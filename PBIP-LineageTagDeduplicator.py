#!/usr/bin/env python3
"""
Power BI PBIP Duplicate LineageTag Fixer (PBIP-LineageTagDeduplicator.py).

Fixes Power BI Desktop deserialization errors such as:
  "Failed to add a deserialized Column object into the model - name: '...',
   detailed error: An object with lineage-tag '<uuid>' already exists in the collection."

Features:
1. Groups `.tmdl` files by Semantic Model (`*.SemanticModel` / `definition` folder) so
   separate semantic models in the same repo never collide with each other.
2. Indexes every `lineageTag:` property inside a semantic model along with its exact
   TMDL object owner path (table, column, measure, hierarchy, level, partition, expression, etc.),
   while skipping DAX/M expression blocks and unresolved Git conflict markers.
3. Detects duplicate `lineageTag` values anywhere within the same semantic model
   (same file or across different table/expression/role `.tmdl` files).
4. Lets you choose which object keeps the original `lineageTag` (or auto-keeps first/last)
   and assigns brand-new unique UUID v4 values (`uuid.uuid4()`) to the duplicates.
5. Leaves `sourceLineageTag` untouched and preserves UTF-8 BOM, CRLF/LF line endings, and formatting.

Standard Library Only — Zero external dependencies required.
"""

import argparse
import os
import re
import sys
import uuid
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional, Set, Tuple

if sys.platform == "win32":
    try:
        os.system("")
    except Exception:
        pass

CLR_RESET = "\033[0m"
CLR_BOLD = "\033[1m"
CLR_YELLOW = "\033[1;33m"
CLR_GREEN = "\033[1;32m"
CLR_RED = "\033[1;31m"
CLR_CYAN = "\033[1;36m"
CLR_DIM = "\033[2m"

IGNORED_DIRS = {".git", "__pycache__", ".vs", "node_modules"}

TMDL_OBJ_PATTERN = re.compile(
    r"^(?P<indent>\s*)(?P<type>table|column|measure|partition|hierarchy|level|"
    r"variation|relationship|role|calculationGroup|calculationItem|perspective|"
    r"cultureInfo|culture|calendar|model|queryGroup|tablePermission|database)(?:\s+(?P<header>.+))?$",
    re.IGNORECASE,
)

# Match ONLY `lineageTag:` (never `sourceLineageTag:`)
LINEAGE_TAG_LINE_RE = re.compile(
    r"^(?P<prefix>\s*[\"']?lineageTag[\"']?\s*:\s*)(?P<rest>.*?)(?P<eol>\r?\n|\r?)$",
    re.IGNORECASE,
)

# Valid TMDL property prefixes used only to detect exit out of multi-line DAX/M bodies
_EXIT_PROP_COLON_RE = re.compile(r"^(?P<key>[A-Za-z_][A-Za-z0-9_]*)\s*:\s*(?P<val>.*)$")
_EXIT_ANNOTATION_RE = re.compile(r"^(?:annotation|extendedProperty)\s+[^=\s]+(?:\s*=.*)?$", re.IGNORECASE)
_EXIT_CHANGED_RE = re.compile(r"^changedProperty\s*=\s*.+$", re.IGNORECASE)
_EXIT_REF_RE = re.compile(r"^ref\s+(?:table|cultureInfo|role|expression|perspective)\s+.+$", re.IGNORECASE)
KNOWN_BOOL_FLAGS = {
    "ishidden",
    "isdefault",
    "iskey",
    "isnullable",
    "isnameinferred",
    "isdatatypeinferred",
    "isavailableinmdx",
    "isdefaultlabel",
    "isdefaultimage",
    "isunique",
    "keepuniquerows",
    "legacyredirects",
    "returnerrorvaluesasnull",
    "discourageimplicitmeasures",
    "isprivate",
    "showasvariationsonly",
}
KNOWN_EXIT_COLON_KEYS = {
    "lineagetag",
    "sourcelineagetag",
    "logicalid",
    "sourcelogicalid",
    "formatstring",
    "formatstringdefinition",
    "datatype",
    "datacategory",
    "summarizeby",
    "sourcecolumn",
    "sortbycolumn",
    "sourceprovidertype",
    "displayfolder",
    "description",
    "querygroup",
    "mode",
    "encoding",
    "detail",
    "defaulthierarchy",
    "relationship",
    "fromcolumn",
    "tocolumn",
    "isactive",
    "dataview",
}


@dataclass
class LineageTagOccurrence:
    file_path: Path
    line_idx: int          # 0-indexed
    raw_value: str
    norm_value: str        # lowercase trimmed value
    prefix: str
    suffix: str
    owner_key: Tuple[Tuple[str, str], ...]
    owner_label: str


@dataclass
class DedupStats:
    models_scanned: int = 0
    tmdl_files_scanned: int = 0
    files_skipped_git_conflicts: int = 0
    files_modified: int = 0
    duplicate_tag_groups_found: int = 0
    duplicate_tag_groups_fixed: int = 0
    duplicate_tag_groups_skipped: int = 0
    lineage_tags_regenerated: int = 0


def get_indent_level(ws: str) -> int:
    return ws.count("\t") * 4 + ws.count(" ")


def unquote_tmdl_name(raw: str) -> str:
    s = raw.strip()
    if len(s) >= 2 and s[0] == "'" and s[-1] == "'":
        return s[1:-1].replace("''", "'")
    if len(s) >= 2 and s[0] == '"' and s[-1] == '"':
        return s[1:-1]
    if len(s) >= 2 and s[0] == "`" and s[-1] == "`":
        return s[1:-1]
    return s


def extract_tmdl_obj_name(header_str: str) -> Tuple[str, bool]:
    """Returns (unquoted_name, header_contains_equals_outside_quotes)."""
    if not header_str:
        return "", False
    in_sq = False
    in_dq = False
    split_pos = None
    i = 0
    while i < len(header_str):
        ch = header_str[i]
        if ch == "'" and not in_dq:
            if in_sq and i + 1 < len(header_str) and header_str[i + 1] == "'":
                i += 2
                continue
            in_sq = not in_sq
        elif ch == '"' and not in_sq:
            in_dq = not in_dq
        elif ch == "=" and not in_sq and not in_dq:
            split_pos = i
            break
        i += 1
    if split_pos is not None:
        return unquote_tmdl_name(header_str[:split_pos].strip()), True
    return unquote_tmdl_name(header_str.strip()), False


def _is_valid_tmdl_obj(m_obj: Optional[re.Match]) -> bool:
    if not m_obj:
        return False
    otype = m_obj.group("type").lower()
    hdr = (m_obj.group("header") or "").strip()
    if hdr.startswith(("=", ":")):
        return False
    if otype not in ("model", "calendar", "database") and not hdr:
        return False
    return True


def _is_tmdl_fence_line(st: str) -> bool:
    return st.startswith("```") or bool(re.search(r"=\s*```", st))


def _looks_like_expr_exit_prop(line: str, stripped: str, ind: int, expr_owner_indent: int, expr_otype: str) -> bool:
    m_nx = TMDL_OBJ_PATTERN.match(line)
    if _is_valid_tmdl_obj(m_nx):
        ot = m_nx.group("type").lower()
        if ind <= expr_owner_indent:
            return True
        if ind <= expr_owner_indent + 4 and ot in ("variation", "hierarchy", "level", "column", "measure", "partition"):
            return True
    if ind <= expr_owner_indent + 4:
        if expr_otype == "table" and ind <= expr_owner_indent:
            return False
        if (
            _EXIT_CHANGED_RE.match(stripped)
            or _EXIT_ANNOTATION_RE.match(stripped)
            or _EXIT_REF_RE.match(stripped)
        ):
            return True
        if re.match(r"^[A-Za-z_][A-Za-z0-9_]*$", stripped) and stripped.lower() in KNOWN_BOOL_FLAGS:
            return True
        m_col = _EXIT_PROP_COLON_RE.match(stripped)
        if m_col:
            kr = m_col.group("key")
            return kr[0].islower() and kr.lower() in KNOWN_EXIT_COLON_KEYS
    return False


def _resolve_scan_root(target_path: Path) -> Path:
    """Expands a table subfolder or single .tmdl file up to its SemanticModel / definition root."""
    p = target_path if target_path.is_dir() else target_path.parent
    for parent in [p] + list(p.parents):
        if parent.name.lower().endswith(".semanticmodel"):
            return target_path if target_path.is_dir() and any(
                d.name.lower().endswith(".semanticmodel") for d in target_path.iterdir() if d.is_dir()
            ) else parent
    for parent in [p] + list(p.parents):
        if parent.name.lower() == "definition":
            return parent
    return p


def _infer_semantic_model_root(file_path: Path, fallback_root: Path) -> Path:
    """Finds the enclosing *.SemanticModel or `definition` scope root for a .tmdl file."""
    for parent in file_path.parents:
        low = parent.name.lower()
        if low.endswith(".semanticmodel"):
            return parent
    for parent in file_path.parents:
        if parent.name.lower() == "definition":
            return parent.parent
    return fallback_root if fallback_root.is_dir() else fallback_root.parent


def collect_tmdl_files_by_model(target_path: Path) -> Dict[Path, List[Path]]:
    """Collects all .tmdl files grouped by Semantic Model root."""
    scan_root = _resolve_scan_root(target_path)
    files_list: List[Path] = []
    for root, dirs, files in os.walk(scan_root):
        dirs[:] = sorted(d for d in dirs if d not in IGNORED_DIRS)
        for fname in sorted(files):
            fp = Path(root) / fname
            if fp.suffix.lower() == ".tmdl":
                files_list.append(fp)

    grouped: Dict[Path, List[Path]] = {}
    for fp in files_list:
        mroot = _infer_semantic_model_root(fp, scan_root)
        grouped.setdefault(mroot, []).append(fp)
    return grouped


def parse_lineage_tags_in_file(
    file_path: Path,
    lines: List[str],
) -> Tuple[List[LineageTagOccurrence], bool]:
    """
    Scans a single .tmdl file for all `lineageTag:` lines and attaches each one
    to its enclosing TMDL object path while skipping DAX/M expression blocks.
    Returns (occurrences, has_git_conflict_markers).
    """
    has_conflicts = any(
        l.strip().startswith(("<<<<<<<", "=======", ">>>>>>>")) for l in lines
    )
    if has_conflicts:
        return [], True

    occs: List[LineageTagOccurrence] = []
    stack: List[Tuple[int, str, str, str]] = []  # (indent, obj_type, norm_name, disp_name)
    in_fence = False
    in_expr_body = False
    expr_owner_indent = -1
    expr_otype = ""

    for i, line in enumerate(lines):
        stripped = line.strip()

        if stripped.startswith("///") and not in_fence:
            continue

        if _is_tmdl_fence_line(stripped):
            if stripped.count("```") % 2 == 1:
                in_fence = not in_fence
            continue

        if in_fence or not stripped:
            continue

        ws = line[: len(line) - len(line.lstrip())]
        ind = get_indent_level(ws)

        if in_expr_body:
            if _looks_like_expr_exit_prop(line, stripped, ind, expr_owner_indent, expr_otype):
                in_expr_body = False
                expr_otype = ""
            else:
                continue

        while stack and stack[-1][0] >= ind:
            stack.pop()

        m_obj = TMDL_OBJ_PATTERN.match(line)
        if _is_valid_tmdl_obj(m_obj):
            otype = m_obj.group("type").lower()
            hdr = m_obj.group("header") or ""
            oname, has_eq = extract_tmdl_obj_name(hdr)
            disp = oname if oname else f"({otype})"
            stack.append((ind, otype, disp.lower(), disp))
            if has_eq and otype in ("table", "measure", "column", "expression", "calculationitem", "partition"):
                in_expr_body = True
                expr_owner_indent = ind
                expr_otype = otype
            continue

        # Detect `source =` / `expression =` / `filterExpression =` / `formatStringDefinition =` body inside objects
        m_eq_start = re.match(r"^(source|expression|filterExpression|formatStringDefinition)\s*=", stripped)
        if m_eq_start and stack:
            in_expr_body = True
            expr_owner_indent = ind
            expr_otype = "prop"
            continue

        m_lt = LINEAGE_TAG_LINE_RE.match(line)
        if not m_lt:
            continue

        prefix = m_lt.group("prefix")
        rest = m_lt.group("rest")
        eol = m_lt.group("eol")

        rest_no_trail = rest.rstrip(" \t")
        trailing_ws = rest[len(rest_no_trail):]
        open_q = ""
        close_q = ""
        inner = rest_no_trail
        if (
            len(rest_no_trail) >= 2
            and rest_no_trail[0] in ('"', "'")
            and rest_no_trail[-1] == rest_no_trail[0]
            and rest_no_trail[0] not in rest_no_trail[1:-1]
        ):
            open_q = rest_no_trail[0]
            close_q = rest_no_trail[-1]
            inner = rest_no_trail[1:-1].strip()

        if not inner:
            continue

        if stack:
            owner_key = tuple((item[1], item[2]) for item in stack)
            owner_label = " -> ".join(
                f"{item[1]} '{item[3]}'" if item[3] and not item[3].startswith("(") else item[1]
                for item in stack
            )
        else:
            owner_key = (("file", file_path.stem.lower()),)
            owner_label = f"file '{file_path.name}'"

        occs.append(
            LineageTagOccurrence(
                file_path=file_path,
                line_idx=i,
                raw_value=inner,
                norm_value=inner.lower(),
                prefix=prefix + open_q,
                suffix=close_q + trailing_ws + eol,
                owner_key=owner_key,
                owner_label=owner_label,
            )
        )

    return occs, False


def _format_rel_path(fp: Path, model_root: Path) -> str:
    try:
        return str(fp.relative_to(model_root))
    except Exception:
        return fp.name


def _generate_unique_guid(used_norm_tags: Set[str]) -> str:
    while True:
        cand = str(uuid.uuid4())
        if cand.lower() not in used_norm_tags:
            used_norm_tags.add(cand.lower())
            return cand


def process_lineage_tag_dedup(
    target_path: Path,
    dry_run: bool,
    auto_fix: bool,
    keep_pref: str,
) -> DedupStats:
    """
    Scans every Semantic Model under target_path, finds duplicate `lineageTag` values,
    lets the user keep one owner's original tag, and regenerates unique UUIDs for duplicates.
    """
    grouped = collect_tmdl_files_by_model(target_path)
    stats = DedupStats()

    if not grouped:
        print(f"\nNo .tmdl files found under '{target_path}'.")
        return stats

    print("\n" + CLR_CYAN + "=" * 80 + CLR_RESET)
    title = "DRY-RUN DUPLICATE LINEAGETAG SCAN" if dry_run else "PBIP DUPLICATE LINEAGETAG FIXER"
    print(f"{CLR_BOLD}  {title}{CLR_RESET}")
    print(f"  Semantic model scope(s) detected: {len(grouped)}")
    print(CLR_CYAN + "=" * 80 + CLR_RESET)

    global_choice: Optional[str] = keep_pref if auto_fix else None  # "first" | "last"
    quit_requested = False

    for m_idx, (model_root, tmdl_files) in enumerate(sorted(grouped.items(), key=lambda kv: str(kv[0]).lower()), 1):
        if quit_requested:
            break

        stats.models_scanned += 1
        print(f"\n{CLR_BOLD}Model [{m_idx}/{len(grouped)}]: {model_root}{CLR_RESET} ({len(tmdl_files)} .tmdl files)")

        file_cache: Dict[Path, Tuple[bool, List[str]]] = {}
        by_tag: Dict[str, List[LineageTagOccurrence]] = {}
        used_norm_tags: Set[str] = set()

        for fp in tmdl_files:
            try:
                raw_bytes = fp.read_bytes()
                has_bom = raw_bytes.startswith(b"\xef\xbb\xbf")
                text = (raw_bytes[3:] if has_bom else raw_bytes).decode("utf-8")
            except Exception as exc:
                print(f"  {CLR_RED}[READ ERROR]{CLR_RESET} {fp}: {exc}")
                continue

            stats.tmdl_files_scanned += 1
            lines = text.splitlines(keepends=True)
            occs, has_conflicts = parse_lineage_tags_in_file(fp, lines)
            if has_conflicts:
                stats.files_skipped_git_conflicts += 1
                print(
                    f"  {CLR_YELLOW}[SKIPPED - GIT CONFLICTS]{CLR_RESET} {_format_rel_path(fp, model_root)} "
                    f"(resolve <<<<<<< markers first)"
                )
                continue

            # Sanity-check: ensure NO `lineageTag:` outside ``` fences was missed
            parsed_lines = {o.line_idx for o in occs}
            in_f_raw = False
            for r_idx, r_line in enumerate(lines):
                rs = r_line.strip()
                if rs.startswith("///") and not in_f_raw:
                    continue
                if _is_tmdl_fence_line(rs):
                    if rs.count("```") % 2 == 1:
                        in_f_raw = not in_f_raw
                    continue
                if not in_f_raw and r_idx not in parsed_lines:
                    m_raw = LINEAGE_TAG_LINE_RE.match(r_line)
                    if m_raw:
                        r_val = m_raw.group("rest").strip().strip("\"'")
                        if r_val:
                            occs.append(
                                LineageTagOccurrence(
                                    file_path=fp,
                                    line_idx=r_idx,
                                    raw_value=r_val,
                                    norm_value=r_val.lower(),
                                    prefix=m_raw.group("prefix"),
                                    suffix=r_line[len(m_raw.group("prefix") + m_raw.group("rest")):],
                                    owner_key=(("file", fp.stem.lower()),),
                                    owner_label=f"{fp.name} (line {r_idx + 1})",
                                )
                            )

            file_cache[fp] = (has_bom, lines)
            for occ in occs:
                by_tag.setdefault(occ.norm_value, []).append(occ)
                used_norm_tags.add(occ.norm_value)

        dup_groups = [
            (tag, occ_list) for tag, occ_list in by_tag.items() if len(occ_list) > 1
        ]
        dup_groups.sort(key=lambda item: (_format_rel_path(item[1][0].file_path, model_root), item[1][0].line_idx))

        if not dup_groups:
            print(f"  {CLR_GREEN}[CLEAN]{CLR_RESET} All {len(used_norm_tags)} lineageTag(s) in this model are unique.")
            continue

        print(f"  {CLR_RED}Found {len(dup_groups)} duplicate lineageTag group(s)!{CLR_RESET}")

        pending_updates: Dict[Path, Dict[int, str]] = {}  # file -> {line_idx: new_line}

        for g_idx, (_, occ_list) in enumerate(dup_groups, 1):
            if quit_requested:
                break

            stats.duplicate_tag_groups_found += 1
            owner_keys = {o.owner_key for o in occ_list}
            same_owner_note = ""
            if len(owner_keys) == 1:
                same_owner_note = (
                    f" {CLR_YELLOW}[WARNING: Identical object path appears {len(occ_list)}x — "
                    f"may also be a duplicate object/property]{CLR_RESET}"
                )

            print(
                f"\n  {CLR_RED}[DUPLICATE #{g_idx}/{len(dup_groups)}]{CLR_RESET} "
                f"lineageTag: {CLR_YELLOW}{occ_list[0].raw_value}{CLR_RESET}{same_owner_note}"
            )
            for idx_o, occ in enumerate(occ_list, 1):
                rel = _format_rel_path(occ.file_path, model_root)
                print(f"    {idx_o} - {occ.owner_label}  ({rel}:{occ.line_idx + 1})")

            if dry_run:
                continue

            keep_idx: Optional[int] = None
            if global_choice == "first":
                keep_idx = 0
                print(f"    {CLR_GREEN}[AUTO-FIRST]{CLR_RESET} Keeping original lineageTag on #1.")
            elif global_choice == "last":
                keep_idx = len(occ_list) - 1
                print(f"    {CLR_GREEN}[AUTO-LAST]{CLR_RESET} Keeping original lineageTag on #{keep_idx + 1}.")
            else:
                while True:
                    ans = input(
                        f"    Choose which KEEPS original lineageTag (1-{len(occ_list)}, "
                        f"1A = Always keep 1st, 2A = Always keep last, s = Skip, q = Save & quit): "
                    ).strip().lower()
                    if ans in ("s", "skip"):
                        keep_idx = None
                        break
                    if ans in ("q", "quit"):
                        keep_idx = None
                        quit_requested = True
                        break
                    if ans == "1a":
                        global_choice = "first"
                        keep_idx = 0
                        break
                    if ans in ("2a", "la"):
                        global_choice = "last"
                        keep_idx = len(occ_list) - 1
                        break
                    if ans.isdigit() and 1 <= int(ans) <= len(occ_list):
                        keep_idx = int(ans) - 1
                        break
                    print(f"    Invalid input. Enter 1-{len(occ_list)}, 1A, 2A, s, or q.")

            if keep_idx is None:
                stats.duplicate_tag_groups_skipped += 1
                if not quit_requested:
                    print(f"    {CLR_YELLOW}Skipped.{CLR_RESET}")
                continue

            stats.duplicate_tag_groups_fixed += 1
            for idx_o, occ in enumerate(occ_list):
                if idx_o == keep_idx:
                    continue
                new_guid = _generate_unique_guid(used_norm_tags)
                new_line = f"{occ.prefix}{new_guid}{occ.suffix}"
                pending_updates.setdefault(occ.file_path, {})[occ.line_idx] = new_line
                stats.lineage_tags_regenerated += 1
                rel = _format_rel_path(occ.file_path, model_root)
                print(
                    f"    {CLR_GREEN}[REGENERATED]{CLR_RESET} #{idx_o + 1} ({occ.owner_label}, {rel}:{occ.line_idx + 1}) "
                    f"-> {new_guid}"
                )

        if not dry_run and pending_updates:
            for fp, line_map in sorted(pending_updates.items(), key=lambda kv: str(kv[0]).lower()):
                has_bom, lines = file_cache[fp]
                updated_lines = list(lines)
                for l_idx, new_line in line_map.items():
                    updated_lines[l_idx] = new_line
                encoded = "".join(updated_lines).encode("utf-8")
                if has_bom:
                    encoded = b"\xef\xbb\xbf" + encoded
                fp.write_bytes(encoded)
                stats.files_modified += 1
                print(f"  {CLR_GREEN}[SAVED]{CLR_RESET} {fp} ({len(line_map)} lineageTag(s) updated)")

    print("\n" + CLR_CYAN + "=" * 80 + CLR_RESET)
    print(CLR_BOLD + ("  DRY-RUN SUMMARY" if dry_run else "  FINAL SUMMARY") + CLR_RESET)
    print(CLR_CYAN + "=" * 80 + CLR_RESET)
    print(f"  Semantic models scanned        : {stats.models_scanned}")
    print(f"  TMDL files scanned             : {stats.tmdl_files_scanned}")
    print(f"  Files skipped (Git conflicts)  : {stats.files_skipped_git_conflicts}")
    print(f"  Files modified                 : {stats.files_modified}")
    print(f"  Duplicate lineageTag groups    : {stats.duplicate_tag_groups_found}")
    if not dry_run:
        print(f"  Duplicate groups fixed         : {stats.duplicate_tag_groups_fixed}")
        print(f"  Duplicate groups skipped       : {stats.duplicate_tag_groups_skipped}")
        print(f"  New unique lineageTags written : {stats.lineage_tags_regenerated}")

    return stats


def choose_menu_option() -> Optional[str]:
    print("\n" + CLR_CYAN + "=" * 80 + CLR_RESET)
    print(CLR_BOLD + "  Power BI PBIP Duplicate LineageTag Fixer" + CLR_RESET)
    print(CLR_CYAN + "=" * 80 + CLR_RESET)
    print("  1 - Find & Fix Duplicate LineageTags Interactively (choose which object keeps original)")
    print("  2 - Auto-Fix All Duplicate LineageTags (keep 1st occurrence, assign new UUIDs to rest)")
    print("  3 - Dry-Run Scan Only (report duplicate LineageTags without modifying files)")
    print("  4 - Exit")
    while True:
        c = input("Enter option (1, 2, 3, or 4): ").strip()
        if c in ("1", "2", "3"):
            return c
        if c == "4":
            return None
        print("Invalid input. Please enter 1, 2, 3, or 4.")


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Find and fix duplicate lineageTag UUIDs across Power BI PBIP semantic models."
    )
    parser.add_argument("path", nargs="?", help="Path to PBIP project folder, .SemanticModel, definition folder, or .tmdl file.")
    parser.add_argument(
        "--auto-fix",
        action="store_true",
        help="Automatically regenerate unique UUIDs for duplicate lineageTag occurrences without prompting.",
    )
    parser.add_argument(
        "--keep",
        choices=["first", "last"],
        default="first",
        help="Which occurrence keeps the original lineageTag in --auto-fix mode (default: first).",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Scan and report duplicate lineageTags without modifying any files.",
    )
    args = parser.parse_args()

    path_str = args.path or input("Enter PBIP folder or SemanticModel path: ").strip()
    path_str = path_str.strip("\"'")
    if not path_str:
        print("Error: No path provided.", file=sys.stderr)
        sys.exit(1)

    target_path = Path(path_str)
    if not target_path.exists():
        print(f"Error: Path '{path_str}' does not exist.", file=sys.stderr)
        sys.exit(1)

    if args.dry_run or args.auto_fix:
        process_lineage_tag_dedup(
            target_path=target_path,
            dry_run=args.dry_run,
            auto_fix=args.auto_fix,
            keep_pref=args.keep,
        )
        return

    while True:
        sel = choose_menu_option()
        if sel is None:
            print("\nExiting. Goodbye!")
            return
        if sel == "1":
            process_lineage_tag_dedup(target_path, dry_run=False, auto_fix=False, keep_pref="first")
        elif sel == "2":
            process_lineage_tag_dedup(target_path, dry_run=False, auto_fix=True, keep_pref="first")
        elif sel == "3":
            process_lineage_tag_dedup(target_path, dry_run=True, auto_fix=False, keep_pref="first")


if __name__ == "__main__":
    main()
