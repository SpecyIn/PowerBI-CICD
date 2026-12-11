#!/usr/bin/env python3
"""
Power BI PBIP Database Path Resolution Fixer (PBIP-PathResolutionFixer.py).

Fixes Power BI Desktop deserialization / path resolution errors such as:
  "Cannot resolve all the paths while de-serializing Database.
   Resolution Errors:
     Property FromColumn of object 'relationship 88a47b4e-6bd9-a55a-3ec2-8c926c60794d'
     refers to an object which cannot be found"

Also detects and resolves ALL other broken TMDL object-path references per Semantic Model:
1. `relationships.tmdl`: `fromColumn` / `toColumn` pointing to missing tables, missing columns,
   or case/quoting mismatches (offers auto-repair on exact case match or fuzzy suggestions,
   or deleting the orphaned relationship along with any `variation` block tied to it).
2. `tables/*.tmdl` -> `variation`: `defaultHierarchy` pointing to missing `LocalDateTable_*`
   or missing `Hierarchy`, and `relationship: <guid>` pointing to a missing relationship.
3. `tables/*.tmdl` -> `column`: `sortByColumn` pointing to a missing/renamed column.
4. `tables/*.tmdl` -> `hierarchy` -> `level`: `column:` pointing to a missing column.
5. `model.tmdl`: `ref table` / `ref role` / `ref cultureInfo` / `ref expression` pointing to
   missing objects (and alerts on tables in `tables/*.tmdl` missing from `model.tmdl`).

Preserves UTF-8 BOM, CRLF/LF line endings, and clean TMDL formatting.
Standard Library Only — Zero external dependencies required.
"""

import argparse
import difflib
import os
import re
import sys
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
REF_LINE_RE = re.compile(
    r"^(?P<indent>\s*)ref\s+(?P<kind>table|cultureInfo|role|expression|perspective)\s+(?P<name>.+?)(?P<eol>\r?\n|\r?)$",
    re.IGNORECASE,
)
PROP_COLON_RE = re.compile(r"^(?P<indent>\s*)(?P<key>[A-Za-z_][A-Za-z0-9_]*)\s*:\s*(?P<val>.*?)(?P<eol>\r?\n|\r?)$")


@dataclass
class TableInfo:
    exact_name: str
    file_path: Path
    columns: Dict[str, str] = field(default_factory=dict)       # norm_col -> exact_col
    hierarchies: Dict[str, str] = field(default_factory=dict)   # norm_hier -> exact_hier


@dataclass
class ModelSchema:
    model_root: Path
    tmdl_files: List[Path]
    tables: Dict[str, TableInfo] = field(default_factory=dict)  # norm_table -> TableInfo
    relationships: Dict[str, Tuple[Path, int, int]] = field(default_factory=dict)  # norm_id -> (file, start, end)
    roles: Set[str] = field(default_factory=set)
    cultures: Set[str] = field(default_factory=set)
    expressions: Set[str] = field(default_factory=set)
    perspectives: Set[str] = field(default_factory=set)
    git_conflict_files: Set[Path] = field(default_factory=set)


@dataclass
class PathStats:
    models_scanned: int = 0
    files_modified: int = 0
    files_skipped_git_conflicts: int = 0
    issues_found: int = 0
    issues_fixed: int = 0
    issues_skipped: int = 0


def detect_eol(lines: List[str]) -> str:
    for l in lines:
        if l.endswith("\r\n"):
            return "\r\n"
    return "\n"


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


def quote_tmdl_ident(name: str) -> str:
    if not name:
        return "''"
    if re.match(r"^[A-Za-z_][A-Za-z0-9_]*$", name):
        return name
    return "'" + name.replace("'", "''") + "'"


def extract_tmdl_name(header_str: str) -> Tuple[str, bool]:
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


def parse_tmdl_dot_ref(ref_str: str) -> Tuple[Optional[str], Optional[str]]:
    """Parses `Table.Column` or `'Table Name'.'Column Name'`."""
    s = ref_str.strip()
    if not s:
        return None, None
    in_sq = False
    dot_pos = None
    i = 0
    while i < len(s):
        ch = s[i]
        if ch == "'":
            if in_sq and i + 1 < len(s) and s[i + 1] == "'":
                i += 2
                continue
            in_sq = not in_sq
        elif ch == "." and not in_sq:
            dot_pos = i
            break
        i += 1
    if dot_pos is None:
        return None, None
    return (unquote_tmdl_name(s[:dot_pos]) or None), (unquote_tmdl_name(s[dot_pos + 1 :]) or None)


def format_tmdl_dot_ref(table_name: str, member_name: str) -> str:
    return f"{quote_tmdl_ident(table_name)}.{quote_tmdl_ident(member_name)}"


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


def _infer_semantic_model_root(file_path: Path, fallback_root: Path) -> Path:
    for parent in file_path.parents:
        if parent.name.lower().endswith(".semanticmodel"):
            return parent
    for parent in file_path.parents:
        if parent.name.lower() == "definition":
            return parent.parent
    return fallback_root if fallback_root.is_dir() else fallback_root.parent


def collect_tmdl_by_model(target_path: Path) -> Dict[Path, List[Path]]:
    files_list: List[Path] = []
    if target_path.is_file():
        if target_path.suffix.lower() == ".tmdl":
            files_list.append(target_path)
    else:
        for root, dirs, files in os.walk(target_path):
            dirs[:] = sorted(d for d in dirs if d not in IGNORED_DIRS)
            for fname in sorted(files):
                fp = Path(root) / fname
                if fp.suffix.lower() == ".tmdl":
                    files_list.append(fp)

    grouped: Dict[Path, List[Path]] = {}
    for fp in files_list:
        grouped.setdefault(_infer_semantic_model_root(fp, target_path), []).append(fp)
    return grouped


def read_utf8_lines(fp: Path) -> Tuple[bool, List[str]]:
    raw = fp.read_bytes()
    has_bom = raw.startswith(b"\xef\xbb\xbf")
    text = (raw[3:] if has_bom else raw).decode("utf-8")
    return has_bom, text.splitlines(keepends=True)


def write_utf8_lines(fp: Path, lines: List[str], has_bom: bool) -> None:
    encoded = "".join(lines).encode("utf-8")
    if has_bom:
        encoded = b"\xef\xbb\xbf" + encoded
    fp.write_bytes(encoded)


def collapse_excessive_blanks(lines: List[str], eol: str) -> List[str]:
    out: List[str] = []
    run = 0
    for l in lines:
        if not l.strip():
            run += 1
            if run <= 1:
                out.append(eol if l.endswith("\n") else l)
        else:
            run = 0
            out.append(l)
    return out


def build_model_schema(model_root: Path, tmdl_files: List[Path]) -> ModelSchema:
    schema = ModelSchema(model_root=model_root, tmdl_files=tmdl_files)
    for fp in tmdl_files:
        try:
            _, lines = read_utf8_lines(fp)
        except Exception:
            continue

        if any(l.strip().startswith(("<<<<<<<", "=======", ">>>>>>>")) for l in lines):
            schema.git_conflict_files.add(fp)
            continue

        in_fence = False
        in_expr = False
        expr_indent = -1
        stack: List[Tuple[int, str, str]] = []  # (indent, obj_type, norm_name)

        n = len(lines)
        i = 0
        while i < n:
            line = lines[i]
            st = line.strip()
            if "```" in st:
                if st.count("```") % 2 == 1:
                    in_fence = not in_fence
                i += 1
                continue
            if in_fence or not st or st.startswith("///"):
                i += 1
                continue

            ind = get_indent_level(line[: len(line) - len(line.lstrip())])
            if in_expr:
                m_nx = TMDL_OBJ_PATTERN.match(line)
                if _is_valid_tmdl_obj(m_nx) and ind <= expr_indent:
                    in_expr = False
                elif re.match(r"^(?:[a-z][A-Za-z0-9_]*\s*:|annotation\s|changedProperty\s*=|extendedProperty\s)", st) and ind <= expr_indent + 4:
                    in_expr = False
                else:
                    i += 1
                    continue

            while stack and stack[-1][0] >= ind:
                stack.pop()

            m = TMDL_OBJ_PATTERN.match(line)
            if _is_valid_tmdl_obj(m):
                otype = m.group("type").lower()
                oname, has_eq = extract_tmdl_name(m.group("header") or "")
                norm = oname.lower()
                stack.append((ind, otype, norm))

                cur_tbl = next((it[2] for it in reversed(stack) if it[1] == "table"), None)
                if otype == "table" and norm:
                    if norm not in schema.tables:
                        schema.tables[norm] = TableInfo(exact_name=oname, file_path=fp)
                elif otype == "column" and norm and cur_tbl and cur_tbl in schema.tables:
                    schema.tables[cur_tbl].columns[norm] = oname
                elif otype == "hierarchy" and norm and cur_tbl and cur_tbl in schema.tables:
                    schema.tables[cur_tbl].hierarchies[norm] = oname
                elif otype == "role" and norm:
                    schema.roles.add(norm)
                elif otype in ("cultureinfo", "culture") and norm:
                    schema.cultures.add(norm)
                elif otype == "expression" and norm and len(stack) == 1:
                    schema.expressions.add(norm)
                elif otype == "perspective" and norm:
                    schema.perspectives.add(norm)
                elif otype == "relationship" and norm:
                    # Find end of this relationship block
                    j = i + 1
                    while j < n:
                        js = lines[j].strip()
                        if js and not js.startswith("///"):
                            jind = get_indent_level(lines[j][: len(lines[j]) - len(lines[j].lstrip())])
                            if jind <= ind:
                                break
                        j += 1
                    schema.relationships[norm] = (fp, i, j)

                if has_eq and otype in ("measure", "column", "expression", "calculationitem", "partition"):
                    in_expr = True
                    expr_indent = ind
            elif re.match(r"^(source|expression|filterExpression)\s*=", st):
                in_expr = True
                expr_indent = ind

            i += 1

    return schema


def _find_best_column_match(tbl_info: TableInfo, missing_col: str) -> Optional[str]:
    low = missing_col.lower()
    if low in tbl_info.columns:
        return tbl_info.columns[low]
    matches = difflib.get_close_matches(low, list(tbl_info.columns.keys()), n=1, cutoff=0.75)
    if matches:
        return tbl_info.columns[matches[0]]
    return None


def _prompt_action(prompt_text: str, valid_keys: List[str]) -> str:
    vset = {k.lower() for k in valid_keys}
    while True:
        ans = input(prompt_text).strip().lower()
        if ans in vset:
            return ans
        print(f"    Invalid input. Valid choices: {', '.join(valid_keys)}")


def fix_relationships_paths(
    schema: ModelSchema,
    dry_run: bool,
    auto_fix: bool,
    stats: PathStats,
) -> Set[str]:
    """
    Validates & fixes `fromColumn` / `toColumn` references across relationship blocks.
    Returns lowercase set of relationship IDs deleted so linked `variation` blocks can also be cleaned.
    """
    deleted_rel_ids: Set[str] = set()
    rel_files = sorted({fp for fp, _, _ in schema.relationships.values()}, key=lambda p: str(p).lower())

    for rel_file in rel_files:
        try:
            has_bom, lines = read_utf8_lines(rel_file)
        except Exception:
            continue

        eol = detect_eol(lines)
        n = len(lines)
        blocks_to_delete: List[Tuple[int, int]] = []
        line_replacements: Dict[int, str] = {}
        global_auto_delete = auto_fix
        file_changed = False

        # Collect relationship blocks in this file
        rel_blocks: List[Tuple[str, int, int]] = []
        i = 0
        while i < n:
            m = TMDL_OBJ_PATTERN.match(lines[i])
            if _is_valid_tmdl_obj(m) and m.group("type").lower() == "relationship":
                rid, _ = extract_tmdl_name(m.group("header") or "")
                ind = get_indent_level(m.group("indent"))
                j = i + 1
                while j < n:
                    js = lines[j].strip()
                    if js and not js.startswith("///"):
                        jind = get_indent_level(lines[j][: len(lines[j]) - len(lines[j].lstrip())])
                        if jind <= ind:
                            break
                    j += 1
                rel_blocks.append((rid, i, j))
                i = j
                continue
            i += 1

        for rid, b_start, b_end in rel_blocks:
            from_line_idx: Optional[int] = None
            to_line_idx: Optional[int] = None
            from_raw = ""
            to_raw = ""
            for li in range(b_start + 1, b_end):
                pm = PROP_COLON_RE.match(lines[li])
                if not pm:
                    continue
                pk = pm.group("key").lower()
                if pk == "fromcolumn":
                    from_line_idx = li
                    from_raw = pm.group("val").strip()
                elif pk == "tocolumn":
                    to_line_idx = li
                    to_raw = pm.group("val").strip()

            endpoints = [("FromColumn", from_line_idx, from_raw), ("ToColumn", to_line_idx, to_raw)]
            auto_fixable_lines: Dict[int, Tuple[str, str, str]] = {}
            unresolvable_reasons: List[str] = []

            for label, l_idx, raw_ref in endpoints:
                if l_idx is None:
                    unresolvable_reasons.append(f"Missing `{label}` property")
                    continue
                t_name, c_name = parse_tmdl_dot_ref(raw_ref)
                if not t_name or not c_name:
                    unresolvable_reasons.append(f"{label} invalid syntax: `{raw_ref}`")
                    continue
                tl, cl = t_name.lower(), c_name.lower()
                if tl not in schema.tables:
                    unresolvable_reasons.append(f"{label} `{raw_ref}`: table '{t_name}' does not exist in tables/*.tmdl")
                    continue
                t_info = schema.tables[tl]
                if cl in t_info.columns:
                    exact_t = t_info.exact_name
                    exact_c = t_info.columns[cl]
                    canonical_ref = format_tmdl_dot_ref(exact_t, exact_c)
                    if t_name != exact_t or c_name != exact_c:
                        auto_fixable_lines[l_idx] = (label, raw_ref, canonical_ref)
                    continue
                fuzzy_col = _find_best_column_match(t_info, c_name)
                hint = f" (closest match: `{format_tmdl_dot_ref(t_info.exact_name, fuzzy_col)}`)" if fuzzy_col else ""
                unresolvable_reasons.append(
                    f"{label} `{raw_ref}`: column '{c_name}' not found in table '{t_info.exact_name}'{hint}"
                )

            if not auto_fixable_lines and not unresolvable_reasons:
                continue

            stats.issues_found += 1
            print(
                f"\n  {CLR_RED}[BROKEN RELATIONSHIP]{CLR_RESET} relationship '{rid}' "
                f"({rel_file.name}:{b_start + 1}-{b_end})"
            )
            if from_raw or to_raw:
                print(f"    Current path: {from_raw or '?'} -> {to_raw or '?'}")
            for _, old_r, new_r in auto_fixable_lines.values():
                print(f"    {CLR_YELLOW}[CASE MISMATCH]{CLR_RESET} `{old_r}` -> actual `{new_r}`")
            for msg in unresolvable_reasons:
                print(f"    {CLR_RED}[MISSING OBJECT]{CLR_RESET} {msg}")

            if dry_run:
                continue

            if not unresolvable_reasons and auto_fixable_lines:
                # Only case/quoting fixes needed
                do_fix = auto_fix
                if not do_fix:
                    ans = _prompt_action("    Fix case/quoting to match actual table & column? (y = Yes, s = Skip): ", ["y", "s"])
                    do_fix = ans == "y"
                if do_fix:
                    for l_idx, (_, _, new_ref) in auto_fixable_lines.items():
                        pm = PROP_COLON_RE.match(lines[l_idx])
                        if pm:
                            line_replacements[l_idx] = f"{pm.group('indent')}{pm.group('key')}: {new_ref}{pm.group('eol')}"
                    file_changed = True
                    stats.issues_fixed += 1
                    print(f"    {CLR_GREEN}[FIXED]{CLR_RESET} Updated endpoint casing/quoting.")
                else:
                    stats.issues_skipped += 1
                continue

            # Unresolvable missing table/column -> Delete orphaned relationship OR re-map manually
            if global_auto_delete:
                ans = "1"
                print(f"    {CLR_GREEN}[AUTO-DELETE]{CLR_RESET} Deleting orphaned relationship '{rid}'.")
            else:
                print("    Actions:")
                print("      1 - Delete this broken relationship (also cleans linked column variation if any)")
                print("      1A - Delete ALL broken/orphaned relationships in this file")
                print("      2 - Replace FromColumn / ToColumn manually")
                print("      s - Skip")
                ans = _prompt_action("    Choose action (1, 1A, 2, s): ", ["1", "1a", "2", "s"])
                if ans == "1a":
                    global_auto_delete = True
                    ans = "1"

            if ans == "1":
                blocks_to_delete.append((b_start, b_end))
                deleted_rel_ids.add(rid.lower())
                file_changed = True
                stats.issues_fixed += 1
                print(f"    {CLR_GREEN}[DELETED]{CLR_RESET} Marked relationship '{rid}' for removal.")
            elif ans == "2":
                new_from = input(f"    Enter new FromColumn [{from_raw}]: ").strip() or from_raw
                new_to = input(f"    Enter new ToColumn   [{to_raw}]: ").strip() or to_raw
                if from_line_idx is not None and new_from != from_raw:
                    pm = PROP_COLON_RE.match(lines[from_line_idx])
                    if pm:
                        line_replacements[from_line_idx] = f"{pm.group('indent')}{pm.group('key')}: {new_from}{pm.group('eol')}"
                        file_changed = True
                if to_line_idx is not None and new_to != to_raw:
                    pm = PROP_COLON_RE.match(lines[to_line_idx])
                    if pm:
                        line_replacements[to_line_idx] = f"{pm.group('indent')}{pm.group('key')}: {new_to}{pm.group('eol')}"
                        file_changed = True
                if file_changed:
                    stats.issues_fixed += 1
                else:
                    stats.issues_skipped += 1
            else:
                stats.issues_skipped += 1

        if file_changed and not dry_run:
            del_indices: Set[int] = set()
            for ds, de in blocks_to_delete:
                for k in range(ds, de):
                    del_indices.add(k)
            new_lines = [
                line_replacements.get(idx, line)
                for idx, line in enumerate(lines)
                if idx not in del_indices
            ]
            cleaned = collapse_excessive_blanks(new_lines, eol)
            write_utf8_lines(rel_file, cleaned, has_bom)
            stats.files_modified += 1
            print(f"  {CLR_GREEN}[SAVED]{CLR_RESET} {rel_file}")

    return deleted_rel_ids


def fix_table_path_references(
    schema: ModelSchema,
    deleted_rel_ids: Set[str],
    dry_run: bool,
    auto_fix: bool,
    stats: PathStats,
) -> None:
    """
    Validates & fixes broken `variation` (`defaultHierarchy` / `relationship`),
    `sortByColumn`, and `hierarchy -> level -> column` paths inside `tables/*.tmdl`.
    """
    active_rel_ids = set(schema.relationships.keys()) - deleted_rel_ids
    table_files = sorted({t.file_path for t in schema.tables.values()}, key=lambda p: str(p).lower())

    for tf in table_files:
        try:
            has_bom, lines = read_utf8_lines(tf)
        except Exception:
            continue

        eol = detect_eol(lines)
        n = len(lines)
        del_indices: Set[int] = set()
        line_replacements: Dict[int, str] = {}
        file_changed = False
        in_fence = False
        in_expr = False
        expr_indent = -1
        cur_table_norm: Optional[str] = None

        # Track blocks inside table: (indent, obj_type, name, start_idx)
        stack: List[Tuple[int, str, str, int]] = []
        blocks: List[Tuple[Optional[str], str, str, int, int, int]] = []  # (table_norm, type, name, indent, start, end)

        i = 0
        while i < n:
            line = lines[i]
            st = line.strip()
            if "```" in st:
                if st.count("```") % 2 == 1:
                    in_fence = not in_fence
                i += 1
                continue
            if in_fence or not st or st.startswith("///"):
                i += 1
                continue

            ind = get_indent_level(line[: len(line) - len(line.lstrip())])
            if in_expr:
                m_nx = TMDL_OBJ_PATTERN.match(line)
                if _is_valid_tmdl_obj(m_nx) and ind <= expr_indent:
                    in_expr = False
                elif re.match(r"^(?:[a-z][A-Za-z0-9_]*\s*:|annotation\s|changedProperty\s*=|extendedProperty\s)", st) and ind <= expr_indent + 4:
                    in_expr = False
                else:
                    i += 1
                    continue

            while stack and stack[-1][0] >= ind:
                c_ind, c_type, c_name, c_start = stack.pop()
                t_ctx = next((it[2] for it in reversed(stack) if it[1] == "table"), cur_table_norm)
                blocks.append((t_ctx, c_type, c_name, c_ind, c_start, i))

            m = TMDL_OBJ_PATTERN.match(line)
            if _is_valid_tmdl_obj(m):
                otype = m.group("type").lower()
                oname, has_eq = extract_tmdl_name(m.group("header") or "")
                if otype == "table":
                    cur_table_norm = oname.lower()
                stack.append((ind, otype, oname.lower() if otype == "table" else oname, i))
                if has_eq and otype in ("measure", "column", "expression", "calculationitem", "partition"):
                    in_expr = True
                    expr_indent = ind
            elif re.match(r"^(source|expression|filterExpression)\s*=", st):
                in_expr = True
                expr_indent = ind
            i += 1

        while stack:
            c_ind, c_type, c_name, c_start = stack.pop()
            t_ctx = next((it[2] for it in reversed(stack) if it[1] == "table"), cur_table_norm)
            blocks.append((t_ctx, c_type, c_name, c_ind, c_start, n))

        # 1. Check variation blocks (`defaultHierarchy` / `relationship`)
        for t_norm, btype, bname, bind, bstart, bend in blocks:
            if bstart in del_indices:
                continue

            if btype == "variation":
                reasons: List[str] = []
                was_deleted_rel = False
                for li in range(bstart + 1, bend):
                    pm = PROP_COLON_RE.match(lines[li])
                    if not pm:
                        continue
                    pk = pm.group("key").lower()
                    pv = pm.group("val").strip()
                    if pk == "relationship":
                        rid_l = unquote_tmdl_name(pv).lower()
                        if rid_l not in active_rel_ids:
                            reasons.append(f"`relationship: {pv}` refers to missing relationship")
                            if rid_l in deleted_rel_ids:
                                was_deleted_rel = True
                    elif pk == "defaulthierarchy":
                        ht, hh = parse_tmdl_dot_ref(pv)
                        if not ht or not hh:
                            reasons.append(f"`defaultHierarchy: {pv}` invalid syntax")
                        elif ht.lower() not in schema.tables:
                            reasons.append(f"`defaultHierarchy: {pv}` -> missing table '{ht}'")
                        elif hh.lower() not in schema.tables[ht.lower()].hierarchies:
                            reasons.append(f"`defaultHierarchy: {pv}` -> missing hierarchy '{hh}' in '{ht}'")

                if not reasons:
                    continue

                stats.issues_found += 1
                print(
                    f"\n  {CLR_RED}[BROKEN VARIATION]{CLR_RESET} {tf.name} variation '{bname}' (lines {bstart + 1}-{bend}):"
                )
                for r in reasons:
                    print(f"    {r}")

                if dry_run:
                    continue

                if auto_fix or was_deleted_rel:
                    ans = "y"
                else:
                    ans = _prompt_action("    Remove this broken variation block? (y = Yes, s = Skip): ", ["y", "s"])
                if ans == "y":
                    for li in range(bstart, bend):
                        del_indices.add(li)
                    file_changed = True
                    stats.issues_fixed += 1
                    print(f"    {CLR_GREEN}[REMOVED]{CLR_RESET} Deleted broken variation '{bname}'.")
                else:
                    stats.issues_skipped += 1

            elif btype == "column" and t_norm and t_norm in schema.tables:
                t_info = schema.tables[t_norm]
                for li in range(bstart + 1, bend):
                    pm = PROP_COLON_RE.match(lines[li])
                    if not pm or pm.group("key").lower() != "sortbycolumn":
                        continue
                    sort_col = unquote_tmdl_name(pm.group("val").strip())
                    if sort_col.lower() in t_info.columns:
                        exact = t_info.columns[sort_col.lower()]
                        if sort_col != exact:
                            stats.issues_found += 1
                            print(
                                f"\n  {CLR_YELLOW}[SORTBY CASE MISMATCH]{CLR_RESET} {tf.name}:{li + 1} "
                                f"`sortByColumn: {sort_col}` -> `{exact}`"
                            )
                            if not dry_run:
                                if auto_fix or _prompt_action("    Fix case? (y/s): ", ["y", "s"]) == "y":
                                    line_replacements[li] = f"{pm.group('indent')}{pm.group('key')}: {quote_tmdl_ident(exact)}{pm.group('eol')}"
                                    file_changed = True
                                    stats.issues_fixed += 1
                                else:
                                    stats.issues_skipped += 1
                    else:
                        stats.issues_found += 1
                        print(
                            f"\n  {CLR_RED}[BROKEN SORTBYCOLUMN]{CLR_RESET} {tf.name}:{li + 1} on column '{bname}': "
                            f"`sortByColumn: {sort_col}` not found in table '{t_info.exact_name}'"
                        )
                        if not dry_run:
                            if auto_fix or _prompt_action("    Remove broken `sortByColumn` line? (y/s): ", ["y", "s"]) == "y":
                                del_indices.add(li)
                                file_changed = True
                                stats.issues_fixed += 1
                            else:
                                stats.issues_skipped += 1

            elif btype == "level" and t_norm and t_norm in schema.tables:
                t_info = schema.tables[t_norm]
                for li in range(bstart + 1, bend):
                    pm = PROP_COLON_RE.match(lines[li])
                    if not pm or pm.group("key").lower() != "column":
                        continue
                    lvl_col = unquote_tmdl_name(pm.group("val").strip())
                    if lvl_col.lower() in t_info.columns:
                        exact = t_info.columns[lvl_col.lower()]
                        if lvl_col != exact:
                            stats.issues_found += 1
                            print(
                                f"\n  {CLR_YELLOW}[LEVEL COLUMN CASE]{CLR_RESET} {tf.name}:{li + 1} "
                                f"level '{bname}' column `{lvl_col}` -> `{exact}`"
                            )
                            if not dry_run:
                                if auto_fix or _prompt_action("    Fix case? (y/s): ", ["y", "s"]) == "y":
                                    line_replacements[li] = f"{pm.group('indent')}{pm.group('key')}: {quote_tmdl_ident(exact)}{pm.group('eol')}"
                                    file_changed = True
                                    stats.issues_fixed += 1
                                else:
                                    stats.issues_skipped += 1
                    else:
                        stats.issues_found += 1
                        print(
                            f"\n  {CLR_RED}[BROKEN HIERARCHY LEVEL]{CLR_RESET} {tf.name}:{li + 1} level '{bname}': "
                            f"column `{lvl_col}` not found in '{t_info.exact_name}'"
                        )
                        if not dry_run:
                            if auto_fix or _prompt_action("    Remove broken level block? (y/s): ", ["y", "s"]) == "y":
                                for k in range(bstart, bend):
                                    del_indices.add(k)
                                file_changed = True
                                stats.issues_fixed += 1
                            else:
                                stats.issues_skipped += 1

        if file_changed and not dry_run:
            new_lines = [
                line_replacements.get(idx, line)
                for idx, line in enumerate(lines)
                if idx not in del_indices
            ]
            cleaned = collapse_excessive_blanks(new_lines, eol)
            write_utf8_lines(tf, cleaned, has_bom)
            stats.files_modified += 1
            print(f"  {CLR_GREEN}[SAVED]{CLR_RESET} {tf}")


def fix_model_tmdl_refs(
    schema: ModelSchema,
    dry_run: bool,
    auto_fix: bool,
    stats: PathStats,
) -> None:
    """Checks `model.tmdl` `ref table` / `ref role` / `ref cultureInfo` / `ref expression` / `ref perspective`."""
    model_files = [fp for fp in schema.tmdl_files if fp.name.lower() == "model.tmdl"]
    for mf in model_files:
        if mf in schema.git_conflict_files:
            continue
        try:
            has_bom, lines = read_utf8_lines(mf)
        except Exception:
            continue

        eol = detect_eol(lines)
        del_indices: Set[int] = set()
        line_replacements: Dict[int, str] = {}
        seen_table_refs: Set[str] = set()
        file_changed = False

        for idx, line in enumerate(lines):
            rm = REF_LINE_RE.match(line)
            if not rm:
                continue
            rkind = rm.group("kind").lower()
            rname = unquote_tmdl_name(rm.group("name"))
            rnorm = rname.lower()

            if rkind == "table":
                seen_table_refs.add(rnorm)
                if rnorm not in schema.tables:
                    stats.issues_found += 1
                    print(f"\n  {CLR_RED}[ORPHAN REF TABLE]{CLR_RESET} {mf.name}:{idx + 1}: `ref table {rname}` does not exist on disk.")
                    if not dry_run:
                        if auto_fix or _prompt_action("    Remove orphan `ref table` line? (y/s): ", ["y", "s"]) == "y":
                            del_indices.add(idx)
                            file_changed = True
                            stats.issues_fixed += 1
                        else:
                            stats.issues_skipped += 1
                else:
                    exact = schema.tables[rnorm].exact_name
                    if rname != exact:
                        stats.issues_found += 1
                        print(f"\n  {CLR_YELLOW}[REF TABLE CASE]{CLR_RESET} {mf.name}:{idx + 1}: `ref table {rname}` -> `{exact}`")
                        if not dry_run:
                            if auto_fix or _prompt_action("    Fix case? (y/s): ", ["y", "s"]) == "y":
                                line_replacements[idx] = f"{rm.group('indent')}ref table {quote_tmdl_ident(exact)}{rm.group('eol')}"
                                file_changed = True
                                stats.issues_fixed += 1
                            else:
                                stats.issues_skipped += 1
            elif rkind == "role" and schema.roles and rnorm not in schema.roles:
                stats.issues_found += 1
                print(f"\n  {CLR_RED}[ORPHAN REF ROLE]{CLR_RESET} {mf.name}:{idx + 1}: `ref role {rname}` not found in roles.")
                if not dry_run:
                    if auto_fix or _prompt_action("    Remove orphan `ref role`? (y/s): ", ["y", "s"]) == "y":
                        del_indices.add(idx)
                        file_changed = True
                        stats.issues_fixed += 1
                    else:
                        stats.issues_skipped += 1
            elif rkind == "cultureinfo" and schema.cultures and rnorm not in schema.cultures:
                stats.issues_found += 1
                print(f"\n  {CLR_RED}[ORPHAN REF CULTURE]{CLR_RESET} {mf.name}:{idx + 1}: `ref cultureInfo {rname}` not found in cultures.")
                if not dry_run:
                    if auto_fix or _prompt_action("    Remove orphan `ref cultureInfo`? (y/s): ", ["y", "s"]) == "y":
                        del_indices.add(idx)
                        file_changed = True
                        stats.issues_fixed += 1
                    else:
                        stats.issues_skipped += 1
            elif rkind == "expression" and schema.expressions and rnorm not in schema.expressions:
                stats.issues_found += 1
                print(f"\n  {CLR_RED}[ORPHAN REF EXPRESSION]{CLR_RESET} {mf.name}:{idx + 1}: `ref expression {rname}` not found in expressions.tmdl.")
                if not dry_run:
                    if auto_fix or _prompt_action("    Remove orphan `ref expression`? (y/s): ", ["y", "s"]) == "y":
                        del_indices.add(idx)
                        file_changed = True
                        stats.issues_fixed += 1
                    else:
                        stats.issues_skipped += 1

        # Also check tables on disk missing `ref table` in model.tmdl
        missing_refs = [t_info.exact_name for t_norm, t_info in sorted(schema.tables.items()) if t_norm not in seen_table_refs]
        if missing_refs:
            stats.issues_found += len(missing_refs)
            print(f"\n  {CLR_YELLOW}[UNREFERENCED TABLES]{CLR_RESET} {len(missing_refs)} table(s) exist in tables/*.tmdl but have no `ref table` in {mf.name}:")
            for mn in missing_refs:
                print(f"    - {mn}")
            if not dry_run:
                if auto_fix or _prompt_action("    Append missing `ref table` entries to model.tmdl? (y/s): ", ["y", "s"]) == "y":
                    if lines and not lines[-1].endswith(("\n", "\r")):
                        lines[-1] += eol
                    for mn in missing_refs:
                        lines.append(f"ref table {quote_tmdl_ident(mn)}{eol}")
                    file_changed = True
                    stats.issues_fixed += len(missing_refs)
                else:
                    stats.issues_skipped += len(missing_refs)

        if file_changed and not dry_run:
            new_lines = [
                line_replacements.get(idx, line)
                for idx, line in enumerate(lines)
                if idx not in del_indices
            ]
            cleaned = collapse_excessive_blanks(new_lines, eol)
            write_utf8_lines(mf, cleaned, has_bom)
            stats.files_modified += 1
            print(f"  {CLR_GREEN}[SAVED]{CLR_RESET} {mf}")


def run_path_resolution_pass(
    target_path: Path,
    dry_run: bool,
    auto_fix: bool,
) -> PathStats:
    grouped = collect_tmdl_by_model(target_path)
    stats = PathStats()

    if not grouped:
        print(f"\nNo .tmdl files found under '{target_path}'.")
        return stats

    print("\n" + CLR_CYAN + "=" * 80 + CLR_RESET)
    title = "DRY-RUN PATH RESOLUTION SCAN" if dry_run else "PBIP DATABASE PATH RESOLUTION FIXER"
    print(f"{CLR_BOLD}  {title}{CLR_RESET}")
    print(f"  Semantic model(s) detected: {len(grouped)}")
    print(CLR_CYAN + "=" * 80 + CLR_RESET)

    for m_idx, (model_root, tmdl_files) in enumerate(sorted(grouped.items(), key=lambda kv: str(kv[0]).lower()), 1):
        stats.models_scanned += 1
        schema = build_model_schema(model_root, tmdl_files)
        print(
            f"\n{CLR_BOLD}Model [{m_idx}/{len(grouped)}]: {model_root}{CLR_RESET}\n"
            f"  Indexed {len(schema.tables)} table(s), {len(schema.relationships)} relationship(s), {len(tmdl_files)} .tmdl file(s)"
        )
        if schema.git_conflict_files:
            stats.files_skipped_git_conflicts += len(schema.git_conflict_files)
            for cf in sorted(schema.git_conflict_files):
                print(f"  {CLR_YELLOW}[SKIPPED - GIT CONFLICTS]{CLR_RESET} {cf.name}")

        before_issues = stats.issues_found
        deleted_rels = fix_relationships_paths(schema, dry_run=dry_run, auto_fix=auto_fix, stats=stats)
        fix_table_path_references(schema, deleted_rel_ids=deleted_rels, dry_run=dry_run, auto_fix=auto_fix, stats=stats)
        fix_model_tmdl_refs(schema, dry_run=dry_run, auto_fix=auto_fix, stats=stats)

        if stats.issues_found == before_issues:
            print(f"  {CLR_GREEN}[CLEAN]{CLR_RESET} All object paths in this model resolved cleanly.")

    print("\n" + CLR_CYAN + "=" * 80 + CLR_RESET)
    print(CLR_BOLD + ("  DRY-RUN SUMMARY" if dry_run else "  FINAL SUMMARY") + CLR_RESET)
    print(CLR_CYAN + "=" * 80 + CLR_RESET)
    print(f"  Semantic models scanned        : {stats.models_scanned}")
    print(f"  Files skipped (Git conflicts)  : {stats.files_skipped_git_conflicts}")
    print(f"  Files modified                 : {stats.files_modified}")
    print(f"  Path resolution issues found   : {stats.issues_found}")
    if not dry_run:
        print(f"  Path resolution issues fixed   : {stats.issues_fixed}")
        print(f"  Path resolution issues skipped : {stats.issues_skipped}")
    return stats


def choose_menu_option() -> Optional[str]:
    print("\n" + CLR_CYAN + "=" * 80 + CLR_RESET)
    print(CLR_BOLD + "  Power BI PBIP Database Path Resolution Fixer" + CLR_RESET)
    print(CLR_CYAN + "=" * 80 + CLR_RESET)
    print("  1 - Deep Scan & Fix Path Resolution Errors Interactively (Relationships, Variations, SortBy, Levels, Refs)")
    print("  2 - Auto-Fix All Broken Paths (fix casing, delete orphaned relationships/variations & missing refs)")
    print("  3 - Dry-Run Scan Only (report all broken path references without editing files)")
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
        description="Find and fix PBIP TMDL Database path resolution errors (FromColumn, ToColumn, Variations, SortByColumn, Refs)."
    )
    parser.add_argument("path", nargs="?", help="Path to PBIP folder, SemanticModel, definition folder, or .tmdl file.")
    parser.add_argument(
        "--auto-fix",
        action="store_true",
        help="Automatically repair case mismatches and remove orphaned relationships, broken variations, and missing refs.",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Report all broken path references without modifying any files.",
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
        run_path_resolution_pass(target_path, dry_run=args.dry_run, auto_fix=args.auto_fix)
        return

    while True:
        sel = choose_menu_option()
        if sel is None:
            print("\nExiting. Goodbye!")
            return
        if sel == "1":
            run_path_resolution_pass(target_path, dry_run=False, auto_fix=False)
        elif sel == "2":
            run_path_resolution_pass(target_path, dry_run=False, auto_fix=True)
        elif sel == "3":
            run_path_resolution_pass(target_path, dry_run=True, auto_fix=False)


if __name__ == "__main__":
    main()
