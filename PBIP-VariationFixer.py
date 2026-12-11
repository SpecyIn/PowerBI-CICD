#!/usr/bin/env python3
"""
Power BI PBIP Variation & Relationship Consistency Fixer (PBIP-VariationFixer.py).

Fixes Power BI Desktop errors such as:
  "The relationship for Variation 'Variation' must be defined on the current table,
   when a relationship is specified."

Validates every column `variation` block across every Semantic Model against
`relationships.tmdl` and `tables/*.tmdl` (including `LocalDateTable_*` tables):
1. Checks that `variation.relationship` exists in `relationships.tmdl`.
2. Checks that the referenced relationship's `fromColumn` is actually on the
   **current table AND current column** owning the `variation`.
3. Checks that `variation.defaultHierarchy` (`Table.'Hierarchy'`) exists on disk
   and matches the relationship's `toTable`.
4. Smart auto-recovery (`[RECOMMENDED]`):
   - If `relationships.tmdl` already has a relationship owned by `(curTable, curCol)`
     pointing to a valid `LocalDateTable_*` (or matching `defaultHierarchy` table),
     repairs `variation.relationship` (and `defaultHierarchy` if mismatched) to match.
   - If `defaultHierarchy` points to an unused existing `LocalDateTable_*` (with `Date`
     column & hierarchy) and no relationship exists for `(curTable, curCol)` yet,
     offers creating the `joinOnDateBehavior: datePartOnly` relationship and linking it.
   - Otherwise, cleanly removes the stale/broken `variation` block so Power BI Desktop
     opens cleanly without errors.

Preserves UTF-8 BOM, CRLF/LF line endings, and clean TMDL indentation.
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
PROP_COLON_RE = re.compile(r"^(?P<indent>\s*)(?P<key>[A-Za-z_][A-Za-z0-9_]*)\s*:\s*(?P<val>.*?)(?P<eol>\r?\n|\r?)$")


@dataclass
class TableSchema:
    exact_name: str
    norm_name: str
    file_path: Path
    columns: Dict[str, str] = field(default_factory=dict)       # norm_col -> exact_col
    hierarchies: Dict[str, str] = field(default_factory=dict)   # norm_hier -> exact_hier


@dataclass
class RelInfo:
    rid: str
    norm_id: str
    file_path: Path
    from_table: Optional[str]       # norm lowercase
    from_col: Optional[str]         # norm lowercase
    to_table: Optional[str]         # norm lowercase
    to_col: Optional[str]           # norm lowercase
    from_raw: str
    to_raw: str


@dataclass
class VariationBlock:
    file_path: Path
    table_exact: str
    table_norm: str
    col_exact: str
    col_norm: str
    var_name: str
    start_line: int                 # 0-indexed inclusive
    end_line: int                   # 0-indexed exclusive
    prop_indent: str
    rel_line_idx: Optional[int]
    rel_raw: Optional[str]
    rel_norm: Optional[str]
    hier_line_idx: Optional[int]
    hier_raw: Optional[str]
    hier_table_norm: Optional[str]
    hier_name_norm: Optional[str]


@dataclass
class VarStats:
    models_scanned: int = 0
    variations_scanned: int = 0
    files_skipped_git_conflicts: int = 0
    files_modified: int = 0
    issues_found: int = 0
    issues_fixed: int = 0
    issues_skipped: int = 0
    relinked_count: int = 0
    created_rels_count: int = 0
    removed_vars_count: int = 0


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


def index_model_for_variations(
    tmdl_files: List[Path],
) -> Tuple[
    Dict[str, TableSchema],
    Dict[str, RelInfo],
    List[VariationBlock],
    Set[Path],
]:
    tables: Dict[str, TableSchema] = {}
    rels: Dict[str, RelInfo] = {}
    variations: List[VariationBlock] = []
    conflict_files: Set[Path] = set()

    for fp in tmdl_files:
        try:
            _, lines = read_utf8_lines(fp)
        except Exception:
            continue
        if any(l.strip().startswith(("<<<<<<<", "=======", ">>>>>>>")) for l in lines):
            conflict_files.add(fp)
            continue

        in_fence = False
        in_expr = False
        expr_indent = -1
        # (indent, otype, exact_name, norm_name, start_line)
        stack: List[Tuple[int, str, str, str, int]] = []
        n = len(lines)
        i = 0

        def close_top(end_idx: int) -> None:
            ind_c, otype_c, exact_c, norm_c, st_c = stack.pop()
            if otype_c == "relationship":
                ft = fc = tt = tc = None
                f_raw = t_raw = ""
                for li in range(st_c + 1, end_idx):
                    pm = PROP_COLON_RE.match(lines[li])
                    if not pm:
                        continue
                    pk = pm.group("key").lower()
                    pv = pm.group("val").strip()
                    if pk == "fromcolumn":
                        f_raw = pv
                        pt, pc = parse_tmdl_dot_ref(pv)
                        if pt and pc:
                            ft, fc = pt.lower(), pc.lower()
                    elif pk == "tocolumn":
                        t_raw = pv
                        pt, pc = parse_tmdl_dot_ref(pv)
                        if pt and pc:
                            tt, tc = pt.lower(), pc.lower()
                rels[norm_c] = RelInfo(
                    rid=exact_c,
                    norm_id=norm_c,
                    file_path=fp,
                    from_table=ft,
                    from_col=fc,
                    to_table=tt,
                    to_col=tc,
                    from_raw=f_raw,
                    to_raw=t_raw,
                )
            elif otype_c == "variation":
                tbl_item = next((it for it in reversed(stack) if it[1] == "table"), None)
                col_item = next((it for it in reversed(stack) if it[1] == "column"), None)
                if not tbl_item or not col_item:
                    return
                rel_idx = hier_idx = None
                rel_raw = hier_raw = rel_norm = h_tbl = h_name = None
                prop_ind = lines[st_c][: len(lines[st_c]) - len(lines[st_c].lstrip())] + "\t"
                for li in range(st_c + 1, end_idx):
                    pm = PROP_COLON_RE.match(lines[li])
                    if not pm:
                        continue
                    prop_ind = pm.group("indent")
                    pk = pm.group("key").lower()
                    pv = pm.group("val").strip()
                    if pk == "relationship":
                        rel_idx = li
                        rel_raw = pv
                        rel_norm = unquote_tmdl_name(pv).lower()
                    elif pk == "defaulthierarchy":
                        hier_idx = li
                        hier_raw = pv
                        ht, hn = parse_tmdl_dot_ref(pv)
                        h_tbl = ht.lower() if ht else None
                        h_name = hn.lower() if hn else None
                variations.append(
                    VariationBlock(
                        file_path=fp,
                        table_exact=tbl_item[2],
                        table_norm=tbl_item[3],
                        col_exact=col_item[2],
                        col_norm=col_item[3],
                        var_name=exact_c,
                        start_line=st_c,
                        end_line=end_idx,
                        prop_indent=prop_ind,
                        rel_line_idx=rel_idx,
                        rel_raw=rel_raw,
                        rel_norm=rel_norm,
                        hier_line_idx=hier_idx,
                        hier_raw=hier_raw,
                        hier_table_norm=h_tbl,
                        hier_name_norm=h_name,
                    )
                )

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
                close_top(i)

            m = TMDL_OBJ_PATTERN.match(line)
            if _is_valid_tmdl_obj(m):
                otype = m.group("type").lower()
                oname, has_eq = extract_tmdl_name(m.group("header") or "")
                norm = oname.lower()
                stack.append((ind, otype, oname, norm, i))

                cur_tbl = next((it[3] for it in reversed(stack) if it[1] == "table"), None)
                if otype == "table" and norm and norm not in tables:
                    tables[norm] = TableSchema(exact_name=oname, norm_name=norm, file_path=fp)
                elif otype == "column" and norm and cur_tbl and cur_tbl in tables:
                    tables[cur_tbl].columns[norm] = oname
                elif otype == "hierarchy" and norm and cur_tbl and cur_tbl in tables:
                    tables[cur_tbl].hierarchies[norm] = oname

                if has_eq and otype in ("measure", "column", "expression", "calculationitem", "partition"):
                    in_expr = True
                    expr_indent = ind
            elif re.match(r"^(source|expression|filterExpression)\s*=", st):
                in_expr = True
                expr_indent = ind
            i += 1

        while stack:
            close_top(n)

    return tables, rels, variations, conflict_files


def _diagnose_variation(
    v: VariationBlock,
    tables: Dict[str, TableSchema],
    rels: Dict[str, RelInfo],
) -> List[str]:
    issues: List[str] = []
    cur_rel: Optional[RelInfo] = None

    if v.rel_norm:
        cur_rel = rels.get(v.rel_norm)
        if cur_rel is None:
            issues.append(f"`relationship: {v.rel_raw}` not found in relationships.tmdl")
        else:
            if cur_rel.from_table != v.table_norm:
                issues.append(
                    f"`relationship: {v.rel_raw}` is defined on table '{cur_rel.from_table or '?'}' "
                    f"(`{cur_rel.from_raw}`) instead of current table '{v.table_exact}'"
                )
            elif cur_rel.from_col != v.col_norm:
                issues.append(
                    f"`relationship: {v.rel_raw}` is defined on column '{cur_rel.from_col or '?'}' "
                    f"instead of current column '{v.table_exact}.{v.col_exact}'"
                )
    elif v.hier_table_norm and v.hier_table_norm.startswith("localdatetable_"):
        issues.append("Variation references a LocalDateTable defaultHierarchy but has no `relationship:` property")

    if v.hier_table_norm:
        if v.hier_table_norm not in tables:
            issues.append(f"`defaultHierarchy: {v.hier_raw}` -> missing table on disk")
        else:
            t_hier = tables[v.hier_table_norm]
            if v.hier_name_norm and v.hier_name_norm not in t_hier.hierarchies:
                issues.append(f"`defaultHierarchy: {v.hier_raw}` -> missing hierarchy in '{t_hier.exact_name}'")
            if cur_rel is not None and cur_rel.to_table and cur_rel.to_table != v.hier_table_norm:
                issues.append(
                    f"`relationship` points to '{cur_rel.to_table}', which does not match "
                    f"`defaultHierarchy` table '{t_hier.exact_name}'"
                )

    return issues


def _find_matching_rel_for_column(
    v: VariationBlock,
    tables: Dict[str, TableSchema],
    rels: Dict[str, RelInfo],
) -> Optional[RelInfo]:
    """
    Finds an existing valid relationship in `relationships.tmdl` whose `fromColumn` is
    `(v.table_norm, v.col_norm)` and whose `toTable` exists on disk (preferring one matching `v.hier_table_norm`).
    """
    candidates: List[RelInfo] = []
    for r in rels.values():
        if r.from_table == v.table_norm and r.from_col == v.col_norm:
            if r.to_table and r.to_table in tables and tables[r.to_table].hierarchies:
                candidates.append(r)

    if not candidates:
        return None
    if v.hier_table_norm:
        exact = [r for r in candidates if r.to_table == v.hier_table_norm]
        if exact:
            return exact[0]
    ldt = [r for r in candidates if r.to_table and r.to_table.startswith("localdatetable_")]
    return ldt[0] if ldt else candidates[0]


def _can_create_ldt_relationship(
    v: VariationBlock,
    tables: Dict[str, TableSchema],
    rels: Dict[str, RelInfo],
) -> Optional[Tuple[TableSchema, str]]:
    """
    Checks if `v.hier_table_norm` is an existing, unowned `LocalDateTable_*` table with a
    Date column and valid hierarchy, so a missing relationship can be safely synthesized.
    """
    if not v.hier_table_norm or v.hier_table_norm not in tables:
        return None
    ldt = tables[v.hier_table_norm]
    if not ldt.norm_name.startswith("localdatetable_") or not ldt.hierarchies:
        return None
    date_col = ldt.columns.get("date")
    if not date_col:
        return None
    # Ensure no other table/column already owns this LocalDateTable
    for r in rels.values():
        if r.to_table == ldt.norm_name and (r.from_table != v.table_norm or r.from_col != v.col_norm):
            return None
    return ldt, date_col


def process_variations(
    target_path: Path,
    dry_run: bool,
    auto_fix: bool,
) -> VarStats:
    grouped = collect_tmdl_by_model(target_path)
    stats = VarStats()

    if not grouped:
        print(f"\nNo .tmdl files found under '{target_path}'.")
        return stats

    print("\n" + CLR_CYAN + "=" * 80 + CLR_RESET)
    title = "DRY-RUN VARIATION CONSISTENCY SCAN" if dry_run else "PBIP VARIATION & RELATIONSHIP FIXER"
    print(f"{CLR_BOLD}  {title}{CLR_RESET}")
    print(f"  Semantic model(s) detected: {len(grouped)}")
    print(CLR_CYAN + "=" * 80 + CLR_RESET)

    global_auto = auto_fix
    quit_requested = False

    for m_idx, (model_root, tmdl_files) in enumerate(sorted(grouped.items(), key=lambda kv: str(kv[0]).lower()), 1):
        if quit_requested:
            break
        stats.models_scanned += 1

        tables, rels, variations, conflict_files = index_model_for_variations(tmdl_files)
        stats.variations_scanned += len(variations)
        stats.files_skipped_git_conflicts += len(conflict_files)

        print(
            f"\n{CLR_BOLD}Model [{m_idx}/{len(grouped)}]: {model_root}{CLR_RESET}\n"
            f"  Indexed {len(tables)} table(s), {len(rels)} relationship(s), {len(variations)} variation(s)"
        )
        for cf in sorted(conflict_files):
            print(f"  {CLR_YELLOW}[SKIPPED - GIT CONFLICTS]{CLR_RESET} {cf.name}")

        # Pending edits per file
        line_replacements: Dict[Path, Dict[int, str]] = {}
        lines_to_insert_after: Dict[Path, Dict[int, List[str]]] = {}
        lines_to_delete: Dict[Path, Set[int]] = {}
        rels_to_append: Dict[Path, List[str]] = {}
        used_rel_ids: Set[str] = set(rels.keys())

        # Determine relationships file path in this model (if any)
        default_rel_file: Optional[Path] = next(
            (fp for fp in tmdl_files if fp.name.lower() == "relationships.tmdl"),
            next((r.file_path for r in rels.values()), None),
        )
        if default_rel_file is None:
            def_dir = next((fp.parent for fp in tmdl_files if fp.name.lower() == "model.tmdl"), None)
            if def_dir:
                default_rel_file = def_dir / "relationships.tmdl"

        model_issues_before = stats.issues_found

        for v in variations:
            if quit_requested:
                break

            issues = _diagnose_variation(v, tables, rels)
            if not issues:
                continue

            stats.issues_found += 1
            matching_rel = _find_matching_rel_for_column(v, tables, rels)
            synth_ldt = None if matching_rel else _can_create_ldt_relationship(v, tables, rels)

            print(
                f"\n  {CLR_RED}[INVALID VARIATION]{CLR_RESET} {v.file_path.name}:{v.start_line + 1} "
                f"({v.table_exact}.{v.col_exact} -> variation '{v.var_name}')"
            )
            for msg in issues:
                print(f"    - {msg}")

            # Describe recommended action
            if matching_rel is not None:
                t_hier = tables[matching_rel.to_table]
                best_hier = (
                    t_hier.hierarchies.get(v.hier_name_norm)
                    or t_hier.hierarchies.get("date hierarchy")
                    or next(iter(t_hier.hierarchies.values()))
                )
                hier_ref_str = f"{quote_tmdl_ident(t_hier.exact_name)}.{quote_tmdl_ident(best_hier)}"
                print(
                    f"    {CLR_GREEN}[RECOMMENDED FIX: RE-LINK]{CLR_RESET} Existing relationship '{matching_rel.rid}' "
                    f"on `{v.table_exact}.{v.col_exact}` -> `{hier_ref_str}`"
                )
                rec_mode = "relink"
            elif synth_ldt is not None and default_rel_file is not None:
                ldt_tbl, ldt_date_col = synth_ldt
                print(
                    f"    {CLR_GREEN}[RECOMMENDED FIX: CREATE LINK]{CLR_RESET} Target `{ldt_tbl.exact_name}` exists on disk "
                    f"— create relationship `{v.table_exact}.{v.col_exact} -> {ldt_tbl.exact_name}.{ldt_date_col}`"
                )
                rec_mode = "create_link"
            else:
                print(
                    f"    {CLR_YELLOW}[RECOMMENDED FIX: REMOVE]{CLR_RESET} No valid LocalDateTable relationship exists "
                    f"for `{v.table_exact}.{v.col_exact}` — remove stale variation '{v.var_name}'."
                )
                rec_mode = "remove"

            if dry_run:
                continue

            action = ""
            if global_auto:
                action = "r"
                print(f"    {CLR_GREEN}[AUTO]{CLR_RESET} Applying recommended fix ({rec_mode}).")
            else:
                while True:
                    ans = input(
                        "    Choose action (r = Apply Recommended, d = Remove variation, rA = Apply Recommended to ALL, s = Skip, q = Save & quit): "
                    ).strip().lower()
                    if ans in ("r", "d", "ra", "s", "q"):
                        action = ans
                        break
                    print("    Invalid choice. Enter r, d, rA, s, or q.")

            if action == "q":
                quit_requested = True
                stats.issues_skipped += 1
                break
            if action == "s":
                stats.issues_skipped += 1
                print(f"    {CLR_YELLOW}Skipped.{CLR_RESET}")
                continue
            if action == "ra":
                global_auto = True
                action = "r"

            chosen_mode = "remove" if action == "d" else rec_mode

            if chosen_mode == "relink" and matching_rel is not None:
                _, orig_lines = read_utf8_lines(v.file_path)
                eol = detect_eol(orig_lines)
                t_hier = tables[matching_rel.to_table]
                best_hier = (
                    t_hier.hierarchies.get(v.hier_name_norm or "")
                    or t_hier.hierarchies.get("date hierarchy")
                    or next(iter(t_hier.hierarchies.values()))
                )
                hier_ref_str = f"{quote_tmdl_ident(t_hier.exact_name)}.{quote_tmdl_ident(best_hier)}"

                if v.rel_line_idx is not None:
                    line_replacements.setdefault(v.file_path, {})[v.rel_line_idx] = (
                        f"{v.prop_indent}relationship: {matching_rel.rid}{eol}"
                    )
                else:
                    lines_to_insert_after.setdefault(v.file_path, {}).setdefault(v.start_line, []).append(
                        f"{v.prop_indent}relationship: {matching_rel.rid}{eol}"
                    )

                if v.hier_line_idx is not None:
                    line_replacements.setdefault(v.file_path, {})[v.hier_line_idx] = (
                        f"{v.prop_indent}defaultHierarchy: {hier_ref_str}{eol}"
                    )
                else:
                    lines_to_insert_after.setdefault(v.file_path, {}).setdefault(v.start_line, []).append(
                        f"{v.prop_indent}defaultHierarchy: {hier_ref_str}{eol}"
                    )

                stats.issues_fixed += 1
                stats.relinked_count += 1
                print(f"    {CLR_GREEN}[FIXED]{CLR_RESET} Re-linked variation to relationship `{matching_rel.rid}`.")

            elif chosen_mode == "create_link" and synth_ldt is not None and default_rel_file is not None:
                ldt_tbl, ldt_date_col = synth_ldt
                _, orig_lines = read_utf8_lines(v.file_path)
                eol = detect_eol(orig_lines)

                new_rid = str(uuid.uuid4())
                while new_rid.lower() in used_rel_ids:
                    new_rid = str(uuid.uuid4())
                used_rel_ids.add(new_rid.lower())

                from_ref = f"{quote_tmdl_ident(v.table_exact)}.{quote_tmdl_ident(v.col_exact)}"
                to_ref = f"{quote_tmdl_ident(ldt_tbl.exact_name)}.{quote_tmdl_ident(ldt_date_col)}"
                rel_eol = eol
                if default_rel_file.exists():
                    _, existing_rlines = read_utf8_lines(default_rel_file)
                    rel_eol = detect_eol(existing_rlines)

                rels_to_append.setdefault(default_rel_file, []).extend([
                    f"relationship {new_rid}{rel_eol}",
                    f"\tjoinOnDateBehavior: datePartOnly{rel_eol}",
                    f"\tfromColumn: {from_ref}{rel_eol}",
                    f"\ttoColumn: {to_ref}{rel_eol}",
                    rel_eol,
                ])

                rels[new_rid.lower()] = RelInfo(
                    rid=new_rid,
                    norm_id=new_rid.lower(),
                    file_path=default_rel_file,
                    from_table=v.table_norm,
                    from_col=v.col_norm,
                    to_table=ldt_tbl.norm_name,
                    to_col=ldt_date_col.lower(),
                    from_raw=from_ref,
                    to_raw=to_ref,
                )

                if v.rel_line_idx is not None:
                    line_replacements.setdefault(v.file_path, {})[v.rel_line_idx] = (
                        f"{v.prop_indent}relationship: {new_rid}{eol}"
                    )
                else:
                    lines_to_insert_after.setdefault(v.file_path, {}).setdefault(v.start_line, []).append(
                        f"{v.prop_indent}relationship: {new_rid}{eol}"
                    )

                stats.issues_fixed += 1
                stats.created_rels_count += 1
                print(
                    f"    {CLR_GREEN}[FIXED]{CLR_RESET} Created relationship `{new_rid}` ({from_ref} -> {to_ref}) and linked variation."
                )

            else:
                del_set = lines_to_delete.setdefault(v.file_path, set())
                for k in range(v.start_line, v.end_line):
                    del_set.add(k)
                stats.issues_fixed += 1
                stats.removed_vars_count += 1
                print(f"    {CLR_GREEN}[REMOVED]{CLR_RESET} Removed broken variation '{v.var_name}'.")

        if stats.issues_found == model_issues_before:
            print(f"  {CLR_GREEN}[CLEAN]{CLR_RESET} All variation blocks in this model are consistent.")
            continue

        if dry_run:
            continue

        touched_files = (
            set(line_replacements.keys())
            | set(lines_to_insert_after.keys())
            | set(lines_to_delete.keys())
        )
        for fp in sorted(touched_files, key=lambda p: str(p).lower()):
            has_bom, lines = read_utf8_lines(fp)
            eol = detect_eol(lines)
            repl = line_replacements.get(fp, {})
            ins = lines_to_insert_after.get(fp, {})
            dels = lines_to_delete.get(fp, set())

            new_lines: List[str] = []
            for idx, line in enumerate(lines):
                if idx in dels:
                    continue
                new_lines.append(repl.get(idx, line))
                if idx in ins:
                    new_lines.extend(ins[idx])

            cleaned = collapse_excessive_blanks(new_lines, eol)
            write_utf8_lines(fp, cleaned, has_bom)
            stats.files_modified += 1
            print(f"  {CLR_GREEN}[SAVED]{CLR_RESET} {fp}")

        for rel_fp, extra_lines in sorted(rels_to_append.items(), key=lambda kv: str(kv[0]).lower()):
            if rel_fp.exists():
                has_bom, rlines = read_utf8_lines(rel_fp)
                eol = detect_eol(rlines)
                if rlines and rlines[-1].strip():
                    rlines.append(eol)
                if rlines and rlines[-1] != eol:
                    pass
                rlines.extend(extra_lines)
                cleaned = collapse_excessive_blanks(rlines, eol)
                write_utf8_lines(rel_fp, cleaned, has_bom)
            else:
                write_utf8_lines(rel_fp, extra_lines, has_bom=False)
            stats.files_modified += 1
            print(f"  {CLR_GREEN}[SAVED]{CLR_RESET} {rel_fp}")

    print("\n" + CLR_CYAN + "=" * 80 + CLR_RESET)
    print(CLR_BOLD + ("  DRY-RUN SUMMARY" if dry_run else "  FINAL SUMMARY") + CLR_RESET)
    print(CLR_CYAN + "=" * 80 + CLR_RESET)
    print(f"  Semantic models scanned        : {stats.models_scanned}")
    print(f"  Variation blocks scanned       : {stats.variations_scanned}")
    print(f"  Files skipped (Git conflicts)  : {stats.files_skipped_git_conflicts}")
    print(f"  Files modified                 : {stats.files_modified}")
    print(f"  Variation issues found         : {stats.issues_found}")
    if not dry_run:
        print(f"  Variation issues fixed         : {stats.issues_fixed}")
        print(f"  Variation issues skipped       : {stats.issues_skipped}")
        print(f"  Re-linked to matching rel      : {stats.relinked_count}")
        print(f"  Created & linked missing rel   : {stats.created_rels_count}")
        print(f"  Removed stale variations       : {stats.removed_vars_count}")
    return stats


def choose_menu_option() -> Optional[str]:
    print("\n" + CLR_CYAN + "=" * 80 + CLR_RESET)
    print(CLR_BOLD + "  Power BI PBIP Variation & Relationship Fixer" + CLR_RESET)
    print(CLR_CYAN + "=" * 80 + CLR_RESET)
    print("  1 - Scan & Fix Variation Errors Interactively (smart auto-match recommendations)")
    print("  2 - Auto-Fix All Variation Errors (re-link valid rels, create missing LocalDateTable links, or remove stale)")
    print("  3 - Dry-Run Scan Only (report all Variation & relationship mismatches without modifying files)")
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
        description="Fix PBIP Variation 'relationship must be defined on the current table' and LocalDateTable errors."
    )
    parser.add_argument("path", nargs="?", help="Path to PBIP folder, SemanticModel, definition folder, or .tmdl file.")
    parser.add_argument(
        "--auto-fix",
        action="store_true",
        help="Automatically apply recommended Variation fixes without prompting.",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Scan and report Variation mismatches without modifying any files.",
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
        process_variations(target_path, dry_run=args.dry_run, auto_fix=args.auto_fix)
        return

    while True:
        sel = choose_menu_option()
        if sel is None:
            print("\nExiting. Goodbye!")
            return
        if sel == "1":
            process_variations(target_path, dry_run=False, auto_fix=False)
        elif sel == "2":
            process_variations(target_path, dry_run=False, auto_fix=True)
        elif sel == "3":
            process_variations(target_path, dry_run=True, auto_fix=False)


if __name__ == "__main__":
    main()
