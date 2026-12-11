#!/usr/bin/env python3
"""
Power BI PBIP Variation & Relationship A-to-Z Consistency Fixer (PBIP-VariationFixer.py).

Fixes Power BI Desktop errors such as:
  "The relationship for Variation 'Variation' must be defined on the current table,
   when a relationship is specified."

Performs a complete A-to-Z audit across EVERY `.tmdl` file in each Semantic Model
(including calculated tables, calculated columns, normal columns, `LocalDateTable_*`,
and `relationships.tmdl`):
1. Auto-expands single-file or `tables/` paths up to the enclosing `definition` /
   `*.SemanticModel` folder so `relationships.tmdl` and all tables are always indexed.
2. Validates EVERY `variation` block (fixing `in_expr` handling on calculated columns):
   - Checks `relationship: <guid>` exists in `relationships.tmdl` (cleans duplicate lines).
   - Checks `relationship.fromColumn` is defined on the **current table AND current column**.
   - Detects flipped `LocalDateTable` relationships (`fromColumn: LocalDateTable_...`,
     `toColumn: CurTable.CurCol`) and repairs them.
   - Checks `defaultHierarchy` (`Table.'Hierarchy'`) exists on disk and matches `toTable`.
3. Smart auto-recovery (`[RECOMMENDED]`):
   - Re-links to an existing valid relationship owned by `(curTable, curCol)` -> `LocalDateTable_*`.
   - Or flips a reversed `LocalDateTable -> curTable.curCol` relationship if unowned.
   - Or creates a missing `joinOnDateBehavior: datePartOnly` relationship if an unused
     matching `LocalDateTable_*` exists on disk.
   - Or cleanly removes stale/orphaned `variation` blocks when no valid `LocalDateTable`
     exists so Power BI Desktop loads cleanly.
4. Also checks `relationships.tmdl` for orphaned/broken `LocalDateTable_*` relationships
   (missing source/target tables or columns) and cleans them up safely.

Preserves UTF-8 BOM, CRLF/LF line endings, and clean TMDL formatting.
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

KNOWN_TMDL_COLON_PROPS = {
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
    "expression",
    "alternatesourceprecedence",
    "resulttype",
}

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
    start_line: int
    end_line: int
    from_line_idx: Optional[int]
    to_line_idx: Optional[int]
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
    rel_line_indices: List[int] = field(default_factory=list)
    rel_raws: List[str] = field(default_factory=list)
    rel_norms: List[str] = field(default_factory=list)
    hier_line_indices: List[int] = field(default_factory=list)
    hier_raws: List[str] = field(default_factory=list)
    hier_table_norm: Optional[str] = None
    hier_name_norm: Optional[str] = None

    @property
    def rel_line_idx(self) -> Optional[int]:
        return self.rel_line_indices[0] if self.rel_line_indices else None

    @property
    def rel_raw(self) -> Optional[str]:
        return self.rel_raws[0] if self.rel_raws else None

    @property
    def rel_norm(self) -> Optional[str]:
        return self.rel_norms[0] if self.rel_norms else None

    @property
    def hier_line_idx(self) -> Optional[int]:
        return self.hier_line_indices[0] if self.hier_line_indices else None

    @property
    def hier_raw(self) -> Optional[str]:
        return self.hier_raws[0] if self.hier_raws else None


@dataclass
class VarStats:
    models_scanned: int = 0
    variations_scanned: int = 0
    relationships_scanned: int = 0
    files_skipped_git_conflicts: int = 0
    files_modified: int = 0
    issues_found: int = 0
    issues_fixed: int = 0
    issues_skipped: int = 0
    relinked_count: int = 0
    flipped_rels_count: int = 0
    created_rels_count: int = 0
    removed_vars_count: int = 0
    removed_orphan_rels_count: int = 0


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
    in_dq = False
    dot_pos = None
    i = 0
    while i < len(s):
        ch = s[i]
        if ch == "'" and not in_dq:
            if in_sq and i + 1 < len(s) and s[i + 1] == "'":
                i += 2
                continue
            in_sq = not in_sq
        elif ch == '"' and not in_sq:
            in_dq = not in_dq
        elif ch == "." and not in_sq and not in_dq:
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


def _is_expr_exit_line(line: str, st: str, ind: int, expr_indent: int, expr_otype: str) -> bool:
    """Determines whether a line inside a DAX/M expression exits the expression body."""
    m_nx = TMDL_OBJ_PATTERN.match(line)
    if _is_valid_tmdl_obj(m_nx):
        otype = m_nx.group("type").lower()
        if ind <= expr_indent:
            return True
        if ind <= expr_indent + 4 and otype in ("variation", "hierarchy", "level", "column", "measure", "partition"):
            return True
    if ind <= expr_indent + 4:
        # Note: for `table Name = ...`, table's own properties/columns are indented at > expr_indent
        if expr_otype == "table" and ind <= expr_indent:
            return False
        m_col_p = re.match(r"^([a-z][A-Za-z0-9_]*)\s*:", st)
        if m_col_p and m_col_p.group(1).lower() in KNOWN_TMDL_COLON_PROPS:
            return True
        if re.match(r"^(?:annotation\s|changedProperty\s*=|extendedProperty\s)", st):
            return True
        if re.match(r"^[A-Za-z_][A-Za-z0-9_]*$", st) and st.lower() in KNOWN_BOOL_FLAGS:
            return True
    return False


def _is_tmdl_fence_line(st: str) -> bool:
    return st.startswith("```") or bool(re.search(r"=\s*```", st))


def _resolve_scan_root(target_path: Path) -> Path:
    """
    If user passes a single `.tmdl` file or `definition/tables` subfolder, automatically
    expand up to the enclosing `definition` or `*.SemanticModel` folder so `relationships.tmdl`
    and all sibling tables are indexed.
    """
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
    for parent in file_path.parents:
        if parent.name.lower().endswith(".semanticmodel"):
            return parent
    for parent in file_path.parents:
        if parent.name.lower() == "definition":
            return parent.parent
    return fallback_root if fallback_root.is_dir() else fallback_root.parent


def collect_tmdl_by_model(target_path: Path) -> Dict[Path, List[Path]]:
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
        grouped.setdefault(_infer_semantic_model_root(fp, scan_root), []).append(fp)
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
    Dict[str, List[RelInfo]],
    List[VariationBlock],
    Set[Path],
]:
    tables: Dict[str, TableSchema] = {}
    rels_by_id: Dict[str, List[RelInfo]] = {}
    variations: List[VariationBlock] = []
    conflict_files: Set[Path] = set()

    for fp in tmdl_files:
        try:
            _, lines = read_utf8_lines(fp)
        except Exception as exc:
            print(f"  {CLR_RED}[READ ERROR]{CLR_RESET} {fp}: {exc}")
            continue
        if any(l.strip().startswith(("<<<<<<<", "=======", ">>>>>>>")) for l in lines):
            conflict_files.add(fp)
            continue

        in_fence = False
        in_expr = False
        expr_indent = -1
        expr_otype = ""
        in_multiline_prop = False
        multiline_prop_indent = -1
        # (indent, otype, exact_name, norm_name, start_line)
        stack: List[Tuple[int, str, str, str, int]] = []
        n = len(lines)
        i = 0

        def close_top(end_idx: int) -> None:
            ind_c, otype_c, exact_c, norm_c, st_c = stack.pop()
            if otype_c == "relationship":
                ft = fc = tt = tc = None
                fl_idx = tl_idx = None
                f_raw = t_raw = ""
                for li in range(st_c + 1, end_idx):
                    pm = PROP_COLON_RE.match(lines[li])
                    if not pm:
                        continue
                    pk = pm.group("key").lower()
                    pv = pm.group("val").strip()
                    if pk == "fromcolumn":
                        fl_idx = li
                        f_raw = pv
                        pt, pc = parse_tmdl_dot_ref(pv)
                        if pt and pc:
                            ft, fc = pt.lower(), pc.lower()
                    elif pk == "tocolumn":
                        tl_idx = li
                        t_raw = pv
                        pt, pc = parse_tmdl_dot_ref(pv)
                        if pt and pc:
                            tt, tc = pt.lower(), pc.lower()
                rels_by_id.setdefault(norm_c, []).append(
                    RelInfo(
                        rid=exact_c,
                        norm_id=norm_c,
                        file_path=fp,
                        start_line=st_c,
                        end_line=end_idx,
                        from_line_idx=fl_idx,
                        to_line_idx=tl_idx,
                        from_table=ft,
                        from_col=fc,
                        to_table=tt,
                        to_col=tc,
                        from_raw=f_raw,
                        to_raw=t_raw,
                    )
                )
            elif otype_c == "variation":
                tbl_item = next((it for it in reversed(stack) if it[1] == "table"), None)
                col_item = next((it for it in reversed(stack) if it[1] == "column"), None)
                if not tbl_item or not col_item:
                    return
                rel_idxs: List[int] = []
                rel_raws: List[str] = []
                rel_norms: List[str] = []
                hier_idxs: List[int] = []
                hier_raws: List[str] = []
                h_tbl = h_name = None
                prop_ind = lines[st_c][: len(lines[st_c]) - len(lines[st_c].lstrip())] + "\t"
                for li in range(st_c + 1, end_idx):
                    pm = PROP_COLON_RE.match(lines[li])
                    if not pm:
                        continue
                    prop_ind = pm.group("indent")
                    pk = pm.group("key").lower()
                    pv = pm.group("val").strip()
                    if pk == "relationship":
                        rel_idxs.append(li)
                        rel_raws.append(pv)
                        rel_norms.append(unquote_tmdl_name(pv).lower())
                    elif pk == "defaulthierarchy":
                        hier_idxs.append(li)
                        hier_raws.append(pv)
                        if h_tbl is None:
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
                        rel_line_indices=rel_idxs,
                        rel_raws=rel_raws,
                        rel_norms=rel_norms,
                        hier_line_indices=hier_idxs,
                        hier_raws=hier_raws,
                        hier_table_norm=h_tbl,
                        hier_name_norm=h_name,
                    )
                )

        while i < n:
            line = lines[i]
            st = line.strip()
            if st.startswith("///") and not in_fence:
                i += 1
                continue
            if _is_tmdl_fence_line(st):
                if st.count("```") % 2 == 1:
                    in_fence = not in_fence
                i += 1
                continue
            if in_fence or not st:
                i += 1
                continue

            ind = get_indent_level(line[: len(line) - len(line.lstrip())])

            if in_multiline_prop:
                if ind > multiline_prop_indent:
                    i += 1
                    continue
                in_multiline_prop = False

            if in_expr:
                if _is_expr_exit_line(line, st, ind, expr_indent, expr_otype):
                    in_expr = False
                    expr_otype = ""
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

                if has_eq and otype in ("table", "measure", "column", "expression", "calculationitem", "partition"):
                    in_expr = True
                    expr_indent = ind
                    expr_otype = otype
            elif re.match(r"^(source|expression|filterExpression|formatStringDefinition)\s*=", st):
                in_expr = True
                expr_indent = ind
                expr_otype = "prop"
            elif re.match(r"^(?:annotation|extendedProperty)\s+[^=\s]+\s*=", st, re.IGNORECASE):
                in_multiline_prop = True
                multiline_prop_indent = ind
            i += 1

        while stack:
            close_top(n)

    # Sanity-check: ensure no `^\s*variation\s+` header outside fences was missed
    parsed_var_locs = {(v.file_path, v.start_line) for v in variations}
    for fp in tmdl_files:
        if fp in conflict_files:
            continue
        try:
            _, lines = read_utf8_lines(fp)
        except Exception:
            continue
        in_f = False
        for li, line in enumerate(lines):
            st = line.strip()
            if _is_tmdl_fence_line(st):
                if st.count("```") % 2 == 1:
                    in_f = not in_f
                continue
            if not in_f and re.match(r"^\s*variation\s+\S+", line, re.IGNORECASE):
                if (fp, li) not in parsed_var_locs:
                    print(
                        f"  {CLR_YELLOW}[WARNING - UNPARSED VARIATION]{CLR_RESET} {fp.name}:{li + 1} "
                        f"(`{st}`) — check enclosing table/column structure."
                    )

    return tables, rels_by_id, variations, conflict_files


def _diagnose_variation(
    v: VariationBlock,
    tables: Dict[str, TableSchema],
    rels_by_id: Dict[str, List[RelInfo]],
) -> List[str]:
    issues: List[str] = []
    cur_rel: Optional[RelInfo] = None

    if len(v.rel_norms) > 1:
        issues.append(f"Duplicated `relationship:` property ({len(v.rel_norms)} entries)")
    if len(v.hier_raws) > 1:
        issues.append(f"Duplicated `defaultHierarchy:` property ({len(v.hier_raws)} entries)")

    if v.rel_norm:
        matches = rels_by_id.get(v.rel_norm, [])
        if not matches:
            issues.append(f"`relationship: {v.rel_raw}` not found in relationships.tmdl")
        elif len(matches) > 1:
            issues.append(f"`relationship: {v.rel_raw}` is declared {len(matches)} times in relationships.tmdl")
        else:
            cur_rel = matches[0]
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
            else:
                ft_ex, fc_ex = parse_tmdl_dot_ref(cur_rel.from_raw)
                if ft_ex != v.table_exact or fc_ex != v.col_exact:
                    issues.append(
                        f"`relationship: {v.rel_raw}` `fromColumn: {cur_rel.from_raw}` casing differs from "
                        f"`{v.table_exact}.{v.col_exact}`"
                    )
            if cur_rel.to_table and cur_rel.to_table not in tables:
                issues.append(
                    f"`relationship: {v.rel_raw}` toTable '{cur_rel.to_table}' does not exist in tables/*.tmdl"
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
    rels_by_id: Dict[str, List[RelInfo]],
) -> Optional[RelInfo]:
    """Finds an existing valid relationship whose fromColumn is `(v.table_norm, v.col_norm)` and toTable exists."""
    candidates: List[RelInfo] = []
    for r_list in rels_by_id.values():
        if len(r_list) != 1:
            continue
        r = r_list[0]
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


def _find_flipped_ldt_relationship(
    v: VariationBlock,
    tables: Dict[str, TableSchema],
    rels_by_id: Dict[str, List[RelInfo]],
) -> Optional[RelInfo]:
    """Detects a swapped LocalDateTable relationship: `fromColumn: LocalDateTable_*.Date -> toColumn: CurTable.CurCol`."""
    for r_list in rels_by_id.values():
        if len(r_list) != 1:
            continue
        r = r_list[0]
        if (
            r.to_table == v.table_norm
            and r.to_col == v.col_norm
            and r.from_table
            and r.from_table.startswith("localdatetable_")
            and r.from_table in tables
            and tables[r.from_table].hierarchies
        ):
            if not v.hier_table_norm or v.hier_table_norm == r.from_table:
                return r
    return None


def _can_create_ldt_relationship(
    v: VariationBlock,
    tables: Dict[str, TableSchema],
    rels_by_id: Dict[str, List[RelInfo]],
) -> Optional[Tuple[TableSchema, str]]:
    if not v.hier_table_norm or v.hier_table_norm not in tables:
        return None
    ldt = tables[v.hier_table_norm]
    if not ldt.norm_name.startswith("localdatetable_") or not ldt.hierarchies:
        return None
    date_col = ldt.columns.get("date")
    if not date_col:
        return None
    for r_list in rels_by_id.values():
        for r in r_list:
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
    title = "DRY-RUN VARIATION & RELATIONSHIP A-TO-Z SCAN" if dry_run else "PBIP VARIATION & RELATIONSHIP A-TO-Z FIXER"
    print(f"{CLR_BOLD}  {title}{CLR_RESET}")
    print(f"  Semantic model(s) detected: {len(grouped)}")
    print(CLR_CYAN + "=" * 80 + CLR_RESET)

    global_auto = auto_fix
    quit_requested = False

    for m_idx, (model_root, tmdl_files) in enumerate(sorted(grouped.items(), key=lambda kv: str(kv[0]).lower()), 1):
        if quit_requested:
            break
        stats.models_scanned += 1

        tables, rels_by_id, variations, conflict_files = index_model_for_variations(tmdl_files)
        total_rels = sum(len(v) for v in rels_by_id.values())
        stats.variations_scanned += len(variations)
        stats.relationships_scanned += total_rels
        stats.files_skipped_git_conflicts += len(conflict_files)

        print(
            f"\n{CLR_BOLD}Model [{m_idx}/{len(grouped)}]: {model_root}{CLR_RESET}\n"
            f"  Indexed {len(tables)} table(s), {total_rels} relationship(s), {len(variations)} variation(s)"
        )
        if variations:
            by_file_counts: Dict[str, int] = {}
            for _v in variations:
                by_file_counts[_v.file_path.name] = by_file_counts.get(_v.file_path.name, 0) + 1
            summary_list = ", ".join(f"{fn} ({cnt})" for fn, cnt in sorted(by_file_counts.items()))
            print(f"  Variation inventory: {summary_list}")
        for cf in sorted(conflict_files):
            print(f"  {CLR_YELLOW}[SKIPPED - GIT CONFLICTS]{CLR_RESET} {cf}")

        line_replacements: Dict[Path, Dict[int, str]] = {}
        lines_to_insert_after: Dict[Path, Dict[int, List[str]]] = {}
        lines_to_delete: Dict[Path, Set[int]] = {}
        rels_to_append: Dict[Path, List[str]] = {}
        used_rel_ids: Set[str] = set(rels_by_id.keys())

        default_rel_file: Optional[Path] = next(
            (fp for fp in tmdl_files if fp.name.lower() == "relationships.tmdl"),
            next((rl[0].file_path for rl in rels_by_id.values() if rl), None),
        )
        if default_rel_file is None:
            def_dir = next((fp.parent for fp in tmdl_files if fp.name.lower() == "model.tmdl"), None)
            if def_dir:
                default_rel_file = def_dir / "relationships.tmdl"

        model_issues_before = stats.issues_found

        # Step 1: Validate every variation block in all tables/*.tmdl (including calculated columns)
        for v in variations:
            if quit_requested:
                break

            issues = _diagnose_variation(v, tables, rels_by_id)
            if not issues:
                continue

            stats.issues_found += 1
            matching_rel = _find_matching_rel_for_column(v, tables, rels_by_id)
            flipped_rel = None if matching_rel else _find_flipped_ldt_relationship(v, tables, rels_by_id)
            synth_ldt = None if (matching_rel or flipped_rel) else _can_create_ldt_relationship(v, tables, rels_by_id)

            print(
                f"\n  {CLR_RED}[INVALID VARIATION]{CLR_RESET} {v.file_path.name}:{v.start_line + 1} "
                f"({v.table_exact}.{v.col_exact} -> variation '{v.var_name}')"
            )
            for msg in issues:
                print(f"    - {msg}")

            if matching_rel is not None:
                t_hier = tables[matching_rel.to_table]
                best_hier = (
                    t_hier.hierarchies.get(v.hier_name_norm or "")
                    or t_hier.hierarchies.get("date hierarchy")
                    or next(iter(t_hier.hierarchies.values()))
                )
                hier_ref_str = f"{quote_tmdl_ident(t_hier.exact_name)}.{quote_tmdl_ident(best_hier)}"
                print(
                    f"    {CLR_GREEN}[RECOMMENDED FIX: RE-LINK]{CLR_RESET} Existing relationship '{matching_rel.rid}' "
                    f"on `{v.table_exact}.{v.col_exact}` -> `{hier_ref_str}`"
                )
                rec_mode = "relink"
            elif flipped_rel is not None:
                print(
                    f"    {CLR_GREEN}[RECOMMENDED FIX: SWAP & RE-LINK]{CLR_RESET} Relationship '{flipped_rel.rid}' has swapped endpoints "
                    f"(`{flipped_rel.from_raw} -> {flipped_rel.to_raw}`)"
                )
                rec_mode = "flip_relink"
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

            def _write_variation_prop(var_obj: VariationBlock, rel_id_val: str, hier_ref_val: str, eol_s: str) -> None:
                if var_obj.rel_line_indices:
                    line_replacements.setdefault(var_obj.file_path, {})[var_obj.rel_line_indices[0]] = (
                        f"{var_obj.prop_indent}relationship: {rel_id_val}{eol_s}"
                    )
                    for extra_ri in var_obj.rel_line_indices[1:]:
                        lines_to_delete.setdefault(var_obj.file_path, set()).add(extra_ri)
                else:
                    lines_to_insert_after.setdefault(var_obj.file_path, {}).setdefault(var_obj.start_line, []).append(
                        f"{var_obj.prop_indent}relationship: {rel_id_val}{eol_s}"
                    )
                if var_obj.hier_line_indices:
                    line_replacements.setdefault(var_obj.file_path, {})[var_obj.hier_line_indices[0]] = (
                        f"{var_obj.prop_indent}defaultHierarchy: {hier_ref_val}{eol_s}"
                    )
                    for extra_hi in var_obj.hier_line_indices[1:]:
                        lines_to_delete.setdefault(var_obj.file_path, set()).add(extra_hi)
                else:
                    lines_to_insert_after.setdefault(var_obj.file_path, {}).setdefault(var_obj.start_line, []).append(
                        f"{var_obj.prop_indent}defaultHierarchy: {hier_ref_val}{eol_s}"
                    )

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
                _write_variation_prop(v, matching_rel.rid, hier_ref_str, eol)

                # Also normalize exact casing on matching_rel.fromColumn / toColumn if needed
                _, rel_lines = read_utf8_lines(matching_rel.file_path)
                rel_eol = detect_eol(rel_lines)
                canon_from = f"{quote_tmdl_ident(v.table_exact)}.{quote_tmdl_ident(v.col_exact)}"
                if matching_rel.from_line_idx is not None and matching_rel.from_raw != canon_from:
                    f_ind = rel_lines[matching_rel.from_line_idx][: len(rel_lines[matching_rel.from_line_idx]) - len(rel_lines[matching_rel.from_line_idx].lstrip())]
                    line_replacements.setdefault(matching_rel.file_path, {})[matching_rel.from_line_idx] = (
                        f"{f_ind}fromColumn: {canon_from}{rel_eol}"
                    )
                if matching_rel.to_line_idx is not None and matching_rel.to_col:
                    exact_to_col = t_hier.columns.get(matching_rel.to_col) or matching_rel.to_col
                    canon_to = f"{quote_tmdl_ident(t_hier.exact_name)}.{quote_tmdl_ident(exact_to_col)}"
                    if matching_rel.to_raw != canon_to:
                        t_ind = rel_lines[matching_rel.to_line_idx][: len(rel_lines[matching_rel.to_line_idx]) - len(rel_lines[matching_rel.to_line_idx].lstrip())]
                        line_replacements.setdefault(matching_rel.file_path, {})[matching_rel.to_line_idx] = (
                            f"{t_ind}toColumn: {canon_to}{rel_eol}"
                        )

                stats.issues_fixed += 1
                stats.relinked_count += 1
                print(f"    {CLR_GREEN}[FIXED]{CLR_RESET} Re-linked variation to relationship `{matching_rel.rid}`.")

            elif chosen_mode == "flip_relink" and flipped_rel is not None:
                _, v_lines = read_utf8_lines(v.file_path)
                v_eol = detect_eol(v_lines)
                _, r_lines = read_utf8_lines(flipped_rel.file_path)
                r_eol = detect_eol(r_lines)
                new_from = f"{quote_tmdl_ident(v.table_exact)}.{quote_tmdl_ident(v.col_exact)}"
                t_hier = tables[flipped_rel.from_table]
                date_col = t_hier.columns.get("date") or "Date"
                new_to = f"{quote_tmdl_ident(t_hier.exact_name)}.{quote_tmdl_ident(date_col)}"
                if flipped_rel.from_line_idx is not None:
                    f_ind = r_lines[flipped_rel.from_line_idx][: len(r_lines[flipped_rel.from_line_idx]) - len(r_lines[flipped_rel.from_line_idx].lstrip())]
                    line_replacements.setdefault(flipped_rel.file_path, {})[flipped_rel.from_line_idx] = (
                        f"{f_ind}fromColumn: {new_from}{r_eol}"
                    )
                if flipped_rel.to_line_idx is not None:
                    t_ind = r_lines[flipped_rel.to_line_idx][: len(r_lines[flipped_rel.to_line_idx]) - len(r_lines[flipped_rel.to_line_idx].lstrip())]
                    line_replacements.setdefault(flipped_rel.file_path, {})[flipped_rel.to_line_idx] = (
                        f"{t_ind}toColumn: {new_to}{r_eol}"
                    )
                flipped_rel.from_table, flipped_rel.to_table = v.table_norm, t_hier.norm_name
                flipped_rel.from_col, flipped_rel.to_col = v.col_norm, date_col.lower()
                best_hier = (
                    t_hier.hierarchies.get(v.hier_name_norm or "")
                    or t_hier.hierarchies.get("date hierarchy")
                    or next(iter(t_hier.hierarchies.values()))
                )
                hier_ref_str = f"{quote_tmdl_ident(t_hier.exact_name)}.{quote_tmdl_ident(best_hier)}"
                _write_variation_prop(v, flipped_rel.rid, hier_ref_str, v_eol)
                stats.issues_fixed += 1
                stats.flipped_rels_count += 1
                print(f"    {CLR_GREEN}[FIXED]{CLR_RESET} Swapped relationship `{flipped_rel.rid}` endpoints & linked variation.")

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

                rels_by_id[new_rid.lower()] = [
                    RelInfo(
                        rid=new_rid,
                        norm_id=new_rid.lower(),
                        file_path=default_rel_file,
                        start_line=-1,
                        end_line=-1,
                        from_line_idx=None,
                        to_line_idx=None,
                        from_table=v.table_norm,
                        from_col=v.col_norm,
                        to_table=ldt_tbl.norm_name,
                        to_col=ldt_date_col.lower(),
                        from_raw=from_ref,
                        to_raw=to_ref,
                    )
                ]

                best_hier = (
                    ldt_tbl.hierarchies.get(v.hier_name_norm or "")
                    or ldt_tbl.hierarchies.get("date hierarchy")
                    or next(iter(ldt_tbl.hierarchies.values()))
                )
                hier_ref_str = f"{quote_tmdl_ident(ldt_tbl.exact_name)}.{quote_tmdl_ident(best_hier)}"
                _write_variation_prop(v, new_rid, hier_ref_str, eol)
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

        # Step 2: A-to-Z check across relationships.tmdl for orphaned LocalDateTable relationships
        for norm_id, r_list in sorted(rels_by_id.items()):
            for r in r_list:
                if r.start_line < 0:
                    continue
                is_ldt_rel = bool(
                    (r.from_table and r.from_table.startswith("localdatetable_"))
                    or (r.to_table and r.to_table.startswith("localdatetable_"))
                )
                if not is_ldt_rel:
                    continue
                from_ok = bool(r.from_table in tables and r.from_col and r.from_col in tables[r.from_table].columns)
                to_ok = bool(r.to_table in tables and r.to_col and r.to_col in tables[r.to_table].columns)
                if from_ok and to_ok:
                    continue

                stats.issues_found += 1
                print(
                    f"\n  {CLR_RED}[ORPHAN LOCALDATETABLE RELATIONSHIP]{CLR_RESET} "
                    f"{r.file_path.name}:{r.start_line + 1} relationship '{r.rid}' ({r.from_raw} -> {r.to_raw})"
                )
                if dry_run:
                    continue
                if global_auto:
                    do_del = True
                    print(f"    {CLR_GREEN}[AUTO-DELETE]{CLR_RESET} Removing orphaned LocalDateTable relationship.")
                else:
                    ans = input("    Remove this orphaned LocalDateTable relationship? (y/s): ").strip().lower()
                    do_del = ans == "y"
                if do_del:
                    del_set = lines_to_delete.setdefault(r.file_path, set())
                    for k in range(r.start_line, r.end_line):
                        del_set.add(k)
                    stats.issues_fixed += 1
                    stats.removed_orphan_rels_count += 1
                else:
                    stats.issues_skipped += 1

        if stats.issues_found == model_issues_before:
            print(f"  {CLR_GREEN}[CLEAN]{CLR_RESET} All variations and LocalDateTable relationships in this model are consistent.")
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
    print(f"  Relationships scanned          : {stats.relationships_scanned}")
    print(f"  Files skipped (Git conflicts)  : {stats.files_skipped_git_conflicts}")
    print(f"  Files modified                 : {stats.files_modified}")
    print(f"  Issues found                   : {stats.issues_found}")
    if not dry_run:
        print(f"  Issues fixed                   : {stats.issues_fixed}")
        print(f"  Issues skipped                 : {stats.issues_skipped}")
        print(f"  Re-linked to matching rel      : {stats.relinked_count}")
        print(f"  Flipped swapped LDT rels       : {stats.flipped_rels_count}")
        print(f"  Created & linked missing rel   : {stats.created_rels_count}")
        print(f"  Removed stale variations       : {stats.removed_vars_count}")
        print(f"  Removed orphan LDT rels        : {stats.removed_orphan_rels_count}")
    return stats


def choose_menu_option() -> Optional[str]:
    print("\n" + CLR_CYAN + "=" * 80 + CLR_RESET)
    print(CLR_BOLD + "  Power BI PBIP Variation & Relationship A-to-Z Fixer" + CLR_RESET)
    print(CLR_CYAN + "=" * 80 + CLR_RESET)
    print("  1 - A-to-Z Scan & Fix Variation + Relationship Errors Interactively")
    print("  2 - Auto-Fix All Variation & Relationship Errors (re-link, flip, create, or remove stale)")
    print("  3 - Dry-Run Scan Only (report all Variation & relationship mismatches without editing)")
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
        description="A-to-Z PBIP Variation & Relationship Consistency Fixer."
    )
    parser.add_argument("path", nargs="?", help="Path to PBIP folder, SemanticModel, definition folder, or .tmdl file.")
    parser.add_argument(
        "--auto-fix",
        action="store_true",
        help="Automatically apply recommended Variation & relationship fixes without prompting.",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Scan and report Variation & relationship mismatches without modifying any files.",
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
