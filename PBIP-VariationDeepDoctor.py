#!/usr/bin/env python3
"""
Power BI PBIP Variation & Auto-Date/Time Deep Doctor (PBIP-VariationDeepDoctor.py).

Full architectural analyzer & fixer for Power BI / Analysis Services Tabular errors:
  - PFE_TM_VARIATION_RELATIONSHIP_NOT_CURRENT_TABLE:
    "The relationship for Variation 'Variation' must be defined on the current table,
     when a relationship is specified."
  - Broken `LocalDateTable_*` / `DateTableTemplate_*` variations, duplicate variations,
    reversed LocalDateTable relationships, `defaultColumn`/`defaultHierarchy` mismatches,
    stale Auto Date/Time artifacts clashing with `PBI_customCalendars` (Custom Calendars).

Capabilities:
  Option 1: Deep 10-Point Architectural Audit (Dry-Run) — prints every variation,
            relationship, LocalDateTable, Custom Calendar, and TOM rule violation.
  Option 2: Smart Repair & Re-Link — repairs casing/quoting, swaps reversed LDT rels,
            re-links to valid `(Table, Column)` relationships, syncs `model.tmdl` refs,
            and strips only unrepairable variations + orphaned LDT relationships.
  Option 3: Strip Only Broken Variations & Orphan LDT Relationships — leaves valid
            variations intact while guaranteeing PFE_TM_VARIATION errors are eliminated.
  Option 4: Full Auto Date/Time Purge (Best Practice for Custom Calendars / `PBI_customCalendars`)
            — sets `__PBI_TimeIntelligenceEnabled = 0`, strips all `variation` blocks,
            removes LDT/DateTableTemplate relationships & `ref table` entries, and
            archives/removes `LocalDateTable_*.tmdl` & `DateTableTemplate_*.tmdl`.

Preserves UTF-8 BOM, CRLF/LF line endings, and clean TMDL formatting.
Standard Library Only — Zero external dependencies required.
"""

import argparse
import json
import os
import re
import shutil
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

IGNORED_DIRS = {".git", "__pycache__", ".vs", "node_modules", "_archive_autodate"}

TMDL_OBJ_PATTERN = re.compile(
    r"^(?P<indent>\s*)(?P<type>table|column|measure|partition|hierarchy|level|"
    r"variation|relationship|role|calculationGroup|calculationItem|perspective|"
    r"cultureInfo|culture|calendar|model|queryGroup|tablePermission|database)(?:\s+(?P<header>.+))?$",
    re.IGNORECASE,
)
PROP_COLON_RE = re.compile(
    r"^(?P<indent>\s*)(?P<key>[A-Za-z_][A-Za-z0-9_]*)\s*:\s*(?P<val>.*?)(?P<eol>\r?\n|\r?)$"
)
REF_TABLE_RE = re.compile(
    r"^(?P<indent>\s*)ref\s+table\s+(?P<name>.+?)(?P<eol>\r?\n|\r?)$",
    re.IGNORECASE,
)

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
    "defaultcolumn",
    "relationship",
    "fromcolumn",
    "tocolumn",
    "fromcardinality",
    "tocardinality",
    "crossfilteringbehavior",
    "securityfilteringbehavior",
    "joinondatedbehavior",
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
class TableInfo:
    exact_name: str
    norm_name: str
    file_path: Path
    columns: Dict[str, str] = field(default_factory=dict)       # norm_col -> exact_col
    hierarchies: Dict[str, str] = field(default_factory=dict)   # norm_hier -> exact_hier
    has_calendar: bool = False
    is_auto_date_table: bool = False  # LocalDateTable_* or DateTableTemplate_*


@dataclass
class RelRecord:
    rid: str
    norm_id: str
    file_path: Path
    start_line: int
    end_line: int
    from_line_idx: Optional[int]
    to_line_idx: Optional[int]
    from_raw: str
    to_raw: str
    from_table_exact: Optional[str]
    from_col_exact: Optional[str]
    to_table_exact: Optional[str]
    to_col_exact: Optional[str]
    from_table_norm: Optional[str]
    from_col_norm: Optional[str]
    to_table_norm: Optional[str]
    to_col_norm: Optional[str]


@dataclass
class VarRecord:
    file_path: Path
    table_exact: str
    table_norm: str
    col_exact: str
    col_norm: str
    var_name: str
    start_line: int
    end_line: int
    prop_indent: str
    is_default: bool = False
    rel_line_indices: List[int] = field(default_factory=list)
    rel_raws: List[str] = field(default_factory=list)
    rel_norms: List[str] = field(default_factory=list)
    hier_line_indices: List[int] = field(default_factory=list)
    hier_raws: List[str] = field(default_factory=list)
    hier_table_norm: Optional[str] = None
    hier_name_norm: Optional[str] = None
    col_line_indices: List[int] = field(default_factory=list)
    col_raws: List[str] = field(default_factory=list)
    default_col_table_norm: Optional[str] = None
    default_col_name_norm: Optional[str] = None
    fallback_parsed: bool = False

    @property
    def rel_norm(self) -> Optional[str]:
        return self.rel_norms[0] if self.rel_norms else None

    @property
    def rel_raw(self) -> Optional[str]:
        return self.rel_raws[0] if self.rel_raws else None


@dataclass
class AuditFinding:
    code: str
    severity: str   # "ERROR" | "WARN"
    location: str
    message: str
    variation: Optional[VarRecord] = None
    rel: Optional[RelRecord] = None


@dataclass
class DoctorStats:
    models_scanned: int = 0
    variations_found: int = 0
    relationships_found: int = 0
    local_date_tables_found: int = 0
    files_skipped_git_conflicts: int = 0
    files_modified: int = 0
    findings_total: int = 0
    findings_fixed: int = 0
    findings_skipped: int = 0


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


def parse_tmdl_member_ref(ref_str: str) -> Tuple[Optional[str], Optional[str]]:
    """
    Parses BOTH dot syntax (`Table.Column`, `'Table Name'.'Col Name'`) AND
    bracket syntax (`'Table Name'[Col Name]`, `Table[Col]`).
    """
    s = ref_str.strip()
    if not s:
        return None, None

    # 1. Try Table.Member outside quotes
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
    if dot_pos is not None:
        left = unquote_tmdl_name(s[:dot_pos])
        right = s[dot_pos + 1 :].strip()
        if len(right) >= 2 and right[0] == "[" and right[-1] == "]":
            right = right[1:-1].replace("]]", "]").strip()
        else:
            right = unquote_tmdl_name(right)
        return (left or None), (right or None)

    # 2. Try DAX-style `'Table'[Member]` or `Table[Member]`
    m_brk = re.match(r"^(?P<tbl>.+?)\[(?P<mem>[^\]]+)\]$", s)
    if m_brk:
        left = unquote_tmdl_name(m_brk.group("tbl"))
        right = m_brk.group("mem").replace("]]", "]").strip()
        return (left or None), (right or None)

    return None, None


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


def _is_expr_exit_line(line: str, st: str, ind: int, expr_indent: int, expr_otype: str) -> bool:
    m_nx = TMDL_OBJ_PATTERN.match(line)
    if _is_valid_tmdl_obj(m_nx):
        ot = m_nx.group("type").lower()
        if ind <= expr_indent:
            return True
        if ind <= expr_indent + 4 and ot in ("variation", "hierarchy", "level", "column", "measure", "partition", "calendar"):
            return True
    if ind <= expr_indent + 4:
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


def _resolve_scan_root(target_path: Path) -> Path:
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


def _read_variation_body(
    fp: Path,
    lines: List[str],
    st_c: int,
    end_idx: int,
    table_exact: str,
    table_norm: str,
    col_exact: str,
    col_norm: str,
    var_name: str,
    fallback: bool = False,
) -> VarRecord:
    rel_idxs: List[int] = []
    rel_raws: List[str] = []
    rel_norms: List[str] = []
    hier_idxs: List[int] = []
    hier_raws: List[str] = []
    col_idxs: List[int] = []
    col_raws: List[str] = []
    h_tbl = h_name = dc_tbl = dc_name = None
    is_def = False
    prop_ind = lines[st_c][: len(lines[st_c]) - len(lines[st_c].lstrip())] + "\t"

    for li in range(st_c + 1, end_idx):
        ls = lines[li].strip()
        if ls.lower() == "isdefault":
            is_def = True
            prop_ind = lines[li][: len(lines[li]) - len(lines[li].lstrip())]
            continue
        pm = PROP_COLON_RE.match(lines[li])
        if not pm:
            continue
        prop_ind = pm.group("indent")
        pk = pm.group("key").lower()
        pv = pm.group("val").strip()
        if not pv and li + 1 < end_idx:
            pv = lines[li + 1].strip()
        if pk == "relationship":
            rel_idxs.append(li)
            rel_raws.append(pv)
            rel_norms.append(unquote_tmdl_name(pv).lower())
        elif pk == "defaulthierarchy":
            hier_idxs.append(li)
            hier_raws.append(pv)
            if h_tbl is None:
                ht, hn = parse_tmdl_member_ref(pv)
                h_tbl = ht.lower() if ht else None
                h_name = hn.lower() if hn else None
        elif pk == "defaultcolumn":
            col_idxs.append(li)
            col_raws.append(pv)
            if dc_tbl is None:
                dt, dn = parse_tmdl_member_ref(pv)
                dc_tbl = dt.lower() if dt else None
                dc_name = dn.lower() if dn else None

    return VarRecord(
        file_path=fp,
        table_exact=table_exact,
        table_norm=table_norm,
        col_exact=col_exact,
        col_norm=col_norm,
        var_name=var_name,
        start_line=st_c,
        end_line=end_idx,
        prop_indent=prop_ind,
        is_default=is_def,
        rel_line_indices=rel_idxs,
        rel_raws=rel_raws,
        rel_norms=rel_norms,
        hier_line_indices=hier_idxs,
        hier_raws=hier_raws,
        hier_table_norm=h_tbl,
        hier_name_norm=h_name,
        col_line_indices=col_idxs,
        col_raws=col_raws,
        default_col_table_norm=dc_tbl,
        default_col_name_norm=dc_name,
        fallback_parsed=fallback,
    )


def inspect_semantic_model(
    model_root: Path,
    tmdl_files: List[Path],
) -> Tuple[
    Dict[str, TableInfo],
    Dict[str, List[RelRecord]],
    List[VarRecord],
    Set[str],
    Optional[str],
    Set[Path],
]:
    """
    Indexes ALL tables, columns, hierarchies, custom calendars, relationships,
    model.tmdl `ref table`s, `__PBI_TimeIntelligenceEnabled` flag, and variations.
    Includes a raw fallback sweep so literally NO `variation` in any file is missed.
    """
    tables: Dict[str, TableInfo] = {}
    rels_by_id: Dict[str, List[RelRecord]] = {}
    variations: List[VarRecord] = []
    model_ref_tables: Set[str] = set()
    time_intel_flag: Optional[str] = None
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

        is_model_file = fp.name.lower() == "model.tmdl"
        if is_model_file:
            for line in lines:
                rm = REF_TABLE_RE.match(line)
                if rm:
                    model_ref_tables.add(unquote_tmdl_name(rm.group("name")).lower())
                tm = re.match(r"^\s*annotation\s+__PBI_TimeIntelligenceEnabled\s*=\s*(\S+)", line, re.IGNORECASE)
                if tm:
                    time_intel_flag = tm.group(1).strip()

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
                ft_ex = fc_ex = tt_ex = tc_ex = None
                ft_n = fc_n = tt_n = tc_n = None
                fl_idx = tl_idx = None
                f_raw = t_raw = ""
                for li in range(st_c + 1, end_idx):
                    pm = PROP_COLON_RE.match(lines[li])
                    if not pm:
                        continue
                    pk = pm.group("key").lower()
                    pv = pm.group("val").strip()
                    if not pv and li + 1 < end_idx:
                        pv = lines[li + 1].strip()
                    if pk == "fromcolumn":
                        fl_idx = li
                        f_raw = pv
                        pt, pc = parse_tmdl_member_ref(pv)
                        if pt and pc:
                            ft_ex, fc_ex = pt, pc
                            ft_n, fc_n = pt.lower(), pc.lower()
                    elif pk == "tocolumn":
                        tl_idx = li
                        t_raw = pv
                        pt, pc = parse_tmdl_member_ref(pv)
                        if pt and pc:
                            tt_ex, tc_ex = pt, pc
                            tt_n, tc_n = pt.lower(), pc.lower()
                rels_by_id.setdefault(norm_c, []).append(
                    RelRecord(
                        rid=exact_c,
                        norm_id=norm_c,
                        file_path=fp,
                        start_line=st_c,
                        end_line=end_idx,
                        from_line_idx=fl_idx,
                        to_line_idx=tl_idx,
                        from_raw=f_raw,
                        to_raw=t_raw,
                        from_table_exact=ft_ex,
                        from_col_exact=fc_ex,
                        to_table_exact=tt_ex,
                        to_col_exact=tc_ex,
                        from_table_norm=ft_n,
                        from_col_norm=fc_n,
                        to_table_norm=tt_n,
                        to_col_norm=tc_n,
                    )
                )
            elif otype_c == "variation":
                tbl_item = next((it for it in reversed(stack) if it[1] == "table"), None)
                col_item = next((it for it in reversed(stack) if it[1] == "column"), None)
                if not tbl_item or not col_item:
                    return
                variations.append(
                    _read_variation_body(
                        fp, lines, st_c, end_idx,
                        table_exact=tbl_item[2], table_norm=tbl_item[3],
                        col_exact=col_item[2], col_norm=col_item[3],
                        var_name=exact_c, fallback=False,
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
                if otype == "table" and norm:
                    if norm not in tables:
                        is_auto = norm.startswith(("localdatetable_", "datetabletemplate_"))
                        tables[norm] = TableInfo(
                            exact_name=oname, norm_name=norm, file_path=fp, is_auto_date_table=is_auto
                        )
                elif otype == "column" and norm and cur_tbl and cur_tbl in tables:
                    tables[cur_tbl].columns[norm] = oname
                elif otype == "hierarchy" and norm and cur_tbl and cur_tbl in tables:
                    tables[cur_tbl].hierarchies[norm] = oname
                elif otype == "calendar" and cur_tbl and cur_tbl in tables:
                    tables[cur_tbl].has_calendar = True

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

        # Fallback sweep on THIS file: ensure NO `variation` header outside ``` fences was skipped
        parsed_locs = {(v.file_path, v.start_line) for v in variations if v.file_path == fp}
        in_f = False
        last_tbl: Optional[Tuple[str, str]] = None
        last_col: Optional[Tuple[str, str]] = None
        for li, line in enumerate(lines):
            st = line.strip()
            if st.startswith("///") and not in_f:
                continue
            if _is_tmdl_fence_line(st):
                if st.count("```") % 2 == 1:
                    in_f = not in_f
                continue
            if in_f or not st:
                continue
            m_fb = TMDL_OBJ_PATTERN.match(line)
            if _is_valid_tmdl_obj(m_fb):
                ot = m_fb.group("type").lower()
                on, _ = extract_tmdl_name(m_fb.group("header") or "")
                if ot == "table" and on:
                    last_tbl = (on, on.lower())
                    last_col = None
                elif ot == "column" and on:
                    last_col = (on, on.lower())
                elif ot == "variation" and (fp, li) not in parsed_locs and last_tbl and last_col:
                    vind = get_indent_level(line[: len(line) - len(line.lstrip())])
                    ej = li + 1
                    while ej < n:
                        ejs = lines[ej].strip()
                        if ejs and not ejs.startswith("///"):
                            if get_indent_level(lines[ej][: len(lines[ej]) - len(lines[ej].lstrip())]) <= vind:
                                break
                        ej += 1
                    variations.append(
                        _read_variation_body(
                            fp, lines, li, ej,
                            table_exact=last_tbl[0], table_norm=last_tbl[1],
                            col_exact=last_col[0], col_norm=last_col[1],
                            var_name=on or "Variation", fallback=True,
                        )
                    )

    return tables, rels_by_id, variations, model_ref_tables, time_intel_flag, conflict_files


def audit_model(
    tables: Dict[str, TableInfo],
    rels_by_id: Dict[str, List[RelRecord]],
    variations: List[VarRecord],
    model_ref_tables: Set[str],
    time_intel_flag: Optional[str],
) -> List[AuditFinding]:
    """Runs the 10-point TOM / TMDL architectural audit across variations and relationships."""
    findings: List[AuditFinding] = []

    # Check 8b: multiple `isDefault` variations on same (table, column)
    isdef_by_col: Dict[Tuple[str, str], List[VarRecord]] = {}
    for v in variations:
        if v.is_default:
            isdef_by_col.setdefault((v.table_norm, v.col_norm), []).append(v)

    for (tn, cn), vlist in isdef_by_col.items():
        if len(vlist) > 1:
            findings.append(AuditFinding(
                code="MULTIPLE_ISDEFAULT",
                severity="ERROR",
                location=f"{vlist[0].file_path.name}:{vlist[0].start_line + 1}",
                message=f"Column `{vlist[0].table_exact}.{vlist[0].col_exact}` has {len(vlist)} `isDefault` variations.",
                variation=vlist[1],
            ))

    for v in variations:
        loc = f"{v.file_path.name}:{v.start_line + 1} ({v.table_exact}.{v.col_exact} -> variation '{v.var_name}')"
        cur_rel: Optional[RelRecord] = None

        if len(v.rel_norms) > 1 or len(v.hier_raws) > 1 or len(v.col_raws) > 1:
            findings.append(AuditFinding(
                code="DUPLICATE_VARIATION_PROPS",
                severity="ERROR",
                location=loc,
                message=(
                    f"Duplicated property inside variation (relationship x{len(v.rel_norms)}, "
                    f"defaultHierarchy x{len(v.hier_raws)}, defaultColumn x{len(v.col_raws)})."
                ),
                variation=v,
            ))

        if v.rel_norm:
            matches = rels_by_id.get(v.rel_norm, [])
            if not matches:
                findings.append(AuditFinding(
                    code="REL_MISSING",
                    severity="ERROR",
                    location=loc,
                    message=f"`relationship: {v.rel_raw}` does not exist in relationships.tmdl.",
                    variation=v,
                ))
            elif len(matches) > 1:
                findings.append(AuditFinding(
                    code="REL_DUPLICATE_ID",
                    severity="ERROR",
                    location=loc,
                    message=f"`relationship: {v.rel_raw}` is declared {len(matches)}x in relationships.tmdl.",
                    variation=v,
                ))
            else:
                cur_rel = matches[0]
                if cur_rel.from_table_norm != v.table_norm:
                    code = (
                        "REL_REVERSED_DIRECTION"
                        if (cur_rel.to_table_norm == v.table_norm and cur_rel.from_table_norm and cur_rel.from_table_norm.startswith("localdatetable_"))
                        else "REL_WRONG_TABLE"
                    )
                    findings.append(AuditFinding(
                        code=code,
                        severity="ERROR",
                        location=loc,
                        message=(
                            f"PFE_TM_VARIATION_RELATIONSHIP_NOT_CURRENT_TABLE: `{v.rel_raw}` has "
                            f"fromColumn=`{cur_rel.from_raw}` (table '{cur_rel.from_table_exact or '?'}'), "
                            f"must be on current table '{v.table_exact}'."
                        ),
                        variation=v,
                        rel=cur_rel,
                    ))
                elif cur_rel.from_col_norm != v.col_norm:
                    findings.append(AuditFinding(
                        code="REL_WRONG_COLUMN",
                        severity="ERROR",
                        location=loc,
                        message=(
                            f"`{v.rel_raw}` has fromColumn=`{cur_rel.from_raw}`, expected column "
                            f"'{v.table_exact}.{v.col_exact}'."
                        ),
                        variation=v,
                        rel=cur_rel,
                    ))
                elif cur_rel.from_table_exact != v.table_exact or cur_rel.from_col_exact != v.col_exact:
                    findings.append(AuditFinding(
                        code="REL_CASE_OR_QUOTE_MISMATCH",
                        severity="ERROR",
                        location=loc,
                        message=(
                            f"`{v.rel_raw}` fromColumn `{cur_rel.from_raw}` differs in casing/quoting "
                            f"from `{v.table_exact}.{v.col_exact}`."
                        ),
                        variation=v,
                        rel=cur_rel,
                    ))
        elif v.hier_table_norm and v.hier_table_norm.startswith("localdatetable_"):
            findings.append(AuditFinding(
                code="MISSING_VARIATION_REL_PROP",
                severity="ERROR",
                location=loc,
                message="Variation targets a LocalDateTable hierarchy without a `relationship:` line.",
                variation=v,
            ))

        if v.hier_table_norm:
            if v.hier_table_norm not in tables:
                findings.append(AuditFinding(
                    code="HIER_TABLE_MISSING",
                    severity="ERROR",
                    location=loc,
                    message=f"`defaultHierarchy: {v.hier_raw}` targets missing table '{v.hier_table_norm}'.",
                    variation=v,
                ))
            else:
                th = tables[v.hier_table_norm]
                if v.hier_name_norm and v.hier_name_norm not in th.hierarchies:
                    findings.append(AuditFinding(
                        code="HIER_MISSING",
                        severity="ERROR",
                        location=loc,
                        message=f"`defaultHierarchy: {v.hier_raw}` hierarchy not found in '{th.exact_name}'.",
                        variation=v,
                    ))
                if cur_rel and cur_rel.to_table_norm and cur_rel.to_table_norm != v.hier_table_norm:
                    findings.append(AuditFinding(
                        code="HIER_REL_TARGET_MISMATCH",
                        severity="ERROR",
                        location=loc,
                        message=f"`relationship` toTable '{cur_rel.to_table_exact}' != `defaultHierarchy` table '{th.exact_name}'.",
                        variation=v,
                    ))
                if model_ref_tables and th.norm_name not in model_ref_tables:
                    findings.append(AuditFinding(
                        code="UNREFERENCED_LDT_TABLE",
                        severity="ERROR",
                        location=loc,
                        message=f"Target table '{th.exact_name}' is missing `ref table` in model.tmdl.",
                        variation=v,
                    ))

        if v.default_col_table_norm:
            if v.default_col_table_norm not in tables:
                findings.append(AuditFinding(
                    code="DEFAULT_COL_TABLE_MISSING",
                    severity="ERROR",
                    location=loc,
                    message=f"`defaultColumn: {v.col_raws[0]}` targets missing table.",
                    variation=v,
                ))
            elif v.default_col_name_norm and v.default_col_name_norm not in tables[v.default_col_table_norm].columns:
                findings.append(AuditFinding(
                    code="DEFAULT_COL_MISSING",
                    severity="ERROR",
                    location=loc,
                    message=f"`defaultColumn: {v.col_raws[0]}` column does not exist.",
                    variation=v,
                ))

    # Check 9: Orphan LocalDateTable relationships
    for norm_id, rlist in sorted(rels_by_id.items()):
        for r in rlist:
            is_ldt = bool(
                (r.from_table_norm and r.from_table_norm.startswith("localdatetable_"))
                or (r.to_table_norm and r.to_table_norm.startswith("localdatetable_"))
            )
            if not is_ldt:
                continue
            f_ok = bool(r.from_table_norm in tables and r.from_col_norm and r.from_col_norm in tables[r.from_table_norm].columns)
            t_ok = bool(r.to_table_norm in tables and r.to_col_norm and r.to_col_norm in tables[r.to_table_norm].columns)
            if not (f_ok and t_ok):
                findings.append(AuditFinding(
                    code="ORPHAN_LDT_RELATIONSHIP",
                    severity="ERROR",
                    location=f"{r.file_path.name}:{r.start_line + 1} relationship '{r.rid}'",
                    message=f"LocalDateTable relationship `{r.from_raw} -> {r.to_raw}` references missing table/column.",
                    rel=r,
                ))

    # Check 10: Custom Calendar + Auto Date/Time clash check
    cal_tables = [t.exact_name for t in tables.values() if t.has_calendar]
    if cal_tables and (variations or any(t.is_auto_date_table for t in tables.values())):
        findings.append(AuditFinding(
            code="CUSTOM_CALENDAR_CLASH",
            severity="WARN",
            location="model",
            message=(
                f"Custom Calendar table(s) ({', '.join(cal_tables)}) coexist with "
                f"{len(variations)} Auto Date/Time variation(s) / LocalDateTable(s); Power BI docs require disabling Auto Date/Time with Custom Calendars."
            ),
        ))
    elif time_intel_flag == "0" and variations:
        findings.append(AuditFinding(
            code="STUCK_AUTODATE_WITH_TI_OFF",
            severity="WARN",
            location="model.tmdl",
            message=f"`__PBI_TimeIntelligenceEnabled = 0`, yet {len(variations)} leftover variation(s) remain.",
        ))

    return findings


def _find_matching_rel(
    v: VarRecord,
    tables: Dict[str, TableInfo],
    rels_by_id: Dict[str, List[RelRecord]],
) -> Optional[RelRecord]:
    cands: List[RelRecord] = []
    for rlist in rels_by_id.values():
        if len(rlist) != 1:
            continue
        r = rlist[0]
        if r.from_table_norm == v.table_norm and r.from_col_norm == v.col_norm:
            if r.to_table_norm and r.to_table_norm in tables and tables[r.to_table_norm].hierarchies:
                cands.append(r)
    if not cands:
        return None
    if v.hier_table_norm:
        exact = [r for r in cands if r.to_table_norm == v.hier_table_norm]
        if exact:
            return exact[0]
    ldt = [r for r in cands if r.to_table_norm and r.to_table_norm.startswith("localdatetable_")]
    return ldt[0] if ldt else cands[0]


def _find_reversed_ldt_rel(
    v: VarRecord,
    tables: Dict[str, TableInfo],
    rels_by_id: Dict[str, List[RelRecord]],
) -> Optional[RelRecord]:
    for rlist in rels_by_id.values():
        if len(rlist) != 1:
            continue
        r = rlist[0]
        if (
            r.to_table_norm == v.table_norm
            and r.to_col_norm == v.col_norm
            and r.from_table_norm
            and r.from_table_norm.startswith("localdatetable_")
            and r.from_table_norm in tables
            and tables[r.from_table_norm].hierarchies
        ):
            if not v.hier_table_norm or v.hier_table_norm == r.from_table_norm:
                return r
    return None


def _can_create_ldt_rel(
    v: VarRecord,
    tables: Dict[str, TableInfo],
    rels_by_id: Dict[str, List[RelRecord]],
) -> Optional[Tuple[TableInfo, str]]:
    if not v.hier_table_norm or v.hier_table_norm not in tables:
        return None
    ldt = tables[v.hier_table_norm]
    if not ldt.norm_name.startswith("localdatetable_") or not ldt.hierarchies:
        return None
    dcol = ldt.columns.get("date")
    if not dcol:
        return None
    for rlist in rels_by_id.values():
        for r in rlist:
            if r.to_table_norm == ldt.norm_name and (r.from_table_norm != v.table_norm or r.from_col_norm != v.col_norm):
                return None
    return ldt, dcol


def _purge_auto_datetime_model(
    model_root: Path,
    tmdl_files: List[Path],
    tables: Dict[str, TableInfo],
    rels_by_id: Dict[str, List[RelRecord]],
    variations: List[VarRecord],
    delete_files: bool,
    stats: DoctorStats,
) -> None:
    """
    Full Auto Date/Time Purge (Best Practice for Custom Calendars / `PBI_customCalendars`):
    - Strips all `variation` blocks in regular tables.
    - Removes all LocalDateTable_* / DateTableTemplate_* relationships.
    - Updates `model.tmdl` (`__PBI_TimeIntelligenceEnabled = 0`, removes orphan `ref table` & `PBI_QueryOrder` entries).
    - Deletes or archives (`_archive_autodate/`) LocalDateTable_*.tmdl & DateTableTemplate_*.tmdl.
    """
    files_del_lines: Dict[Path, Set[int]] = {}
    for v in variations:
        s = files_del_lines.setdefault(v.file_path, set())
        for k in range(v.start_line, v.end_line):
            s.add(k)
        stats.findings_fixed += 1

    auto_tables = {t.norm_name: t for t in tables.values() if t.is_auto_date_table}
    for rlist in rels_by_id.values():
        for r in rlist:
            if (r.from_table_norm in auto_tables) or (r.to_table_norm in auto_tables):
                s = files_del_lines.setdefault(r.file_path, set())
                for k in range(r.start_line, r.end_line):
                    s.add(k)
                stats.findings_fixed += 1

    for fp, dset in sorted(files_del_lines.items(), key=lambda kv: str(kv[0]).lower()):
        if fp.name.lower().startswith(("localdatetable_", "datetabletemplate_")):
            continue
        has_bom, lines = read_utf8_lines(fp)
        eol = detect_eol(lines)
        kept = [l for idx, l in enumerate(lines) if idx not in dset]
        cleaned = collapse_excessive_blanks(kept, eol)
        write_utf8_lines(fp, cleaned, has_bom)
        stats.files_modified += 1
        print(f"  {CLR_GREEN}[CLEANED VARIATIONS/RELS]{CLR_RESET} {fp}")

    # Clean model.tmdl: set __PBI_TimeIntelligenceEnabled = 0, drop ref table LocalDateTable_*/DateTableTemplate_*, clean PBI_QueryOrder
    for fp in tmdl_files:
        if fp.name.lower() != "model.tmdl":
            continue
        has_bom, lines = read_utf8_lines(fp)
        eol = detect_eol(lines)
        new_lines: List[str] = []
        changed = False
        saw_ti = False
        i = 0
        while i < len(lines):
            line = lines[i]
            rm = REF_TABLE_RE.match(line)
            if rm:
                t_low = unquote_tmdl_name(rm.group("name")).lower()
                if t_low.startswith(("localdatetable_", "datetabletemplate_")):
                    changed = True
                    i += 1
                    continue
            tm = re.match(r"^(\s*annotation\s+__PBI_TimeIntelligenceEnabled\s*=\s*)(\S+)(.*)$", line, re.IGNORECASE)
            if tm:
                saw_ti = True
                if tm.group(2).strip() != "0":
                    line = f"{tm.group(1)}0{tm.group(3)}"
                    if not line.endswith(("\n", "\r")):
                        line += eol
                    changed = True
                new_lines.append(line)
                i += 1
                continue
            if re.match(r"^\s*annotation\s+PBI_QueryOrder\s*=\s*\[", line, re.IGNORECASE):
                m_q = re.match(r"^(\s*annotation\s+PBI_QueryOrder\s*=\s*)(\[.*?\])(.*)$", line.rstrip("\r\n"), re.IGNORECASE)
                if m_q:
                    try:
                        q_list = json.loads(m_q.group(2))
                        filtered = [q for q in q_list if not str(q).lower().startswith(("localdatetable_", "datetabletemplate_"))]
                        if len(filtered) != len(q_list):
                            line = f"{m_q.group(1)}{json.dumps(filtered)}{eol}"
                            changed = True
                    except Exception:
                        pass
            new_lines.append(line)
            i += 1

        if not saw_ti and any(l.strip().lower().startswith("model ") for l in new_lines):
            # Insert annotation __PBI_TimeIntelligenceEnabled = 0 right after `model ...`
            for idx_m, ml in enumerate(new_lines):
                if ml.strip().lower().startswith("model "):
                    new_lines.insert(idx_m + 1, f"\tannotation __PBI_TimeIntelligenceEnabled = 0{eol}")
                    changed = True
                    break

        if changed:
            cleaned = collapse_excessive_blanks(new_lines, eol)
            write_utf8_lines(fp, cleaned, has_bom)
            stats.files_modified += 1
            print(f"  {CLR_GREEN}[UPDATED model.tmdl]{CLR_RESET} {fp}")

    # Remove or archive LocalDateTable_*.tmdl & DateTableTemplate_*.tmdl
    auto_files = sorted(
        {t.file_path for t in auto_tables.values() if t.file_path.name.lower().startswith(("localdatetable_", "datetabletemplate_"))},
        key=lambda p: str(p).lower(),
    )
    if auto_files:
        archive_dir = model_root / "_archive_autodate"
        if not delete_files:
            archive_dir.mkdir(parents=True, exist_ok=True)
        for af in auto_files:
            if not af.exists():
                continue
            if delete_files:
                af.unlink()
            else:
                shutil.move(str(af), str(archive_dir / af.name))
            stats.files_modified += 1
        verb = "Deleted" if delete_files else f"Archived to {archive_dir}"
        print(f"  {CLR_GREEN}[AUTO-DATE TABLES]{CLR_RESET} {verb} {len(auto_files)} LocalDateTable/DateTableTemplate file(s).")


def run_variation_deep_doctor(
    target_path: Path,
    mode: str,                 # "audit" | "repair" | "strip_broken" | "purge_autodate"
    auto_yes: bool = False,
    delete_archived: bool = False,
) -> DoctorStats:
    grouped = collect_tmdl_by_model(target_path)
    stats = DoctorStats()

    if not grouped:
        print(f"\nNo .tmdl files found under '{target_path}'.")
        return stats

    print("\n" + CLR_CYAN + "=" * 80 + CLR_RESET)
    titles = {
        "audit": "DEEP 10-POINT VARIATION & AUTO-DATE/TIME AUDIT (DRY-RUN)",
        "repair": "DEEP VARIATION REPAIR & RE-LINK MODE",
        "strip_broken": "STRIP BROKEN VARIATIONS & ORPHAN LDT RELATIONSHIPS MODE",
        "purge_autodate": "FULL AUTO-DATE/TIME PURGE MODE (CUSTOM CALENDAR BEST PRACTICE)",
    }
    print(f"{CLR_BOLD}  {titles[mode]}{CLR_RESET}")
    print(f"  Semantic model(s) detected: {len(grouped)}")
    print(CLR_CYAN + "=" * 80 + CLR_RESET)

    for m_idx, (model_root, tmdl_files) in enumerate(sorted(grouped.items(), key=lambda kv: str(kv[0]).lower()), 1):
        stats.models_scanned += 1
        tables, rels_by_id, variations, model_ref_tables, ti_flag, conflict_files = inspect_semantic_model(model_root, tmdl_files)

        ldt_count = sum(1 for t in tables.values() if t.is_auto_date_table)
        total_rels = sum(len(rl) for rl in rels_by_id.values())
        stats.variations_found += len(variations)
        stats.relationships_found += total_rels
        stats.local_date_tables_found += ldt_count
        stats.files_skipped_git_conflicts += len(conflict_files)

        print(
            f"\n{CLR_BOLD}Model [{m_idx}/{len(grouped)}]: {model_root}{CLR_RESET}\n"
            f"  Tables: {len(tables)} (LocalDateTable/Templates: {ldt_count}) | "
            f"Relationships: {total_rels} | Variations: {len(variations)} | TI Flag: {ti_flag or '(unset)'}"
        )
        for cf in sorted(conflict_files):
            print(f"  {CLR_YELLOW}[SKIPPED - GIT CONFLICTS]{CLR_RESET} {cf}")

        findings = audit_model(tables, rels_by_id, variations, model_ref_tables, ti_flag)
        stats.findings_total += len(findings)

        if findings:
            print(f"  Found {len(findings)} diagnostic finding(s):")
            for f in findings:
                clr = CLR_RED if f.severity == "ERROR" else CLR_YELLOW
                print(f"    {clr}[{f.code}]{CLR_RESET} {f.location}")
                print(f"      {f.message}")
        else:
            print(f"  {CLR_GREEN}[CLEAN]{CLR_RESET} Zero Variation / LocalDateTable issues found.")

        if mode == "audit":
            continue

        if conflict_files and mode == "purge_autodate":
            print(f"  {CLR_YELLOW}[WARNING]{CLR_RESET} Resolving remaining Git conflicts before full purge is safer.")

        if mode == "purge_autodate":
            if not auto_yes:
                ans = input(
                    f"  Purge ALL Auto Date/Time artifacts in {model_root.name}? "
                    f"(y = Archive LDT files & clean, d = Permanently delete LDT files, s = Skip): "
                ).strip().lower()
                if ans in ("s", "skip"):
                    stats.findings_skipped += len(findings)
                    continue
                del_opt = ans == "d"
            else:
                del_opt = delete_archived
            _purge_auto_datetime_model(model_root, tmdl_files, tables, rels_by_id, variations, del_opt, stats)
            continue

        if not findings:
            continue

        # Build broken variation map & orphan rels from findings
        broken_vars: Dict[Tuple[Path, int], VarRecord] = {}
        orphan_rels: Dict[Tuple[Path, int], RelRecord] = {}
        for f in findings:
            if f.variation is not None and f.severity == "ERROR":
                broken_vars[(f.variation.file_path, f.variation.start_line)] = f.variation
            if f.code == "ORPHAN_LDT_RELATIONSHIP" and f.rel is not None:
                orphan_rels[(f.rel.file_path, f.rel.start_line)] = f.rel

        line_replacements: Dict[Path, Dict[int, str]] = {}
        lines_to_insert_after: Dict[Path, Dict[int, List[str]]] = {}
        lines_to_delete: Dict[Path, Set[int]] = {}
        rels_to_append: Dict[Path, List[str]] = {}
        model_missing_refs: Set[str] = set()
        used_rel_ids: Set[str] = set(rels_by_id.keys())
        # Track variations already owning a clean slot on (table_norm, col_norm) -> rel_norm
        healthy_col_var_rel: Dict[Tuple[str, str], Set[str]] = {}
        for _v in variations:
            if (_v.file_path, _v.start_line) not in broken_vars and _v.rel_norm:
                healthy_col_var_rel.setdefault((_v.table_norm, _v.col_norm), set()).add(_v.rel_norm)

        default_rel_file: Optional[Path] = next(
            (fp for fp in tmdl_files if fp.name.lower() == "relationships.tmdl"),
            next((rl[0].file_path for rl in rels_by_id.values() if rl), None),
        )
        if default_rel_file is None:
            def_dir = next((fp.parent for fp in tmdl_files if fp.name.lower() == "model.tmdl"), None)
            if def_dir:
                default_rel_file = def_dir / "relationships.tmdl"

        for _, v in sorted(broken_vars.items(), key=lambda kv: (str(kv[0][0]).lower(), kv[0][1])):
            if mode == "strip_broken":
                del_s = lines_to_delete.setdefault(v.file_path, set())
                for k in range(v.start_line, v.end_line):
                    del_s.add(k)
                stats.findings_fixed += 1
                print(f"    {CLR_GREEN}[STRIPPED BROKEN VARIATION]{CLR_RESET} {v.table_exact}.{v.col_exact}")
                continue

            matching_rel = _find_matching_rel(v, tables, rels_by_id)
            rev_rel = None if matching_rel else _find_reversed_ldt_rel(v, tables, rels_by_id)
            synth_ldt = None if (matching_rel or rev_rel) else _can_create_ldt_rel(v, tables, rels_by_id)

            _, v_lines = read_utf8_lines(v.file_path)
            v_eol = detect_eol(v_lines)

            def _apply_var_lines(rel_id_val: str, hier_ref_val: str) -> None:
                if v.rel_line_indices:
                    line_replacements.setdefault(v.file_path, {})[v.rel_line_indices[0]] = (
                        f"{v.prop_indent}relationship: {rel_id_val}{v_eol}"
                    )
                    for ex_r in v.rel_line_indices[1:]:
                        lines_to_delete.setdefault(v.file_path, set()).add(ex_r)
                else:
                    lines_to_insert_after.setdefault(v.file_path, {}).setdefault(v.start_line, []).append(
                        f"{v.prop_indent}relationship: {rel_id_val}{v_eol}"
                    )
                if v.hier_line_indices:
                    line_replacements.setdefault(v.file_path, {})[v.hier_line_indices[0]] = (
                        f"{v.prop_indent}defaultHierarchy: {hier_ref_val}{v_eol}"
                    )
                    for ex_h in v.hier_line_indices[1:]:
                        lines_to_delete.setdefault(v.file_path, set()).add(ex_h)
                else:
                    lines_to_insert_after.setdefault(v.file_path, {}).setdefault(v.start_line, []).append(
                        f"{v.prop_indent}defaultHierarchy: {hier_ref_val}{v_eol}"
                    )
                for ex_c in v.col_line_indices:
                    lines_to_delete.setdefault(v.file_path, set()).add(ex_c)

            if matching_rel is not None:
                col_slot = (v.table_norm, v.col_norm)
                if matching_rel.norm_id in healthy_col_var_rel.get(col_slot, set()):
                    del_s = lines_to_delete.setdefault(v.file_path, set())
                    for k in range(v.start_line, v.end_line):
                        del_s.add(k)
                    stats.findings_fixed += 1
                    print(f"    {CLR_GREEN}[DEDUPED REDUNDANT VARIATION]{CLR_RESET} {v.table_exact}.{v.col_exact} -> '{v.var_name}'")
                    continue
                healthy_col_var_rel.setdefault(col_slot, set()).add(matching_rel.norm_id)
                th = tables[matching_rel.to_table_norm]
                best_h = th.hierarchies.get(v.hier_name_norm or "") or th.hierarchies.get("date hierarchy") or next(iter(th.hierarchies.values()))
                _apply_var_lines(matching_rel.rid, f"{quote_tmdl_ident(th.exact_name)}.{quote_tmdl_ident(best_h)}")
                _, rlines = read_utf8_lines(matching_rel.file_path)
                reol = detect_eol(rlines)
                canon_from = f"{quote_tmdl_ident(v.table_exact)}.{quote_tmdl_ident(v.col_exact)}"
                if matching_rel.from_line_idx is not None and matching_rel.from_raw != canon_from:
                    fi = rlines[matching_rel.from_line_idx][: len(rlines[matching_rel.from_line_idx]) - len(rlines[matching_rel.from_line_idx].lstrip())]
                    line_replacements.setdefault(matching_rel.file_path, {})[matching_rel.from_line_idx] = f"{fi}fromColumn: {canon_from}{reol}"
                if matching_rel.to_line_idx is not None and matching_rel.to_col_norm:
                    canon_tc = th.columns.get(matching_rel.to_col_norm) or matching_rel.to_col_exact or matching_rel.to_col_norm
                    canon_to = f"{quote_tmdl_ident(th.exact_name)}.{quote_tmdl_ident(canon_tc)}"
                    if matching_rel.to_raw != canon_to:
                        ti = rlines[matching_rel.to_line_idx][: len(rlines[matching_rel.to_line_idx]) - len(rlines[matching_rel.to_line_idx].lstrip())]
                        line_replacements.setdefault(matching_rel.file_path, {})[matching_rel.to_line_idx] = f"{ti}toColumn: {canon_to}{reol}"
                if th.norm_name not in model_ref_tables:
                    model_missing_refs.add(th.exact_name)
                stats.findings_fixed += 1
                print(f"    {CLR_GREEN}[RE-LINKED]{CLR_RESET} {v.table_exact}.{v.col_exact} -> relationship `{matching_rel.rid}`")
            elif rev_rel is not None:
                th = tables[rev_rel.from_table_norm]
                dcol = th.columns.get("date") or "Date"
                _, rlines = read_utf8_lines(rev_rel.file_path)
                reol = detect_eol(rlines)
                if rev_rel.from_line_idx is not None:
                    fi = rlines[rev_rel.from_line_idx][: len(rlines[rev_rel.from_line_idx]) - len(rlines[rev_rel.from_line_idx].lstrip())]
                    line_replacements.setdefault(rev_rel.file_path, {})[rev_rel.from_line_idx] = (
                        f"{fi}fromColumn: {quote_tmdl_ident(v.table_exact)}.{quote_tmdl_ident(v.col_exact)}{reol}"
                    )
                if rev_rel.to_line_idx is not None:
                    ti = rlines[rev_rel.to_line_idx][: len(rlines[rev_rel.to_line_idx]) - len(rlines[rev_rel.to_line_idx].lstrip())]
                    line_replacements.setdefault(rev_rel.file_path, {})[rev_rel.to_line_idx] = (
                        f"{ti}toColumn: {quote_tmdl_ident(th.exact_name)}.{quote_tmdl_ident(dcol)}{reol}"
                    )
                best_h = th.hierarchies.get(v.hier_name_norm or "") or th.hierarchies.get("date hierarchy") or next(iter(th.hierarchies.values()))
                _apply_var_lines(rev_rel.rid, f"{quote_tmdl_ident(th.exact_name)}.{quote_tmdl_ident(best_h)}")
                if th.norm_name not in model_ref_tables:
                    model_missing_refs.add(th.exact_name)
                stats.findings_fixed += 1
                print(f"    {CLR_GREEN}[SWAPPED & LINKED]{CLR_RESET} {v.table_exact}.{v.col_exact} -> relationship `{rev_rel.rid}`")
            elif synth_ldt is not None and default_rel_file is not None:
                ldt_tbl, dcol = synth_ldt
                new_rid = str(uuid.uuid4())
                while new_rid.lower() in used_rel_ids:
                    new_rid = str(uuid.uuid4())
                used_rel_ids.add(new_rid.lower())
                rel_eol = detect_eol(read_utf8_lines(default_rel_file)[1]) if default_rel_file.exists() else v_eol
                from_ref = f"{quote_tmdl_ident(v.table_exact)}.{quote_tmdl_ident(v.col_exact)}"
                to_ref = f"{quote_tmdl_ident(ldt_tbl.exact_name)}.{quote_tmdl_ident(dcol)}"
                rels_to_append.setdefault(default_rel_file, []).extend([
                    f"relationship {new_rid}{rel_eol}",
                    f"\tjoinOnDateBehavior: datePartOnly{rel_eol}",
                    f"\tfromColumn: {from_ref}{rel_eol}",
                    f"\ttoColumn: {to_ref}{rel_eol}",
                    rel_eol,
                ])
                best_h = ldt_tbl.hierarchies.get(v.hier_name_norm or "") or ldt_tbl.hierarchies.get("date hierarchy") or next(iter(ldt_tbl.hierarchies.values()))
                _apply_var_lines(new_rid, f"{quote_tmdl_ident(ldt_tbl.exact_name)}.{quote_tmdl_ident(best_h)}")
                if ldt_tbl.norm_name not in model_ref_tables:
                    model_missing_refs.add(ldt_tbl.exact_name)
                stats.findings_fixed += 1
                print(f"    {CLR_GREEN}[CREATED & LINKED]{CLR_RESET} {v.table_exact}.{v.col_exact} -> new `{new_rid}`")
            else:
                del_s = lines_to_delete.setdefault(v.file_path, set())
                for k in range(v.start_line, v.end_line):
                    del_s.add(k)
                stats.findings_fixed += 1
                print(f"    {CLR_GREEN}[REMOVED STALE VARIATION]{CLR_RESET} {v.table_exact}.{v.col_exact}")

        for _, r in sorted(orphan_rels.items(), key=lambda kv: (str(kv[0][0]).lower(), kv[0][1])):
            del_s = lines_to_delete.setdefault(r.file_path, set())
            for k in range(r.start_line, r.end_line):
                del_s.add(k)
            stats.findings_fixed += 1
            print(f"    {CLR_GREEN}[REMOVED ORPHAN LDT REL]{CLR_RESET} `{r.rid}`")

        # Write pending changes
        touched = set(line_replacements.keys()) | set(lines_to_insert_after.keys()) | set(lines_to_delete.keys())
        for fp in sorted(touched, key=lambda p: str(p).lower()):
            has_bom, lines = read_utf8_lines(fp)
            eol = detect_eol(lines)
            repl = line_replacements.get(fp, {})
            ins = lines_to_insert_after.get(fp, {})
            dels = lines_to_delete.get(fp, set())
            out_lines: List[str] = []
            for idx, l in enumerate(lines):
                if idx in dels:
                    continue
                out_lines.append(repl.get(idx, l))
                if idx in ins:
                    out_lines.extend(ins[idx])
            write_utf8_lines(fp, collapse_excessive_blanks(out_lines, eol), has_bom)
            stats.files_modified += 1
            print(f"  {CLR_GREEN}[SAVED]{CLR_RESET} {fp}")

        for rfp, extra in sorted(rels_to_append.items(), key=lambda kv: str(kv[0]).lower()):
            if rfp.exists():
                has_bom, rlines = read_utf8_lines(rfp)
                eol = detect_eol(rlines)
                if rlines and rlines[-1].strip():
                    rlines.append(eol)
                rlines.extend(extra)
                write_utf8_lines(rfp, collapse_excessive_blanks(rlines, eol), has_bom)
            else:
                write_utf8_lines(rfp, extra, has_bom=False)
            stats.files_modified += 1
            print(f"  {CLR_GREEN}[SAVED]{CLR_RESET} {rfp}")

        if model_missing_refs:
            mfile = next((fp for fp in tmdl_files if fp.name.lower() == "model.tmdl"), None)
            if mfile and mfile.exists():
                has_bom, mlines = read_utf8_lines(mfile)
                eol = detect_eol(mlines)
                if mlines and not mlines[-1].endswith(("\n", "\r")):
                    mlines[-1] += eol
                for tname in sorted(model_missing_refs):
                    mlines.append(f"ref table {quote_tmdl_ident(tname)}{eol}")
                write_utf8_lines(mfile, collapse_excessive_blanks(mlines, eol), has_bom)
                stats.files_modified += 1
                print(f"  {CLR_GREEN}[SYNCED ref table]{CLR_RESET} {mfile}")

    print("\n" + CLR_CYAN + "=" * 80 + CLR_RESET)
    print(CLR_BOLD + "  VARIATION DEEP DOCTOR SUMMARY" + CLR_RESET)
    print(CLR_CYAN + "=" * 80 + CLR_RESET)
    print(f"  Semantic models scanned        : {stats.models_scanned}")
    print(f"  Variations scanned             : {stats.variations_found}")
    print(f"  Relationships scanned          : {stats.relationships_found}")
    print(f"  LocalDateTable/Template count  : {stats.local_date_tables_found}")
    print(f"  Files skipped (Git conflicts)  : {stats.files_skipped_git_conflicts}")
    print(f"  Diagnostic findings            : {stats.findings_total}")
    if mode != "audit":
        print(f"  Files modified                 : {stats.files_modified}")
        print(f"  Findings resolved              : {stats.findings_fixed}")
        print(f"  Findings skipped               : {stats.findings_skipped}")
    return stats


def choose_menu_option() -> Optional[str]:
    print("\n" + CLR_CYAN + "=" * 80 + CLR_RESET)
    print(CLR_BOLD + "  Power BI PBIP Variation & Auto-Date/Time Deep Doctor" + CLR_RESET)
    print(CLR_CYAN + "=" * 80 + CLR_RESET)
    print("  1 - Deep 10-Point Architectural Audit Only (Dry-Run report without edits)")
    print("  2 - Smart Repair & Re-Link Broken Variations (fix casing, swap reversed rels, sync refs)")
    print("  3 - Strip Broken Variations & Orphan LDT Relationships Only (clean surgical fix)")
    print("  4 - Full Auto-Date/Time Purge (Best Practice for Custom Calendars / PBI_customCalendars)")
    print("  5 - Exit")
    while True:
        c = input("Enter option (1, 2, 3, 4, or 5): ").strip()
        if c == "1":
            return "audit"
        if c == "2":
            return "repair"
        if c == "3":
            return "strip_broken"
        if c == "4":
            return "purge_autodate"
        if c == "5":
            return None
        print("Invalid input. Please enter 1, 2, 3, 4, or 5.")


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Deep architectural analyzer & fixer for PBIP Variation & LocalDateTable / Custom Calendar issues."
    )
    parser.add_argument("path", nargs="?", help="Path to PBIP project folder, SemanticModel, definition folder, or .tmdl file.")
    group = parser.add_mutually_exclusive_group()
    group.add_argument("--audit", "--dry-run", dest="mode", action="store_const", const="audit", help="Run 10-point diagnostic audit only.")
    group.add_argument("--repair", dest="mode", action="store_const", const="repair", help="Smart repair/re-link broken variations.")
    group.add_argument("--strip-broken-variations", dest="mode", action="store_const", const="strip_broken", help="Remove all broken variations & orphan LDT relationships.")
    group.add_argument("--purge-auto-datetime", dest="mode", action="store_const", const="purge_autodate", help="Purge all Auto Date/Time variations, LDTs, and set TI=0.")
    parser.add_argument("--yes", action="store_true", help="Non-interactive confirmation (archives LDT files in purge mode unless --delete-ldt-files).")
    parser.add_argument("--delete-ldt-files", action="store_true", help="With --purge-auto-datetime --yes, permanently delete LocalDateTable_*.tmdl files instead of archiving.")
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

    if args.mode:
        run_variation_deep_doctor(
            target_path,
            mode=args.mode,
            auto_yes=args.yes or args.mode in ("audit", "repair", "strip_broken"),
            delete_archived=args.delete_ldt_files,
        )
        return

    while True:
        sel = choose_menu_option()
        if sel is None:
            print("\nExiting. Goodbye!")
            return
        run_variation_deep_doctor(target_path, mode=sel, auto_yes=False)


if __name__ == "__main__":
    main()
