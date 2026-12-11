#!/usr/bin/env python3
"""
Power BI PBIP Model & Relationships Conflict Resolver + Deep Validator (PBIP-ModelRelationshipResolver.py).

Two dedicated modes for Power BI PBIP / Fabric TMDL semantic models:

1. Option 1 — Fix model.tmdl:
   - Merges Git conflict blocks and resolves duplicates across model.tmdl:
   - Merges JSON-array annotations from BOTH sides (especially `annotation PBI_QueryOrder = [...]`
     and `annotation PBI_ProTooling = [...]`) with case-insensitive deduplication.
   - Merges `ref table` (and other `ref` directives) from BOTH Incoming and Outgoing sides,
     checking case-insensitive duplicates (e.g., `ref table workforce` vs `ref table WORKFORCE`)
     both within conflicts, across conflicts, and in existing model.tmdl lines.
   - Prompts whether to prioritize Incoming or Outgoing casing/order (also showing the actual
     table name casing from individual `tables/*.tmdl` files when available).

2. Option 2 — Fix relationships.tmdl & Complete A-to-Z Deep Validation:
   - Accepts unique relationships from BOTH Incoming and Outgoing sides.
   - Removes duplicate & reverse-pair relationships (same table+column endpoints, case-insensitive),
     prompting Incoming vs Outgoing when duplicates conflict.
   - Performs an A-to-Z deep validation pass against all individual `tables/*.tmdl` files and `model.tmdl`:
     a) Missing `fromColumn` / `toColumn` properties.
     b) Existence of `fromTable` and `toTable` in individual `.tmdl` table files.
     c) Existence of `fromColumn` and `toColumn` in those tables.
     d) Exact table/column casing & quoting verification (with interactive/auto casing fix).
     e) Self-referencing relationship check (`Table.Col -> Table.Col`).
     f) Endpoint column `dataType` compatibility check.
     g) Duplicate relationship IDs and duplicate endpoint pairs.
     h) Multiple active relationships between the same pair of tables & active path cycles/ambiguity.
     i) Cross-check that referenced tables exist in `model.tmdl` (`ref table`).

Standard Library Only — Zero external dependencies required.
"""

import argparse
import json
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

REF_LINE_PATTERN = re.compile(
    r"^(?P<indent>\s*)ref\s+(?P<kind>table|cultureInfo|role|expression|perspective)\s+(?P<name>.+?)\s*$",
    re.IGNORECASE,
)

ANNOT_START_PATTERN = re.compile(
    r"^(?P<indent>\s*)annotation\s+(?P<name>[^=\s]+)\s*=\s*(?P<val>.*)$",
    re.IGNORECASE,
)

REL_HEADER_PATTERN = re.compile(
    r"^(?P<indent>\s*)relationship\s+(?P<id>.+?)\s*$",
    re.IGNORECASE,
)

TMDL_OBJ_PATTERN = re.compile(
    r"^(?P<indent>\s*)(?P<type>table|column|measure|partition|hierarchy|level|"
    r"expression|relationship|role|calculationGroup|calculationItem|perspective|"
    r"culture|calendar|model)(?:\s+(?P<header>.+))?$",
    re.IGNORECASE,
)

FROM_COL_PATTERN = re.compile(r"^(?P<prefix>\s*fromColumn\s*:\s*)(?P<val>.+?)\s*$", re.IGNORECASE)
TO_COL_PATTERN = re.compile(r"^(?P<prefix>\s*toColumn\s*:\s*)(?P<val>.+?)\s*$", re.IGNORECASE)
IS_ACTIVE_PATTERN = re.compile(r"^\s*isActive\s*:\s*(?P<val>true|false)\s*$", re.IGNORECASE)
FROM_CARD_PATTERN = re.compile(r"^\s*fromCardinality\s*:\s*(?P<val>one|many)\s*$", re.IGNORECASE)
TO_CARD_PATTERN = re.compile(r"^\s*toCardinality\s*:\s*(?P<val>one|many)\s*$", re.IGNORECASE)
CROSS_FILTER_PATTERN = re.compile(r"^\s*crossFilteringBehavior\s*:\s*(?P<val>oneDirection|bothDirections)\s*$", re.IGNORECASE)
DATATYPE_PATTERN = re.compile(r"^\s*dataType\s*:\s*(?P<val>\S+)\s*$", re.IGNORECASE)


@dataclass
class TableColumnInfo:
    name: str
    norm_name: str
    data_type: Optional[str] = None
    is_hidden: bool = False


@dataclass
class TableSchemaInfo:
    file_path: Path
    table_name: str
    norm_name: str
    columns: Dict[str, TableColumnInfo] = field(default_factory=dict)  # norm_col_name -> TableColumnInfo


@dataclass
class RelationshipBlock:
    rel_id: str
    norm_id: str
    lines: List[str]
    from_raw: Optional[str] = None
    to_raw: Optional[str] = None
    from_table: Optional[str] = None
    from_col: Optional[str] = None
    to_table: Optional[str] = None
    to_col: Optional[str] = None
    is_active: bool = True
    from_cardinality: str = "many"
    to_cardinality: str = "one"
    cross_filtering: Optional[str] = None
    origin: str = "existing"  # "existing" | "HEAD" | "INCOMING"

    @property
    def canonical_pair_key(self) -> Optional[Tuple[Tuple[str, str], Tuple[str, str]]]:
        if self.from_table is None or self.from_col is None or self.to_table is None or self.to_col is None:
            return None
        p1 = (self.from_table.lower(), self.from_col.lower())
        p2 = (self.to_table.lower(), self.to_col.lower())
        return tuple(sorted([p1, p2]))  # type: ignore[return-value]

    @property
    def display_endpoints(self) -> str:
        f_str = f"{self.from_table}.{self.from_col}" if self.from_table and self.from_col else (self.from_raw or "?")
        t_str = f"{self.to_table}.{self.to_col}" if self.to_table and self.to_col else (self.to_raw or "?")
        return f"{f_str} -> {t_str}"


@dataclass
class ValidationIssue:
    severity: str       # "ERROR" | "WARNING" | "FIXED"
    rel_id: str
    endpoints: str
    message: str


@dataclass
class SemanticModelBundle:
    root_dir: Path
    model_tmdl: Optional[Path]
    relationships_tmdl: Optional[Path]
    table_files: List[Path]


def detect_eol(lines: List[str]) -> str:
    for l in lines:
        if l.endswith("\r\n"):
            return "\r\n"
    return "\n"


def get_indent_level(indent_str: str) -> int:
    return indent_str.count("\t") * 4 + indent_str.count(" ")


def unquote_tmdl_name(raw: str) -> str:
    s = raw.strip()
    if len(s) >= 2 and s[0] == "'" and s[-1] == "'":
        return s[1:-1].replace("''", "'")
    if len(s) >= 2 and s[0] == '"' and s[-1] == '"':
        return s[1:-1]
    if len(s) >= 2 and s[0] == "`" and s[-1] == "`":
        return s[1:-1]
    return s


def quote_tmdl_identifier(name: str) -> str:
    if re.match(r"^[A-Za-z_][A-Za-z0-9_]*$", name):
        return name
    return "'" + name.replace("'", "''") + "'"


def extract_tmdl_header_name(header_str: str) -> str:
    if not header_str:
        return ""
    in_single = False
    in_double = False
    split_pos = None
    for idx, ch in enumerate(header_str):
        if ch == "'" and not in_double:
            in_single = not in_single
        elif ch == '"' and not in_single:
            in_double = not in_double
        elif ch == "=" and not in_single and not in_double:
            split_pos = idx
            break
    name_part = header_str[:split_pos].strip() if split_pos is not None else header_str.strip()
    return unquote_tmdl_name(name_part)


def parse_column_reference(ref_str: str) -> Tuple[Optional[str], Optional[str]]:
    """
    Parses TMDL fromColumn / toColumn reference like:
      FactSales.CustomerKey
      'Fact Sales'.'Customer Key'
      'Fact.Sales'.ColName
      'Fact Sales'[Customer Key]
    Returns (table_name, column_name) unquoted, or (None, None) if unparseable.
    """
    s = ref_str.strip()
    if not s:
        return None, None

    # Format: Table[Column] or 'Table'[Column]
    if s.endswith("]"):
        in_sq = False
        bracket_pos = None
        for idx, ch in enumerate(s):
            if ch == "'":
                in_sq = not in_sq
            elif ch == "[" and not in_sq:
                bracket_pos = idx
                break
        if bracket_pos is not None:
            t_part = unquote_tmdl_name(s[:bracket_pos].strip())
            c_part = s[bracket_pos + 1 : -1].strip()
            if t_part and c_part:
                return t_part, c_part

    # Format: Table.Column or 'Table Name'.'Col Name' (split on '.' outside single quotes)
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

    if dot_pos is not None:
        t_raw = s[:dot_pos].strip()
        c_raw = s[dot_pos + 1 :].strip()
        t_name = unquote_tmdl_name(t_raw)
        c_name = unquote_tmdl_name(c_raw)
        if t_name and c_name:
            return t_name, c_name

    return None, None


def read_utf8_lines(file_path: Path) -> Tuple[bool, List[str]]:
    raw = file_path.read_bytes()
    has_bom = raw.startswith(b"\xef\xbb\xbf")
    text = (raw[3:] if has_bom else raw).decode("utf-8")
    return has_bom, text.splitlines(keepends=True)


def write_utf8_lines(file_path: Path, lines: List[str], has_bom: bool) -> None:
    encoded = "".join(lines).encode("utf-8")
    if has_bom:
        encoded = b"\xef\xbb\xbf" + encoded
    file_path.write_bytes(encoded)


def discover_semantic_model_bundles(target_path: Path) -> List[SemanticModelBundle]:
    """
    Discovers SemanticModel bundles (each pairing model.tmdl, relationships.tmdl, and tables/*.tmdl)
    from a PBIP root directory, a definition directory, or a direct model.tmdl / relationships.tmdl path.
    """
    if target_path.is_file():
        parent = target_path.parent
        name_l = target_path.name.lower()
        if name_l in ("model.tmdl", "relationships.tmdl"):
            def_dir = parent
        elif parent.name.lower() == "tables":
            def_dir = parent.parent
        else:
            def_dir = parent

        model_p = def_dir / "model.tmdl"
        rel_p = def_dir / "relationships.tmdl"
        tables_dir = def_dir / "tables"
        tbl_files = sorted(tables_dir.glob("*.tmdl")) if tables_dir.is_dir() else []
        return [
            SemanticModelBundle(
                root_dir=def_dir,
                model_tmdl=model_p if model_p.is_file() else (target_path if name_l == "model.tmdl" else None),
                relationships_tmdl=rel_p if rel_p.is_file() else (target_path if name_l == "relationships.tmdl" else None),
                table_files=tbl_files,
            )
        ]

    bundles_by_def: Dict[Path, SemanticModelBundle] = {}
    for root, dirs, files in os.walk(target_path):
        dirs[:] = sorted(d for d in dirs if d not in IGNORED_DIRS)
        root_p = Path(root)
        for fname in sorted(files):
            fn_l = fname.lower()
            if fn_l in ("model.tmdl", "relationships.tmdl"):
                def_dir = root_p
                if def_dir not in bundles_by_def:
                    tables_dir = def_dir / "tables"
                    tbl_files = sorted(tables_dir.glob("*.tmdl")) if tables_dir.is_dir() else []
                    bundles_by_def[def_dir] = SemanticModelBundle(
                        root_dir=def_dir,
                        model_tmdl=(def_dir / "model.tmdl") if (def_dir / "model.tmdl").is_file() else None,
                        relationships_tmdl=(def_dir / "relationships.tmdl") if (def_dir / "relationships.tmdl").is_file() else None,
                        table_files=tbl_files,
                    )

    if not bundles_by_def:
        # Fallback: maybe user passed a folder containing table .tmdl files directly
        tmdls = sorted(target_path.rglob("*.tmdl"))
        if tmdls:
            bundles_by_def[target_path] = SemanticModelBundle(
                root_dir=target_path,
                model_tmdl=None,
                relationships_tmdl=None,
                table_files=tmdls,
            )

    return [bundles_by_def[k] for k in sorted(bundles_by_def.keys())]


def load_table_schemas(table_files: List[Path]) -> Dict[str, TableSchemaInfo]:
    """
    Parses all individual table .tmdl files to extract table names, column names,
    and column dataType / isHidden metadata for A-to-Z validation.
    Returns dict keyed by norm_table_name -> TableSchemaInfo.
    """
    schemas: Dict[str, TableSchemaInfo] = {}
    for tf in table_files:
        try:
            _, lines = read_utf8_lines(tf)
        except Exception:
            continue

        cur_table: Optional[TableSchemaInfo] = None
        cur_col: Optional[TableColumnInfo] = None
        cur_col_indent = -1
        in_fence = False

        for line in lines:
            stripped = line.strip()
            if stripped.startswith("```"):
                in_fence = not in_fence
                continue
            if in_fence or not stripped or stripped.startswith("///"):
                continue
            if stripped.startswith(("<<<<<<<", "=======", ">>>>>>>", "|||||||")):
                continue

            ws = line[: len(line) - len(line.lstrip())]
            ind = get_indent_level(ws)

            if cur_col is not None and ind <= cur_col_indent:
                cur_col = None
                cur_col_indent = -1

            m_obj = TMDL_OBJ_PATTERN.match(line)
            if m_obj:
                otype = m_obj.group("type").lower()
                oname = extract_tmdl_header_name(m_obj.group("header") or "")
                if otype == "table" and oname:
                    cur_table = schemas.get(oname.lower())
                    if cur_table is None:
                        cur_table = TableSchemaInfo(
                            file_path=tf,
                            table_name=oname,
                            norm_name=oname.lower(),
                        )
                        schemas[oname.lower()] = cur_table
                    cur_col = None
                    continue
                elif otype == "column" and oname and cur_table is not None:
                    cur_col = cur_table.columns.get(oname.lower())
                    if cur_col is None:
                        cur_col = TableColumnInfo(name=oname, norm_name=oname.lower())
                        cur_table.columns[oname.lower()] = cur_col
                    cur_col_indent = ind
                    continue
                else:
                    if cur_col is not None and ind <= cur_col_indent:
                        cur_col = None
                    continue

            if cur_col is not None and ind > cur_col_indent:
                m_dt = DATATYPE_PATTERN.match(line)
                if m_dt:
                    cur_col.data_type = m_dt.group("val").strip()
                elif stripped.lower() == "ishidden":
                    cur_col.is_hidden = True

    return schemas


@dataclass
class FileSegment:
    kind: str                  # "normal" | "conflict"
    normal_lines: List[str]    # if kind == "normal"
    head_lines: List[str]      # if kind == "conflict"
    inc_lines: List[str]       # if kind == "conflict"
    head_ref: str = "HEAD"
    inc_ref: str = "incoming"
    start_line: int = 0
    end_line: int = 0


def parse_file_segments(lines: List[str]) -> List[FileSegment]:
    segments: List[FileSegment] = []
    normal_buf: List[str] = []
    normal_start = 0
    i = 0
    n = len(lines)

    while i < n:
        s = lines[i].strip()
        if s.startswith("<<<<<<<"):
            head_ref = s[7:].strip() or "HEAD"
            base_idx: Optional[int] = None
            sep_idx: Optional[int] = None
            end_idx: Optional[int] = None
            inc_ref = "incoming"
            j = i + 1
            while j < n:
                js = lines[j].strip()
                if js.startswith("|||||||") and sep_idx is None:
                    base_idx = j
                elif js.startswith("=======") and sep_idx is None:
                    sep_idx = j
                elif js.startswith(">>>>>>>") and sep_idx is not None:
                    end_idx = j
                    inc_ref = js[7:].strip() or "incoming"
                    break
                elif js.startswith("<<<<<<<"):
                    break
                j += 1
            if sep_idx is not None and end_idx is not None:
                if normal_buf:
                    segments.append(
                        FileSegment(
                            kind="normal",
                            normal_lines=normal_buf,
                            head_lines=[],
                            inc_lines=[],
                            start_line=normal_start,
                            end_line=i,
                        )
                    )
                    normal_buf = []
                head_end = base_idx if base_idx is not None else sep_idx
                segments.append(
                    FileSegment(
                        kind="conflict",
                        normal_lines=[],
                        head_lines=lines[i + 1 : head_end],
                        inc_lines=lines[sep_idx + 1 : end_idx],
                        head_ref=head_ref,
                        inc_ref=inc_ref,
                        start_line=i,
                        end_line=end_idx + 1,
                    )
                )
                i = end_idx + 1
                normal_start = i
                continue

        normal_buf.append(lines[i])
        i += 1

    if normal_buf:
        segments.append(
            FileSegment(
                kind="normal",
                normal_lines=normal_buf,
                head_lines=[],
                inc_lines=[],
                start_line=normal_start,
                end_line=n,
            )
        )
    return segments


# ==============================================================================
# OPTION 1: model.tmdl MERGER & CASE-INSENSITIVE REF DEDUPLICATOR
# ==============================================================================

def try_parse_json_array_annotation(annot_lines: List[str]) -> Optional[Tuple[str, str, List[str], bool]]:
    """
    If annot_lines represents `annotation Name = [...]` (single-line or multi-line JSON array),
    returns (indent, raw_annot_name, list_of_strings, was_multiline).
    """
    if not annot_lines:
        return None
    m = ANNOT_START_PATTERN.match(annot_lines[0].rstrip("\r\n"))
    if not m:
        return None
    indent = m.group("indent")
    raw_name = m.group("name")
    first_val = m.group("val").strip()
    rest_text = "".join(annot_lines[1:]).strip()
    full_val = (first_val + ("\n" + rest_text if rest_text else "")).strip()
    if not (full_val.startswith("[") and full_val.endswith("]")):
        return None
    try:
        parsed = json.loads(full_val)
    except Exception:
        return None
    if not isinstance(parsed, list) or not all(isinstance(x, str) for x in parsed):
        return None
    return indent, raw_name, parsed, len(annot_lines) > 1


def merge_string_lists_case_insensitive(
    primary_list: List[str],
    secondary_list: List[str],
) -> List[str]:
    """
    Merges two string lists keeping items from BOTH lists,
    deduplicating case-insensitively and keeping primary_list's casing on collisions.
    """
    merged: List[str] = []
    seen_lower: Set[str] = set()
    for item in primary_list + secondary_list:
        key = item.strip().lower()
        if key not in seen_lower:
            seen_lower.add(key)
            merged.append(item)
    return merged


@dataclass
class ModelItem:
    kind: str            # "header_prop" | "annotation_array" | "annotation_scalar" | "ref" | "blank" | "other"
    key: str             # canonical key for deduplication
    display_name: str    # original casing name (for ref / annotation)
    lines: List[str]
    origin: str          # "existing" | "HEAD" | "INCOMING"
    array_items: List[str] = field(default_factory=list)
    array_indent: str = ""
    array_raw_name: str = ""
    array_multiline: bool = False
    ref_kind: str = ""   # "table" | "cultureInfo" | "role" | ...


def parse_model_tmdl_slice(slice_lines: List[str], origin: str) -> List[ModelItem]:
    """Parses a slice of model.tmdl into logical ModelItem blocks."""
    items: List[ModelItem] = []
    i = 0
    n = len(slice_lines)

    while i < n:
        line = slice_lines[i]
        stripped = line.strip()

        if not stripped:
            items.append(ModelItem(kind="blank", key="", display_name="", lines=[line], origin=origin))
            i += 1
            continue

        # Annotation block (may span multiple lines if JSON array/object or deeper indent)
        m_ann = ANNOT_START_PATTERN.match(line.rstrip("\r\n"))
        if m_ann:
            ann_indent = get_indent_level(m_ann.group("indent"))
            ann_name = m_ann.group("name")
            ann_lines = [line]
            j = i + 1
            val_start = m_ann.group("val").strip()
            in_brackets = val_start.startswith("[") and not val_start.endswith("]")
            in_braces = val_start.startswith("{") and not val_start.endswith("}")
            while j < n:
                nl = slice_lines[j]
                ns = nl.strip()
                if in_brackets or in_braces:
                    ann_lines.append(nl)
                    j += 1
                    if (in_brackets and ns.endswith("]")) or (in_braces and ns.endswith("}")):
                        break
                    continue
                if ns:
                    n_ind = get_indent_level(nl[: len(nl) - len(nl.lstrip())])
                    if n_ind > ann_indent:
                        ann_lines.append(nl)
                        j += 1
                        continue
                break

            arr_info = try_parse_json_array_annotation(ann_lines)
            if arr_info is not None:
                a_ind, a_raw, arr_vals, is_ml = arr_info
                items.append(
                    ModelItem(
                        kind="annotation_array",
                        key=f"ann:{ann_name.lower()}",
                        display_name=ann_name,
                        lines=ann_lines,
                        origin=origin,
                        array_items=arr_vals,
                        array_indent=a_ind,
                        array_raw_name=a_raw,
                        array_multiline=is_ml,
                    )
                )
            else:
                items.append(
                    ModelItem(
                        kind="annotation_scalar",
                        key=f"ann:{ann_name.lower()}",
                        display_name=ann_name,
                        lines=ann_lines,
                        origin=origin,
                    )
                )
            i = j
            continue

        # ref <kind> <name>
        m_ref = REF_LINE_PATTERN.match(line.rstrip("\r\n"))
        if m_ref:
            r_kind = m_ref.group("kind").lower()
            r_disp = unquote_tmdl_name(m_ref.group("name"))
            ref_lines = [line]
            ref_ind = get_indent_level(m_ref.group("indent"))
            j = i + 1
            while j < n:
                ns = slice_lines[j].strip()
                if ns:
                    n_ind = get_indent_level(slice_lines[j][: len(slice_lines[j]) - len(slice_lines[j].lstrip())])
                    if n_ind > ref_ind:
                        ref_lines.append(slice_lines[j])
                        j += 1
                        continue
                break
            items.append(
                ModelItem(
                    kind="ref",
                    key=f"ref:{r_kind}:{r_disp.lower()}",
                    display_name=r_disp,
                    lines=ref_lines,
                    origin=origin,
                    ref_kind=r_kind,
                )
            )
            i = j
            continue

        # Multi-line block like `dataAccessOptions` or `model Model`
        m_colon = re.match(r"^(\s*)([A-Za-z_][A-Za-z0-9_]*)\s*:\s*(.*)$", line)
        if m_colon:
            items.append(
                ModelItem(
                    kind="header_prop",
                    key=f"prop:{m_colon.group(2).lower()}",
                    display_name=m_colon.group(2),
                    lines=[line],
                    origin=origin,
                )
            )
            i += 1
            continue

        # Block header without colon (e.g. `model Model` or `dataAccessOptions`)
        ws = line[: len(line) - len(line.lstrip())]
        ind = get_indent_level(ws)
        if stripped.lower().startswith("model "):
            items.append(
                ModelItem(
                    kind="other",
                    key="model_header",
                    display_name="model",
                    lines=[line],
                    origin=origin,
                )
            )
            i += 1
            continue

        # Indented sub-block like dataAccessOptions + children
        if stripped.lower() == "dataaccessoptions":
            block_lines = [line]
            j = i + 1
            while j < n:
                ns = slice_lines[j].strip()
                if ns:
                    n_ind = get_indent_level(slice_lines[j][: len(slice_lines[j]) - len(slice_lines[j].lstrip())])
                    if n_ind > ind:
                        block_lines.append(slice_lines[j])
                        j += 1
                        continue
                break
            items.append(
                ModelItem(
                    kind="other",
                    key="block:dataaccessoptions",
                    display_name="dataAccessOptions",
                    lines=block_lines,
                    origin=origin,
                )
            )
            i = j
            continue

        items.append(
            ModelItem(
                kind="other",
                key=f"line:{stripped.lower()}",
                display_name=stripped,
                lines=[line],
                origin=origin,
            )
        )
        i += 1

    return items


def ask_priority_side(
    label: str,
    head_desc: str,
    inc_desc: str,
    preset_accept: Optional[str],
    auto_priority: Optional[str],
) -> Tuple[str, Optional[str]]:
    """
    Asks user whether to prioritize Incoming (1) or Outgoing (2) on case/order/value collisions.
    Returns (chosen_side ['incoming'|'outgoing'], updated_auto_priority).
    """
    if preset_accept in ("incoming", "outgoing"):
        return preset_accept, auto_priority
    if auto_priority in ("incoming", "outgoing"):
        return auto_priority, auto_priority

    print(f"\n  {CLR_YELLOW}[PRIORITY CHOICE]{CLR_RESET} {label}")
    print(f"    1 - Prioritize {CLR_GREEN}INCOMING{CLR_RESET} : {inc_desc}")
    print(f"    2 - Prioritize {CLR_RED}OUTGOING{CLR_RESET} : {head_desc}")
    print("    1A - Prioritize INCOMING for ALL remaining collisions in this file")
    print("    2A - Prioritize OUTGOING for ALL remaining collisions in this file")
    while True:
        ans = input("  Enter choice (1, 2, 1A, or 2A): ").strip().lower()
        if ans == "1":
            return "incoming", auto_priority
        if ans == "2":
            return "outgoing", auto_priority
        if ans in ("1a", "a1"):
            return "incoming", "incoming"
        if ans in ("2a", "a2"):
            return "outgoing", "outgoing"
        print("  Invalid choice. Enter 1, 2, 1A, or 2A.")


def format_json_array_annotation(
    indent: str, raw_name: str, items: List[str], eol: str, multiline: bool = False
) -> List[str]:
    if multiline:
        body = json.dumps(items, indent=2).splitlines()
        out = [f"{indent}annotation {raw_name} = {body[0]}{eol}"]
        for b in body[1:]:
            out.append(f"{indent}{b}{eol}")
        return out
    compact = json.dumps(items, separators=(",", ":"))
    return [f"{indent}annotation {raw_name} = {compact}{eol}"]


def fix_model_tmdl_bundle(
    bundle: SemanticModelBundle,
    dry_run: bool,
    preset_accept: Optional[str],
) -> Tuple[bool, List[str]]:
    """
    Option 1: Fixes `model.tmdl`:
    - Merges `annotation PBI_QueryOrder` (and any JSON-array annotations) from both sides, case-insensitive dedup.
    - Merges `ref table` (and other `ref` lines) from BOTH sides, deduplicating case-insensitively
      (e.g. `ref table workforce` vs `ref table WORKFORCE`), asking Incoming vs Outgoing priority!
    - Removes any pre-existing duplicate `ref table` or duplicate `PBI_QueryOrder` lines across model.tmdl.
    Returns (was_modified, report_messages).
    """
    messages: List[str] = []
    if not bundle.model_tmdl or not bundle.model_tmdl.is_file():
        return False, ["  [SKIP] No model.tmdl found in bundle."]

    model_path = bundle.model_tmdl
    has_bom, lines = read_utf8_lines(model_path)
    eol = detect_eol(lines)
    table_schemas = load_table_schemas(bundle.table_files)

    segments = parse_file_segments(lines)
    has_conflicts = any(seg.kind == "conflict" for seg in segments)

    # Flatten all ModelItems preserving conflict vs normal origins
    all_items: List[ModelItem] = []
    for seg in segments:
        if seg.kind == "normal":
            all_items.extend(parse_model_tmdl_slice(seg.normal_lines, "existing"))
        else:
            all_items.extend(parse_model_tmdl_slice(seg.head_lines, "HEAD"))
            all_items.extend(parse_model_tmdl_slice(seg.inc_lines, "INCOMING"))

    # Quick check: are there any conflicts, duplicate refs, or duplicate annotations?
    ref_counts: Dict[str, List[ModelItem]] = {}
    arr_ann_groups: Dict[str, List[ModelItem]] = {}
    scalar_ann_groups: Dict[str, List[ModelItem]] = {}
    prop_groups: Dict[str, List[ModelItem]] = {}

    for it in all_items:
        if it.kind == "ref":
            ref_counts.setdefault(it.key, []).append(it)
        elif it.kind == "annotation_array":
            arr_ann_groups.setdefault(it.key, []).append(it)
        elif it.kind == "annotation_scalar":
            scalar_ann_groups.setdefault(it.key, []).append(it)
        elif it.kind == "header_prop":
            prop_groups.setdefault(it.key, []).append(it)

    has_dup_refs = any(len(v) > 1 for v in ref_counts.values())
    has_dup_anns = any(len(v) > 1 for v in arr_ann_groups.values()) or any(len(v) > 1 for v in scalar_ann_groups.values())

    print("\n" + CLR_CYAN + "=" * 80 + CLR_RESET)
    print(f"{CLR_BOLD}  OPTION 1: Fixing model.tmdl -> {model_path}{CLR_RESET}")
    if dry_run:
        print(f"  {CLR_YELLOW}[DRY-RUN MODE] No changes will be written.{CLR_RESET}")
    print(CLR_CYAN + "=" * 80 + CLR_RESET)

    if not has_conflicts and not has_dup_refs and not has_dup_anns:
        msg = "  [OK] No Git conflicts or duplicate refs/annotations found in model.tmdl."
        print(CLR_GREEN + msg + CLR_RESET)
        messages.append(msg)
        return False, messages

    auto_priority: Optional[str] = preset_accept

    # 1. Resolve JSON-array annotations (e.g. PBI_QueryOrder, PBI_ProTooling)
    resolved_arrays: Dict[str, List[str]] = {}
    for a_key, a_list in arr_ann_groups.items():
        if len(a_list) == 1:
            resolved_arrays[a_key] = a_list[0].lines
            continue

        # Group by origin: HEAD/existing vs INCOMING
        head_items = [x for x in a_list if x.origin in ("HEAD", "existing")]
        inc_items = [x for x in a_list if x.origin == "INCOMING"]

        head_vals: List[str] = []
        for hi in head_items:
            head_vals = merge_string_lists_case_insensitive(head_vals, hi.array_items)
        inc_vals: List[str] = []
        for ii in inc_items:
            inc_vals = merge_string_lists_case_insensitive(inc_vals, ii.array_items)

        # Check for case collisions between head_vals and inc_vals (or even differing order)
        head_map_ci = {v.lower(): v for v in head_vals}
        inc_map_ci = {v.lower(): v for v in inc_vals}
        case_diffs = [
            (head_map_ci[k], inc_map_ci[k])
            for k in head_map_ci
            if k in inc_map_ci and head_map_ci[k] != inc_map_ci[k]
        ]

        prio = "incoming"
        if case_diffs or (head_vals and inc_vals and head_vals != inc_vals):
            diff_preview = (
                f"case diffs: {', '.join(f'{h} vs {i}' for h, i in case_diffs)}"
                if case_diffs
                else "merge order & casing"
            )
            if not dry_run:
                prio, auto_priority = ask_priority_side(
                    f"annotation {a_list[0].display_name} ({diff_preview})",
                    json.dumps(head_vals),
                    json.dumps(inc_vals),
                    preset_accept,
                    auto_priority,
                )
            else:
                print(f"  [PREVIEW] annotation {a_list[0].display_name}: will merge {len(head_vals)} + {len(inc_vals)} entries ({diff_preview}).")

        if prio == "incoming" and inc_vals:
            merged_arr = merge_string_lists_case_insensitive(inc_vals, head_vals)
            tmpl = inc_items[0]
        else:
            merged_arr = merge_string_lists_case_insensitive(head_vals, inc_vals)
            tmpl = head_items[0] if head_items else a_list[0]

        resolved_arrays[a_key] = format_json_array_annotation(
            tmpl.array_indent, tmpl.array_raw_name, merged_arr, eol, multiline=tmpl.array_multiline
        )
        msg = f"  [MERGED] annotation {tmpl.array_raw_name}: {len(merged_arr)} unique item(s) -> {json.dumps(merged_arr)}"
        print(CLR_GREEN + msg + CLR_RESET)
        messages.append(msg)

    # 2. Resolve ref table / ref * (accept from BOTH sides, case-insensitive dedup with priority!)
    resolved_refs: Dict[str, List[str]] = {}
    for r_key, r_list in ref_counts.items():
        if len(r_list) == 1:
            resolved_refs[r_key] = r_list[0].lines
            continue

        # Check if there are case variations (e.g. `workforce` vs `WORKFORCE`) or different origins
        distinct_names = []
        seen_exact: Set[str] = set()
        for it in r_list:
            if it.display_name not in seen_exact:
                seen_exact.add(it.display_name)
                distinct_names.append(it)

        if len(distinct_names) == 1:
            # Exact duplicate (same casing) -> keep once
            resolved_refs[r_key] = distinct_names[0].lines
            msg = f"  [DEDUP] {distinct_names[0].ref_kind} '{distinct_names[0].display_name}': removed {len(r_list) - 1} duplicate(s)."
            print(CLR_GREEN + msg + CLR_RESET)
            messages.append(msg)
            continue

        # Case mismatch collision! (e.g. `ref table workforce` vs `ref table WORKFORCE`)
        inc_cand = next((x for x in r_list if x.origin == "INCOMING"), None)
        head_cand = next((x for x in r_list if x.origin in ("HEAD", "existing")), None)
        if inc_cand is None:
            inc_cand = distinct_names[-1]
        if head_cand is None or head_cand.display_name == inc_cand.display_name:
            head_cand = next((x for x in distinct_names if x.display_name != inc_cand.display_name), distinct_names[0])

        schema_hint = ""
        if inc_cand.ref_kind == "table" and inc_cand.display_name.lower() in table_schemas:
            disk_name = table_schemas[inc_cand.display_name.lower()].table_name
            schema_hint = f" [Disk .tmdl defines: '{disk_name}']"

        if dry_run:
            print(
                f"  [PREVIEW CASE CONFLICT] ref {inc_cand.ref_kind}: "
                f"Incoming '{inc_cand.display_name}' vs Outgoing '{head_cand.display_name}'{schema_hint}"
            )
            resolved_refs[r_key] = inc_cand.lines
            continue

        prio, auto_priority = ask_priority_side(
            f"Case-insensitive duplicate ref {inc_cand.ref_kind}{schema_hint}",
            f"ref {head_cand.ref_kind} {head_cand.display_name}",
            f"ref {inc_cand.ref_kind} {inc_cand.display_name}",
            preset_accept,
            auto_priority,
        )
        chosen_ref = inc_cand if prio == "incoming" else head_cand
        resolved_refs[r_key] = chosen_ref.lines
        msg = (
            f"  [RESOLVED REF] Kept '{chosen_ref.display_name}' "
            f"(prioritized {prio.upper()}, removed {len(r_list) - 1} duplicate/case-variant)."
        )
        print(CLR_GREEN + msg + CLR_RESET)
        messages.append(msg)

    # 3. Resolve duplicate scalar annotations & header properties
    resolved_scalars: Dict[str, List[str]] = {}
    for s_key, s_list in list(scalar_ann_groups.items()) + list(prop_groups.items()):
        if len(s_list) == 1:
            resolved_scalars[s_key] = s_list[0].lines
            continue
        norm_bodies = {tuple(l.strip() for l in x.lines) for x in s_list}
        if len(norm_bodies) == 1:
            resolved_scalars[s_key] = s_list[0].lines
        else:
            inc_cand = next((x for x in s_list if x.origin == "INCOMING"), s_list[-1])
            head_cand = next((x for x in s_list if x.origin in ("HEAD", "existing")), s_list[0])
            if dry_run:
                print(f"  [PREVIEW CONFLICT] {s_list[0].display_name}: {''.join(head_cand.lines).strip()} vs {''.join(inc_cand.lines).strip()}")
                resolved_scalars[s_key] = inc_cand.lines
            else:
                prio, auto_priority = ask_priority_side(
                    f"Property/Annotation '{s_list[0].display_name}'",
                    "".join(head_cand.lines).strip(),
                    "".join(inc_cand.lines).strip(),
                    preset_accept,
                    auto_priority,
                )
                resolved_scalars[s_key] = (inc_cand if prio == "incoming" else head_cand).lines

    # 4. Reconstruct clean model.tmdl preserving structure & ordering without duplicates
    if dry_run:
        # Also report any missing/extra ref table vs disk tables
        if table_schemas:
            model_tbl_keys = {
                it.display_name.lower() for it in all_items if it.kind == "ref" and it.ref_kind == "table"
            }
            for t_norm, ts in table_schemas.items():
                if t_norm not in model_tbl_keys:
                    print(f"  {CLR_YELLOW}[NOTE]{CLR_RESET} Disk table '{ts.table_name}' ({ts.file_path.name}) is not in model.tmdl `ref table`.")
        return False, messages

    final_lines: List[str] = []
    emitted_keys: Set[str] = set()
    blank_run = 0

    for it in all_items:
        if it.kind == "blank":
            blank_run += 1
            if blank_run <= 1 and final_lines:
                final_lines.append(eol)
            continue

        if it.kind == "annotation_array":
            if it.key in emitted_keys:
                continue
            emitted_keys.add(it.key)
            final_lines.extend(resolved_arrays[it.key])
            blank_run = 0
        elif it.kind == "ref":
            if it.key in emitted_keys:
                continue
            emitted_keys.add(it.key)
            final_lines.extend(resolved_refs[it.key])
            blank_run = 0
        elif it.kind in ("annotation_scalar", "header_prop"):
            if it.key in emitted_keys:
                continue
            emitted_keys.add(it.key)
            final_lines.extend(resolved_scalars[it.key])
            blank_run = 0
        else:
            if it.key in emitted_keys:
                continue
            emitted_keys.add(it.key)
            final_lines.extend(it.lines)
            blank_run = 0

    # Cross-check disk tables vs model.tmdl `ref table`
    if table_schemas:
        ref_table_norms = {
            k.split(":", 2)[2] for k in emitted_keys if k.startswith("ref:table:")
        }
        missing_in_model = [ts for tn, ts in table_schemas.items() if tn not in ref_table_norms]
        missing_on_disk = [
            k.split(":", 2)[2] for k in emitted_keys if k.startswith("ref:table:") and k.split(":", 2)[2] not in table_schemas
        ]
        for ts in missing_in_model:
            print(f"  {CLR_YELLOW}[NOTE]{CLR_RESET} Table '{ts.table_name}' exists on disk ({ts.file_path.name}) but is missing `ref table` in model.tmdl.")
        for mn in missing_on_disk:
            print(f"  {CLR_YELLOW}[WARNING]{CLR_RESET} `ref table {mn}` in model.tmdl has no matching .tmdl file in tables/.")

    if final_lines == lines:
        print("  [OK] No changes needed for model.tmdl.")
        return False, messages

    write_utf8_lines(model_path, final_lines, has_bom)
    print(f"  {CLR_GREEN}[SAVED]{CLR_RESET} {model_path}")
    return True, messages


# ==============================================================================
# OPTION 2: relationships.tmdl MERGER, DEDUP & A-TO-Z DEEP VALIDATOR
# ==============================================================================

def parse_relationships_slice(slice_lines: List[str], origin: str) -> List[RelationshipBlock]:
    """Parses a slice of relationships.tmdl into RelationshipBlock objects."""
    blocks: List[RelationshipBlock] = []
    i = 0
    n = len(slice_lines)

    while i < n:
        line = slice_lines[i]
        m_rel = REL_HEADER_PATTERN.match(line.rstrip("\r\n"))
        if not m_rel:
            i += 1
            continue

        rel_id = unquote_tmdl_name(m_rel.group("id"))
        rel_ind = get_indent_level(m_rel.group("indent"))
        blk_lines = [line]
        j = i + 1
        while j < n:
            cl = slice_lines[j]
            cs = cl.strip()
            if not cs:
                # Peek next non-blank line
                k = j + 1
                next_ind = None
                while k < n:
                    ks = slice_lines[k].strip()
                    if ks:
                        next_ind = get_indent_level(slice_lines[k][: len(slice_lines[k]) - len(slice_lines[k].lstrip())])
                        break
                    k += 1
                if next_ind is not None and next_ind <= rel_ind:
                    break
                blk_lines.append(cl)
                j += 1
                continue

            cind = get_indent_level(cl[: len(cl) - len(cl.lstrip())])
            if cind <= rel_ind:
                break
            blk_lines.append(cl)
            j += 1

        while blk_lines and not blk_lines[-1].strip():
            blk_lines.pop()

        rb = RelationshipBlock(
            rel_id=rel_id,
            norm_id=rel_id.lower(),
            lines=blk_lines,
            origin=origin,
        )
        for bl in blk_lines[1:]:
            mf = FROM_COL_PATTERN.match(bl)
            if mf:
                rb.from_raw = mf.group("val").strip()
                rb.from_table, rb.from_col = parse_column_reference(rb.from_raw)
            mt = TO_COL_PATTERN.match(bl)
            if mt:
                rb.to_raw = mt.group("val").strip()
                rb.to_table, rb.to_col = parse_column_reference(rb.to_raw)
            ma = IS_ACTIVE_PATTERN.match(bl)
            if ma:
                rb.is_active = ma.group("val").strip().lower() == "true"
            mfc = FROM_CARD_PATTERN.match(bl)
            if mfc:
                rb.from_cardinality = mfc.group("val").strip().lower()
            mtc = TO_CARD_PATTERN.match(bl)
            if mtc:
                rb.to_cardinality = mtc.group("val").strip().lower()
            mcf = CROSS_FILTER_PATTERN.match(bl)
            if mcf:
                rb.cross_filtering = mcf.group("val").strip().lower()

        blocks.append(rb)
        i = j

    return blocks


def extract_all_relationship_blocks_from_file(
    lines: List[str],
) -> Tuple[List[RelationshipBlock], bool]:
    """
    Extracts all RelationshipBlock items from relationships.tmdl, handling BOTH:
    1. Outer Git conflicts wrapping whole `relationship <id>` blocks, AND
    2. Inner Git conflicts inside a `relationship <id>` block (e.g. `fromColumn` / `toColumn`
       or `isActive` inside `<<<<<<< ... ======= ... >>>>>>>` under `relationship <id>`),
       expanding them into HEAD and INCOMING candidate RelationshipBlocks.
    Returns (all_relationships, has_any_conflicts).
    """
    all_rels: List[RelationshipBlock] = []
    has_conflicts = False
    i = 0
    n = len(lines)

    while i < n:
        stripped = lines[i].strip()

        # Case 1: Top-level Git conflict block (outside any relationship block)
        if stripped.startswith("<<<<<<<"):
            base_idx: Optional[int] = None
            sep_idx: Optional[int] = None
            end_idx: Optional[int] = None
            j = i + 1
            while j < n:
                js = lines[j].strip()
                if js.startswith("|||||||") and sep_idx is None:
                    base_idx = j
                elif js.startswith("=======") and sep_idx is None:
                    sep_idx = j
                elif js.startswith(">>>>>>>") and sep_idx is not None:
                    end_idx = j
                    break
                elif js.startswith("<<<<<<<"):
                    break
                j += 1

            if sep_idx is not None and end_idx is not None:
                has_conflicts = True
                head_end = base_idx if base_idx is not None else sep_idx
                all_rels.extend(parse_relationships_slice(lines[i + 1 : head_end], "HEAD"))
                all_rels.extend(parse_relationships_slice(lines[sep_idx + 1 : end_idx], "INCOMING"))
                i = end_idx + 1
                continue

        # Case 2: Relationship block (which may itself enclose inner conflict markers!)
        m_rel = REL_HEADER_PATTERN.match(lines[i].rstrip("\r\n"))
        if m_rel:
            rel_ind = get_indent_level(m_rel.group("indent"))
            raw_blk: List[str] = [lines[i]]
            j = i + 1
            in_inner_conflict = False
            while j < n:
                cl = lines[j]
                cs = cl.strip()

                if cs.startswith("<<<<<<<"):
                    # Peek ahead to check if this conflict contains a sibling `relationship ` header;
                    # if so, it is an outer conflict starting after this relationship, not an inner one.
                    k_peek = j + 1
                    is_outer_rel_conflict = False
                    while k_peek < n:
                        ks_peek = lines[k_peek].strip()
                        if ks_peek.startswith(">>>>>>>"):
                            break
                        if REL_HEADER_PATTERN.match(lines[k_peek].rstrip("\r\n")):
                            is_outer_rel_conflict = True
                            break
                        k_peek += 1
                    if is_outer_rel_conflict:
                        break
                    in_inner_conflict = True
                    raw_blk.append(cl)
                    j += 1
                    continue
                if cs.startswith(("=======", "|||||||")) and in_inner_conflict:
                    raw_blk.append(cl)
                    j += 1
                    continue
                if cs.startswith(">>>>>>>") and in_inner_conflict:
                    in_inner_conflict = False
                    raw_blk.append(cl)
                    j += 1
                    continue
                if in_inner_conflict:
                    # If a new `relationship ` header starts inside this conflict, wait: if the inner conflict
                    # was actually inside this relationship, it won't have `relationship ` at <= rel_ind,
                    # unless the conflict starts inside this block and closes after another relationship.
                    raw_blk.append(cl)
                    j += 1
                    continue

                if not cs:
                    k = j + 1
                    next_ind = None
                    next_starts_conflict = False
                    while k < n:
                        ks = lines[k].strip()
                        if ks.startswith("<<<<<<<"):
                            next_starts_conflict = True
                            break
                        if ks:
                            next_ind = get_indent_level(lines[k][: len(lines[k]) - len(lines[k].lstrip())])
                            break
                        k += 1
                    if next_starts_conflict or (next_ind is not None and next_ind <= rel_ind):
                        break
                    raw_blk.append(cl)
                    j += 1
                    continue

                cind = get_indent_level(cl[: len(cl) - len(cl.lstrip())])
                if cind <= rel_ind:
                    break
                raw_blk.append(cl)
                j += 1

            inner_segs = parse_file_segments(raw_blk)
            if any(seg.kind == "conflict" for seg in inner_segs):
                has_conflicts = True
                head_variant: List[str] = []
                inc_variant: List[str] = []
                for seg in inner_segs:
                    if seg.kind == "normal":
                        head_variant.extend(seg.normal_lines)
                        inc_variant.extend(seg.normal_lines)
                    else:
                        head_variant.extend(seg.head_lines)
                        inc_variant.extend(seg.inc_lines)
                all_rels.extend(parse_relationships_slice(head_variant, "HEAD"))
                all_rels.extend(parse_relationships_slice(inc_variant, "INCOMING"))
            else:
                all_rels.extend(parse_relationships_slice(raw_blk, "existing"))

            i = j
            continue

        i += 1

    return all_rels, has_conflicts


def are_data_types_compatible(dt1: Optional[str], dt2: Optional[str]) -> Tuple[bool, str]:
    """Checks Power BI relationship endpoint dataType compatibility."""
    if not dt1 or not dt2:
        return True, ""
    a = dt1.strip().lower()
    b = dt2.strip().lower()
    if a == b:
        return True, ""
    numeric_types = {"int64", "double", "decimal"}
    if a in numeric_types and b in numeric_types:
        return True, f"Numeric precision difference ({dt1} vs {dt2})"
    return False, f"Incompatible column dataTypes: {dt1} vs {dt2}"


def build_directed_filter_graph(
    rels: List[RelationshipBlock],
) -> Dict[str, List[Tuple[str, RelationshipBlock]]]:
    """
    Builds Power BI's directed filter-propagation graph from active relationships:
    - N:1 (default): toTable -> fromTable; if bothDirections, also fromTable -> toTable.
    - 1:N: fromTable -> toTable; if bothDirections, also toTable -> fromTable.
    - 1:1: both directions unless crossFilteringBehavior == oneDirection (toTable -> fromTable).
    - M:N: both directions if bothDirections, else toTable -> fromTable.
    """
    adj: Dict[str, List[Tuple[str, RelationshipBlock]]] = {}
    for rb in rels:
        if not rb.is_active or not rb.from_table or not rb.to_table:
            continue
        ft = rb.from_table.lower()
        tt = rb.to_table.lower()
        if ft == tt:
            continue
        fc = rb.from_cardinality
        tc = rb.to_cardinality
        cb = rb.cross_filtering or ("bothdirections" if (fc == "one" and tc == "one") else "onedirection")

        if fc == "many" and tc == "one":
            adj.setdefault(tt, []).append((ft, rb))
            if cb == "bothdirections":
                adj.setdefault(ft, []).append((tt, rb))
        elif fc == "one" and tc == "many":
            adj.setdefault(ft, []).append((tt, rb))
            if cb == "bothdirections":
                adj.setdefault(tt, []).append((ft, rb))
        elif fc == "one" and tc == "one":
            adj.setdefault(tt, []).append((ft, rb))
            if cb != "onedirection":
                adj.setdefault(ft, []).append((tt, rb))
        else:
            adj.setdefault(tt, []).append((ft, rb))
            if cb == "bothdirections":
                adj.setdefault(ft, []).append((tt, rb))
    return adj


def find_active_filter_ambiguities(
    rels: List[RelationshipBlock],
) -> List[Tuple[str, List[RelationshipBlock]]]:
    """
    Finds true Power BI active filter ambiguities/cycles in the directed filter graph:
    - Directed cycles (A -> ... -> A using >= 2 distinct relationships), OR
    - Multiple distinct directed filter paths from some source table S to the same target table T.
    Returns list of (human_description, involved_relationships).
    """
    adj = build_directed_filter_graph(rels)
    ambiguities: List[Tuple[str, List[RelationshipBlock]]] = []
    seen_rel_sets: Set[Tuple[str, ...]] = set()

    from collections import deque

    for start in sorted(adj.keys()):
        # BFS tracking simple paths: (current_node, path_nodes, path_rels)
        # Keep at most first path seen to each node; if a second distinct path reaches the same node -> ambiguity!
        first_path_to: Dict[str, Tuple[List[str], List[RelationshipBlock]]] = {}
        queue = deque([(start, [start], [])])
        visited_states = 0

        while queue and visited_states < 5000:
            visited_states += 1
            curr, p_nodes, p_rels = queue.popleft()
            used_ids = {r.norm_id for r in p_rels}

            for nxt, rb in adj.get(curr, []):
                if rb.norm_id in used_ids:
                    continue
                new_nodes = p_nodes + [nxt]
                new_rels = p_rels + [rb]

                if nxt == start and len(new_rels) >= 2:
                    key = tuple(sorted(r.norm_id for r in new_rels))
                    if key not in seen_rel_sets:
                        seen_rel_sets.add(key)
                        desc = f"Directed active filter cycle: {' -> '.join(new_nodes)}"
                        ambiguities.append((desc, new_rels))
                    continue

                if nxt in p_nodes:
                    continue

                if nxt in first_path_to:
                    prev_nodes, prev_rels = first_path_to[nxt]
                    # Skip 1-hop vs 1-hop direct parallel edges (already handled by Pass 2 Multiple ACTIVE check)
                    if len(prev_rels) == 1 and len(new_rels) == 1:
                        continue
                    combined_rels = []
                    seen_r = set()
                    for r in prev_rels + new_rels:
                        if r.norm_id not in seen_r:
                            seen_r.add(r.norm_id)
                            combined_rels.append(r)
                    key = tuple(sorted(r.norm_id for r in combined_rels))
                    if key not in seen_rel_sets:
                        seen_rel_sets.add(key)
                        desc = (
                            f"Ambiguous active filter paths from '{start}' to '{nxt}': "
                            f"({' -> '.join(prev_nodes)}) vs ({' -> '.join(new_nodes)})"
                        )
                        ambiguities.append((desc, combined_rels))
                    continue

                first_path_to[nxt] = (new_nodes, new_rels)
                queue.append((nxt, new_nodes, new_rels))

    return ambiguities


def set_relationship_inactive(rb: RelationshipBlock, eol: str) -> None:
    """Sets `isActive: false` on a RelationshipBlock (updating existing `isActive:` or inserting it)."""
    if not rb.is_active:
        return
    new_lines: List[str] = []
    replaced = False
    prop_indent = "\t"
    for idx, l in enumerate(rb.lines):
        if idx > 0 and l.strip():
            prop_indent = l[: len(l) - len(l.lstrip())]
            break
    for l in rb.lines:
        m = IS_ACTIVE_PATTERN.match(l.rstrip("\r\n"))
        if m:
            indent = l[: len(l) - len(l.lstrip())]
            new_lines.append(f"{indent}isActive: false{eol}")
            replaced = True
        else:
            new_lines.append(l)
    if not replaced:
        if new_lines and not new_lines[-1].endswith(("\n", "\r")):
            new_lines[-1] = new_lines[-1] + eol
        new_lines.append(f"{prop_indent}isActive: false{eol}")
    rb.lines = new_lines
    rb.is_active = False


def update_table_column_datatype(
    table_schema: TableSchemaInfo, col_norm: str, new_datatype: str
) -> bool:
    """Updates `dataType:` for a column inside its individual table .tmdl file."""
    col_info = table_schema.columns.get(col_norm)
    if col_info is None:
        return False
    try:
        has_bom, tlines = read_utf8_lines(table_schema.file_path)
    except Exception:
        return False

    teol = detect_eol(tlines)
    in_fence = False
    in_target_col = False
    col_indent = -1
    prop_indent_str = "\t\t"
    col_hdr_idx = -1
    updated = False
    new_lines: List[str] = []

    for idx, line in enumerate(tlines):
        stripped = line.strip()
        if stripped.startswith("```"):
            in_fence = not in_fence
            new_lines.append(line)
            continue
        if not in_fence and stripped and not stripped.startswith("///"):
            ws = line[: len(line) - len(line.lstrip())]
            ind = get_indent_level(ws)
            if in_target_col and ind <= col_indent:
                if not updated and col_hdr_idx >= 0:
                    new_lines.insert(col_hdr_idx + 1, f"{prop_indent_str}dataType: {new_datatype}{teol}")
                    updated = True
                in_target_col = False

            m_obj = TMDL_OBJ_PATTERN.match(line)
            if m_obj and m_obj.group("type").lower() == "column":
                cname = extract_tmdl_header_name(m_obj.group("header") or "")
                if cname.lower() == col_norm:
                    in_target_col = True
                    col_indent = ind
                    prop_indent_str = ws + "\t"
                    col_hdr_idx = len(new_lines)
            elif in_target_col and ind > col_indent:
                m_dt = DATATYPE_PATTERN.match(line)
                if m_dt:
                    new_lines.append(f"{ws}dataType: {new_datatype}{teol}")
                    updated = True
                    continue
        new_lines.append(line)

    if in_target_col and not updated and col_hdr_idx >= 0:
        new_lines.insert(col_hdr_idx + 1, f"{prop_indent_str}dataType: {new_datatype}{teol}")
        updated = True

    if updated:
        write_utf8_lines(table_schema.file_path, new_lines, has_bom)
        col_info.data_type = new_datatype
    return updated


def append_missing_ref_tables_to_model(
    model_path: Optional[Path], missing_table_names: List[str]
) -> List[str]:
    """Appends missing `ref table <Name>` lines to model.tmdl."""
    if not model_path or not model_path.is_file() or not missing_table_names:
        return []
    try:
        has_bom, mlines = read_utf8_lines(model_path)
    except Exception:
        return []
    meol = detect_eol(mlines)
    existing_refs = collect_model_ref_tables(model_path) or set()
    added: List[str] = []
    if mlines and not mlines[-1].endswith(("\n", "\r")):
        mlines[-1] = mlines[-1] + meol
    for tname in missing_table_names:
        if tname.lower() not in existing_refs:
            mlines.append(f"ref table {quote_tmdl_identifier(tname)}{meol}")
            existing_refs.add(tname.lower())
            added.append(tname)
    if added:
        write_utf8_lines(model_path, mlines, has_bom)
    return added


def deep_validate_relationships(
    relationships: List[RelationshipBlock],
    table_schemas: Dict[str, TableSchemaInfo],
    model_path: Optional[Path],
    model_ref_tables: Optional[Set[str]],
    eol: str,
    dry_run: bool,
    auto_fix_casing: bool,
    auto_fix_all: bool = False,
    delete_broken: bool = False,
) -> Tuple[List[RelationshipBlock], List[ValidationIssue], bool]:
    """
    Complete A-to-Z deep validation AND interactive/auto fixing of relationships.tmdl
    against all individual table .tmdl files and model.tmdl:
    - Fixes duplicate relationship IDs (assigns new UUID).
    - Fixes exact table/column casing & quoting mismatches against tables/*.tmdl.
    - Offers to delete broken relationships (missing table/column, invalid syntax, self-ref).
    - Fixes incompatible column dataTypes (update fromColumn/toColumn dataType or delete relationship).
    - Fixes multiple ACTIVE relationships between the same pair of tables (sets secondary ones `isActive: false`).
    - Fixes ACTIVE relationship cycles/ambiguity (sets chosen cycle edge `isActive: false`).
    - Adds missing `ref table` entries to `model.tmdl`.
    Returns (possibly_updated_relationships, issues, any_modified).
    """
    issues: List[ValidationIssue] = []
    any_modified = False
    working_rels = list(relationships)
    auto_delete_broken = delete_broken
    auto_add_model_refs = auto_fix_all
    fix_casing_yes = auto_fix_casing or auto_fix_all

    # Pass 1: Per-relationship checks & fixes (IDs, missing/self-ref, table/col existence, casing, dataType)
    seen_ids: Set[str] = set()
    seen_pairs: Dict[Tuple[Tuple[str, str], Tuple[str, str]], RelationshipBlock] = {}
    kept_rels: List[RelationshipBlock] = []
    missing_model_tables: Dict[str, str] = {}  # norm_name -> canonical TableName

    def ask_delete_broken(rb_obj: RelationshipBlock, reason: str) -> bool:
        nonlocal auto_delete_broken
        if dry_run:
            return False
        if auto_delete_broken:
            return True
        print(f"  {CLR_RED}[BROKEN RELATIONSHIP]{CLR_RESET} '{rb_obj.rel_id}' ({rb_obj.display_endpoints}): {reason}")
        while True:
            ans = input("  Fix by deleting this broken relationship? (d = Delete, da = Delete ALL broken, s = Skip): ").strip().lower()
            if ans in ("d", "del", "delete", "y", "yes"):
                return True
            if ans in ("da", "all"):
                auto_delete_broken = True
                return True
            if ans in ("s", "skip", "n", "no"):
                return False
            print("  Invalid choice. Enter d, da, or s.")

    for rb in working_rels:
        # 1. Duplicate relationship ID check -> assign new UUID
        if rb.norm_id in seen_ids:
            if not dry_run:
                old_id = rb.rel_id
                new_id = str(uuid.uuid4())
                while new_id.lower() in seen_ids:
                    new_id = str(uuid.uuid4())
                if rb.lines:
                    indent = rb.lines[0][: len(rb.lines[0]) - len(rb.lines[0].lstrip())]
                    rb.lines[0] = f"{indent}relationship {new_id}{eol}"
                rb.rel_id = new_id
                rb.norm_id = new_id.lower()
                any_modified = True
                issues.append(
                    ValidationIssue(
                        severity="FIXED",
                        rel_id=new_id,
                        endpoints=rb.display_endpoints,
                        message=f"Replaced duplicate relationship ID '{old_id}' with new UUID '{new_id}'.",
                    )
                )
            else:
                issues.append(
                    ValidationIssue(
                        severity="ERROR",
                        rel_id=rb.rel_id,
                        endpoints=rb.display_endpoints,
                        message=f"Duplicate relationship ID '{rb.rel_id}' found.",
                    )
                )
        seen_ids.add(rb.norm_id)

        # 2. Missing fromColumn / toColumn syntax
        missing_reasons: List[str] = []
        if not rb.from_table or not rb.from_col:
            missing_reasons.append(f"Missing or invalid `fromColumn` ({rb.from_raw!r}).")
        if not rb.to_table or not rb.to_col:
            missing_reasons.append(f"Missing or invalid `toColumn` ({rb.to_raw!r}).")

        if missing_reasons:
            reason_txt = " ".join(missing_reasons)
            if ask_delete_broken(rb, reason_txt):
                any_modified = True
                issues.append(
                    ValidationIssue(
                        severity="FIXED",
                        rel_id=rb.rel_id,
                        endpoints=rb.display_endpoints,
                        message=f"Deleted broken relationship ({reason_txt})",
                    )
                )
                continue
            for r_txt in missing_reasons:
                issues.append(
                    ValidationIssue(severity="ERROR", rel_id=rb.rel_id, endpoints=rb.display_endpoints, message=r_txt)
                )
            kept_rels.append(rb)
            continue

        assert rb.from_table and rb.from_col and rb.to_table and rb.to_col
        ft_norm = rb.from_table.lower()
        fc_norm = rb.from_col.lower()
        tt_norm = rb.to_table.lower()
        tc_norm = rb.to_col.lower()

        # 3. Self-referencing column check
        if ft_norm == tt_norm and fc_norm == tc_norm:
            reason = "Self-referencing relationship: `fromColumn` and `toColumn` point to the exact same column."
            if ask_delete_broken(rb, reason):
                any_modified = True
                issues.append(
                    ValidationIssue(
                        severity="FIXED",
                        rel_id=rb.rel_id,
                        endpoints=rb.display_endpoints,
                        message="Deleted self-referencing relationship.",
                    )
                )
                continue
            issues.append(
                ValidationIssue(severity="ERROR", rel_id=rb.rel_id, endpoints=rb.display_endpoints, message=reason)
            )
            kept_rels.append(rb)
            continue

        # 4. Duplicate / reverse endpoint pair check
        cpair = rb.canonical_pair_key
        if cpair is not None and cpair in seen_pairs:
            prev = seen_pairs[cpair]
            msg = f"Duplicate/reverse endpoint pair matching relationship '{prev.rel_id}' ({prev.display_endpoints})."
            if not dry_run and (auto_fix_all or ask_delete_broken(rb, msg)):
                any_modified = True
                issues.append(
                    ValidationIssue(
                        severity="FIXED",
                        rel_id=rb.rel_id,
                        endpoints=rb.display_endpoints,
                        message=f"Removed duplicate/reverse relationship matching '{prev.rel_id}'.",
                    )
                )
                continue
            issues.append(
                ValidationIssue(severity="ERROR", rel_id=rb.rel_id, endpoints=rb.display_endpoints, message=msg)
            )
        elif cpair is not None:
            seen_pairs[cpair] = rb

        # 5. Table & column existence + exact casing check against individual tables/*.tmdl
        from_col_info: Optional[TableColumnInfo] = None
        to_col_info: Optional[TableColumnInfo] = None
        from_schema: Optional[TableSchemaInfo] = None
        to_schema: Optional[TableSchemaInfo] = None
        broken_target_msgs: List[str] = []

        if table_schemas:
            from_schema = table_schemas.get(ft_norm)
            if from_schema is None:
                broken_target_msgs.append(f"fromTable '{rb.from_table}' does not exist in any table .tmdl file.")
            else:
                from_col_info = from_schema.columns.get(fc_norm)
                if from_col_info is None:
                    broken_target_msgs.append(
                        f"fromColumn '{rb.from_col}' does not exist in table '{from_schema.table_name}' ({from_schema.file_path.name})."
                    )
                elif rb.from_table != from_schema.table_name or rb.from_col != from_col_info.name:
                    expected_ref = f"{quote_tmdl_identifier(from_schema.table_name)}.{quote_tmdl_identifier(from_col_info.name)}"
                    do_fix = False
                    if not dry_run:
                        if fix_casing_yes:
                            do_fix = True
                        else:
                            ans = input(
                                f"  {CLR_YELLOW}[CASING MISMATCH]{CLR_RESET} rel '{rb.rel_id}' fromColumn '{rb.from_raw}' "
                                f"-> disk .tmdl is '{expected_ref}'. Fix casing? (y = Yes, ya = Yes all, n = Skip): "
                            ).strip().lower()
                            if ans in ("ya", "all"):
                                fix_casing_yes = True
                                do_fix = True
                            else:
                                do_fix = ans in ("y", "yes")
                    if do_fix:
                        new_lines: List[str] = []
                        for bl in rb.lines:
                            mf = FROM_COL_PATTERN.match(bl.rstrip("\r\n"))
                            if mf:
                                new_lines.append(f"{mf.group('prefix')}{expected_ref}{eol}")
                            else:
                                new_lines.append(bl)
                        rb.lines = new_lines
                        rb.from_raw = expected_ref
                        rb.from_table = from_schema.table_name
                        rb.from_col = from_col_info.name
                        any_modified = True
                        issues.append(
                            ValidationIssue(
                                severity="FIXED",
                                rel_id=rb.rel_id,
                                endpoints=rb.display_endpoints,
                                message=f"Fixed `fromColumn` casing to '{expected_ref}'.",
                            )
                        )
                    else:
                        issues.append(
                            ValidationIssue(
                                severity="WARNING",
                                rel_id=rb.rel_id,
                                endpoints=rb.display_endpoints,
                                message=f"`fromColumn` casing mismatch: '{rb.from_raw}' vs '{expected_ref}' in {from_schema.file_path.name}.",
                            )
                        )

            to_schema = table_schemas.get(tt_norm)
            if to_schema is None:
                broken_target_msgs.append(f"toTable '{rb.to_table}' does not exist in any table .tmdl file.")
            else:
                to_col_info = to_schema.columns.get(tc_norm)
                if to_col_info is None:
                    broken_target_msgs.append(
                        f"toColumn '{rb.to_col}' does not exist in table '{to_schema.table_name}' ({to_schema.file_path.name})."
                    )
                elif rb.to_table != to_schema.table_name or rb.to_col != to_col_info.name:
                    expected_ref = f"{quote_tmdl_identifier(to_schema.table_name)}.{quote_tmdl_identifier(to_col_info.name)}"
                    do_fix = False
                    if not dry_run:
                        if fix_casing_yes:
                            do_fix = True
                        else:
                            ans = input(
                                f"  {CLR_YELLOW}[CASING MISMATCH]{CLR_RESET} rel '{rb.rel_id}' toColumn '{rb.to_raw}' "
                                f"-> disk .tmdl is '{expected_ref}'. Fix casing? (y = Yes, ya = Yes all, n = Skip): "
                            ).strip().lower()
                            if ans in ("ya", "all"):
                                fix_casing_yes = True
                                do_fix = True
                            else:
                                do_fix = ans in ("y", "yes")
                    if do_fix:
                        new_lines = []
                        for bl in rb.lines:
                            mt = TO_COL_PATTERN.match(bl.rstrip("\r\n"))
                            if mt:
                                new_lines.append(f"{mt.group('prefix')}{expected_ref}{eol}")
                            else:
                                new_lines.append(bl)
                        rb.lines = new_lines
                        rb.to_raw = expected_ref
                        rb.to_table = to_schema.table_name
                        rb.to_col = to_col_info.name
                        any_modified = True
                        issues.append(
                            ValidationIssue(
                                severity="FIXED",
                                rel_id=rb.rel_id,
                                endpoints=rb.display_endpoints,
                                message=f"Fixed `toColumn` casing to '{expected_ref}'.",
                            )
                        )
                    else:
                        issues.append(
                            ValidationIssue(
                                severity="WARNING",
                                rel_id=rb.rel_id,
                                endpoints=rb.display_endpoints,
                                message=f"`toColumn` casing mismatch: '{rb.to_raw}' vs '{expected_ref}' in {to_schema.file_path.name}.",
                            )
                        )

            if broken_target_msgs:
                combined_msg = " ".join(broken_target_msgs)
                if ask_delete_broken(rb, combined_msg):
                    any_modified = True
                    issues.append(
                        ValidationIssue(
                            severity="FIXED",
                            rel_id=rb.rel_id,
                            endpoints=rb.display_endpoints,
                            message=f"Deleted broken relationship ({combined_msg})",
                        )
                    )
                    continue
                for bm in broken_target_msgs:
                    issues.append(
                        ValidationIssue(severity="ERROR", rel_id=rb.rel_id, endpoints=rb.display_endpoints, message=bm)
                    )
                kept_rels.append(rb)
                continue

            # 6. DataType compatibility check & fix
            if from_col_info is not None and to_col_info is not None and from_schema is not None and to_schema is not None:
                compat_ok, dt_msg = are_data_types_compatible(from_col_info.data_type, to_col_info.data_type)
                if not compat_ok:
                    if not dry_run:
                        print(f"\n  {CLR_RED}[DATATYPE MISMATCH]{CLR_RESET} rel '{rb.rel_id}' ({rb.display_endpoints}): {dt_msg}")
                        print(f"    1 - Update {from_schema.table_name}.{from_col_info.name} dataType in {from_schema.file_path.name} -> {to_col_info.data_type}")
                        print(f"    2 - Update {to_schema.table_name}.{to_col_info.name} dataType in {to_schema.file_path.name} -> {from_col_info.data_type}")
                        print("    d - Delete this invalid relationship")
                        print("    s - Skip (leave as error)")
                        if auto_fix_all:
                            dt_choice = "2" if to_col_info.data_type else "s"
                            if from_col_info.data_type and to_col_info.data_type:
                                dt_choice = "1"
                        else:
                            while True:
                                dt_choice = input("  Enter choice (1, 2, d, or s): ").strip().lower()
                                if dt_choice in ("1", "2", "d", "del", "delete", "s", "skip"):
                                    break
                                print("  Invalid choice. Enter 1, 2, d, or s.")

                        if dt_choice == "1" and to_col_info.data_type:
                            if update_table_column_datatype(from_schema, fc_norm, to_col_info.data_type):
                                issues.append(
                                    ValidationIssue(
                                        severity="FIXED",
                                        rel_id=rb.rel_id,
                                        endpoints=rb.display_endpoints,
                                        message=f"Updated {from_schema.table_name}.{from_col_info.name} dataType to '{to_col_info.data_type}' in {from_schema.file_path.name}.",
                                    )
                                )
                            else:
                                issues.append(
                                    ValidationIssue(severity="ERROR", rel_id=rb.rel_id, endpoints=rb.display_endpoints, message=dt_msg)
                                )
                        elif dt_choice == "2" and from_col_info.data_type:
                            if update_table_column_datatype(to_schema, tc_norm, from_col_info.data_type):
                                issues.append(
                                    ValidationIssue(
                                        severity="FIXED",
                                        rel_id=rb.rel_id,
                                        endpoints=rb.display_endpoints,
                                        message=f"Updated {to_schema.table_name}.{to_col_info.name} dataType to '{from_col_info.data_type}' in {to_schema.file_path.name}.",
                                    )
                                )
                            else:
                                issues.append(
                                    ValidationIssue(severity="ERROR", rel_id=rb.rel_id, endpoints=rb.display_endpoints, message=dt_msg)
                                )
                        elif dt_choice in ("d", "del", "delete"):
                            any_modified = True
                            issues.append(
                                ValidationIssue(
                                    severity="FIXED",
                                    rel_id=rb.rel_id,
                                    endpoints=rb.display_endpoints,
                                    message=f"Deleted relationship due to incompatible dataTypes ({dt_msg}).",
                                )
                            )
                            continue
                        else:
                            issues.append(
                                ValidationIssue(severity="ERROR", rel_id=rb.rel_id, endpoints=rb.display_endpoints, message=dt_msg)
                            )
                    else:
                        issues.append(
                            ValidationIssue(severity="ERROR", rel_id=rb.rel_id, endpoints=rb.display_endpoints, message=dt_msg)
                        )
                elif dt_msg:
                    issues.append(
                        ValidationIssue(severity="WARNING", rel_id=rb.rel_id, endpoints=rb.display_endpoints, message=dt_msg)
                    )

        # 7. Track missing `ref table` in model.tmdl
        if model_ref_tables is not None:
            if ft_norm not in model_ref_tables:
                if from_schema is not None and not dry_run:
                    missing_model_tables[ft_norm] = from_schema.table_name
                else:
                    issues.append(
                        ValidationIssue(
                            severity="WARNING",
                            rel_id=rb.rel_id,
                            endpoints=rb.display_endpoints,
                            message=f"fromTable '{rb.from_table}' is missing `ref table` in model.tmdl.",
                        )
                    )
            if tt_norm not in model_ref_tables:
                if to_schema is not None and not dry_run:
                    missing_model_tables[tt_norm] = to_schema.table_name
                else:
                    issues.append(
                        ValidationIssue(
                            severity="WARNING",
                            rel_id=rb.rel_id,
                            endpoints=rb.display_endpoints,
                            message=f"toTable '{rb.to_table}' is missing `ref table` in model.tmdl.",
                        )
                    )

        kept_rels.append(rb)

    # Fix missing ref table entries in model.tmdl
    if missing_model_tables and model_path is not None and not dry_run:
        missing_names = [missing_model_tables[k] for k in sorted(missing_model_tables.keys())]
        do_add_refs = auto_add_model_refs
        if not do_add_refs:
            ans = input(
                f"\n  {CLR_YELLOW}[MISSING REF TABLE IN model.tmdl]{CLR_RESET} "
                f"Tables {missing_names} are used in relationships but missing from model.tmdl. Add them? (y/n): "
            ).strip().lower()
            do_add_refs = ans in ("y", "yes", "ya", "all")
        if do_add_refs:
            added_names = append_missing_ref_tables_to_model(model_path, missing_names)
            if added_names:
                issues.append(
                    ValidationIssue(
                        severity="FIXED",
                        rel_id="(model.tmdl)",
                        endpoints=", ".join(added_names),
                        message=f"Added missing `ref table` entries to model.tmdl: {', '.join(added_names)}.",
                    )
                )
        else:
            for tn in missing_names:
                issues.append(
                    ValidationIssue(
                        severity="WARNING",
                        rel_id="(model.tmdl)",
                        endpoints=tn,
                        message=f"Table '{tn}' is missing `ref table` in model.tmdl.",
                    )
                )

    # Pass 2: Fix multiple ACTIVE relationships between the same pair of tables
    active_table_pairs: Dict[Tuple[str, str], List[RelationshipBlock]] = {}
    for rb in kept_rels:
        if rb.is_active and rb.from_table and rb.to_table:
            ft_norm = rb.from_table.lower()
            tt_norm = rb.to_table.lower()
            if ft_norm != tt_norm:
                t_pair = (min(ft_norm, tt_norm), max(ft_norm, tt_norm))
                active_table_pairs.setdefault(t_pair, []).append(rb)

    for (ta, tb), active_rels in active_table_pairs.items():
        if len(active_rels) <= 1:
            continue
        rel_list_str = ", ".join(f"{r.rel_id} ({r.display_endpoints})" for r in active_rels)
        if dry_run:
            issues.append(
                ValidationIssue(
                    severity="ERROR",
                    rel_id=active_rels[0].rel_id,
                    endpoints=f"{ta} <-> {tb}",
                    message=f"Multiple ACTIVE relationships between tables '{ta}' and '{tb}': {rel_list_str}. Only one can be active.",
                )
            )
            continue

        print(f"\n  {CLR_RED}[MULTIPLE ACTIVE RELATIONSHIPS]{CLR_RESET} Between '{ta}' and '{tb}':")
        for idx_r, r_obj in enumerate(active_rels, 1):
            print(f"    {idx_r} - Keep ACTIVE: {r_obj.rel_id} ({r_obj.display_endpoints})")
        print("    s - Skip (leave both active as error)")
        if auto_fix_all:
            keep_idx = 0
        else:
            while True:
                ans = input(f"  Which relationship should stay ACTIVE (1-{len(active_rels)}, or s): ").strip().lower()
                if ans in ("s", "skip"):
                    keep_idx = -1
                    break
                if ans.isdigit() and 1 <= int(ans) <= len(active_rels):
                    keep_idx = int(ans) - 1
                    break
                print(f"  Invalid choice. Enter 1-{len(active_rels)} or s.")

        if keep_idx < 0:
            issues.append(
                ValidationIssue(
                    severity="ERROR",
                    rel_id=active_rels[0].rel_id,
                    endpoints=f"{ta} <-> {tb}",
                    message=f"Multiple ACTIVE relationships between tables '{ta}' and '{tb}': {rel_list_str}. Only one can be active.",
                )
            )
        else:
            for idx_r, r_obj in enumerate(active_rels):
                if idx_r != keep_idx:
                    set_relationship_inactive(r_obj, eol)
                    any_modified = True
                    issues.append(
                        ValidationIssue(
                            severity="FIXED",
                            rel_id=r_obj.rel_id,
                            endpoints=r_obj.display_endpoints,
                            message=f"Set `isActive: false` (kept '{active_rels[keep_idx].rel_id}' as the single active relationship between '{ta}' and '{tb}').",
                        )
                    )

    # Pass 3: Fix active relationship cycles / directed filter ambiguities iteratively
    while True:
        ambiguities = find_active_filter_ambiguities(kept_rels)
        if not ambiguities:
            break

        if dry_run:
            for desc, amb_rels in ambiguities:
                issues.append(
                    ValidationIssue(
                        severity="ERROR",
                        rel_id="(graph)",
                        endpoints=", ".join(r.rel_id for r in amb_rels),
                        message=desc,
                    )
                )
            break

        desc, amb_rels = ambiguities[0]
        if not amb_rels:
            break

        print(f"\n  {CLR_RED}[ACTIVE AMBIGUITY / CYCLE]{CLR_RESET} {desc}")
        for idx_r, r_obj in enumerate(amb_rels, 1):
            print(f"    {idx_r} - Set INACTIVE (`isActive: false`): {r_obj.rel_id} ({r_obj.display_endpoints})")
        print("    s - Skip (leave ambiguity as error)")

        if auto_fix_all:
            deact_idx = len(amb_rels) - 1
        else:
            while True:
                ans = input(f"  Which relationship should be set INACTIVE to resolve ambiguity (1-{len(amb_rels)}, or s): ").strip().lower()
                if ans in ("s", "skip"):
                    deact_idx = -1
                    break
                if ans.isdigit() and 1 <= int(ans) <= len(amb_rels):
                    deact_idx = int(ans) - 1
                    break
                print(f"  Invalid choice. Enter 1-{len(amb_rels)} or s.")

        if deact_idx < 0:
            for d_rem, r_rem in ambiguities:
                issues.append(
                    ValidationIssue(
                        severity="ERROR",
                        rel_id="(graph)",
                        endpoints=", ".join(r.rel_id for r in r_rem),
                        message=d_rem,
                    )
                )
            break

        chosen_rel = amb_rels[deact_idx]
        set_relationship_inactive(chosen_rel, eol)
        any_modified = True
        issues.append(
            ValidationIssue(
                severity="FIXED",
                rel_id=chosen_rel.rel_id,
                endpoints=chosen_rel.display_endpoints,
                message=f"Set `isActive: false` to resolve ambiguity ({desc}).",
            )
        )

    return kept_rels, issues, any_modified


def collect_model_ref_tables(model_path: Optional[Path]) -> Optional[Set[str]]:
    if not model_path or not model_path.is_file():
        return None
    try:
        _, lines = read_utf8_lines(model_path)
    except Exception:
        return None
    refs: Set[str] = set()
    for l in lines:
        m = REF_LINE_PATTERN.match(l.rstrip("\r\n"))
        if m and m.group("kind").lower() == "table":
            refs.add(unquote_tmdl_name(m.group("name")).lower())
    return refs


def fix_and_validate_relationships_bundle(
    bundle: SemanticModelBundle,
    dry_run: bool,
    preset_accept: Optional[str],
    auto_fix_casing: bool,
    auto_fix_all: bool = False,
    delete_broken: bool = False,
) -> Tuple[bool, List[ValidationIssue]]:
    """
    Option 2:
    1. Accepts relationships from BOTH sides of Git conflicts in `relationships.tmdl`.
    2. Deduplicates identical, same-endpoint, and reverse-endpoint relationships (prompting on conflicts).
    3. Runs A-to-Z deep validation against all individual `tables/*.tmdl` files and `model.tmdl`.
    """
    if not bundle.relationships_tmdl or not bundle.relationships_tmdl.is_file():
        print("  [SKIP] No relationships.tmdl found in bundle.")
        return False, []

    rel_path = bundle.relationships_tmdl
    has_bom, lines = read_utf8_lines(rel_path)
    eol = detect_eol(lines)
    table_schemas = load_table_schemas(bundle.table_files)
    model_refs = collect_model_ref_tables(bundle.model_tmdl)

    all_rels, has_conflicts = extract_all_relationship_blocks_from_file(lines)

    print("\n" + CLR_CYAN + "=" * 80 + CLR_RESET)
    print(f"{CLR_BOLD}  OPTION 2: Fixing & Deep-Validating relationships.tmdl -> {rel_path}{CLR_RESET}")
    print(f"  Discovered {len(table_schemas)} table schema(s) in individual .tmdl files.")
    if dry_run:
        print(f"  {CLR_YELLOW}[DRY-RUN MODE] No files will be modified.{CLR_RESET}")
    print(CLR_CYAN + "=" * 80 + CLR_RESET)

    # Part A: Merge from both sides & remove duplicates (by canonical endpoint pair & by ID)
    deduped_rels: List[RelationshipBlock] = []
    by_pair: Dict[Tuple[Tuple[str, str], Tuple[str, str]], int] = {}
    by_id: Dict[str, int] = {}
    auto_priority: Optional[str] = preset_accept
    merge_changes = has_conflicts

    for rb in all_rels:
        cpair = rb.canonical_pair_key
        existing_idx: Optional[int] = None
        match_reason = ""

        if cpair is not None and cpair in by_pair:
            existing_idx = by_pair[cpair]
            match_reason = f"same endpoints ({rb.display_endpoints})"
        elif rb.norm_id in by_id:
            prev_cand = deduped_rels[by_id[rb.norm_id]]
            if cpair is None or prev_cand.canonical_pair_key is None or cpair == prev_cand.canonical_pair_key:
                existing_idx = by_id[rb.norm_id]
                match_reason = f"same relationship ID '{rb.rel_id}'"

        if existing_idx is None:
            pos = len(deduped_rels)
            deduped_rels.append(rb)
            if cpair is not None:
                by_pair[cpair] = pos
            by_id[rb.norm_id] = pos
            continue

        # Duplicate relationship found!
        merge_changes = True
        prev = deduped_rels[existing_idx]
        prev_body_norm = [l.strip() for l in prev.lines[1:]]
        cur_body_norm = [l.strip() for l in rb.lines[1:]]

        if prev.norm_id == rb.norm_id and prev_body_norm == cur_body_norm:
            print(f"  {CLR_GREEN}[DEDUP]{CLR_RESET} Exact duplicate relationship '{rb.rel_id}' ({rb.display_endpoints}) removed.")
            continue

        # Determine Incoming vs Outgoing representation
        if rb.origin == "INCOMING" and prev.origin != "INCOMING":
            head_rel, inc_rel = prev, rb
        elif prev.origin == "INCOMING" and rb.origin != "INCOMING":
            head_rel, inc_rel = rb, prev
        else:
            head_rel, inc_rel = prev, rb

        if dry_run:
            print(
                f"  {CLR_YELLOW}[PREVIEW DUPLICATE REL]{CLR_RESET} {match_reason}: "
                f"Outgoing '{head_rel.rel_id}' ({head_rel.display_endpoints}) vs Incoming '{inc_rel.rel_id}' ({inc_rel.display_endpoints})"
            )
            chosen = inc_rel if preset_accept == "incoming" else head_rel
        else:
            prio, auto_priority = ask_priority_side(
                f"Duplicate relationship ({match_reason})",
                f"{head_rel.rel_id} ({head_rel.display_endpoints})",
                f"{inc_rel.rel_id} ({inc_rel.display_endpoints})",
                preset_accept,
                auto_priority,
            )
            chosen = inc_rel if prio == "incoming" else head_rel
            print(f"  {CLR_GREEN}[DEDUP]{CLR_RESET} Kept {prio.upper()} relationship '{chosen.rel_id}' ({chosen.display_endpoints}).")

        deduped_rels[existing_idx] = chosen
        if chosen.canonical_pair_key is not None:
            by_pair[chosen.canonical_pair_key] = existing_idx
        by_id[chosen.norm_id] = existing_idx

    print(
        f"\n  Relationships summary: {len(all_rels)} raw block(s) -> {len(deduped_rels)} unique relationship(s)."
    )

    # Part B: Complete A-to-Z Deep Validation against individual tables/*.tmdl & model.tmdl
    print(f"\n  {CLR_CYAN}Running A-to-Z Deep Validation against {len(table_schemas)} individual table .tmdl file(s)...{CLR_RESET}")
    validated_rels, issues, val_modified = deep_validate_relationships(
        deduped_rels,
        table_schemas,
        bundle.model_tmdl,
        model_refs,
        eol,
        dry_run=dry_run,
        auto_fix_casing=auto_fix_casing,
        auto_fix_all=auto_fix_all,
        delete_broken=delete_broken,
    )

    errors = [iss for iss in issues if iss.severity == "ERROR"]
    warnings = [iss for iss in issues if iss.severity == "WARNING"]
    fixed = [iss for iss in issues if iss.severity == "FIXED"]

    if not issues:
        print(f"  {CLR_GREEN}[ALL VALID]{CLR_RESET} All {len(validated_rels)} relationship(s) passed A-to-Z deep validation!")
    else:
        for iss in fixed:
            print(f"  {CLR_GREEN}[FIXED]{CLR_RESET} {iss.rel_id} ({iss.endpoints}): {iss.message}")
        for iss in warnings:
            print(f"  {CLR_YELLOW}[WARNING]{CLR_RESET} {iss.rel_id} ({iss.endpoints}): {iss.message}")
        for iss in errors:
            print(f"  {CLR_RED}[ERROR]{CLR_RESET} {iss.rel_id} ({iss.endpoints}): {iss.message}")

    print(
        f"\n  Deep Validation Totals: {CLR_GREEN}{len(fixed)} fixed{CLR_RESET} | "
        f"{CLR_YELLOW}{len(warnings)} warning(s){CLR_RESET} | "
        f"{CLR_RED}{len(errors)} error(s){CLR_RESET}"
    )

    if dry_run:
        return False, issues

    # Reconstruct clean relationships.tmdl
    out_lines: List[str] = []
    for idx, rb in enumerate(validated_rels):
        if idx > 0:
            if out_lines and not out_lines[-1].endswith(("\n", "\r")):
                out_lines[-1] = out_lines[-1] + eol
            out_lines.append(eol)
        out_lines.extend(rb.lines)
    if out_lines and not out_lines[-1].endswith(("\n", "\r")):
        out_lines[-1] = out_lines[-1] + eol

    if out_lines != lines or merge_changes or val_modified:
        if out_lines != lines:
            write_utf8_lines(rel_path, out_lines, has_bom)
            print(f"  {CLR_GREEN}[SAVED]{CLR_RESET} {rel_path}")
            return True, issues

    print("  [OK] No file changes needed for relationships.tmdl.")
    return False, issues


def choose_menu_option() -> Optional[str]:
    """Returns ('model'|'relationships'|'both'|'dry_run') or None to exit."""
    print("\n" + CLR_CYAN + "=" * 80 + CLR_RESET)
    print(CLR_BOLD + "  Power BI PBIP Model & Relationships Resolver + Deep Validator" + CLR_RESET)
    print(CLR_CYAN + "=" * 80 + CLR_RESET)
    print("  1 - Fix model.tmdl (Merge PBI_QueryOrder + Case-Insensitive ref table Dedup)")
    print("  2 - Fix & Deep-Validate relationships.tmdl (Merge Both Sides, Remove Duplicates, A-to-Z Check vs Table TMDLs)")
    print("  3 - Run Both (Option 1: model.tmdl + Option 2: relationships.tmdl & Deep Validation)")
    print("  4 - Dry-Run Preview (Scan & Validate Both Without Modifying Files)")
    print("  5 - Exit")
    while True:
        choice = input("Enter option (1, 2, 3, 4, or 5): ").strip()
        if choice == "1":
            return "model"
        if choice == "2":
            return "relationships"
        if choice == "3":
            return "both"
        if choice == "4":
            return "dry_run"
        if choice == "5":
            return None
        print("Invalid input. Please enter 1, 2, 3, 4, or 5.")


def run_mode(
    bundles: List[SemanticModelBundle],
    mode: str,
    dry_run: bool,
    preset_accept: Optional[str],
    auto_fix_casing: bool,
    auto_fix_all: bool = False,
    delete_broken: bool = False,
) -> None:
    models_modified = 0
    rels_modified = 0
    total_errors = 0
    total_warnings = 0
    total_fixed = 0

    for b_idx, bundle in enumerate(bundles, 1):
        print(f"\n{CLR_BOLD}>>> Semantic Model Bundle [{b_idx}/{len(bundles)}]: {bundle.root_dir}{CLR_RESET}")
        if mode in ("model", "both"):
            mod_m, _ = fix_model_tmdl_bundle(bundle, dry_run=dry_run, preset_accept=preset_accept)
            if mod_m:
                models_modified += 1
        if mode in ("relationships", "both"):
            mod_r, issues = fix_and_validate_relationships_bundle(
                bundle,
                dry_run=dry_run,
                preset_accept=preset_accept,
                auto_fix_casing=auto_fix_casing,
                auto_fix_all=auto_fix_all,
                delete_broken=delete_broken,
            )
            if mod_r:
                rels_modified += 1
            total_errors += sum(1 for i in issues if i.severity == "ERROR")
            total_warnings += sum(1 for i in issues if i.severity == "WARNING")
            total_fixed += sum(1 for i in issues if i.severity == "FIXED")

    print("\n" + CLR_CYAN + "=" * 80 + CLR_RESET)
    print(CLR_BOLD + ("  DRY-RUN SUMMARY" if dry_run else "  FINAL SUMMARY") + CLR_RESET)
    print(CLR_CYAN + "=" * 80 + CLR_RESET)
    print(f"  Semantic model bundles processed: {len(bundles)}")
    if mode in ("model", "both"):
        print(f"  model.tmdl files modified       : {models_modified}")
    if mode in ("relationships", "both"):
        print(f"  relationships.tmdl modified     : {rels_modified}")
        print(f"  Deep validation fixed           : {total_fixed}")
        print(f"  Deep validation warnings        : {total_warnings}")
        print(f"  Deep validation errors          : {total_errors}")


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Fix model.tmdl (PBI_QueryOrder + case-insensitive ref tables) and relationships.tmdl (merge, dedup, A-to-Z deep validation + fixing)."
    )
    parser.add_argument("path", nargs="?", help="Path to PBIP project folder, definition folder, model.tmdl, or relationships.tmdl.")
    parser.add_argument(
        "--mode",
        choices=["model", "relationships", "both"],
        help="Execution mode: 'model' (Option 1), 'relationships' (Option 2), or 'both'.",
    )
    parser.add_argument(
        "--accept",
        choices=["incoming", "outgoing"],
        help="Prioritize 'incoming' or 'outgoing' automatically on casing/duplicate collisions.",
    )
    parser.add_argument(
        "--fix-casing",
        action="store_true",
        help="Automatically fix relationship fromColumn/toColumn casing mismatches against table .tmdl files.",
    )
    parser.add_argument(
        "--auto-fix",
        action="store_true",
        help="Automatically fix deep-validation errors (casing, duplicate IDs, dataType, missing model refs, multiple active & cycles).",
    )
    parser.add_argument(
        "--delete-broken",
        action="store_true",
        help="Automatically delete broken relationships (missing table/column or self-referencing).",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Preview conflicts and deep validation results without modifying any files.",
    )
    args = parser.parse_args()

    path_str = args.path or input("Enter PBIP folder or file path: ").strip()
    path_str = path_str.strip("\"'")
    if not path_str:
        print("Error: No path provided.", file=sys.stderr)
        sys.exit(1)

    target_path = Path(path_str)
    if not target_path.exists():
        print(f"Error: Path '{path_str}' does not exist.", file=sys.stderr)
        sys.exit(1)

    bundles = discover_semantic_model_bundles(target_path)
    if not bundles:
        print(f"No model.tmdl, relationships.tmdl, or table .tmdl files found under '{target_path}'.")
        return

    if args.mode or args.dry_run or args.accept or args.fix_casing or args.auto_fix or args.delete_broken:
        mode = args.mode or "both"
        run_mode(bundles, mode, args.dry_run, args.accept, args.fix_casing, args.auto_fix, args.delete_broken)
        return

    while True:
        sel = choose_menu_option()
        if sel is None:
            print("\nExiting. Goodbye!")
            return
        if sel == "dry_run":
            run_mode(bundles, "both", True, None, False)
        else:
            run_mode(bundles, sel, False, None, False)


if __name__ == "__main__":
    main()
