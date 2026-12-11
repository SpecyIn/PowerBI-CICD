#!/usr/bin/env python3
"""
Power BI PBIP LineageTag & LogicalId Conflict Sync Resolver (PBIP-IdConflictResolver.py).

Purpose-built interactive and CLI tool that fixes LineageTag / LogicalId conflicts FIRST
while preserving all remaining additions and non-ID conflicts:

1. Matches objects by type & name (e.g. same column/measure/table name in table.tmdl,
   both within a Git conflict block and against existing objects in the same .tmdl file,
   as well as matching IDs in .platform / .json / .pbir / .pbip files).
2. Prompts the user to accept either Incoming or Outgoing (Current / HEAD) IDs
   (with per-category 1A/2A and global 1ALL/2ALL auto-accept options, plus skip/quit).
3. Updates ONLY the ID values (lineageTag, sourceLineageTag, logicalId, sourceLogicalId)
   so both sides have the exact same ID:
   - If no other differences remain -> cleanly resolves & removes the conflict markers.
   - If additions or other differences remain -> keeps the Git conflict markers intact
     with both sides now sharing the same chosen ID.
4. Never merges IDs across two different column/object names (pure additions stay untouched).
5. Preserves UTF-8 BOM, original line endings (CRLF/LF), indentation, and JSON commas.

Standard Library Only — Zero external dependencies required.
"""

import argparse
import os
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional, Set, Tuple

# Enable ANSI escape sequences on Windows console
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

LINEAGE_KEYS = {"lineagetag", "sourcelineagetag"}
LOGICAL_ID_KEYS = {"logicalid", "sourcelogicalid"}
ALL_ID_KEYS = LINEAGE_KEYS | LOGICAL_ID_KEYS

# TMDL semantic object keywords that can own lineageTag / logicalId properties
TMDL_OBJECT_PATTERN = re.compile(
    r"^(?P<indent>\s*)(?P<type>table|column|measure|partition|hierarchy|level|"
    r"expression|relationship|role|calculationGroup|calculationItem|perspective|"
    r"culture|calendar|model)(?:\s+(?P<header>.+))?$",
    re.IGNORECASE,
)

# Any property line for lineageTag / sourceLineageTag / logicalId / sourceLogicalId
ID_LINE_PATTERN = re.compile(
    r"^(?P<prefix>\s*[\"']?(?P<key>lineageTag|sourceLineageTag|logicalId|sourceLogicalId)[\"']?\s*:\s*)"
    r"(?P<rest>.*?)(?P<eol>\r?\n|\r?)$",
    re.IGNORECASE,
)

JSON_NAME_PATTERN = re.compile(
    r"^\s*\"(?P<key>name|displayName|id)\"\s*:\s*\"(?P<val>[^\"]+)\"\s*,?\s*$",
    re.IGNORECASE,
)

IGNORED_DIRS = {".git", "__pycache__", ".vs", "node_modules"}


@dataclass
class ParsedIDLine:
    line_idx: int
    key: str            # lowercase: lineagetag, sourcelineagetag, logicalid, sourcelogicalid
    raw_key: str        # original casing
    value: str          # inner ID value (without outer quotes/comma)
    prefix: str         # everything before value (including opening quote if any)
    suffix: str         # everything after value (closing quote, comma, eol)
    owner_key: Tuple[Tuple[str, str], ...]  # full TMDL object path or JSON scope key
    owner_label: str            # human-readable label e.g. "column 'CustomerKey'"


@dataclass
class ConflictBlock:
    start_line: int               # <<<<<<<
    base_line: Optional[int]      # ||||||| (diff3)
    sep_line: int                 # =======
    end_line: int                 # >>>>>>>
    head_ref: str
    incoming_ref: str
    head_indices: List[int]       # line indices for Outgoing / HEAD
    inc_indices: List[int]        # line indices for Incoming
    enclosing_stack: List[Tuple[int, str, str, str]]  # (indent, obj_type, norm_name, display_name)


@dataclass
class IDConflictMatch:
    conflict_idx: int             # primary conflict block index
    category: str                 # "lineage" or "logical_id"
    id_key: str                   # e.g. "lineagetag"
    owner_label: str              # e.g. "column 'CustomerKey'"
    match_kind: str               # "within_conflict" | "existing_vs_conflict" | "across_conflicts"
    head_line_idx: int            # Outgoing / Existing line index in working_lines
    inc_line_idx: int             # Incoming line index in working_lines
    head_val: str
    inc_val: str
    head_ref: str
    incoming_ref: str
    conflict_start: int           # 0-indexed start line of conflict block
    conflict_end: int             # 0-indexed end line of conflict block
    sync_line_indices: List[int] = field(default_factory=list)   # all line indices to update on sync
    involved_conflicts: Set[int] = field(default_factory=set)    # all conflict indices touched


@dataclass
class Stats:
    files_scanned: int = 0
    files_with_conflicts: int = 0
    files_modified: int = 0
    files_skipped_binary: int = 0
    id_matches_found: int = 0
    id_matches_synced: int = 0
    id_matches_skipped: int = 0
    blocks_fully_resolved: int = 0
    blocks_kept_with_additions: int = 0
    blocks_untouched_other: int = 0
    col_conflicts_found: int = 0
    col_conflicts_merged: int = 0
    col_conflicts_skipped: int = 0


@dataclass
class ColumnEntry:
    key: Tuple[str, str]   # e.g. ("flag", "ishidden"), ("prop", "formatstring"), ("changedproperty", "ishidden"), ("annotation", "pbi_formathint")
    kind: str              # "flag" | "prop" | "multi" | "comment" | "other"
    raw_key: str           # display label for prompts
    value: str             # normalized value for equality/conflict checks
    lines: List[str]       # exact source lines belonging to this entry
    line_indices: List[int] = field(default_factory=list)  # original 0-indexed line numbers


@dataclass
class ParsedColumnBlock:
    table_key: Tuple[str, str]  # ("table", norm_table_name) or ("file", "root")
    col_name: str               # display name
    norm_name: str              # lowercase name
    start_line: int             # 0-indexed first line (including leading /// doc comments if attached)
    end_line: int               # 0-indexed exclusive
    doc_comments: List[str]     # leading /// lines
    header_lines: List[str]     # column header + any DAX expression continuation lines
    entries: List[ColumnEntry]  # parsed column properties/flags/annotations/etc.
    prop_indent_str: str        # indentation string for column body properties


@dataclass
class PropertyValueConflict:
    key: Tuple[str, str]
    label: str
    head_entry: Optional[ColumnEntry]
    inc_entry: Optional[ColumnEntry]
    head_lines: Optional[List[str]] = None
    inc_lines: Optional[List[str]] = None
    is_header_conflict: bool = False


def get_indent_level(indent_str: str) -> int:
    return indent_str.count("\t") * 4 + indent_str.count(" ")


def extract_tmdl_object_name(header_str: str) -> str:
    """Extracts object name from a TMDL header, stripping '= ...' and outer quotes."""
    if not header_str:
        return ""
    # Split on '=' only outside quotes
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
    if len(name_part) >= 2 and name_part[0] in ("'", '"', "`") and name_part[0] == name_part[-1]:
        return name_part[1:-1]
    return name_part


def parse_id_line(
    line: str, line_idx: int, owner_key: Tuple[Tuple[str, str], ...], owner_label: str
) -> Optional[ParsedIDLine]:
    """Parses a lineageTag / sourceLineageTag / logicalId / sourceLogicalId line preserving formatting."""
    stripped = line.lstrip()
    if stripped.startswith("///") or stripped.startswith("//"):
        return None

    m = ID_LINE_PATTERN.match(line)
    if not m:
        return None

    prefix = m.group("prefix")
    raw_key = m.group("key")
    key_lower = raw_key.lower()
    rest = m.group("rest")
    eol = m.group("eol")

    # Separate trailing comma and trailing spaces before EOL
    rest_no_trail = rest.rstrip(" \t")
    trailing_ws = rest[len(rest_no_trail):]
    comma = ""
    if rest_no_trail.endswith(","):
        comma = ","
        val_part = rest_no_trail[:-1].rstrip(" \t")
        ws_before_comma = rest_no_trail[len(val_part):-1]
    else:
        val_part = rest_no_trail
        ws_before_comma = ""

    # Check if val_part is cleanly wrapped in matching quotes (e.g. JSON "uuid")
    inner_val = val_part
    open_q = ""
    close_q = ""
    if (
        len(val_part) >= 2
        and val_part[0] in ('"', "'")
        and val_part[-1] == val_part[0]
        and val_part[0] not in val_part[1:-1]
    ):
        open_q = val_part[0]
        close_q = val_part[-1]
        inner_val = val_part[1:-1]

    if not inner_val:
        return None

    return ParsedIDLine(
        line_idx=line_idx,
        key=key_lower,
        raw_key=raw_key,
        value=inner_val,
        prefix=prefix + open_q,
        suffix=close_q + ws_before_comma + comma + trailing_ws + eol,
        owner_key=owner_key,
        owner_label=owner_label,
    )


def build_updated_id_line(template_line: str, new_val: str) -> str:
    """Replaces ONLY the ID value in template_line while preserving key, quotes, indentation, comma, and EOL."""
    parsed = parse_id_line(template_line, 0, ("", ""), "")
    if not parsed:
        return template_line
    return f"{parsed.prefix}{new_val}{parsed.suffix}"


def should_include_key(key_lower: str, filter_mode: str) -> bool:
    if filter_mode == "both":
        return key_lower in ALL_ID_KEYS
    if filter_mode == "lineage":
        return key_lower in LINEAGE_KEYS
    if filter_mode == "logical_id":
        return key_lower in LOGICAL_ID_KEYS
    return False


def get_category(key_lower: str) -> str:
    return "lineage" if key_lower in LINEAGE_KEYS else "logical_id"


def parse_tmdl_blocks_and_existing_objects(
    lines: List[str],
) -> Tuple[List[ConflictBlock], Dict[Tuple[Tuple[str, str], ...], List[ParsedIDLine]]]:
    """
    Single-pass TMDL scanner:
    - Extracts all Git conflict blocks along with the enclosing TMDL object stack at <<<<<<<.
    - Extracts all non-conflicted objects' ID lines keyed by full TMDL object path so that
      an ID inside a conflict block can also match an existing object in the same table.tmdl.
    """
    conflicts: List[ConflictBlock] = []
    existing_ids: Dict[Tuple[Tuple[str, str], ...], List[ParsedIDLine]] = {}

    stack: List[Tuple[int, str, str, str]] = []  # (indent, obj_type, norm_name, display_name)
    in_fence = False
    i = 0
    n = len(lines)

    while i < n:
        line = lines[i]
        stripped = line.strip()

        if stripped.startswith("<<<<<<<"):
            head_ref = stripped[7:].strip() or "HEAD"
            base_idx: Optional[int] = None
            sep_idx: Optional[int] = None
            end_idx: Optional[int] = None
            inc_ref = "incoming"

            j = i + 1
            while j < n:
                s = lines[j].strip()
                if s.startswith("|||||||") and sep_idx is None:
                    base_idx = j
                elif s.startswith("=======") and sep_idx is None:
                    sep_idx = j
                elif s.startswith(">>>>>>>") and sep_idx is not None:
                    end_idx = j
                    inc_ref = s[7:].strip() or "incoming"
                    break
                elif s.startswith("<<<<<<<"):
                    # Malformed nested/unclosed marker; bail out of this marker
                    break
                j += 1

            if sep_idx is not None and end_idx is not None:
                head_end = base_idx if base_idx is not None else sep_idx
                conflicts.append(
                    ConflictBlock(
                        start_line=i,
                        base_line=base_idx,
                        sep_line=sep_idx,
                        end_line=end_idx,
                        head_ref=head_ref,
                        incoming_ref=inc_ref,
                        head_indices=list(range(i + 1, head_end)),
                        inc_indices=list(range(sep_idx + 1, end_idx)),
                        enclosing_stack=list(stack),
                    )
                )
                i = end_idx + 1
                continue

        if stripped.startswith("```"):
            in_fence = not in_fence
            i += 1
            continue

        if not in_fence and stripped and not stripped.startswith("///"):
            indent = get_indent_level(line[: len(line) - len(line.lstrip())])
            m_obj = TMDL_OBJECT_PATTERN.match(line)
            if m_obj:
                obj_type = m_obj.group("type").lower()
                header = m_obj.group("header") or ""
                display_name = extract_tmdl_object_name(header) if header else f"({obj_type})"
                norm_name = display_name.lower()
                while stack and stack[-1][0] >= indent:
                    stack.pop()
                stack.append((indent, obj_type, norm_name, display_name))
            else:
                while stack and stack[-1][0] >= indent:
                    stack.pop()

                if stack:
                    _, o_type, _, o_disp = stack[-1]
                    owner_key = tuple((item[1], item[2]) for item in stack)
                    owner_label = f"{o_type} '{o_disp}'"
                else:
                    owner_key = (("file", "root"),)
                    owner_label = "file root"

                parsed = parse_id_line(line, i, owner_key, owner_label)
                if parsed:
                    existing_ids.setdefault(owner_key, []).append(parsed)

        i += 1

    return conflicts, existing_ids


def extract_tmdl_ids_in_slice(
    lines: List[str],
    indices: List[int],
    initial_stack: List[Tuple[int, str, str, str]],
) -> List[ParsedIDLine]:
    """Extracts ParsedIDLine items inside one side of a conflict block using an initial enclosing TMDL stack."""
    stack = list(initial_stack)
    in_fence = False
    found: List[ParsedIDLine] = []

    for idx in indices:
        line = lines[idx]
        stripped = line.strip()

        if stripped.startswith("```"):
            in_fence = not in_fence
            continue

        if in_fence or not stripped or stripped.startswith("///"):
            continue

        indent = get_indent_level(line[: len(line) - len(line.lstrip())])
        m_obj = TMDL_OBJECT_PATTERN.match(line)
        if m_obj:
            obj_type = m_obj.group("type").lower()
            header = m_obj.group("header") or ""
            display_name = extract_tmdl_object_name(header) if header else f"({obj_type})"
            norm_name = display_name.lower()
            while stack and stack[-1][0] >= indent:
                stack.pop()
            stack.append((indent, obj_type, norm_name, display_name))
            continue

        while stack and stack[-1][0] >= indent:
            stack.pop()

        if stack:
            _, o_type, _, o_disp = stack[-1]
            owner_key = tuple((item[1], item[2]) for item in stack)
            owner_label = f"{o_type} '{o_disp}'"
        else:
            owner_key = (("file", "root"),)
            owner_label = "file root"

        parsed = parse_id_line(line, idx, owner_key, owner_label)
        if parsed:
            found.append(parsed)

    return found


def parse_generic_conflict_blocks(lines: List[str]) -> List[ConflictBlock]:
    """Parses Git conflict blocks in non-TMDL files (.platform, .json, .pbir, .pbip, etc.)."""
    conflicts: List[ConflictBlock] = []
    i = 0
    n = len(lines)
    while i < n:
        stripped = lines[i].strip()
        if stripped.startswith("<<<<<<<"):
            head_ref = stripped[7:].strip() or "HEAD"
            base_idx: Optional[int] = None
            sep_idx: Optional[int] = None
            end_idx: Optional[int] = None
            inc_ref = "incoming"
            j = i + 1
            while j < n:
                s = lines[j].strip()
                if s.startswith("|||||||") and sep_idx is None:
                    base_idx = j
                elif s.startswith("=======") and sep_idx is None:
                    sep_idx = j
                elif s.startswith(">>>>>>>") and sep_idx is not None:
                    end_idx = j
                    inc_ref = s[7:].strip() or "incoming"
                    break
                elif s.startswith("<<<<<<<"):
                    break
                j += 1
            if sep_idx is not None and end_idx is not None:
                head_end = base_idx if base_idx is not None else sep_idx
                conflicts.append(
                    ConflictBlock(
                        start_line=i,
                        base_line=base_idx,
                        sep_line=sep_idx,
                        end_line=end_idx,
                        head_ref=head_ref,
                        incoming_ref=inc_ref,
                        head_indices=list(range(i + 1, head_end)),
                        inc_indices=list(range(sep_idx + 1, end_idx)),
                        enclosing_stack=[],
                    )
                )
                i = end_idx + 1
                continue
        i += 1
    return conflicts


def extract_json_ids_in_slice(lines: List[str], indices: List[int], file_name: str) -> List[ParsedIDLine]:
    """
    Extracts ID lines in a slice of a JSON/platform conflict block.
    Tracks nearby displayName/id if multiple objects appear in the same slice,
    and falls back to per-key occurrence index for single/platform objects.
    """
    found: List[ParsedIDLine] = []
    key_counts: Dict[str, int] = {}
    current_brace_depth = 0
    scope_names: Dict[int, str] = {}

    for idx in indices:
        line = lines[idx]
        stripped = line.strip()

        open_braces = line.count("{")
        close_braces = line.count("}")
        current_brace_depth = max(0, current_brace_depth + open_braces - close_braces)

        m_name = JSON_NAME_PATTERN.match(stripped)
        if m_name and m_name.group("key").lower() == "displayname":
            scope_names[current_brace_depth] = m_name.group("val")

        # Check if line has an ID key
        m_id = ID_LINE_PATTERN.match(line)
        if m_id:
            k_lower = m_id.group("key").lower()
            occ = key_counts.get(k_lower, 0)
            key_counts[k_lower] = occ + 1

            disp = scope_names.get(current_brace_depth)
            if disp:
                owner_key: Tuple[Tuple[str, str], ...] = (("json_named", f"{disp.lower()}::{k_lower}"),)
                owner_label = f"{file_name} ('{disp}')"
            else:
                owner_key = (("json_occ", f"{k_lower}#{occ}"),)
                owner_label = f"{file_name} ({m_id.group('key')})"

            parsed = parse_id_line(line, idx, owner_key, owner_label)
            if parsed:
                found.append(parsed)

    return found


def find_id_matches_for_file(
    file_path: Path, lines: List[str], filter_mode: str
) -> Tuple[List[ConflictBlock], List[IDConflictMatch]]:
    """
    Finds all ID conflict matches in a single file according to filter_mode ('both', 'lineage', 'logical_id').
    """
    is_tmdl = file_path.suffix.lower() == ".tmdl"

    if is_tmdl:
        conflicts, existing_ids = parse_tmdl_blocks_and_existing_objects(lines)
    else:
        conflicts = parse_generic_conflict_blocks(lines)
        existing_ids = {}

    if not conflicts:
        return [], []

    matches: List[IDConflictMatch] = []
    # Unmatched ID occurrences across conflict blocks: (owner_key, id_key) -> list of (c_idx, side, side_ref, ParsedIDLine)
    unmatched_by_key: Dict[Tuple[Tuple[Tuple[str, str], ...], str], List[Tuple[int, str, str, ParsedIDLine]]] = {}

    for c_idx, conflict in enumerate(conflicts):
        if is_tmdl:
            head_ids = extract_tmdl_ids_in_slice(lines, conflict.head_indices, conflict.enclosing_stack)
            inc_ids = extract_tmdl_ids_in_slice(lines, conflict.inc_indices, conflict.enclosing_stack)
        else:
            head_ids = extract_json_ids_in_slice(lines, conflict.head_indices, file_path.name)
            inc_ids = extract_json_ids_in_slice(lines, conflict.inc_indices, file_path.name)

        head_ids = [x for x in head_ids if should_include_key(x.key, filter_mode)]
        inc_ids = [x for x in inc_ids if should_include_key(x.key, filter_mode)]

        # Index by (owner_key, id_key)
        head_map: Dict[Tuple[Tuple[Tuple[str, str], ...], str], List[ParsedIDLine]] = {}
        inc_map: Dict[Tuple[Tuple[Tuple[str, str], ...], str], List[ParsedIDLine]] = {}

        for item in head_ids:
            head_map.setdefault((item.owner_key, item.key), []).append(item)
        for item in inc_ids:
            inc_map.setdefault((item.owner_key, item.key), []).append(item)

        matched_inc_line_indices: Set[int] = set()
        matched_head_line_indices: Set[int] = set()

        # 1. Match objects present on BOTH sides of the SAME conflict block
        for composite_key, h_list in head_map.items():
            i_list = inc_map.get(composite_key, [])
            for h_item, i_item in zip(h_list, i_list):
                matched_head_line_indices.add(h_item.line_idx)
                matched_inc_line_indices.add(i_item.line_idx)
                if h_item.value != i_item.value:
                    matches.append(
                        IDConflictMatch(
                            conflict_idx=c_idx,
                            category=get_category(h_item.key),
                            id_key=h_item.raw_key,
                            owner_label=h_item.owner_label,
                            match_kind="within_conflict",
                            head_line_idx=h_item.line_idx,
                            inc_line_idx=i_item.line_idx,
                            head_val=h_item.value,
                            inc_val=i_item.value,
                            head_ref=conflict.head_ref,
                            incoming_ref=conflict.incoming_ref,
                            conflict_start=conflict.start_line,
                            conflict_end=conflict.end_line,
                            sync_line_indices=[h_item.line_idx, i_item.line_idx],
                            involved_conflicts={c_idx},
                        )
                    )

        # Collect unmatched items for across-conflict and existing-object matching
        for item in head_ids:
            if item.line_idx not in matched_head_line_indices:
                unmatched_by_key.setdefault((item.owner_key, item.key), []).append(
                    (c_idx, "HEAD", conflict.head_ref, item)
                )
        for item in inc_ids:
            if item.line_idx not in matched_inc_line_indices:
                unmatched_by_key.setdefault((item.owner_key, item.key), []).append(
                    (c_idx, "INCOMING", conflict.incoming_ref, item)
                )

    # 2. Match unmatched TMDL objects ACROSS different conflict blocks and/or against EXISTING objects in table.tmdl
    if is_tmdl:
        for (owner_key, id_key), occs in unmatched_by_key.items():
            if owner_key == (("file", "root"),):
                continue

            ext_candidates = [e for e in existing_ids.get(owner_key, []) if e.key == id_key]
            ext_item = ext_candidates[0] if len(ext_candidates) == 1 else None

            all_vals = {o[3].value for o in occs}
            if ext_item is not None:
                all_vals.add(ext_item.value)

            # Need at least 2 occurrences with differing values
            total_occ_count = len(occs) + (1 if ext_item is not None else 0)
            if total_occ_count < 2 or len(all_vals) <= 1:
                continue

            # Determine representative Outgoing (ext or first HEAD) and Incoming (first INCOMING or last occ)
            head_occs = [o for o in occs if o[1] == "HEAD"]
            inc_occs = [o for o in occs if o[1] == "INCOMING"]

            if ext_item is not None:
                rep_head_idx = ext_item.line_idx
                rep_head_val = ext_item.value
                rep_head_ref = f"Existing {file_path.name}"
                # Pick first occurrence whose value differs from ext_item (prefer INCOMING)
                diff_inc = [o for o in inc_occs if o[3].value != ext_item.value]
                rep_occ = diff_inc[0] if diff_inc else next(o for o in occs if o[3].value != ext_item.value)
                rep_c_idx, rep_side, rep_side_ref, rep_item = rep_occ
                rep_inc_idx = rep_item.line_idx
                rep_inc_val = rep_item.value
                rep_inc_ref = rep_side_ref if rep_side == "INCOMING" else f"{rep_side_ref} (Conflict #{rep_c_idx + 1})"
                match_kind = "existing_vs_conflict"
                primary_c_idx = rep_c_idx
            else:
                # Across two different conflict blocks!
                rep_h_occ = head_occs[0] if head_occs else occs[0]
                rep_i_occ = next(
                    (o for o in inc_occs if o[3].value != rep_h_occ[3].value),
                    next((o for o in occs if o[3].value != rep_h_occ[3].value), occs[-1]),
                )
                h_c_idx, _, h_ref, h_item = rep_h_occ
                i_c_idx, _, i_ref, i_item = rep_i_occ
                rep_head_idx = h_item.line_idx
                rep_head_val = h_item.value
                rep_head_ref = f"Conflict #{h_c_idx + 1} ({h_ref})"
                rep_inc_idx = i_item.line_idx
                rep_inc_val = i_item.value
                rep_inc_ref = f"Conflict #{i_c_idx + 1} ({i_ref})"
                match_kind = "across_conflicts"
                primary_c_idx = h_c_idx

            sync_indices = [o[3].line_idx for o in occs]
            if ext_item is not None:
                sync_indices.append(ext_item.line_idx)
            involved_cs = {o[0] for o in occs}

            matches.append(
                IDConflictMatch(
                    conflict_idx=primary_c_idx,
                    category=get_category(id_key),
                    id_key=occs[0][3].raw_key,
                    owner_label=occs[0][3].owner_label,
                    match_kind=match_kind,
                    head_line_idx=rep_head_idx,
                    inc_line_idx=rep_inc_idx,
                    head_val=rep_head_val,
                    inc_val=rep_inc_val,
                    head_ref=rep_head_ref,
                    incoming_ref=rep_inc_ref,
                    conflict_start=conflicts[primary_c_idx].start_line,
                    conflict_end=conflicts[primary_c_idx].end_line,
                    sync_line_indices=sync_indices,
                    involved_conflicts=involved_cs,
                )
            )

    return conflicts, matches


def detect_file_eol(lines: List[str]) -> str:
    for l in lines:
        if l.endswith("\r\n"):
            return "\r\n"
    return "\n"


def parse_column_entries(
    lines: List[str],
    indices: List[int],
    prop_indent: Optional[int] = None,
) -> Tuple[List[ColumnEntry], str]:
    """
    Parses a slice of lines inside a TMDL column body into logical ColumnEntry items
    (flags, single-valued properties, changedProperty, annotation, extendedProperty, variation, comments).
    Returns (entries, detected_prop_indent_str).
    """
    if not indices:
        return [], "\t\t"

    # Determine property indentation level
    detected_indent_str = "\t\t"
    if prop_indent is None:
        min_ind = None
        for idx in indices:
            s = lines[idx].strip()
            if not s:
                continue
            ws = lines[idx][: len(lines[idx]) - len(lines[idx].lstrip())]
            ind = get_indent_level(ws)
            if min_ind is None or ind < min_ind:
                min_ind = ind
                detected_indent_str = ws
        prop_indent = min_ind if min_ind is not None else 8
    else:
        for idx in indices:
            s = lines[idx].strip()
            if s:
                ws = lines[idx][: len(lines[idx]) - len(lines[idx].lstrip())]
                if get_indent_level(ws) == prop_indent:
                    detected_indent_str = ws
                    break

    groups: List[Tuple[List[str], List[int]]] = []
    current_group: List[str] = []
    current_idxs: List[int] = []
    in_fence = False

    for pos, idx in enumerate(indices):
        line = lines[idx]
        stripped = line.strip()

        if stripped.startswith("```"):
            in_fence = not in_fence
            current_group.append(line)
            current_idxs.append(idx)
            continue

        if in_fence:
            current_group.append(line)
            current_idxs.append(idx)
            continue

        if not stripped:
            # Keep blank line inside current_group only if followed by a deeper-indented continuation
            if current_group:
                has_deeper_next = False
                for nxt_idx in indices[pos + 1 :]:
                    ns = lines[nxt_idx].strip()
                    if ns:
                        n_ws = lines[nxt_idx][: len(lines[nxt_idx]) - len(lines[nxt_idx].lstrip())]
                        if get_indent_level(n_ws) > prop_indent:
                            has_deeper_next = True
                        break
                if has_deeper_next:
                    current_group.append(line)
                    current_idxs.append(idx)
                else:
                    groups.append((current_group, current_idxs))
                    current_group = []
                    current_idxs = []
            continue

        ws = line[: len(line) - len(line.lstrip())]
        ind = get_indent_level(ws)
        if ind <= prop_indent:
            if current_group:
                groups.append((current_group, current_idxs))
            current_group = [line]
            current_idxs = [idx]
        else:
            current_group.append(line)
            current_idxs.append(idx)

    if current_group:
        groups.append((current_group, current_idxs))

    entries: List[ColumnEntry] = []
    for grp, grp_idxs in groups:
        # Trim trailing blank lines inside group
        while grp and not grp[-1].strip():
            grp.pop()
            grp_idxs.pop()
        if not grp:
            continue

        first = grp[0].strip()
        norm_full = "\n".join(l.rstrip(" \t\r\n") for l in grp)

        if first.startswith("///"):
            entries.append(
                ColumnEntry(
                    key=("comment", first),
                    kind="comment",
                    raw_key="///",
                    value=first,
                    lines=grp,
                    line_indices=grp_idxs,
                )
            )
            continue

        m_changed = re.match(r"^changedProperty\s*=\s*(.+)$", first, re.IGNORECASE)
        if m_changed:
            prop_name = m_changed.group(1).strip()
            entries.append(
                ColumnEntry(
                    key=("changedproperty", prop_name.lower()),
                    kind="multi",
                    raw_key=f"changedProperty = {prop_name}",
                    value=norm_full,
                    lines=grp,
                    line_indices=grp_idxs,
                )
            )
            continue

        m_annot = re.match(r"^annotation\s+([^=\s]+)(?:\s*=\s*(.*))?$", first, re.IGNORECASE)
        if m_annot:
            a_name = m_annot.group(1).strip().strip("'\"")
            entries.append(
                ColumnEntry(
                    key=("annotation", a_name.lower()),
                    kind="multi",
                    raw_key=f"annotation {a_name}",
                    value=norm_full,
                    lines=grp,
                    line_indices=grp_idxs,
                )
            )
            continue

        m_ext = re.match(r"^extendedProperty\s+([^=\s]+)(?:\s*=\s*(.*))?$", first, re.IGNORECASE)
        if m_ext:
            e_name = m_ext.group(1).strip().strip("'\"")
            entries.append(
                ColumnEntry(
                    key=("extendedproperty", e_name.lower()),
                    kind="multi",
                    raw_key=f"extendedProperty {e_name}",
                    value=norm_full,
                    lines=grp,
                    line_indices=grp_idxs,
                )
            )
            continue

        m_var = re.match(r"^variation\s+(.+)$", first, re.IGNORECASE)
        if m_var:
            v_name = extract_tmdl_object_name(m_var.group(1))
            entries.append(
                ColumnEntry(
                    key=("variation", v_name.lower()),
                    kind="multi",
                    raw_key=f"variation {v_name}",
                    value=norm_full,
                    lines=grp,
                    line_indices=grp_idxs,
                )
            )
            continue

        m_colon = re.match(r"^([A-Za-z_][A-Za-z0-9_]*)\s*:\s*(.*)$", first)
        if m_colon:
            k_raw = m_colon.group(1)
            v_raw = m_colon.group(2).strip()
            val_norm = v_raw if len(grp) == 1 else norm_full
            entries.append(
                ColumnEntry(
                    key=("prop", k_raw.lower()),
                    kind="prop",
                    raw_key=k_raw,
                    value=val_norm,
                    lines=grp,
                    line_indices=grp_idxs,
                )
            )
            continue

        m_eq = re.match(r"^([A-Za-z_][A-Za-z0-9_]*)\s*=\s*(.*)$", first)
        if m_eq:
            k_raw = m_eq.group(1)
            entries.append(
                ColumnEntry(
                    key=("prop", k_raw.lower()),
                    kind="prop",
                    raw_key=k_raw,
                    value=norm_full,
                    lines=grp,
                    line_indices=grp_idxs,
                )
            )
            continue

        if re.match(r"^[A-Za-z_][A-Za-z0-9_]*$", first):
            entries.append(
                ColumnEntry(
                    key=("flag", first.lower()),
                    kind="flag",
                    raw_key=first,
                    value=first.lower(),
                    lines=grp,
                    line_indices=grp_idxs,
                )
            )
            continue

        entries.append(
            ColumnEntry(
                key=("other", norm_full),
                kind="other",
                raw_key=first,
                value=norm_full,
                lines=grp,
                line_indices=grp_idxs,
            )
        )

    return entries, detected_indent_str


def parse_columns_from_slice(
    lines: List[str],
    indices: List[int],
    table_key: Tuple[str, str],
) -> Tuple[bool, List[ParsedColumnBlock]]:
    """
    Parses a slice (e.g. HEAD or Incoming inside a conflict block) expecting ONLY TMDL column blocks.
    Returns (is_pure_columns, list_of_ParsedColumnBlock).
    If any non-column TMDL object is encountered, returns (False, []).
    """
    columns: List[ParsedColumnBlock] = []
    pos = 0
    n = len(indices)

    while pos < n:
        idx = indices[pos]
        line = lines[idx]
        stripped = line.strip()

        if not stripped:
            pos += 1
            continue

        doc_comments: List[str] = []
        block_start = idx
        while pos < n and lines[indices[pos]].strip().startswith("///"):
            doc_comments.append(lines[indices[pos]])
            pos += 1

        while pos < n and not lines[indices[pos]].strip():
            pos += 1

        if pos >= n:
            # Trailing comments only — not a column block
            if doc_comments:
                return False, []
            break

        hdr_idx = indices[pos]
        hdr_line = lines[hdr_idx]
        m_obj = TMDL_OBJECT_PATTERN.match(hdr_line)
        if not m_obj or m_obj.group("type").lower() != "column":
            return False, []

        col_indent = get_indent_level(hdr_line[: len(hdr_line) - len(hdr_line.lstrip())])
        col_name = extract_tmdl_object_name(m_obj.group("header") or "")
        norm_name = col_name.lower()

        pos += 1
        body_indices: List[int] = []
        in_fence = False
        while pos < n:
            cur_idx = indices[pos]
            cur_line = lines[cur_idx]
            cur_stripped = cur_line.strip()

            if cur_stripped.startswith("```"):
                in_fence = not in_fence
                body_indices.append(cur_idx)
                pos += 1
                continue

            if not in_fence and cur_stripped:
                cur_ind = get_indent_level(cur_line[: len(cur_line) - len(cur_line.lstrip())])
                if cur_ind <= col_indent:
                    break
            body_indices.append(cur_idx)
            pos += 1

        # Trim trailing blank lines from body_indices
        while body_indices and not lines[body_indices[-1]].strip():
            body_indices.pop()

        # Separate DAX expression continuation lines (before first property/flag at property indent)
        header_lines = [hdr_line]
        prop_start_pos = 0
        if "=" in (m_obj.group("header") or ""):
            # For calculated columns, lines at deepest indent immediately after '=' before property lines are DAX
            # Specifically, determine property indent from first prop/flag/annotation/changedProperty line
            found_prop_indent: Optional[int] = None
            for b_pos, b_idx in enumerate(body_indices):
                bs = lines[b_idx].strip()
                if not bs or bs.startswith("///"):
                    continue
                if (
                    re.match(r"^(?:[A-Za-z_][A-Za-z0-9_]*\s*:|changedProperty\s*=|annotation\s+|extendedProperty\s+|variation\s+|isHidden\b|isKey\b|isNullable\b|isNameInferred\b|isDataTypeInferred\b|isAvailableInMdx\b|isDefaultLabel\b|isDefaultImage\b|isUnique\b|keepUniqueRows\b)", bs, re.IGNORECASE)
                ):
                    b_ws = lines[b_idx][: len(lines[b_idx]) - len(lines[b_idx].lstrip())]
                    found_prop_indent = get_indent_level(b_ws)
                    prop_start_pos = b_pos
                    break
            else:
                prop_start_pos = len(body_indices)

            for k in range(prop_start_pos):
                header_lines.append(body_indices[k])
            prop_indices = body_indices[prop_start_pos:]
            entries, prop_indent_str = parse_column_entries(lines, prop_indices, found_prop_indent)
        else:
            entries, prop_indent_str = parse_column_entries(lines, body_indices, None)

        end_line = (body_indices[-1] + 1) if body_indices else (hdr_idx + 1)
        columns.append(
            ParsedColumnBlock(
                table_key=table_key,
                col_name=col_name,
                norm_name=norm_name,
                start_line=block_start,
                end_line=end_line,
                doc_comments=doc_comments,
                header_lines=header_lines,
                entries=entries,
                prop_indent_str=prop_indent_str,
            )
        )

    return True, columns


def collect_existing_tmdl_columns(
    lines: List[str], conflicts: List[ConflictBlock]
) -> Tuple[
    Dict[Tuple[Tuple[str, str], str], ParsedColumnBlock],
    Dict[int, List[ColumnEntry]],
    Dict[int, int],
]:
    """
    Scans lines OUTSIDE Git conflict blocks to extract:
    1. Existing non-conflicted column blocks keyed by (table_key, norm_col_name).
    2. For each conflict block whose enclosing object is a 'column', the column's outside entries
       (both above start_line and below end_line) to prevent any duplicate properties.
    3. Mapping from conflict index -> enclosing column header line index.
    """
    in_conflict_line: Set[int] = set()
    conflict_by_start: Dict[int, int] = {}
    for c_idx, c in enumerate(conflicts):
        conflict_by_start[c.start_line] = c_idx
        for li in range(c.start_line, c.end_line + 1):
            in_conflict_line.add(li)

    existing_cols: Dict[Tuple[Tuple[str, str], str], ParsedColumnBlock] = {}
    enclosing_outside_entries: Dict[int, List[ColumnEntry]] = {}
    enclosing_col_hdr_idx: Dict[int, int] = {}

    current_table_key: Tuple[str, str] = ("file", "root")
    current_table_indent = -1

    i = 0
    n = len(lines)
    in_fence = False

    while i < n:
        if i in in_conflict_line:
            i += 1
            continue

        line = lines[i]
        stripped = line.strip()

        if stripped.startswith("```"):
            in_fence = not in_fence
            i += 1
            continue

        if in_fence or not stripped:
            i += 1
            continue

        ws = line[: len(line) - len(line.lstrip())]
        ind = get_indent_level(ws)

        if ind <= current_table_indent:
            current_table_key = ("file", "root")
            current_table_indent = -1

        m_obj = TMDL_OBJECT_PATTERN.match(line)
        if m_obj:
            o_type = m_obj.group("type").lower()
            o_name = extract_tmdl_object_name(m_obj.group("header") or "")
            if o_type == "table":
                current_table_key = ("table", o_name.lower())
                current_table_indent = ind
                i += 1
                continue

            if o_type == "column":
                col_indent = ind
                hdr_idx = i
                # Collect all lines belonging to this column (tracking any enclosed conflicts)
                j = i + 1
                outside_body_indices: List[int] = []
                enclosed_c_indices: List[int] = []
                col_fence = False
                while j < n:
                    if j in conflict_by_start:
                        c_idx = conflict_by_start[j]
                        c = conflicts[c_idx]
                        # Check if conflict stays indented inside this column
                        inner_lines = c.head_indices + c.inc_indices
                        has_outer_obj = any(
                            lines[li].strip()
                            and get_indent_level(lines[li][: len(lines[li]) - len(lines[li].lstrip())]) <= col_indent
                            for li in inner_lines
                        )
                        if has_outer_obj:
                            break
                        enclosed_c_indices.append(c_idx)
                        j = c.end_line + 1
                        continue

                    if j in in_conflict_line:
                        j += 1
                        continue

                    cline = lines[j]
                    cstrip = cline.strip()
                    if cstrip.startswith("```"):
                        col_fence = not col_fence
                        outside_body_indices.append(j)
                        j += 1
                        continue
                    if not col_fence and cstrip:
                        cind = get_indent_level(cline[: len(cline) - len(cline.lstrip())])
                        if cind <= col_indent:
                            break
                    outside_body_indices.append(j)
                    j += 1

                while outside_body_indices and not lines[outside_body_indices[-1]].strip():
                    outside_body_indices.pop()

                # Separate DAX expression header if calculated column
                header_lines = [lines[hdr_idx]]
                prop_indices = outside_body_indices
                found_prop_indent: Optional[int] = None
                if "=" in (m_obj.group("header") or ""):
                    prop_start = len(outside_body_indices)
                    for b_pos, b_idx in enumerate(outside_body_indices):
                        bs = lines[b_idx].strip()
                        if not bs or bs.startswith("///"):
                            continue
                        if re.match(
                            r"^(?:[A-Za-z_][A-Za-z0-9_]*\s*:|changedProperty\s*=|annotation\s+|extendedProperty\s+|variation\s+|isHidden\b|isKey\b|isNullable\b|isNameInferred\b|isDataTypeInferred\b|isAvailableInMdx\b|isDefaultLabel\b|isDefaultImage\b|isUnique\b|keepUniqueRows\b)",
                            bs,
                            re.IGNORECASE,
                        ):
                            b_ws = lines[b_idx][: len(lines[b_idx]) - len(lines[b_idx].lstrip())]
                            found_prop_indent = get_indent_level(b_ws)
                            prop_start = b_pos
                            break
                    for k in range(prop_start):
                        header_lines.append(outside_body_indices[k])
                    prop_indices = outside_body_indices[prop_start:]

                outside_entries, prop_indent_str = parse_column_entries(lines, prop_indices, found_prop_indent)

                if enclosed_c_indices:
                    for c_idx in enclosed_c_indices:
                        enclosing_outside_entries[c_idx] = outside_entries
                        enclosing_col_hdr_idx[c_idx] = hdr_idx
                else:
                    # Pure non-conflicted existing column
                    key = (current_table_key, o_name.lower())
                    if key not in existing_cols:
                        end_ln = (outside_body_indices[-1] + 1) if outside_body_indices else (hdr_idx + 1)
                        existing_cols[key] = ParsedColumnBlock(
                            table_key=current_table_key,
                            col_name=o_name,
                            norm_name=o_name.lower(),
                            start_line=hdr_idx,
                            end_line=end_ln,
                            doc_comments=[],
                            header_lines=header_lines,
                            entries=outside_entries,
                            prop_indent_str=prop_indent_str,
                        )
                i = j
                continue

        i += 1

    return existing_cols, enclosing_outside_entries, enclosing_col_hdr_idx


def merge_column_entry_lists(
    head_entries: List[ColumnEntry],
    inc_entries: List[ColumnEntry],
    outside_entries: List[ColumnEntry],
    allow_outside_dupes_update: bool = False,
) -> Tuple[List[ColumnEntry], List[PropertyValueConflict], bool]:
    """
    Merges head_entries and inc_entries while preventing any duplicate flags, properties,
    changedProperty, or annotation entries (including against outside_entries).

    Returns (merged_entries_only_for_conflict_site, value_conflicts, has_blocking_id_conflict).
    """
    outside_map: Dict[Tuple[str, str], ColumnEntry] = {}
    for e in outside_entries:
        if e.key not in outside_map:
            outside_map[e.key] = e

    head_map: Dict[Tuple[str, str], ColumnEntry] = {}
    for e in head_entries:
        if e.key not in head_map:
            head_map[e.key] = e

    inc_map: Dict[Tuple[str, str], ColumnEntry] = {}
    for e in inc_entries:
        if e.key not in inc_map:
            inc_map[e.key] = e

    # 1. Check if lineageTag / logicalId still conflicts (requires Option 1 first)
    for id_k in ALL_ID_KEYS:
        k = ("prop", id_k)
        vals = {m[k].value for m in (head_map, inc_map, outside_map) if k in m}
        if len(vals) > 1:
            return [], [], True

    # 2. Detect single-valued property or annotation value conflicts
    value_conflicts: List[PropertyValueConflict] = []
    seen_ordered: Set[Tuple[str, str]] = set()
    all_keys_ordered: List[Tuple[str, str]] = []
    for e in head_entries + inc_entries:
        if e.key not in seen_ordered:
            seen_ordered.add(e.key)
            all_keys_ordered.append(e.key)

    for k in all_keys_ordered:
        h_e = head_map.get(k)
        i_e = inc_map.get(k)
        o_e = outside_map.get(k)

        if h_e and i_e and h_e.value != i_e.value and h_e.kind in ("prop", "multi"):
            value_conflicts.append(PropertyValueConflict(key=k, label=h_e.raw_key, head_entry=h_e, inc_entry=i_e))
        elif o_e and h_e and o_e.value != h_e.value and h_e.kind in ("prop", "multi"):
            value_conflicts.append(PropertyValueConflict(key=k, label=h_e.raw_key, head_entry=o_e, inc_entry=h_e))
        elif o_e and i_e and o_e.value != i_e.value and i_e.kind in ("prop", "multi"):
            value_conflicts.append(PropertyValueConflict(key=k, label=i_e.raw_key, head_entry=o_e, inc_entry=i_e))

    # 3. Merge main entries (flags/props/comments/other) preserving relative order, then metadata entries
    seen: Set[Tuple[str, str]] = set() if allow_outside_dupes_update else {e.key for e in outside_entries}

    main_entries: List[ColumnEntry] = []
    meta_entries: List[ColumnEntry] = []
    meta_kinds = {"multi"}

    # Deduplicate head_entries preserving order
    head_main: List[ColumnEntry] = []
    head_meta: List[ColumnEntry] = []
    for e in head_entries:
        if e.key in seen:
            continue
        seen.add(e.key)
        if e.kind in meta_kinds:
            head_meta.append(e)
        else:
            head_main.append(e)

    # Walk inc_entries and insert new main entries near their predecessor in main_entries
    main_entries = list(head_main)
    last_anchor_idx = -1
    for idx_i, e in enumerate(inc_entries):
        if e.kind in meta_kinds:
            if e.key not in seen:
                seen.add(e.key)
                meta_entries.append(e)
            continue

        if e.key in seen:
            # Update anchor index if this entry exists in main_entries
            for pos_m, me in enumerate(main_entries):
                if me.key == e.key:
                    last_anchor_idx = pos_m
                    break
            continue

        seen.add(e.key)
        insert_pos = last_anchor_idx + 1 if last_anchor_idx >= 0 else 0
        # If there are following keys in inc_entries that match later in main_entries, place before first matching follower
        if last_anchor_idx < 0:
            for nxt_e in inc_entries[idx_i + 1 :]:
                found_nxt = next((pm for pm, me in enumerate(main_entries) if me.key == nxt_e.key), None)
                if found_nxt is not None:
                    insert_pos = found_nxt
                    break
            else:
                insert_pos = len(main_entries)
        main_entries.insert(insert_pos, e)
        last_anchor_idx = insert_pos

    # Combine head_meta + new meta_entries
    all_meta = head_meta + meta_entries
    return main_entries + all_meta, value_conflicts, False


def render_column_entries_lines(entries: List[ColumnEntry], eol: str, add_leading_blank_before_meta: bool = True) -> List[str]:
    """Renders ColumnEntry list back to lines, placing blank lines cleanly around metadata entries."""
    out: List[str] = []
    prev_was_meta = False
    for idx, e in enumerate(entries):
        is_meta = e.kind == "multi"
        if is_meta and (add_leading_blank_before_meta or prev_was_meta) and out and out[-1].strip():
            out.append(eol)
        out.extend(e.lines)
        prev_was_meta = is_meta
    return out


def render_column_block(col: ParsedColumnBlock, eol: str) -> List[str]:
    out: List[str] = []
    out.extend(col.doc_comments)
    out.extend(col.header_lines)
    out.extend(render_column_entries_lines(col.entries, eol, add_leading_blank_before_meta=True))
    return out


def merge_two_column_blocks(
    head_col: ParsedColumnBlock,
    inc_col: ParsedColumnBlock,
) -> Tuple[Optional[ParsedColumnBlock], List[PropertyValueConflict], bool]:
    """Merges two ParsedColumnBlock instances with the same norm_name."""
    value_conflicts: List[PropertyValueConflict] = []

    h_hdr_norm = [l.rstrip(" \t\r\n") for l in head_col.header_lines]
    i_hdr_norm = [l.rstrip(" \t\r\n") for l in inc_col.header_lines]
    if h_hdr_norm != i_hdr_norm:
        value_conflicts.append(
            PropertyValueConflict(
                key=("header", head_col.norm_name),
                label=f"column '{head_col.col_name}' header/expression",
                head_entry=None,
                inc_entry=None,
                head_lines=head_col.header_lines,
                inc_lines=inc_col.header_lines,
                is_header_conflict=True,
            )
        )

    merged_entries, entry_conflicts, has_id_conflict = merge_column_entry_lists(
        head_col.entries, inc_col.entries, []
    )
    if has_id_conflict:
        return None, [], True

    value_conflicts.extend(entry_conflicts)

    # Deduplicate doc comments
    seen_comments: Set[str] = set()
    merged_comments: List[str] = []
    for c_line in head_col.doc_comments + inc_col.doc_comments:
        cn = c_line.strip()
        if cn not in seen_comments:
            seen_comments.add(cn)
            merged_comments.append(c_line)

    merged_col = ParsedColumnBlock(
        table_key=head_col.table_key,
        col_name=head_col.col_name,
        norm_name=head_col.norm_name,
        start_line=head_col.start_line,
        end_line=head_col.end_line,
        doc_comments=merged_comments,
        header_lines=list(head_col.header_lines),
        entries=merged_entries,
        prop_indent_str=head_col.prop_indent_str,
    )
    return merged_col, value_conflicts, False


def resolve_value_conflicts_interactive(
    col_label: str,
    merged_col: Optional[ParsedColumnBlock],
    merged_entries: List[ColumnEntry],
    value_conflicts: List[PropertyValueConflict],
    preset_accept: Optional[str],
) -> Optional[Tuple[Optional[ParsedColumnBlock], List[ColumnEntry]]]:
    """
    Prompts user for any conflicting single-valued property (e.g., formatString: A vs formatString: B)
    so we never emit duplicate property keys. Returns None if user skips.
    """
    if not value_conflicts:
        return merged_col, merged_entries

    entry_map = {e.key: e for e in merged_entries}
    for vc in value_conflicts:
        if preset_accept in ("incoming", "outgoing"):
            pick = preset_accept
        else:
            print(f"  {CLR_YELLOW}[PROPERTY VALUE CONFLICT]{CLR_RESET} {col_label} -> '{vc.label}' has different values:")
            if vc.is_header_conflict:
                print(f"    1 (Incoming): {''.join(vc.inc_lines or []).strip()}")
                print(f"    2 (Outgoing): {''.join(vc.head_lines or []).strip()}")
            else:
                print(f"    1 (Incoming): {vc.inc_entry.value if vc.inc_entry else ''}")
                print(f"    2 (Outgoing): {vc.head_entry.value if vc.head_entry else ''}")
            while True:
                ans = input("  Choose value to keep (1 = Incoming, 2 = Outgoing, s = Skip this conflict block): ").strip().lower()
                if ans == "1":
                    pick = "incoming"
                    break
                if ans == "2":
                    pick = "outgoing"
                    break
                if ans in ("s", "skip"):
                    return None
                print("  Invalid choice. Enter 1, 2, or s.")

        if vc.is_header_conflict and merged_col is not None:
            merged_col.header_lines = list(vc.inc_lines if pick == "incoming" else vc.head_lines)  # type: ignore[arg-type]
        elif not vc.is_header_conflict:
            chosen = vc.inc_entry if pick == "incoming" else vc.head_entry
            if chosen is not None:
                replaced = False
                for idx, e in enumerate(merged_entries):
                    if e.key == vc.key:
                        merged_entries[idx] = chosen
                        replaced = True
                        break
                if not replaced and vc.key not in entry_map:
                    merged_entries.append(chosen)

    if merged_col is not None:
        merged_col.entries = merged_entries
    return merged_col, merged_entries


def apply_range_replacements(
    lines: List[str], replacements: Dict[Tuple[int, int], List[str]], eol: str
) -> List[str]:
    """Applies non-overlapping (start, end) line-range replacements cleanly."""
    if not replacements:
        return lines

    sorted_ranges = sorted(replacements.keys())
    out: List[str] = []
    cursor = 0
    for start, end in sorted_ranges:
        if start > cursor:
            out.extend(lines[cursor:start])
        rep = replacements[(start, end)]
        out.extend(rep)
        cursor = end
    if cursor < len(lines):
        out.extend(lines[cursor:])

    # Collapse 3+ consecutive blank lines down to 1 blank line
    cleaned: List[str] = []
    blank_run = 0
    for l in out:
        if not l.strip():
            blank_run += 1
            if blank_run <= 1:
                cleaned.append(eol if l.endswith("\n") else l)
        else:
            blank_run = 0
            cleaned.append(l)
    return cleaned


def process_merge_columns(
    target_files: List[Path],
    dry_run: bool,
    preset_accept: Optional[str],
    auto_merge_all: bool,
    stats: Stats,
) -> None:
    """
    Option 2: Merges additions (like isHidden, formatString, annotation, changedProperty, etc.)
    STRICTLY for TMDL column conflicts once LineageTags are synced, preventing all duplicate
    properties and duplicate column definitions.
    """
    auto_yes = auto_merge_all
    quit_requested = False

    print("\n" + CLR_CYAN + "=" * 80 + CLR_RESET)
    print(f"{CLR_BOLD}  PBIP TMDL Column Addition Merger (Option 2 — Columns Only, Zero Duplicates){CLR_RESET}")
    if dry_run:
        print(f"  {CLR_YELLOW}[DRY-RUN MODE] No files will be modified.{CLR_RESET}")
    print(CLR_CYAN + "=" * 80 + CLR_RESET)

    tmdl_files = [f for f in target_files if f.suffix.lower() == ".tmdl"]
    total_files = len(tmdl_files)

    for f_idx, file_path in enumerate(tmdl_files, 1):
        if quit_requested:
            break

        try:
            with open(file_path, "rb") as f:
                chunk = f.read(8192)
                if b"\x00" in chunk:
                    stats.files_skipped_binary += 1
                    continue
                f.seek(0)
                raw_bytes = f.read()
        except Exception:
            stats.files_skipped_binary += 1
            continue

        has_bom = raw_bytes.startswith(b"\xef\xbb\xbf")
        try:
            content = (raw_bytes[3:] if has_bom else raw_bytes).decode("utf-8")
        except UnicodeDecodeError:
            stats.files_skipped_binary += 1
            continue

        stats.files_scanned += 1
        if "<<<<<<<" not in content:
            continue

        lines = content.splitlines(keepends=True)
        eol = detect_file_eol(lines)
        conflicts, _ = parse_tmdl_blocks_and_existing_objects(lines)
        if not conflicts:
            continue

        stats.files_with_conflicts += 1
        existing_cols, enclosing_outside_entries, enclosing_col_hdr_idx = collect_existing_tmdl_columns(lines, conflicts)

        replacements: Dict[Tuple[int, int], List[str]] = {}
        existing_col_updates: Dict[Tuple[Tuple[str, str], str], ParsedColumnBlock] = {}
        emitted_blocks_by_range: Dict[Tuple[int, int], List[ParsedColumnBlock]] = {}
        emitted_col_owner: Dict[Tuple[Tuple[str, str], str], Tuple[Tuple[int, int], int]] = {}
        enclosing_seen_entries: Dict[int, List[ColumnEntry]] = {}
        file_modified = False

        print(f"\n{CLR_BOLD}File [{f_idx}/{total_files}]: {file_path}{CLR_RESET}")

        for c_idx_0, conflict in enumerate(conflicts):
            if quit_requested:
                break
            c_idx = c_idx_0 + 1

            enclosing_is_column = (
                bool(conflict.enclosing_stack) and conflict.enclosing_stack[-1][1] == "column"
            )
            table_key = next(
                (("table", item[2]) for item in conflict.enclosing_stack if item[1] == "table"),
                ("file", "root"),
            )

            # Determine if this conflict block is Type 1 (inside enclosing column) or Type 2 (whole column blocks)
            has_obj_hdr_inside = any(
                TMDL_OBJECT_PATTERN.match(lines[li])
                for li in (conflict.head_indices + conflict.inc_indices)
            )

            if enclosing_is_column and not has_obj_hdr_inside:
                # TYPE 1: Property/flag conflict inside an enclosing column
                col_disp = conflict.enclosing_stack[-1][3]
                hdr_id = enclosing_col_hdr_idx.get(c_idx_0, -1)
                base_outside = enclosing_outside_entries.get(c_idx_0, [])
                prior_merged = enclosing_seen_entries.get(hdr_id, []) if hdr_id >= 0 else []
                outside_entries = base_outside + prior_merged
                head_entries, _ = parse_column_entries(lines, conflict.head_indices)
                inc_entries, _ = parse_column_entries(lines, conflict.inc_indices)

                merged_entries, val_conflicts, has_id_conflict = merge_column_entry_lists(
                    head_entries, inc_entries, outside_entries
                )

                stats.col_conflicts_found += 1
                if has_id_conflict:
                    stats.col_conflicts_skipped += 1
                    print(
                        f"  {CLR_RED}[SKIPPED]{CLR_RESET} Conflict {c_idx}/{len(conflicts)} inside column '{col_disp}' "
                        f"(lines {conflict.start_line + 1}-{conflict.end_line + 1}): "
                        f"LineageTag/LogicalId still differs — run Option 1 first."
                    )
                    continue

                rendered = render_column_entries_lines(
                    merged_entries, eol, add_leading_blank_before_meta=bool(outside_entries)
                )

                print(
                    f"\n  {CLR_BOLD}Column Conflict {c_idx}/{len(conflicts)}{CLR_RESET}: "
                    f"inside column '{col_disp}' (lines {conflict.start_line + 1}-{conflict.end_line + 1})"
                )
                print(f"    {CLR_CYAN}Outgoing [{conflict.head_ref}]:{CLR_RESET}")
                for li in conflict.head_indices:
                    print(f"      {CLR_RED}{lines[li].rstrip()}{CLR_RESET}")
                print(f"    {CLR_CYAN}Incoming [{conflict.incoming_ref}]:{CLR_RESET}")
                for li in conflict.inc_indices:
                    print(f"      {CLR_GREEN}{lines[li].rstrip()}{CLR_RESET}")
                print(f"    {CLR_CYAN}Merged Preview (deduplicated):{CLR_RESET}")
                if rendered:
                    for rl in rendered:
                        print(f"      {CLR_YELLOW}{rl.rstrip()}{CLR_RESET}")
                else:
                    print(f"      {CLR_DIM}(all entries already present in column '{col_disp}' — markers will be cleanly removed){CLR_RESET}")

                if dry_run:
                    continue

                res = resolve_value_conflicts_interactive(
                    f"column '{col_disp}'", None, merged_entries, val_conflicts, preset_accept
                )
                if res is None:
                    stats.col_conflicts_skipped += 1
                    print(f"  {CLR_YELLOW}Skipped.{CLR_RESET}")
                    continue
                _, merged_entries = res

                # If any value conflict involved an outside entry and user picked the new value,
                # update that outside entry in-place and keep it out of merged_entries to avoid duplicates.
                outside_by_key = {e.key: e for e in outside_entries}
                for vc in val_conflicts:
                    if vc.key in outside_by_key:
                        oe = outside_by_key[vc.key]
                        chosen_entry = next((e for e in merged_entries if e.key == vc.key), None)
                        if chosen_entry is not None and oe.line_indices:
                            replacements[(oe.line_indices[0], oe.line_indices[-1] + 1)] = list(chosen_entry.lines)
                            merged_entries = [e for e in merged_entries if e.key != vc.key]

                if not auto_yes:
                    while True:
                        ans = input("  Merge & resolve this column conflict? (y = Yes, ya = Yes to ALL, s = Skip, q = Save & quit): ").strip().lower()
                        if ans in ("y", "1", "yes"):
                            break
                        if ans in ("ya", "a", "all"):
                            auto_yes = True
                            break
                        if ans in ("s", "skip"):
                            stats.col_conflicts_skipped += 1
                            merged_entries = None  # type: ignore[assignment]
                            break
                        if ans in ("q", "quit"):
                            quit_requested = True
                            stats.col_conflicts_skipped += 1
                            merged_entries = None  # type: ignore[assignment]
                            break
                        print("  Invalid choice. Enter y, ya, s, or q.")

                if merged_entries is None:
                    continue

                rendered = render_column_entries_lines(
                    merged_entries, eol, add_leading_blank_before_meta=bool(outside_entries)
                )
                replacements[(conflict.start_line, conflict.end_line + 1)] = rendered
                if hdr_id >= 0:
                    enclosing_seen_entries.setdefault(hdr_id, []).extend(merged_entries)
                stats.col_conflicts_merged += 1
                file_modified = True
                print(f"  {CLR_GREEN}[MERGED]{CLR_RESET} Resolved column '{col_disp}' conflict.")

            else:
                # TYPE 2: Whole column block(s) inside conflict markers
                head_pure, head_cols = parse_columns_from_slice(lines, conflict.head_indices, table_key)
                inc_pure, inc_cols = parse_columns_from_slice(lines, conflict.inc_indices, table_key)

                if not head_pure or not inc_pure or (not head_cols and not inc_cols):
                    stats.blocks_untouched_other += 1
                    print(
                        f"  {CLR_DIM}[SKIPPED - Non-column object]{CLR_RESET} Conflict {c_idx}/{len(conflicts)} "
                        f"(lines {conflict.start_line + 1}-{conflict.end_line + 1}) stays untouched."
                    )
                    continue

                stats.col_conflicts_found += 1

                # Merge columns by norm_name across HEAD and Incoming (preventing duplicates)
                merged_by_name: Dict[str, ParsedColumnBlock] = {}
                ordered_names: List[str] = []
                all_val_conflicts: List[Tuple[str, List[PropertyValueConflict]]] = []
                blocked_by_id = False

                for col in head_cols:
                    if col.norm_name not in merged_by_name:
                        merged_by_name[col.norm_name] = col
                        ordered_names.append(col.norm_name)
                    else:
                        mc, vc, id_err = merge_two_column_blocks(merged_by_name[col.norm_name], col)
                        if id_err or mc is None:
                            blocked_by_id = True
                            break
                        merged_by_name[col.norm_name] = mc
                        if vc:
                            all_val_conflicts.append((col.norm_name, vc))

                if not blocked_by_id:
                    for col in inc_cols:
                        if col.norm_name not in merged_by_name:
                            merged_by_name[col.norm_name] = col
                            ordered_names.append(col.norm_name)
                        else:
                            mc, vc, id_err = merge_two_column_blocks(merged_by_name[col.norm_name], col)
                            if id_err or mc is None:
                                blocked_by_id = True
                                break
                            merged_by_name[col.norm_name] = mc
                            if vc:
                                all_val_conflicts.append((col.norm_name, vc))

                # Also check against existing columns outside conflicts AND columns already emitted by earlier conflicts in the same table.tmdl
                existing_merges: List[Tuple[str, ParsedColumnBlock, ParsedColumnBlock]] = []
                earlier_conflict_merges: List[Tuple[str, Tuple[int, int], int, ParsedColumnBlock]] = []
                if not blocked_by_id:
                    for cname in ordered_names:
                        ext_key = (table_key, cname)
                        ext_col = existing_col_updates.get(ext_key) or existing_cols.get(ext_key)
                        if ext_col is not None:
                            mc, vc, id_err = merge_two_column_blocks(ext_col, merged_by_name[cname])
                            if id_err or mc is None:
                                blocked_by_id = True
                                break
                            existing_merges.append((cname, ext_col, mc))
                            if vc:
                                all_val_conflicts.append((cname, vc))
                        elif ext_key in emitted_col_owner:
                            prev_range, prev_pos = emitted_col_owner[ext_key]
                            prev_col = emitted_blocks_by_range[prev_range][prev_pos]
                            mc, vc, id_err = merge_two_column_blocks(prev_col, merged_by_name[cname])
                            if id_err or mc is None:
                                blocked_by_id = True
                                break
                            earlier_conflict_merges.append((cname, prev_range, prev_pos, mc))
                            if vc:
                                all_val_conflicts.append((cname, vc))

                if blocked_by_id:
                    stats.col_conflicts_skipped += 1
                    print(
                        f"  {CLR_RED}[SKIPPED]{CLR_RESET} Conflict {c_idx}/{len(conflicts)} "
                        f"(lines {conflict.start_line + 1}-{conflict.end_line + 1}): "
                        f"LineageTag/LogicalId still differs — run Option 1 first."
                    )
                    continue

                col_names_str = ", ".join(merged_by_name[n].col_name for n in ordered_names)
                print(
                    f"\n  {CLR_BOLD}Column Conflict {c_idx}/{len(conflicts)}{CLR_RESET}: "
                    f"[{col_names_str}] (lines {conflict.start_line + 1}-{conflict.end_line + 1})"
                )
                for cname, _, _ in existing_merges:
                    print(
                        f"    {CLR_YELLOW}[DEDUP WITH EXISTING]{CLR_RESET} Column '{merged_by_name[cname].col_name}' "
                        f"already exists in {file_path.name} — will merge additions into existing column."
                    )
                for cname, _, _, _ in earlier_conflict_merges:
                    print(
                        f"    {CLR_YELLOW}[DEDUP ACROSS CONFLICTS]{CLR_RESET} Column '{merged_by_name[cname].col_name}' "
                        f"appeared in an earlier conflict block — will merge additions from both sides into one column."
                    )

                if dry_run:
                    continue

                # Resolve any property-level value conflicts before confirming
                vc_by_name: Dict[str, List[PropertyValueConflict]] = {}
                for cname, vc_list in all_val_conflicts:
                    vc_by_name.setdefault(cname, []).extend(vc_list)

                skipped_block = False
                for cname, vc_list in vc_by_name.items():
                    target_col = next(
                        (mc for n2, _, mc in existing_merges if n2 == cname),
                        next(
                            (mc for n2, _, _, mc in earlier_conflict_merges if n2 == cname),
                            merged_by_name[cname],
                        ),
                    )
                    res = resolve_value_conflicts_interactive(
                        f"column '{target_col.col_name}'", target_col, target_col.entries, vc_list, preset_accept
                    )
                    if res is None:
                        skipped_block = True
                        break
                    updated_col, _ = res
                    if updated_col is not None:
                        merged_by_name[cname] = updated_col
                        for idx_em, (n2, ext_c, _) in enumerate(existing_merges):
                            if n2 == cname:
                                existing_merges[idx_em] = (n2, ext_c, updated_col)
                        for idx_ec, (n2, pr, pp, _) in enumerate(earlier_conflict_merges):
                            if n2 == cname:
                                earlier_conflict_merges[idx_ec] = (n2, pr, pp, updated_col)

                if skipped_block:
                    stats.col_conflicts_skipped += 1
                    print(f"  {CLR_YELLOW}Skipped.{CLR_RESET}")
                    continue

                if not auto_yes:
                    while True:
                        ans = input("  Merge & resolve this column conflict? (y = Yes, ya = Yes to ALL, s = Skip, q = Save & quit): ").strip().lower()
                        if ans in ("y", "1", "yes"):
                            break
                        if ans in ("ya", "a", "all"):
                            auto_yes = True
                            break
                        if ans in ("s", "skip"):
                            skipped_block = True
                            stats.col_conflicts_skipped += 1
                            break
                        if ans in ("q", "quit"):
                            quit_requested = True
                            skipped_block = True
                            stats.col_conflicts_skipped += 1
                            break
                        print("  Invalid choice. Enter y, ya, s, or q.")

                if skipped_block:
                    continue

                # Apply existing column updates, earlier conflict merges, and emit remaining columns
                merged_into_prior = {cname for cname, _, _ in existing_merges} | {
                    cname for cname, _, _, _ in earlier_conflict_merges
                }
                for cname, ext_col, updated_ext_col in existing_merges:
                    ext_key = (table_key, cname)
                    existing_col_updates[ext_key] = updated_ext_col
                    replacements[(ext_col.start_line, ext_col.end_line)] = render_column_block(updated_ext_col, eol)

                touched_prev_ranges: Set[Tuple[int, int]] = set()
                for cname, prev_range, prev_pos, updated_prev_col in earlier_conflict_merges:
                    emitted_blocks_by_range[prev_range][prev_pos] = updated_prev_col
                    touched_prev_ranges.add(prev_range)

                for prev_range in touched_prev_ranges:
                    re_rendered: List[str] = []
                    for blk in emitted_blocks_by_range[prev_range]:
                        if re_rendered:
                            re_rendered.append(eol)
                        re_rendered.extend(render_column_block(blk, eol))
                    replacements[prev_range] = re_rendered

                cur_range = (conflict.start_line, conflict.end_line + 1)
                emitted_list: List[ParsedColumnBlock] = []
                emitted_lines: List[str] = []
                for cname in ordered_names:
                    if cname in merged_into_prior:
                        continue
                    col_obj = merged_by_name[cname]
                    emitted_col_owner[(table_key, cname)] = (cur_range, len(emitted_list))
                    emitted_list.append(col_obj)
                    if emitted_lines:
                        emitted_lines.append(eol)
                    emitted_lines.extend(render_column_block(col_obj, eol))

                emitted_blocks_by_range[cur_range] = emitted_list
                replacements[cur_range] = emitted_lines
                stats.col_conflicts_merged += 1
                file_modified = True
                print(f"  {CLR_GREEN}[MERGED]{CLR_RESET} Resolved TMDL column conflict for [{col_names_str}].")

        if file_modified and not dry_run:
            final_lines = apply_range_replacements(lines, replacements, eol)
            encoded = "".join(final_lines).encode("utf-8")
            if has_bom:
                encoded = b"\xef\xbb\xbf" + encoded
            with open(file_path, "wb") as f:
                f.write(encoded)
            stats.files_modified += 1
            print(f"  {CLR_GREEN}[SAVED]{CLR_RESET} {file_path}")


def detect_file_eol(lines: List[str]) -> str:
    for l in lines:
        if l.endswith("\r\n"):
            return "\r\n"
    return "\n"


def parse_column_entries(
    lines: List[str],
    indices: List[int],
    prop_indent: Optional[int] = None,
) -> Tuple[List[ColumnEntry], str]:
    """
    Parses a slice of lines inside a TMDL column body into logical ColumnEntry items
    (flags, single-valued properties, changedProperty, annotation, extendedProperty, variation, comments).
    Returns (entries, detected_prop_indent_str).
    """
    if not indices:
        return [], "\t\t"

    # Determine property indentation level
    detected_indent_str = "\t\t"
    if prop_indent is None:
        min_ind = None
        for idx in indices:
            s = lines[idx].strip()
            if not s:
                continue
            ws = lines[idx][: len(lines[idx]) - len(lines[idx].lstrip())]
            ind = get_indent_level(ws)
            if min_ind is None or ind < min_ind:
                min_ind = ind
                detected_indent_str = ws
        prop_indent = min_ind if min_ind is not None else 8
    else:
        for idx in indices:
            s = lines[idx].strip()
            if s:
                ws = lines[idx][: len(lines[idx]) - len(lines[idx].lstrip())]
                if get_indent_level(ws) == prop_indent:
                    detected_indent_str = ws
                    break

    groups: List[Tuple[List[str], List[int]]] = []
    current_group: List[str] = []
    current_idxs: List[int] = []
    in_fence = False

    for pos, idx in enumerate(indices):
        line = lines[idx]
        stripped = line.strip()

        if stripped.startswith("```"):
            in_fence = not in_fence
            current_group.append(line)
            current_idxs.append(idx)
            continue

        if in_fence:
            current_group.append(line)
            current_idxs.append(idx)
            continue

        if not stripped:
            # Keep blank line inside current_group only if followed by a deeper-indented continuation
            if current_group:
                has_deeper_next = False
                for nxt_idx in indices[pos + 1 :]:
                    ns = lines[nxt_idx].strip()
                    if ns:
                        n_ws = lines[nxt_idx][: len(lines[nxt_idx]) - len(lines[nxt_idx].lstrip())]
                        if get_indent_level(n_ws) > prop_indent:
                            has_deeper_next = True
                        break
                if has_deeper_next:
                    current_group.append(line)
                    current_idxs.append(idx)
                else:
                    groups.append((current_group, current_idxs))
                    current_group = []
                    current_idxs = []
            continue

        ws = line[: len(line) - len(line.lstrip())]
        ind = get_indent_level(ws)
        if ind <= prop_indent:
            if current_group:
                groups.append((current_group, current_idxs))
            current_group = [line]
            current_idxs = [idx]
        else:
            current_group.append(line)
            current_idxs.append(idx)

    if current_group:
        groups.append((current_group, current_idxs))

    entries: List[ColumnEntry] = []
    for grp, grp_idxs in groups:
        # Trim trailing blank lines inside group
        while grp and not grp[-1].strip():
            grp.pop()
            grp_idxs.pop()
        if not grp:
            continue

        first = grp[0].strip()
        norm_full = "\n".join(l.rstrip(" \t\r\n") for l in grp)

        if first.startswith("///"):
            entries.append(
                ColumnEntry(
                    key=("comment", first),
                    kind="comment",
                    raw_key="///",
                    value=first,
                    lines=grp,
                    line_indices=grp_idxs,
                )
            )
            continue

        m_changed = re.match(r"^changedProperty\s*=\s*(.+)$", first, re.IGNORECASE)
        if m_changed:
            prop_name = m_changed.group(1).strip()
            entries.append(
                ColumnEntry(
                    key=("changedproperty", prop_name.lower()),
                    kind="multi",
                    raw_key=f"changedProperty = {prop_name}",
                    value=norm_full,
                    lines=grp,
                    line_indices=grp_idxs,
                )
            )
            continue

        m_annot = re.match(r"^annotation\s+([^=\s]+)(?:\s*=\s*(.*))?$", first, re.IGNORECASE)
        if m_annot:
            a_name = m_annot.group(1).strip().strip("'\"")
            entries.append(
                ColumnEntry(
                    key=("annotation", a_name.lower()),
                    kind="multi",
                    raw_key=f"annotation {a_name}",
                    value=norm_full,
                    lines=grp,
                    line_indices=grp_idxs,
                )
            )
            continue

        m_ext = re.match(r"^extendedProperty\s+([^=\s]+)(?:\s*=\s*(.*))?$", first, re.IGNORECASE)
        if m_ext:
            e_name = m_ext.group(1).strip().strip("'\"")
            entries.append(
                ColumnEntry(
                    key=("extendedproperty", e_name.lower()),
                    kind="multi",
                    raw_key=f"extendedProperty {e_name}",
                    value=norm_full,
                    lines=grp,
                    line_indices=grp_idxs,
                )
            )
            continue

        m_var = re.match(r"^variation\s+(.+)$", first, re.IGNORECASE)
        if m_var:
            v_name = extract_tmdl_object_name(m_var.group(1))
            entries.append(
                ColumnEntry(
                    key=("variation", v_name.lower()),
                    kind="multi",
                    raw_key=f"variation {v_name}",
                    value=norm_full,
                    lines=grp,
                    line_indices=grp_idxs,
                )
            )
            continue

        m_colon = re.match(r"^([A-Za-z_][A-Za-z0-9_]*)\s*:\s*(.*)$", first)
        if m_colon:
            k_raw = m_colon.group(1)
            v_raw = m_colon.group(2).strip()
            val_norm = v_raw if len(grp) == 1 else norm_full
            entries.append(
                ColumnEntry(
                    key=("prop", k_raw.lower()),
                    kind="prop",
                    raw_key=k_raw,
                    value=val_norm,
                    lines=grp,
                    line_indices=grp_idxs,
                )
            )
            continue

        m_eq = re.match(r"^([A-Za-z_][A-Za-z0-9_]*)\s*=\s*(.*)$", first)
        if m_eq:
            k_raw = m_eq.group(1)
            entries.append(
                ColumnEntry(
                    key=("prop", k_raw.lower()),
                    kind="prop",
                    raw_key=k_raw,
                    value=norm_full,
                    lines=grp,
                    line_indices=grp_idxs,
                )
            )
            continue

        if re.match(r"^[A-Za-z_][A-Za-z0-9_]*$", first):
            entries.append(
                ColumnEntry(
                    key=("flag", first.lower()),
                    kind="flag",
                    raw_key=first,
                    value=first.lower(),
                    lines=grp,
                    line_indices=grp_idxs,
                )
            )
            continue

        entries.append(
            ColumnEntry(
                key=("other", norm_full),
                kind="other",
                raw_key=first,
                value=norm_full,
                lines=grp,
                line_indices=grp_idxs,
            )
        )

    return entries, detected_indent_str


def parse_columns_from_slice(
    lines: List[str],
    indices: List[int],
    table_key: Tuple[str, str],
) -> Tuple[bool, List[ParsedColumnBlock]]:
    """
    Parses a slice (e.g. HEAD or Incoming inside a conflict block) expecting ONLY TMDL column blocks.
    Returns (is_pure_columns, list_of_ParsedColumnBlock).
    If any non-column TMDL object is encountered, returns (False, []).
    """
    columns: List[ParsedColumnBlock] = []
    pos = 0
    n = len(indices)

    while pos < n:
        idx = indices[pos]
        line = lines[idx]
        stripped = line.strip()

        if not stripped:
            pos += 1
            continue

        doc_comments: List[str] = []
        block_start = idx
        while pos < n and lines[indices[pos]].strip().startswith("///"):
            doc_comments.append(lines[indices[pos]])
            pos += 1

        while pos < n and not lines[indices[pos]].strip():
            pos += 1

        if pos >= n:
            # Trailing comments only — not a column block
            if doc_comments:
                return False, []
            break

        hdr_idx = indices[pos]
        hdr_line = lines[hdr_idx]
        m_obj = TMDL_OBJECT_PATTERN.match(hdr_line)
        if not m_obj or m_obj.group("type").lower() != "column":
            return False, []

        col_indent = get_indent_level(hdr_line[: len(hdr_line) - len(hdr_line.lstrip())])
        col_name = extract_tmdl_object_name(m_obj.group("header") or "")
        norm_name = col_name.lower()

        pos += 1
        body_indices: List[int] = []
        in_fence = False
        while pos < n:
            cur_idx = indices[pos]
            cur_line = lines[cur_idx]
            cur_stripped = cur_line.strip()

            if cur_stripped.startswith("```"):
                in_fence = not in_fence
                body_indices.append(cur_idx)
                pos += 1
                continue

            if not in_fence and cur_stripped:
                cur_ind = get_indent_level(cur_line[: len(cur_line) - len(cur_line.lstrip())])
                if cur_ind <= col_indent:
                    break
            body_indices.append(cur_idx)
            pos += 1

        # Trim trailing blank lines from body_indices
        while body_indices and not lines[body_indices[-1]].strip():
            body_indices.pop()

        # Separate DAX expression continuation lines (before first property/flag at property indent)
        header_lines = [hdr_line]
        prop_start_pos = 0
        if "=" in (m_obj.group("header") or ""):
            # For calculated columns, lines at deepest indent immediately after '=' before property lines are DAX
            # Specifically, determine property indent from first prop/flag/annotation/changedProperty line
            found_prop_indent: Optional[int] = None
            for b_pos, b_idx in enumerate(body_indices):
                bs = lines[b_idx].strip()
                if not bs or bs.startswith("///"):
                    continue
                if (
                    re.match(r"^(?:[A-Za-z_][A-Za-z0-9_]*\s*:|changedProperty\s*=|annotation\s+|extendedProperty\s+|variation\s+|isHidden\b|isKey\b|isNullable\b|isNameInferred\b|isDataTypeInferred\b|isAvailableInMdx\b|isDefaultLabel\b|isDefaultImage\b|isUnique\b|keepUniqueRows\b)", bs, re.IGNORECASE)
                ):
                    b_ws = lines[b_idx][: len(lines[b_idx]) - len(lines[b_idx].lstrip())]
                    found_prop_indent = get_indent_level(b_ws)
                    prop_start_pos = b_pos
                    break
            else:
                prop_start_pos = len(body_indices)

            for k in range(prop_start_pos):
                header_lines.append(body_indices[k])
            prop_indices = body_indices[prop_start_pos:]
            entries, prop_indent_str = parse_column_entries(lines, prop_indices, found_prop_indent)
        else:
            entries, prop_indent_str = parse_column_entries(lines, body_indices, None)

        end_line = (body_indices[-1] + 1) if body_indices else (hdr_idx + 1)
        columns.append(
            ParsedColumnBlock(
                table_key=table_key,
                col_name=col_name,
                norm_name=norm_name,
                start_line=block_start,
                end_line=end_line,
                doc_comments=doc_comments,
                header_lines=header_lines,
                entries=entries,
                prop_indent_str=prop_indent_str,
            )
        )

    return True, columns


def collect_existing_tmdl_columns(
    lines: List[str], conflicts: List[ConflictBlock]
) -> Tuple[
    Dict[Tuple[Tuple[str, str], str], ParsedColumnBlock],
    Dict[int, List[ColumnEntry]],
    Dict[int, int],
]:
    """
    Scans lines OUTSIDE Git conflict blocks to extract:
    1. Existing non-conflicted column blocks keyed by (table_key, norm_col_name).
    2. For each conflict block whose enclosing object is a 'column', the column's outside entries
       (both above start_line and below end_line) to prevent any duplicate properties.
    3. Mapping from conflict index -> enclosing column header line index.
    """
    in_conflict_line: Set[int] = set()
    conflict_by_start: Dict[int, int] = {}
    for c_idx, c in enumerate(conflicts):
        conflict_by_start[c.start_line] = c_idx
        for li in range(c.start_line, c.end_line + 1):
            in_conflict_line.add(li)

    existing_cols: Dict[Tuple[Tuple[str, str], str], ParsedColumnBlock] = {}
    enclosing_outside_entries: Dict[int, List[ColumnEntry]] = {}
    enclosing_col_hdr_idx: Dict[int, int] = {}

    current_table_key: Tuple[str, str] = ("file", "root")
    current_table_indent = -1

    i = 0
    n = len(lines)
    in_fence = False

    while i < n:
        if i in in_conflict_line:
            i += 1
            continue

        line = lines[i]
        stripped = line.strip()

        if stripped.startswith("```"):
            in_fence = not in_fence
            i += 1
            continue

        if in_fence or not stripped:
            i += 1
            continue

        ws = line[: len(line) - len(line.lstrip())]
        ind = get_indent_level(ws)

        if ind <= current_table_indent:
            current_table_key = ("file", "root")
            current_table_indent = -1

        m_obj = TMDL_OBJECT_PATTERN.match(line)
        if m_obj:
            o_type = m_obj.group("type").lower()
            o_name = extract_tmdl_object_name(m_obj.group("header") or "")
            if o_type == "table":
                current_table_key = ("table", o_name.lower())
                current_table_indent = ind
                i += 1
                continue

            if o_type == "column":
                col_indent = ind
                hdr_idx = i
                # Collect all lines belonging to this column (tracking any enclosed conflicts)
                j = i + 1
                outside_body_indices: List[int] = []
                enclosed_c_indices: List[int] = []
                col_fence = False
                while j < n:
                    if j in conflict_by_start:
                        c_idx = conflict_by_start[j]
                        c = conflicts[c_idx]
                        # Check if conflict stays indented inside this column
                        inner_lines = c.head_indices + c.inc_indices
                        has_outer_obj = any(
                            lines[li].strip()
                            and get_indent_level(lines[li][: len(lines[li]) - len(lines[li].lstrip())]) <= col_indent
                            for li in inner_lines
                        )
                        if has_outer_obj:
                            break
                        enclosed_c_indices.append(c_idx)
                        j = c.end_line + 1
                        continue

                    if j in in_conflict_line:
                        j += 1
                        continue

                    cline = lines[j]
                    cstrip = cline.strip()
                    if cstrip.startswith("```"):
                        col_fence = not col_fence
                        outside_body_indices.append(j)
                        j += 1
                        continue
                    if not col_fence and cstrip:
                        cind = get_indent_level(cline[: len(cline) - len(cline.lstrip())])
                        if cind <= col_indent:
                            break
                    outside_body_indices.append(j)
                    j += 1

                while outside_body_indices and not lines[outside_body_indices[-1]].strip():
                    outside_body_indices.pop()

                # Separate DAX expression header if calculated column
                header_lines = [lines[hdr_idx]]
                prop_indices = outside_body_indices
                found_prop_indent: Optional[int] = None
                if "=" in (m_obj.group("header") or ""):
                    prop_start = len(outside_body_indices)
                    for b_pos, b_idx in enumerate(outside_body_indices):
                        bs = lines[b_idx].strip()
                        if not bs or bs.startswith("///"):
                            continue
                        if re.match(
                            r"^(?:[A-Za-z_][A-Za-z0-9_]*\s*:|changedProperty\s*=|annotation\s+|extendedProperty\s+|variation\s+|isHidden\b|isKey\b|isNullable\b|isNameInferred\b|isDataTypeInferred\b|isAvailableInMdx\b|isDefaultLabel\b|isDefaultImage\b|isUnique\b|keepUniqueRows\b)",
                            bs,
                            re.IGNORECASE,
                        ):
                            b_ws = lines[b_idx][: len(lines[b_idx]) - len(lines[b_idx].lstrip())]
                            found_prop_indent = get_indent_level(b_ws)
                            prop_start = b_pos
                            break
                    for k in range(prop_start):
                        header_lines.append(outside_body_indices[k])
                    prop_indices = outside_body_indices[prop_start:]

                outside_entries, prop_indent_str = parse_column_entries(lines, prop_indices, found_prop_indent)

                if enclosed_c_indices:
                    for c_idx in enclosed_c_indices:
                        enclosing_outside_entries[c_idx] = outside_entries
                        enclosing_col_hdr_idx[c_idx] = hdr_idx
                else:
                    # Pure non-conflicted existing column
                    key = (current_table_key, o_name.lower())
                    if key not in existing_cols:
                        end_ln = (outside_body_indices[-1] + 1) if outside_body_indices else (hdr_idx + 1)
                        existing_cols[key] = ParsedColumnBlock(
                            table_key=current_table_key,
                            col_name=o_name,
                            norm_name=o_name.lower(),
                            start_line=hdr_idx,
                            end_line=end_ln,
                            doc_comments=[],
                            header_lines=header_lines,
                            entries=outside_entries,
                            prop_indent_str=prop_indent_str,
                        )
                i = j
                continue

        i += 1

    return existing_cols, enclosing_outside_entries, enclosing_col_hdr_idx


def merge_column_entry_lists(
    head_entries: List[ColumnEntry],
    inc_entries: List[ColumnEntry],
    outside_entries: List[ColumnEntry],
    allow_outside_dupes_update: bool = False,
) -> Tuple[List[ColumnEntry], List[PropertyValueConflict], bool]:
    """
    Merges head_entries and inc_entries while preventing any duplicate flags, properties,
    changedProperty, or annotation entries (including against outside_entries).

    Returns (merged_entries_only_for_conflict_site, value_conflicts, has_blocking_id_conflict).
    """
    outside_map: Dict[Tuple[str, str], ColumnEntry] = {}
    for e in outside_entries:
        if e.key not in outside_map:
            outside_map[e.key] = e

    head_map: Dict[Tuple[str, str], ColumnEntry] = {}
    for e in head_entries:
        if e.key not in head_map:
            head_map[e.key] = e

    inc_map: Dict[Tuple[str, str], ColumnEntry] = {}
    for e in inc_entries:
        if e.key not in inc_map:
            inc_map[e.key] = e

    # 1. Check if lineageTag / logicalId still conflicts (requires Option 1 first)
    for id_k in ALL_ID_KEYS:
        k = ("prop", id_k)
        vals = {m[k].value for m in (head_map, inc_map, outside_map) if k in m}
        if len(vals) > 1:
            return [], [], True

    # 2. Detect single-valued property or annotation value conflicts
    value_conflicts: List[PropertyValueConflict] = []
    seen_ordered: Set[Tuple[str, str]] = set()
    all_keys_ordered: List[Tuple[str, str]] = []
    for e in head_entries + inc_entries:
        if e.key not in seen_ordered:
            seen_ordered.add(e.key)
            all_keys_ordered.append(e.key)

    for k in all_keys_ordered:
        h_e = head_map.get(k)
        i_e = inc_map.get(k)
        o_e = outside_map.get(k)

        if h_e and i_e and h_e.value != i_e.value and h_e.kind in ("prop", "multi"):
            value_conflicts.append(PropertyValueConflict(key=k, label=h_e.raw_key, head_entry=h_e, inc_entry=i_e))
        elif o_e and h_e and o_e.value != h_e.value and h_e.kind in ("prop", "multi"):
            value_conflicts.append(PropertyValueConflict(key=k, label=h_e.raw_key, head_entry=o_e, inc_entry=h_e))
        elif o_e and i_e and o_e.value != i_e.value and i_e.kind in ("prop", "multi"):
            value_conflicts.append(PropertyValueConflict(key=k, label=i_e.raw_key, head_entry=o_e, inc_entry=i_e))

    # 3. Merge main entries (flags/props/comments/other) preserving relative order, then metadata entries
    seen: Set[Tuple[str, str]] = set() if allow_outside_dupes_update else {e.key for e in outside_entries}

    main_entries: List[ColumnEntry] = []
    meta_entries: List[ColumnEntry] = []
    meta_kinds = {"multi"}

    # Deduplicate head_entries preserving order
    head_main: List[ColumnEntry] = []
    head_meta: List[ColumnEntry] = []
    for e in head_entries:
        if e.key in seen:
            continue
        seen.add(e.key)
        if e.kind in meta_kinds:
            head_meta.append(e)
        else:
            head_main.append(e)

    # Walk inc_entries and insert new main entries near their predecessor in main_entries
    main_entries = list(head_main)
    last_anchor_idx = -1
    for idx_i, e in enumerate(inc_entries):
        if e.kind in meta_kinds:
            if e.key not in seen:
                seen.add(e.key)
                meta_entries.append(e)
            continue

        if e.key in seen:
            # Update anchor index if this entry exists in main_entries
            for pos_m, me in enumerate(main_entries):
                if me.key == e.key:
                    last_anchor_idx = pos_m
                    break
            continue

        seen.add(e.key)
        insert_pos = last_anchor_idx + 1 if last_anchor_idx >= 0 else 0
        # If there are following keys in inc_entries that match later in main_entries, place before first matching follower
        if last_anchor_idx < 0:
            for nxt_e in inc_entries[idx_i + 1 :]:
                found_nxt = next((pm for pm, me in enumerate(main_entries) if me.key == nxt_e.key), None)
                if found_nxt is not None:
                    insert_pos = found_nxt
                    break
            else:
                insert_pos = len(main_entries)
        main_entries.insert(insert_pos, e)
        last_anchor_idx = insert_pos

    # Combine head_meta + new meta_entries
    all_meta = head_meta + meta_entries
    return main_entries + all_meta, value_conflicts, False


def render_column_entries_lines(entries: List[ColumnEntry], eol: str, add_leading_blank_before_meta: bool = True) -> List[str]:
    """Renders ColumnEntry list back to lines, placing blank lines cleanly around metadata entries."""
    out: List[str] = []
    prev_was_meta = False
    for idx, e in enumerate(entries):
        is_meta = e.kind == "multi"
        if is_meta and (add_leading_blank_before_meta or prev_was_meta) and out and out[-1].strip():
            out.append(eol)
        out.extend(e.lines)
        prev_was_meta = is_meta
    return out


def render_column_block(col: ParsedColumnBlock, eol: str) -> List[str]:
    out: List[str] = []
    out.extend(col.doc_comments)
    out.extend(col.header_lines)
    out.extend(render_column_entries_lines(col.entries, eol, add_leading_blank_before_meta=True))
    return out


def merge_two_column_blocks(
    head_col: ParsedColumnBlock,
    inc_col: ParsedColumnBlock,
) -> Tuple[Optional[ParsedColumnBlock], List[PropertyValueConflict], bool]:
    """Merges two ParsedColumnBlock instances with the same norm_name."""
    value_conflicts: List[PropertyValueConflict] = []

    h_hdr_norm = [l.rstrip(" \t\r\n") for l in head_col.header_lines]
    i_hdr_norm = [l.rstrip(" \t\r\n") for l in inc_col.header_lines]
    if h_hdr_norm != i_hdr_norm:
        value_conflicts.append(
            PropertyValueConflict(
                key=("header", head_col.norm_name),
                label=f"column '{head_col.col_name}' header/expression",
                head_entry=None,
                inc_entry=None,
                head_lines=head_col.header_lines,
                inc_lines=inc_col.header_lines,
                is_header_conflict=True,
            )
        )

    merged_entries, entry_conflicts, has_id_conflict = merge_column_entry_lists(
        head_col.entries, inc_col.entries, []
    )
    if has_id_conflict:
        return None, [], True

    value_conflicts.extend(entry_conflicts)

    # Deduplicate doc comments
    seen_comments: Set[str] = set()
    merged_comments: List[str] = []
    for c_line in head_col.doc_comments + inc_col.doc_comments:
        cn = c_line.strip()
        if cn not in seen_comments:
            seen_comments.add(cn)
            merged_comments.append(c_line)

    merged_col = ParsedColumnBlock(
        table_key=head_col.table_key,
        col_name=head_col.col_name,
        norm_name=head_col.norm_name,
        start_line=head_col.start_line,
        end_line=head_col.end_line,
        doc_comments=merged_comments,
        header_lines=list(head_col.header_lines),
        entries=merged_entries,
        prop_indent_str=head_col.prop_indent_str,
    )
    return merged_col, value_conflicts, False


def resolve_value_conflicts_interactive(
    col_label: str,
    merged_col: Optional[ParsedColumnBlock],
    merged_entries: List[ColumnEntry],
    value_conflicts: List[PropertyValueConflict],
    preset_accept: Optional[str],
) -> Optional[Tuple[Optional[ParsedColumnBlock], List[ColumnEntry]]]:
    """
    Prompts user for any conflicting single-valued property (e.g., formatString: A vs formatString: B)
    so we never emit duplicate property keys. Returns None if user skips.
    """
    if not value_conflicts:
        return merged_col, merged_entries

    entry_map = {e.key: e for e in merged_entries}
    for vc in value_conflicts:
        if preset_accept in ("incoming", "outgoing"):
            pick = preset_accept
        else:
            print(f"  {CLR_YELLOW}[PROPERTY VALUE CONFLICT]{CLR_RESET} {col_label} -> '{vc.label}' has different values:")
            if vc.is_header_conflict:
                print(f"    1 (Incoming): {''.join(vc.inc_lines or []).strip()}")
                print(f"    2 (Outgoing): {''.join(vc.head_lines or []).strip()}")
            else:
                print(f"    1 (Incoming): {vc.inc_entry.value if vc.inc_entry else ''}")
                print(f"    2 (Outgoing): {vc.head_entry.value if vc.head_entry else ''}")
            while True:
                ans = input("  Choose value to keep (1 = Incoming, 2 = Outgoing, s = Skip this conflict block): ").strip().lower()
                if ans == "1":
                    pick = "incoming"
                    break
                if ans == "2":
                    pick = "outgoing"
                    break
                if ans in ("s", "skip"):
                    return None
                print("  Invalid choice. Enter 1, 2, or s.")

        if vc.is_header_conflict and merged_col is not None:
            merged_col.header_lines = list(vc.inc_lines if pick == "incoming" else vc.head_lines)  # type: ignore[arg-type]
        elif not vc.is_header_conflict:
            chosen = vc.inc_entry if pick == "incoming" else vc.head_entry
            if chosen is not None:
                replaced = False
                for idx, e in enumerate(merged_entries):
                    if e.key == vc.key:
                        merged_entries[idx] = chosen
                        replaced = True
                        break
                if not replaced and vc.key not in entry_map:
                    merged_entries.append(chosen)

    if merged_col is not None:
        merged_col.entries = merged_entries
    return merged_col, merged_entries


def apply_range_replacements(
    lines: List[str], replacements: Dict[Tuple[int, int], List[str]], eol: str
) -> List[str]:
    """Applies non-overlapping (start, end) line-range replacements cleanly."""
    if not replacements:
        return lines

    sorted_ranges = sorted(replacements.keys())
    out: List[str] = []
    cursor = 0
    for start, end in sorted_ranges:
        if start > cursor:
            out.extend(lines[cursor:start])
        rep = replacements[(start, end)]
        out.extend(rep)
        cursor = end
    if cursor < len(lines):
        out.extend(lines[cursor:])

    # Collapse 3+ consecutive blank lines down to 1 blank line
    cleaned: List[str] = []
    blank_run = 0
    for l in out:
        if not l.strip():
            blank_run += 1
            if blank_run <= 1:
                cleaned.append(eol if l.endswith("\n") else l)
        else:
            blank_run = 0
            cleaned.append(l)
    return cleaned


def process_merge_columns(
    target_files: List[Path],
    dry_run: bool,
    preset_accept: Optional[str],
    auto_merge_all: bool,
    stats: Stats,
) -> None:
    """
    Option 2: Merges additions (like isHidden, formatString, annotation, changedProperty, etc.)
    STRICTLY for TMDL column conflicts once LineageTags are synced, preventing all duplicate
    properties and duplicate column definitions.
    """
    auto_yes = auto_merge_all
    quit_requested = False

    print("\n" + CLR_CYAN + "=" * 80 + CLR_RESET)
    print(f"{CLR_BOLD}  PBIP TMDL Column Addition Merger (Option 2 — Columns Only, Zero Duplicates){CLR_RESET}")
    if dry_run:
        print(f"  {CLR_YELLOW}[DRY-RUN MODE] No files will be modified.{CLR_RESET}")
    print(CLR_CYAN + "=" * 80 + CLR_RESET)

    tmdl_files = [f for f in target_files if f.suffix.lower() == ".tmdl"]
    total_files = len(tmdl_files)

    for f_idx, file_path in enumerate(tmdl_files, 1):
        if quit_requested:
            break

        try:
            with open(file_path, "rb") as f:
                chunk = f.read(8192)
                if b"\x00" in chunk:
                    stats.files_skipped_binary += 1
                    continue
                f.seek(0)
                raw_bytes = f.read()
        except Exception:
            stats.files_skipped_binary += 1
            continue

        has_bom = raw_bytes.startswith(b"\xef\xbb\xbf")
        try:
            content = (raw_bytes[3:] if has_bom else raw_bytes).decode("utf-8")
        except UnicodeDecodeError:
            stats.files_skipped_binary += 1
            continue

        stats.files_scanned += 1
        if "<<<<<<<" not in content:
            continue

        lines = content.splitlines(keepends=True)
        eol = detect_file_eol(lines)
        conflicts, _ = parse_tmdl_blocks_and_existing_objects(lines)
        if not conflicts:
            continue

        stats.files_with_conflicts += 1
        existing_cols, enclosing_outside_entries, enclosing_col_hdr_idx = collect_existing_tmdl_columns(lines, conflicts)

        replacements: Dict[Tuple[int, int], List[str]] = {}
        existing_col_updates: Dict[Tuple[Tuple[str, str], str], ParsedColumnBlock] = {}
        emitted_blocks_by_range: Dict[Tuple[int, int], List[ParsedColumnBlock]] = {}
        emitted_col_owner: Dict[Tuple[Tuple[str, str], str], Tuple[Tuple[int, int], int]] = {}
        enclosing_seen_entries: Dict[int, List[ColumnEntry]] = {}
        file_modified = False

        print(f"\n{CLR_BOLD}File [{f_idx}/{total_files}]: {file_path}{CLR_RESET}")

        for c_idx_0, conflict in enumerate(conflicts):
            if quit_requested:
                break
            c_idx = c_idx_0 + 1

            enclosing_is_column = (
                bool(conflict.enclosing_stack) and conflict.enclosing_stack[-1][1] == "column"
            )
            table_key = next(
                (("table", item[2]) for item in conflict.enclosing_stack if item[1] == "table"),
                ("file", "root"),
            )

            # Determine if this conflict block is Type 1 (inside enclosing column) or Type 2 (whole column blocks)
            has_obj_hdr_inside = any(
                TMDL_OBJECT_PATTERN.match(lines[li])
                for li in (conflict.head_indices + conflict.inc_indices)
            )

            if enclosing_is_column and not has_obj_hdr_inside:
                # TYPE 1: Property/flag conflict inside an enclosing column
                col_disp = conflict.enclosing_stack[-1][3]
                hdr_id = enclosing_col_hdr_idx.get(c_idx_0, -1)
                base_outside = enclosing_outside_entries.get(c_idx_0, [])
                prior_merged = enclosing_seen_entries.get(hdr_id, []) if hdr_id >= 0 else []
                outside_entries = base_outside + prior_merged
                head_entries, _ = parse_column_entries(lines, conflict.head_indices)
                inc_entries, _ = parse_column_entries(lines, conflict.inc_indices)

                merged_entries, val_conflicts, has_id_conflict = merge_column_entry_lists(
                    head_entries, inc_entries, outside_entries
                )

                stats.col_conflicts_found += 1
                if has_id_conflict:
                    stats.col_conflicts_skipped += 1
                    print(
                        f"  {CLR_RED}[SKIPPED]{CLR_RESET} Conflict {c_idx}/{len(conflicts)} inside column '{col_disp}' "
                        f"(lines {conflict.start_line + 1}-{conflict.end_line + 1}): "
                        f"LineageTag/LogicalId still differs — run Option 1 first."
                    )
                    continue

                rendered = render_column_entries_lines(
                    merged_entries, eol, add_leading_blank_before_meta=bool(outside_entries)
                )

                print(
                    f"\n  {CLR_BOLD}Column Conflict {c_idx}/{len(conflicts)}{CLR_RESET}: "
                    f"inside column '{col_disp}' (lines {conflict.start_line + 1}-{conflict.end_line + 1})"
                )
                print(f"    {CLR_CYAN}Outgoing [{conflict.head_ref}]:{CLR_RESET}")
                for li in conflict.head_indices:
                    print(f"      {CLR_RED}{lines[li].rstrip()}{CLR_RESET}")
                print(f"    {CLR_CYAN}Incoming [{conflict.incoming_ref}]:{CLR_RESET}")
                for li in conflict.inc_indices:
                    print(f"      {CLR_GREEN}{lines[li].rstrip()}{CLR_RESET}")
                print(f"    {CLR_CYAN}Merged Preview (deduplicated):{CLR_RESET}")
                if rendered:
                    for rl in rendered:
                        print(f"      {CLR_YELLOW}{rl.rstrip()}{CLR_RESET}")
                else:
                    print(f"      {CLR_DIM}(all entries already present in column '{col_disp}' — markers will be cleanly removed){CLR_RESET}")

                if dry_run:
                    continue

                res = resolve_value_conflicts_interactive(
                    f"column '{col_disp}'", None, merged_entries, val_conflicts, preset_accept
                )
                if res is None:
                    stats.col_conflicts_skipped += 1
                    print(f"  {CLR_YELLOW}Skipped.{CLR_RESET}")
                    continue
                _, merged_entries = res

                # If any value conflict involved an outside entry and user picked the new value,
                # update that outside entry in-place and keep it out of merged_entries to avoid duplicates.
                outside_by_key = {e.key: e for e in outside_entries}
                for vc in val_conflicts:
                    if vc.key in outside_by_key:
                        oe = outside_by_key[vc.key]
                        chosen_entry = next((e for e in merged_entries if e.key == vc.key), None)
                        if chosen_entry is not None and oe.line_indices:
                            replacements[(oe.line_indices[0], oe.line_indices[-1] + 1)] = list(chosen_entry.lines)
                            merged_entries = [e for e in merged_entries if e.key != vc.key]

                if not auto_yes:
                    while True:
                        ans = input("  Merge & resolve this column conflict? (y = Yes, ya = Yes to ALL, s = Skip, q = Save & quit): ").strip().lower()
                        if ans in ("y", "1", "yes"):
                            break
                        if ans in ("ya", "a", "all"):
                            auto_yes = True
                            break
                        if ans in ("s", "skip"):
                            stats.col_conflicts_skipped += 1
                            merged_entries = None  # type: ignore[assignment]
                            break
                        if ans in ("q", "quit"):
                            quit_requested = True
                            stats.col_conflicts_skipped += 1
                            merged_entries = None  # type: ignore[assignment]
                            break
                        print("  Invalid choice. Enter y, ya, s, or q.")

                if merged_entries is None:
                    continue

                rendered = render_column_entries_lines(
                    merged_entries, eol, add_leading_blank_before_meta=bool(outside_entries)
                )
                replacements[(conflict.start_line, conflict.end_line + 1)] = rendered
                if hdr_id >= 0:
                    enclosing_seen_entries.setdefault(hdr_id, []).extend(merged_entries)
                stats.col_conflicts_merged += 1
                file_modified = True
                print(f"  {CLR_GREEN}[MERGED]{CLR_RESET} Resolved column '{col_disp}' conflict.")

            else:
                # TYPE 2: Whole column block(s) inside conflict markers
                head_pure, head_cols = parse_columns_from_slice(lines, conflict.head_indices, table_key)
                inc_pure, inc_cols = parse_columns_from_slice(lines, conflict.inc_indices, table_key)

                if not head_pure or not inc_pure or (not head_cols and not inc_cols):
                    stats.blocks_untouched_other += 1
                    print(
                        f"  {CLR_DIM}[SKIPPED - Non-column object]{CLR_RESET} Conflict {c_idx}/{len(conflicts)} "
                        f"(lines {conflict.start_line + 1}-{conflict.end_line + 1}) stays untouched."
                    )
                    continue

                stats.col_conflicts_found += 1

                # Merge columns by norm_name across HEAD and Incoming (preventing duplicates)
                merged_by_name: Dict[str, ParsedColumnBlock] = {}
                ordered_names: List[str] = []
                all_val_conflicts: List[Tuple[str, List[PropertyValueConflict]]] = []
                blocked_by_id = False

                for col in head_cols:
                    if col.norm_name not in merged_by_name:
                        merged_by_name[col.norm_name] = col
                        ordered_names.append(col.norm_name)
                    else:
                        mc, vc, id_err = merge_two_column_blocks(merged_by_name[col.norm_name], col)
                        if id_err or mc is None:
                            blocked_by_id = True
                            break
                        merged_by_name[col.norm_name] = mc
                        if vc:
                            all_val_conflicts.append((col.norm_name, vc))

                if not blocked_by_id:
                    for col in inc_cols:
                        if col.norm_name not in merged_by_name:
                            merged_by_name[col.norm_name] = col
                            ordered_names.append(col.norm_name)
                        else:
                            mc, vc, id_err = merge_two_column_blocks(merged_by_name[col.norm_name], col)
                            if id_err or mc is None:
                                blocked_by_id = True
                                break
                            merged_by_name[col.norm_name] = mc
                            if vc:
                                all_val_conflicts.append((col.norm_name, vc))

                # Also check against existing columns outside conflicts AND columns already emitted by earlier conflicts in the same table.tmdl
                existing_merges: List[Tuple[str, ParsedColumnBlock, ParsedColumnBlock]] = []
                earlier_conflict_merges: List[Tuple[str, Tuple[int, int], int, ParsedColumnBlock]] = []
                if not blocked_by_id:
                    for cname in ordered_names:
                        ext_key = (table_key, cname)
                        ext_col = existing_col_updates.get(ext_key) or existing_cols.get(ext_key)
                        if ext_col is not None:
                            mc, vc, id_err = merge_two_column_blocks(ext_col, merged_by_name[cname])
                            if id_err or mc is None:
                                blocked_by_id = True
                                break
                            existing_merges.append((cname, ext_col, mc))
                            if vc:
                                all_val_conflicts.append((cname, vc))
                        elif ext_key in emitted_col_owner:
                            prev_range, prev_pos = emitted_col_owner[ext_key]
                            prev_col = emitted_blocks_by_range[prev_range][prev_pos]
                            mc, vc, id_err = merge_two_column_blocks(prev_col, merged_by_name[cname])
                            if id_err or mc is None:
                                blocked_by_id = True
                                break
                            earlier_conflict_merges.append((cname, prev_range, prev_pos, mc))
                            if vc:
                                all_val_conflicts.append((cname, vc))

                if blocked_by_id:
                    stats.col_conflicts_skipped += 1
                    print(
                        f"  {CLR_RED}[SKIPPED]{CLR_RESET} Conflict {c_idx}/{len(conflicts)} "
                        f"(lines {conflict.start_line + 1}-{conflict.end_line + 1}): "
                        f"LineageTag/LogicalId still differs — run Option 1 first."
                    )
                    continue

                col_names_str = ", ".join(merged_by_name[n].col_name for n in ordered_names)
                print(
                    f"\n  {CLR_BOLD}Column Conflict {c_idx}/{len(conflicts)}{CLR_RESET}: "
                    f"[{col_names_str}] (lines {conflict.start_line + 1}-{conflict.end_line + 1})"
                )
                for cname, _, _ in existing_merges:
                    print(
                        f"    {CLR_YELLOW}[DEDUP WITH EXISTING]{CLR_RESET} Column '{merged_by_name[cname].col_name}' "
                        f"already exists in {file_path.name} — will merge additions into existing column."
                    )
                for cname, _, _, _ in earlier_conflict_merges:
                    print(
                        f"    {CLR_YELLOW}[DEDUP ACROSS CONFLICTS]{CLR_RESET} Column '{merged_by_name[cname].col_name}' "
                        f"appeared in an earlier conflict block — will merge additions from both sides into one column."
                    )

                if dry_run:
                    continue

                # Resolve any property-level value conflicts before confirming
                vc_by_name: Dict[str, List[PropertyValueConflict]] = {}
                for cname, vc_list in all_val_conflicts:
                    vc_by_name.setdefault(cname, []).extend(vc_list)

                skipped_block = False
                for cname, vc_list in vc_by_name.items():
                    target_col = next(
                        (mc for n2, _, mc in existing_merges if n2 == cname),
                        next(
                            (mc for n2, _, _, mc in earlier_conflict_merges if n2 == cname),
                            merged_by_name[cname],
                        ),
                    )
                    res = resolve_value_conflicts_interactive(
                        f"column '{target_col.col_name}'", target_col, target_col.entries, vc_list, preset_accept
                    )
                    if res is None:
                        skipped_block = True
                        break
                    updated_col, _ = res
                    if updated_col is not None:
                        merged_by_name[cname] = updated_col
                        for idx_em, (n2, ext_c, _) in enumerate(existing_merges):
                            if n2 == cname:
                                existing_merges[idx_em] = (n2, ext_c, updated_col)
                        for idx_ec, (n2, pr, pp, _) in enumerate(earlier_conflict_merges):
                            if n2 == cname:
                                earlier_conflict_merges[idx_ec] = (n2, pr, pp, updated_col)

                if skipped_block:
                    stats.col_conflicts_skipped += 1
                    print(f"  {CLR_YELLOW}Skipped.{CLR_RESET}")
                    continue

                if not auto_yes:
                    while True:
                        ans = input("  Merge & resolve this column conflict? (y = Yes, ya = Yes to ALL, s = Skip, q = Save & quit): ").strip().lower()
                        if ans in ("y", "1", "yes"):
                            break
                        if ans in ("ya", "a", "all"):
                            auto_yes = True
                            break
                        if ans in ("s", "skip"):
                            skipped_block = True
                            stats.col_conflicts_skipped += 1
                            break
                        if ans in ("q", "quit"):
                            quit_requested = True
                            skipped_block = True
                            stats.col_conflicts_skipped += 1
                            break
                        print("  Invalid choice. Enter y, ya, s, or q.")

                if skipped_block:
                    continue

                # Apply existing column updates, earlier conflict merges, and emit remaining columns
                merged_into_prior = {cname for cname, _, _ in existing_merges} | {
                    cname for cname, _, _, _ in earlier_conflict_merges
                }
                for cname, ext_col, updated_ext_col in existing_merges:
                    ext_key = (table_key, cname)
                    existing_col_updates[ext_key] = updated_ext_col
                    replacements[(ext_col.start_line, ext_col.end_line)] = render_column_block(updated_ext_col, eol)

                touched_prev_ranges: Set[Tuple[int, int]] = set()
                for cname, prev_range, prev_pos, updated_prev_col in earlier_conflict_merges:
                    emitted_blocks_by_range[prev_range][prev_pos] = updated_prev_col
                    touched_prev_ranges.add(prev_range)

                for prev_range in touched_prev_ranges:
                    re_rendered: List[str] = []
                    for blk in emitted_blocks_by_range[prev_range]:
                        if re_rendered:
                            re_rendered.append(eol)
                        re_rendered.extend(render_column_block(blk, eol))
                    replacements[prev_range] = re_rendered

                cur_range = (conflict.start_line, conflict.end_line + 1)
                emitted_list: List[ParsedColumnBlock] = []
                emitted_lines: List[str] = []
                for cname in ordered_names:
                    if cname in merged_into_prior:
                        continue
                    col_obj = merged_by_name[cname]
                    emitted_col_owner[(table_key, cname)] = (cur_range, len(emitted_list))
                    emitted_list.append(col_obj)
                    if emitted_lines:
                        emitted_lines.append(eol)
                    emitted_lines.extend(render_column_block(col_obj, eol))

                emitted_blocks_by_range[cur_range] = emitted_list
                replacements[cur_range] = emitted_lines
                stats.col_conflicts_merged += 1
                file_modified = True
                print(f"  {CLR_GREEN}[MERGED]{CLR_RESET} Resolved TMDL column conflict for [{col_names_str}].")

        if file_modified and not dry_run:
            final_lines = apply_range_replacements(lines, replacements, eol)
            encoded = "".join(final_lines).encode("utf-8")
            if has_bom:
                encoded = b"\xef\xbb\xbf" + encoded
            with open(file_path, "wb") as f:
                f.write(encoded)
            stats.files_modified += 1
            print(f"  {CLR_GREEN}[SAVED]{CLR_RESET} {file_path}")


def sides_now_identical(lines: List[str], conflict: ConflictBlock) -> bool:
    """
    Returns True if Outgoing (HEAD) and Incoming sides of conflict have identical non-empty lines
    (preserving indentation, ignoring trailing whitespace and blank lines).
    """
    head_norm = [lines[i].rstrip(" \t\r\n") for i in conflict.head_indices if lines[i].strip()]
    inc_norm = [lines[i].rstrip(" \t\r\n") for i in conflict.inc_indices if lines[i].strip()]
    return head_norm == inc_norm


def print_conflict_preview(lines: List[str], conflict: ConflictBlock, match: IDConflictMatch) -> None:
    """Displays a concise preview of both sides highlighting the conflicting ID lines and any additions."""
    print(f"  {CLR_CYAN}Outgoing / Current [{match.head_ref}] (Line {match.head_line_idx + 1}):{CLR_RESET}")
    if match.match_kind in ("existing_vs_conflict", "across_conflicts"):
        tag = "EXISTING IN FILE" if match.match_kind == "existing_vs_conflict" else "OUTGOING / CONFLICT"
        print(f"    {CLR_YELLOW}* {lines[match.head_line_idx].rstrip()}   <-- {tag}{CLR_RESET}")
    else:
        for idx in conflict.head_indices[:12]:
            txt = lines[idx].rstrip("\r\n")
            if idx == match.head_line_idx:
                print(f"    {CLR_YELLOW}* {txt}   <-- OUTGOING ID{CLR_RESET}")
            else:
                print(f"    {CLR_RED}  {txt}{CLR_RESET}")
        if len(conflict.head_indices) > 12:
            print(f"    {CLR_DIM}  ... ({len(conflict.head_indices) - 12} more lines){CLR_RESET}")

    print(f"  {CLR_CYAN}Incoming [{match.incoming_ref}] (Line {match.inc_line_idx + 1}):{CLR_RESET}")
    if match.match_kind == "across_conflicts":
        print(f"    {CLR_YELLOW}* {lines[match.inc_line_idx].rstrip()}   <-- INCOMING / CONFLICT{CLR_RESET}")
    else:
        for idx in conflict.inc_indices[:12]:
            txt = lines[idx].rstrip("\r\n")
            if idx == match.inc_line_idx:
                print(f"    {CLR_YELLOW}* {txt}   <-- INCOMING ID{CLR_RESET}")
            else:
                print(f"    {CLR_GREEN}  {txt}{CLR_RESET}")
        if len(conflict.inc_indices) > 12:
            print(f"    {CLR_DIM}  ... ({len(conflict.inc_indices) - 12} more lines){CLR_RESET}")


def will_block_auto_resolve_after_sync(
    lines: List[str],
    conflict: ConflictBlock,
    matches_in_block: List[IDConflictMatch],
) -> bool:
    """Checks if syncing all matched IDs in this conflict block will leave both sides identical."""
    sim = list(lines)
    for m in matches_in_block:
        if m.match_kind == "within_conflict":
            sim[m.head_line_idx] = build_updated_id_line(sim[m.head_line_idx], m.inc_val)
    return sides_now_identical(sim, conflict)


def parse_extensions(ext_str: str) -> Optional[Set[str]]:
    if not ext_str or ext_str.strip().lower() == "all":
        return None
    exts = {e.strip().lstrip(".").lower() for e in ext_str.split(",") if e.strip()}
    return exts if exts else None


def collect_target_files(target_path: Path, extensions: Optional[Set[str]]) -> List[Path]:
    if target_path.is_file():
        return [target_path]
    result: List[Path] = []
    for root, dirs, files in os.walk(target_path):
        dirs[:] = sorted(d for d in dirs if d not in IGNORED_DIRS)
        for fname in sorted(files):
            fpath = Path(root) / fname
            if extensions is None:
                result.append(fpath)
            else:
                ext = fpath.suffix.lstrip(".").lower()
                name = fpath.name.lstrip(".").lower()
                if ext in extensions or name in extensions:
                    result.append(fpath)
    return result


def process_files(
    target_files: List[Path],
    filter_mode: str,
    dry_run: bool,
    preset_accept: Optional[str],
    stats: Stats,
) -> None:
    """
    Runs ID conflict resolution across target_files.
    filter_mode: 'both' | 'lineage' | 'logical_id'
    preset_accept: None (interactive) | 'incoming' | 'outgoing'
    """
    category_auto: Dict[str, str] = {}
    global_auto: Optional[str] = preset_accept  # "incoming" or "outgoing"
    quit_requested = False

    mode_title = {
        "both": "LineageTags & LogicalIds (Both)",
        "lineage": "LineageTags Only (lineageTag, sourceLineageTag)",
        "logical_id": "LogicalIds Only (logicalId, sourceLogicalId)",
    }[filter_mode]

    print("\n" + CLR_CYAN + "=" * 80 + CLR_RESET)
    print(f"{CLR_BOLD}  PBIP ID Conflict Resolver — {mode_title}{CLR_RESET}")
    if dry_run:
        print(f"  {CLR_YELLOW}[DRY-RUN MODE] No files will be modified.{CLR_RESET}")
    print(CLR_CYAN + "=" * 80 + CLR_RESET)

    total_files = len(target_files)
    for f_idx, file_path in enumerate(target_files, 1):
        if quit_requested:
            break

        try:
            with open(file_path, "rb") as f:
                chunk = f.read(8192)
                if b"\x00" in chunk:
                    stats.files_skipped_binary += 1
                    continue
                f.seek(0)
                raw_bytes = f.read()
        except Exception:
            stats.files_skipped_binary += 1
            continue

        has_bom = raw_bytes.startswith(b"\xef\xbb\xbf")
        try:
            content = (raw_bytes[3:] if has_bom else raw_bytes).decode("utf-8")
        except UnicodeDecodeError:
            stats.files_skipped_binary += 1
            continue

        stats.files_scanned += 1
        if "<<<<<<<" not in content:
            continue

        lines = content.splitlines(keepends=True)
        conflicts, matches = find_id_matches_for_file(file_path, lines, filter_mode)
        if not conflicts:
            continue

        stats.files_with_conflicts += 1

        if not matches:
            stats.blocks_untouched_other += len(conflicts)
            if dry_run:
                print(
                    f"\n[{f_idx}/{total_files}] {file_path}: "
                    f"{len(conflicts)} conflict block(s) — no matching ID conflicts (additions/other conflicts stay untouched)."
                )
            continue

        # Group matches by all involved conflict indices for status/resolution evaluation
        matches_by_conflict: Dict[int, List[IDConflictMatch]] = {}
        for m in matches:
            c_set = m.involved_conflicts if m.involved_conflicts else {m.conflict_idx}
            for ci in c_set:
                matches_by_conflict.setdefault(ci, []).append(m)

        stats.blocks_untouched_other += len(conflicts) - len(matches_by_conflict)

        print(f"\n{CLR_BOLD}File [{f_idx}/{total_files}]: {file_path}{CLR_RESET}")
        print(f"  Conflict blocks: {len(conflicts)} | Matched ID conflict(s): {len(matches)}")

        working_lines = list(lines)
        synced_conflicts: Set[int] = set()
        file_changed = False

        for m_idx, match in enumerate(matches, 1):
            stats.id_matches_found += 1
            conflict = conflicts[match.conflict_idx]
            block_matches = matches_by_conflict[match.conflict_idx]
            id_only_block = will_block_auto_resolve_after_sync(working_lines, conflict, block_matches)

            if match.match_kind == "within_conflict":
                kind_badge = f"{CLR_GREEN}[MATCHED IN CONFLICT]{CLR_RESET}"
            elif match.match_kind == "across_conflicts":
                kind_badge = f"{CLR_YELLOW}[MATCHED ACROSS CONFLICT BLOCKS]{CLR_RESET}"
            else:
                kind_badge = f"{CLR_YELLOW}[MATCHED WITH EXISTING {file_path.name}]{CLR_RESET}"
            outcome_badge = (
                f"{CLR_GREEN}[ID-ONLY -> Conflict markers will be resolved]{CLR_RESET}"
                if id_only_block and match.match_kind == "within_conflict"
                else f"{CLR_YELLOW}[HAS ADDITIONS/CHANGES -> Both IDs will match & conflict stays]{CLR_RESET}"
            )

            print(
                f"\n  {CLR_BOLD}ID Conflict {m_idx}/{len(matches)}{CLR_RESET} "
                f"({match.id_key} on {match.owner_label}, lines {match.conflict_start + 1}-{match.conflict_end + 1})"
            )
            print(f"  {kind_badge}  {outcome_badge}")
            print_conflict_preview(working_lines, conflict, match)
            print(f"    Option [1] INCOMING : {CLR_GREEN}{match.inc_val}{CLR_RESET}")
            print(f"    Option [2] OUTGOING : {CLR_RED}{match.head_val}{CLR_RESET}")

            if dry_run:
                continue

            decision: Optional[str] = None  # "incoming", "outgoing", "skip"
            if global_auto in ("incoming", "outgoing"):
                decision = global_auto
                print(f"  {CLR_GREEN}[AUTO-ALL]{CLR_RESET} Accepted {decision.upper()} ID.")
            elif match.category in category_auto:
                decision = category_auto[match.category]
                print(f"  {CLR_GREEN}[AUTO-{match.category.upper()}]{CLR_RESET} Accepted {decision.upper()} ID.")
            else:
                cat_label = "LINEAGE" if match.category == "lineage" else "LOGICAL_ID"
                prompt = (
                    f"  Choose ID to keep for {match.owner_label}:\n"
                    f"    1    = Accept Incoming ID ({match.inc_val})\n"
                    f"    2    = Accept Outgoing ID ({match.head_val})\n"
                    f"    1A   = Accept Incoming ID for ALL remaining {cat_label} conflicts\n"
                    f"    2A   = Accept Outgoing ID for ALL remaining {cat_label} conflicts\n"
                    f"    1ALL = Accept Incoming ID for ALL remaining conflicts (Lineage + LogicalId)\n"
                    f"    2ALL = Accept Outgoing ID for ALL remaining conflicts (Lineage + LogicalId)\n"
                    f"    s    = Skip (leave untouched)\n"
                    f"    q    = Save file changes so far & quit\n"
                    f"  Enter choice: "
                )
                while True:
                    ans = input(prompt).strip().lower()
                    if ans == "1":
                        decision = "incoming"
                        break
                    if ans == "2":
                        decision = "outgoing"
                        break
                    if ans in ("1a", "a1"):
                        decision = "incoming"
                        category_auto[match.category] = "incoming"
                        print(f"  {CLR_GREEN}--> Auto-accepting INCOMING ID for remaining {cat_label} conflicts.{CLR_RESET}")
                        break
                    if ans in ("2a", "a2"):
                        decision = "outgoing"
                        category_auto[match.category] = "outgoing"
                        print(f"  {CLR_GREEN}--> Auto-accepting OUTGOING ID for remaining {cat_label} conflicts.{CLR_RESET}")
                        break
                    if ans == "1all":
                        decision = "incoming"
                        global_auto = "incoming"
                        print(f"  {CLR_GREEN}--> Auto-accepting INCOMING ID for ALL remaining conflicts.{CLR_RESET}")
                        break
                    if ans == "2all":
                        decision = "outgoing"
                        global_auto = "outgoing"
                        print(f"  {CLR_GREEN}--> Auto-accepting OUTGOING ID for ALL remaining conflicts.{CLR_RESET}")
                        break
                    if ans in ("s", "skip"):
                        decision = "skip"
                        break
                    if ans in ("q", "quit"):
                        decision = "skip"
                        quit_requested = True
                        break
                    print("  Invalid choice. Enter 1, 2, 1A, 2A, 1ALL, 2ALL, s, or q.")

            if quit_requested:
                stats.id_matches_skipped += 1
                break

            if decision == "skip" or decision is None:
                stats.id_matches_skipped += 1
                print(f"  {CLR_YELLOW}Skipped.{CLR_RESET}")
                continue

            chosen_val = match.inc_val if decision == "incoming" else match.head_val
            indices_to_update = (
                match.sync_line_indices
                if match.sync_line_indices
                else ([match.head_line_idx] if decision == "incoming" else [match.inc_line_idx])
            )
            for l_idx in indices_to_update:
                working_lines[l_idx] = build_updated_id_line(working_lines[l_idx], chosen_val)

            stats.id_matches_synced += 1
            if match.involved_conflicts:
                synced_conflicts.update(match.involved_conflicts)
            else:
                synced_conflicts.add(match.conflict_idx)
            file_changed = True
            print(f"  {CLR_GREEN}--> Synced {match.id_key} on both sides to: {chosen_val}{CLR_RESET}")

        if dry_run:
            continue

        # Decide for each touched conflict block: remove markers if sides are now identical, else keep markers!
        lines_to_delete: Set[int] = set()
        for c_idx in sorted(synced_conflicts):
            conflict = conflicts[c_idx]
            has_within = any(m.match_kind == "within_conflict" for m in matches_by_conflict[c_idx])
            if has_within and sides_now_identical(working_lines, conflict):
                stats.blocks_fully_resolved += 1
                lines_to_delete.add(conflict.start_line)
                if conflict.base_line is not None:
                    for b_idx in range(conflict.base_line, conflict.sep_line):
                        lines_to_delete.add(b_idx)
                for h_idx in conflict.head_indices:
                    lines_to_delete.add(h_idx)
                lines_to_delete.add(conflict.sep_line)
                lines_to_delete.add(conflict.end_line)
                print(
                    f"  {CLR_GREEN}[RESOLVED]{CLR_RESET} Conflict block lines {conflict.start_line + 1}-{conflict.end_line + 1}: "
                    f"only ID differed — conflict markers removed."
                )
            else:
                stats.blocks_kept_with_additions += 1
                print(
                    f"  {CLR_YELLOW}[KEPT CONFLICT]{CLR_RESET} Conflict block lines {conflict.start_line + 1}-{conflict.end_line + 1}: "
                    f"both sides now have the same ID; remaining additions/diffs kept in conflict markers."
                )

        if file_changed:
            final_lines = [
                line for idx, line in enumerate(working_lines) if idx not in lines_to_delete
            ]
            new_content = "".join(final_lines)
            encoded = new_content.encode("utf-8")
            if has_bom:
                encoded = b"\xef\xbb\xbf" + encoded
            with open(file_path, "wb") as f:
                f.write(encoded)
            stats.files_modified += 1
            print(f"  {CLR_GREEN}[SAVED]{CLR_RESET} {file_path}")


def print_summary(stats: Stats, dry_run: bool, mode: str = "both") -> None:
    print("\n" + CLR_CYAN + "=" * 80 + CLR_RESET)
    print(CLR_BOLD + ("  DRY-RUN SUMMARY" if dry_run else "  FINAL SUMMARY") + CLR_RESET)
    print(CLR_CYAN + "=" * 80 + CLR_RESET)
    print(f"  Files scanned                  : {stats.files_scanned}")
    print(f"  Files with Git conflicts       : {stats.files_with_conflicts}")
    print(f"  Files modified                 : {stats.files_modified}")
    if mode == "merge_columns":
        print(f"  Column conflicts found         : {stats.col_conflicts_found}")
        if not dry_run:
            print(f"  Column conflicts merged        : {stats.col_conflicts_merged}")
            print(f"  Column conflicts skipped       : {stats.col_conflicts_skipped}")
    else:
        print(f"  Matched ID conflicts found     : {stats.id_matches_found}")
        if not dry_run:
            print(f"  ID conflicts synced            : {stats.id_matches_synced}")
            print(f"  ID conflicts skipped           : {stats.id_matches_skipped}")
            print(f"  Blocks resolved (ID-only)      : {stats.blocks_fully_resolved}")
            print(f"  Blocks kept (additions remain) : {stats.blocks_kept_with_additions}")
    print(f"  Other conflict blocks untouched: {stats.blocks_untouched_other}")
    print(f"  Binary/non-UTF8 files skipped  : {stats.files_skipped_binary}")


def choose_menu_option() -> Optional[str]:
    """Returns ('both'|'merge_columns'|'lineage'|'logical_id'|'dry_run') or None to exit."""
    print("\n" + CLR_CYAN + "=" * 80 + CLR_RESET)
    print(CLR_BOLD + "  Power BI PBIP LineageTag, LogicalId & Column Merge Resolver" + CLR_RESET)
    print(CLR_CYAN + "=" * 80 + CLR_RESET)
    print("  1 - Fix All Lineage & Logical IDs First (sync matching IDs, keep additions/conflicts)")
    print("  2 - Merge TMDL Column Additions & Resolve Conflicts (isHidden/extra props, no duplicates)")
    print("  3 - Fix LineageTags Only (lineageTag, sourceLineageTag)")
    print("  4 - Fix LogicalIds Only (logicalId, sourceLogicalId)")
    print("  5 - Dry-Run Preview (Scan & report ID + Column Merge conflicts without modifying files)")
    print("  6 - Exit")
    while True:
        choice = input("Enter option (1, 2, 3, 4, 5, or 6): ").strip()
        if choice == "1":
            return "both"
        if choice == "2":
            return "merge_columns"
        if choice == "3":
            return "lineage"
        if choice == "4":
            return "logical_id"
        if choice == "5":
            return "dry_run"
        if choice == "6":
            return None
        print("Invalid input. Please enter 1, 2, 3, 4, 5, or 6.")


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Sync LineageTag & LogicalId conflicts first, and merge TMDL column additions cleanly."
    )
    parser.add_argument("path", nargs="?", help="Path to PBIP project folder or file.")
    parser.add_argument(
        "--mode",
        choices=["both", "merge_columns", "lineage", "logical_id"],
        help="Mode: 'both' (IDs first), 'merge_columns' (merge TMDL column additions), 'lineage', or 'logical_id'.",
    )
    parser.add_argument(
        "--accept",
        choices=["incoming", "outgoing"],
        help="Auto-accept 'incoming' or 'outgoing' for ID sync or property value conflicts without prompting.",
    )
    parser.add_argument(
        "--auto-merge",
        action="store_true",
        help="Automatically merge compatible TMDL column additions in merge_columns mode without confirmation.",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Preview matching conflicts without modifying any files.",
    )
    parser.add_argument(
        "--extensions",
        type=str,
        default="tmdl,json,pbir,pbip,platform,fabric,definition,item,report",
        help="Comma-separated extensions/filenames to scan (use 'all' for all text files).",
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

    extensions = parse_extensions(args.extensions)
    target_files = collect_target_files(target_path, extensions)

    # CLI direct run if --mode, --dry-run, --accept, or --auto-merge was explicitly passed
    if args.mode or args.dry_run or args.accept or args.auto_merge:
        stats = Stats()
        mode = args.mode or "both"
        if mode == "merge_columns":
            process_merge_columns(target_files, args.dry_run, args.accept, args.auto_merge, stats)
        else:
            process_files(target_files, mode, args.dry_run, args.accept, stats)
        print_summary(stats, args.dry_run, mode=mode)
        return

    # Interactive menu loop
    while True:
        sel = choose_menu_option()
        if sel is None:
            print("\nExiting. Goodbye!")
            return

        target_files = collect_target_files(target_path, extensions)
        stats = Stats()
        if sel == "dry_run":
            process_files(target_files, "both", True, None, stats)
            print_summary(stats, True, mode="both")
            stats_col = Stats()
            process_merge_columns(target_files, True, None, False, stats_col)
            print_summary(stats_col, True, mode="merge_columns")
        elif sel == "merge_columns":
            process_merge_columns(target_files, False, None, False, stats)
            print_summary(stats, False, mode="merge_columns")
        else:
            process_files(target_files, sel, False, None, stats)
            print_summary(stats, False, mode=sel)


if __name__ == "__main__":
    main()
