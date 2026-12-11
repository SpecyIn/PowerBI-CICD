#!/usr/bin/env python3
"""
Power BI PBIP TMDL Duplicate Property & Format Error Fixer (PBIP-TmdlHealthFixer.py).

Detects and fixes TMDL Parsing Errors such as:
  - DuplicatedProperty (e.g. `defaultHierarchy`, `relationship`, `isDefault`, `lineageTag`,
    `sourceLineageTag`, `dataType`, `formatString`, `summarizeBy`, `sourceColumn`, `isHidden`,
    duplicate `changedProperty = ...`, duplicate `annotation ...`, etc. appearing more than
    once in the same TMDL scope such as `variation`, `column`, `table`, `measure`, `hierarchy`).
  - DuplicatedObject (e.g. duplicate `column`, `measure`, `variation`, `level`, `hierarchy`,
    `partition`, or `relationship` inside the same parent scope).
  - Smart cross-checking for `variation` -> `defaultHierarchy` (checks `tables/*.tmdl` for
    existing `LocalDateTable_*` and hierarchies) and `relationship: <guid>` (checks
    `relationships.tmdl`) to recommend the valid entry when duplicates differ.
  - Reports any remaining Git conflict markers (`<<<<<<<`, `=======`, `>>>>>>>`) in `.tmdl` files.

Preserves UTF-8 BOM, original line endings (CRLF/LF), indentation, and DAX/M expression blocks.
Standard Library Only — Zero external dependencies required.
"""

import argparse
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
    r"cultureInfo|culture|calendar|model)(?:\s+(?P<header>.+))?$",
    re.IGNORECASE,
)

# Boolean flags allowed at most once per scope in TMDL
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

PROP_COLON_PATTERN = re.compile(r"^(?P<key>[A-Za-z_][A-Za-z0-9_]*)\s*:\s*(?P<val>.*)$")
PROP_EQ_PATTERN = re.compile(r"^(?P<key>[A-Za-z_][A-Za-z0-9_]*)\s*=\s*(?P<val>.*)$")
CHANGED_PROP_PATTERN = re.compile(r"^changedProperty\s*=\s*(?P<name>.+)$", re.IGNORECASE)
ANNOTATION_PATTERN = re.compile(r"^annotation\s+(?P<name>[^=\s]+)(?:\s*=\s*(?P<val>.*))?$", re.IGNORECASE)
EXT_PROP_PATTERN = re.compile(r"^extendedProperty\s+(?P<name>[^=\s]+)(?:\s*=\s*(?P<val>.*))?$", re.IGNORECASE)
REF_PATTERN = re.compile(r"^ref\s+(?P<kind>table|cultureInfo|role|expression|perspective)\s+(?P<name>.+)$", re.IGNORECASE)


@dataclass
class PropertyEntry:
    key: Tuple[str, str]    # e.g. ("prop", "defaulthierarchy"), ("flag", "isdefault"), ("annotation", "pbi_formathint")
    raw_key: str
    value: str
    start_line: int         # 0-indexed inclusive
    end_line: int           # 0-indexed exclusive
    lines: List[str]


@dataclass
class ScopeNode:
    obj_type: str
    name: str
    indent: int
    start_line: int         # 0-indexed header line (-1 for file root)
    end_line: int           # 0-indexed exclusive
    header_has_eq: bool = False
    properties: List[PropertyEntry] = field(default_factory=list)
    children: List["ScopeNode"] = field(default_factory=list)
    parent: Optional["ScopeNode"] = None

    @property
    def breadcrumb(self) -> str:
        parts: List[str] = []
        cur: Optional[ScopeNode] = self
        while cur is not None and cur.obj_type != "file":
            label = f"{cur.obj_type} '{cur.name}'" if cur.name else cur.obj_type
            parts.append(label)
            cur = cur.parent
        return " -> ".join(reversed(parts)) if parts else "(file root)"


@dataclass
class ProjectCatalog:
    tables_and_hierarchies: Dict[str, Set[str]] = field(default_factory=dict)  # norm_table -> set(norm_hierarchy)
    table_names: Set[str] = field(default_factory=set)
    relationship_ids: Set[str] = field(default_factory=set)


@dataclass
class HealthStats:
    files_scanned: int = 0
    files_modified: int = 0
    files_with_git_conflicts: int = 0
    exact_dups_auto_fixed: int = 0
    diff_prop_dups_found: int = 0
    diff_prop_dups_fixed: int = 0
    diff_prop_dups_skipped: int = 0
    dup_objects_found: int = 0
    dup_objects_fixed: int = 0
    dup_objects_skipped: int = 0
    broken_variation_refs: int = 0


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


def extract_tmdl_name(header_str: str) -> Tuple[str, bool]:
    """Returns (unquoted_name, header_contains_assignment_outside_quotes)."""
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
    """Parses `Table.Hierarchy` or `'Table Name'.'Hierarchy Name'` cleanly."""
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
    t_name = unquote_tmdl_name(s[:dot_pos])
    h_name = unquote_tmdl_name(s[dot_pos + 1 :])
    return (t_name or None), (h_name or None)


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


def collect_tmdl_files(target_path: Path) -> List[Path]:
    if target_path.is_file():
        return [target_path] if target_path.suffix.lower() == ".tmdl" else []
    out: List[Path] = []
    for root, dirs, files in os.walk(target_path):
        dirs[:] = sorted(d for d in dirs if d not in IGNORED_DIRS)
        for fname in sorted(files):
            fp = Path(root) / fname
            if fp.suffix.lower() == ".tmdl":
                out.append(fp)
    return out


def build_project_catalog(tmdl_files: List[Path]) -> ProjectCatalog:
    """Indexes all tables, hierarchies, and relationship IDs across the PBIP project."""
    cat = ProjectCatalog()
    for fp in tmdl_files:
        try:
            _, lines = read_utf8_lines(fp)
        except Exception:
            continue
        cur_table: Optional[str] = None
        in_fence = False
        for line in lines:
            st = line.strip()
            if st.startswith("```"):
                in_fence = not in_fence
                continue
            if in_fence or not st or st.startswith("///"):
                continue
            if st.startswith(("<<<<<<<", "=======", ">>>>>>>", "|||||||")):
                continue
            m = TMDL_OBJ_PATTERN.match(line)
            if not m:
                continue
            otype = m.group("type").lower()
            oname, _ = extract_tmdl_name(m.group("header") or "")
            if otype == "table" and oname:
                cur_table = oname.lower()
                cat.table_names.add(cur_table)
                cat.tables_and_hierarchies.setdefault(cur_table, set())
            elif otype == "hierarchy" and oname and cur_table:
                cat.tables_and_hierarchies.setdefault(cur_table, set()).add(oname.lower())
            elif otype == "relationship" and oname:
                cat.relationship_ids.add(oname.lower())
    return cat


def _looks_like_tmdl_property_line(stripped: str) -> bool:
    """Returns True if `stripped` matches a valid TMDL property/metadata/ref/flag line."""
    if CHANGED_PROP_PATTERN.match(stripped):
        return True
    if ANNOTATION_PATTERN.match(stripped):
        return True
    if EXT_PROP_PATTERN.match(stripped):
        return True
    if REF_PATTERN.match(stripped):
        return True
    if PROP_COLON_PATTERN.match(stripped):
        return True
    if re.match(r"^[A-Za-z_][A-Za-z0-9_]*$", stripped) and stripped.lower() in KNOWN_BOOL_FLAGS:
        return True
    m_eq = PROP_EQ_PATTERN.match(stripped)
    if m_eq and m_eq.group("key").lower() in ("source", "expression", "filterexpression", "linguisticmetadata"):
        return True
    return False


def parse_tmdl_scope_tree(lines: List[str]) -> Tuple[ScopeNode, bool]:
    """
    Parses a .tmdl file into a hierarchical tree of ScopeNodes with PropertyEntry lists.
    Skips DAX/M expression bodies (` ``` ` fences and `= ...` blocks) so expression code
    is never mistaken for duplicated TMDL properties.
    Returns (root_scope, has_git_conflict_markers).
    """
    n = len(lines)
    root = ScopeNode(obj_type="file", name="", indent=-1, start_line=-1, end_line=n)
    stack: List[ScopeNode] = [root]

    has_conflicts = any(
        l.strip().startswith(("<<<<<<<", "=======", ">>>>>>>")) for l in lines
    )

    in_fence = False
    in_expr_body = False
    expr_owner_indent = -1
    in_multiline_prop: Optional[PropertyEntry] = None
    multiline_prop_indent = -1

    i = 0
    while i < n:
        line = lines[i]
        stripped = line.strip()

        if "```" in stripped:
            # Toggle fence per ``` occurrence (handles single-line ```...``` too)
            if stripped.count("```") % 2 == 1:
                in_fence = not in_fence
            if in_multiline_prop is not None:
                in_multiline_prop.lines.append(line)
                in_multiline_prop.end_line = i + 1
            i += 1
            continue

        if in_fence:
            if in_multiline_prop is not None:
                in_multiline_prop.lines.append(line)
                in_multiline_prop.end_line = i + 1
            i += 1
            continue

        if not stripped:
            if in_multiline_prop is not None:
                # Keep blank line inside multiline property only if next non-blank is deeper indented
                k = i + 1
                deeper = False
                while k < n:
                    ks = lines[k].strip()
                    if ks:
                        kws = lines[k][: len(lines[k]) - len(lines[k].lstrip())]
                        if get_indent_level(kws) > multiline_prop_indent:
                            deeper = True
                        break
                    k += 1
                if deeper:
                    in_multiline_prop.lines.append(line)
                    in_multiline_prop.end_line = i + 1
                else:
                    in_multiline_prop = None
            i += 1
            continue

        if stripped.startswith("///"):
            i += 1
            continue

        ws = line[: len(line) - len(line.lstrip())]
        ind = get_indent_level(ws)

        # Close active multiline property if indentation returned to <= property indent
        if in_multiline_prop is not None:
            if ind > multiline_prop_indent:
                in_multiline_prop.lines.append(line)
                in_multiline_prop.end_line = i + 1
                i += 1
                continue
            else:
                in_multiline_prop = None

        # Check if we are inside a DAX/M expression body of an object header (e.g. measure X = ...)
        if in_expr_body:
            if ind <= expr_owner_indent:
                in_expr_body = False
            elif TMDL_OBJ_PATTERN.match(line):
                in_expr_body = False
            elif _looks_like_tmdl_property_line(stripped) and ind <= expr_owner_indent + 4:
                in_expr_body = False
            else:
                i += 1
                continue

        # Close scopes whose indent >= current line indent
        while len(stack) > 1 and stack[-1].indent >= ind:
            closed = stack.pop()
            closed.end_line = i

        m_obj = TMDL_OBJ_PATTERN.match(line)
        if m_obj:
            otype = m_obj.group("type").lower()
            hdr = m_obj.group("header") or ""
            oname, has_eq = extract_tmdl_name(hdr)
            node = ScopeNode(
                obj_type=otype,
                name=oname,
                indent=ind,
                start_line=i,
                end_line=n,
                header_has_eq=has_eq,
                parent=stack[-1],
            )
            stack[-1].children.append(node)
            stack.append(node)

            if has_eq:
                # Check if expression continues on following lines (trailing `=` or non-property lines)
                rhs = hdr.split("=", 1)[1].strip() if "=" in hdr else ""
                if not rhs or rhs.endswith(("=", "(", "{", ",")):
                    in_expr_body = True
                    expr_owner_indent = ind
                elif otype in ("measure", "column", "expression", "calculationitem", "partition"):
                    # Peek next non-blank line; if deeper than typical property or non-property, treat as expr body
                    k = i + 1
                    while k < n and not lines[k].strip():
                        k += 1
                    if k < n:
                        ks = lines[k].strip()
                        kws = lines[k][: len(lines[k]) - len(lines[k].lstrip())]
                        kind = get_indent_level(kws)
                        if kind > ind and not TMDL_OBJ_PATTERN.match(lines[k]) and not _looks_like_tmdl_property_line(ks):
                            in_expr_body = True
                            expr_owner_indent = ind
            i += 1
            continue

        # Parse property entry inside current top scope
        parent_node = stack[-1]
        entry: Optional[PropertyEntry] = None
        is_multiline_start = False

        m_ch = CHANGED_PROP_PATTERN.match(stripped)
        if m_ch:
            pname = m_ch.group("name").strip()
            entry = PropertyEntry(
                key=("changedproperty", pname.lower()),
                raw_key=f"changedProperty = {pname}",
                value=stripped,
                start_line=i,
                end_line=i + 1,
                lines=[line],
            )
        else:
            m_an = ANNOTATION_PATTERN.match(stripped)
            if m_an:
                aname = unquote_tmdl_name(m_an.group("name"))
                aval = (m_an.group("val") or "").strip()
                entry = PropertyEntry(
                    key=("annotation", aname.lower()),
                    raw_key=f"annotation {aname}",
                    value=aval,
                    start_line=i,
                    end_line=i + 1,
                    lines=[line],
                )
                is_multiline_start = True
            else:
                m_ex = EXT_PROP_PATTERN.match(stripped)
                if m_ex:
                    ename = unquote_tmdl_name(m_ex.group("name"))
                    eval_s = (m_ex.group("val") or "").strip()
                    entry = PropertyEntry(
                        key=("extendedproperty", ename.lower()),
                        raw_key=f"extendedProperty {ename}",
                        value=eval_s,
                        start_line=i,
                        end_line=i + 1,
                        lines=[line],
                    )
                    is_multiline_start = True
                else:
                    m_ref = REF_PATTERN.match(stripped)
                    if m_ref:
                        rk = m_ref.group("kind").lower()
                        rn = unquote_tmdl_name(m_ref.group("name"))
                        entry = PropertyEntry(
                            key=("ref", f"{rk}:{rn.lower()}"),
                            raw_key=f"ref {rk}",
                            value=rn,
                            start_line=i,
                            end_line=i + 1,
                            lines=[line],
                        )
                    else:
                        m_col = PROP_COLON_PATTERN.match(stripped)
                        if m_col:
                            k_raw = m_col.group("key")
                            v_raw = m_col.group("val").strip()
                            entry = PropertyEntry(
                                key=("prop", k_raw.lower()),
                                raw_key=k_raw,
                                value=v_raw,
                                start_line=i,
                                end_line=i + 1,
                                lines=[line],
                            )
                            is_multiline_start = True
                        else:
                            m_eq = PROP_EQ_PATTERN.match(stripped)
                            if m_eq:
                                k_raw = m_eq.group("key")
                                v_raw = m_eq.group("val").strip()
                                entry = PropertyEntry(
                                    key=("prop", k_raw.lower()),
                                    raw_key=k_raw,
                                    value=v_raw,
                                    start_line=i,
                                    end_line=i + 1,
                                    lines=[line],
                                )
                                is_multiline_start = True
                            elif re.match(r"^[A-Za-z_][A-Za-z0-9_]*$", stripped) and stripped.lower() in KNOWN_BOOL_FLAGS:
                                entry = PropertyEntry(
                                    key=("flag", stripped.lower()),
                                    raw_key=stripped,
                                    value=stripped.lower(),
                                    start_line=i,
                                    end_line=i + 1,
                                    lines=[line],
                                )

        if entry is not None:
            parent_node.properties.append(entry)
            if is_multiline_start:
                in_multiline_prop = entry
                multiline_prop_indent = ind

        i += 1

    while len(stack) > 1:
        closed = stack.pop()
        closed.end_line = n

    return root, has_conflicts


def score_variation_candidate(
    prop: PropertyEntry,
    catalog: ProjectCatalog,
) -> Tuple[bool, str]:
    """
    Validates a `defaultHierarchy` or `relationship` property against the project catalog.
    Returns (is_valid_in_catalog, reason_note).
    """
    k = prop.key[1]
    if k == "defaulthierarchy":
        t_name, h_name = parse_tmdl_dot_ref(prop.value)
        if not t_name or not h_name:
            return False, "invalid Table.Hierarchy syntax"
        tn_l = t_name.lower()
        hn_l = h_name.lower()
        if tn_l in catalog.tables_and_hierarchies:
            if hn_l in catalog.tables_and_hierarchies[tn_l]:
                return True, f"EXISTS on disk ({t_name}.tmdl -> hierarchy '{h_name}')"
            return True, f"table '{t_name}' exists on disk (hierarchy '{h_name}' not listed)"
        if catalog.table_names:
            return False, f"MISSING table '{t_name}' on disk"
        return False, ""

    if k == "relationship":
        rid = unquote_tmdl_name(prop.value).lower()
        if rid in catalog.relationship_ids:
            return True, "EXISTS in relationships.tmdl"
        if catalog.relationship_ids:
            return False, "MISSING in relationships.tmdl"
        return False, ""

    return False, ""


def collapse_excessive_blank_lines(lines: List[str], eol: str) -> List[str]:
    out: List[str] = []
    blank_run = 0
    for l in lines:
        if not l.strip():
            blank_run += 1
            if blank_run <= 1:
                out.append(eol if l.endswith("\n") else l)
        else:
            blank_run = 0
            out.append(l)
    return out


def fix_tmdl_file_health(
    file_path: Path,
    catalog: ProjectCatalog,
    dry_run: bool,
    auto_fix: bool,
    keep_pref: str,
    validate_variations: bool,
    stats: HealthStats,
) -> None:
    """
    Scans a single .tmdl file for DuplicatedProperty, DuplicatedObject, and broken variation refs,
    fixing them interactively or automatically.
    """
    try:
        has_bom, lines = read_utf8_lines(file_path)
    except Exception:
        return

    stats.files_scanned += 1
    eol = detect_eol(lines)
    root, has_conflicts = parse_tmdl_scope_tree(lines)

    if has_conflicts:
        stats.files_with_git_conflicts += 1
        print(
            f"\n{CLR_YELLOW}[SKIPPED - GIT CONFLICTS PRESENT]{CLR_RESET} {file_path}: "
            f"Resolve <<<<<<< markers first using PBIP-IdConflictResolver.py."
        )
        return

    lines_to_delete: Set[int] = set()
    global_choice: Optional[str] = keep_pref if auto_fix else None  # "first" | "last" | "recommended"
    file_issues_header_printed = False

    def ensure_header() -> None:
        nonlocal file_issues_header_printed
        if not file_issues_header_printed:
            print(f"\n{CLR_BOLD}File: {file_path}{CLR_RESET}")
            file_issues_header_printed = True

    def walk_scope(node: ScopeNode) -> None:
        nonlocal global_choice

        # 1. Check duplicated properties inside THIS scope
        props_by_key: Dict[Tuple[str, str], List[PropertyEntry]] = {}
        for p in node.properties:
            props_by_key.setdefault(p.key, []).append(p)

        for p_key, p_list in props_by_key.items():
            if len(p_list) <= 1:
                continue

            # Check if all occurrences have the exact same normalized body
            norm_bodies = [
                tuple(l.strip() for l in p.lines) for p in p_list
            ]
            if len(set(norm_bodies)) == 1:
                # Exact duplicate property! Safe to auto-remove duplicates (keep occurrence #1)
                ensure_header()
                for dup_p in p_list[1:]:
                    for li in range(dup_p.start_line, dup_p.end_line):
                        lines_to_delete.add(li)
                stats.exact_dups_auto_fixed += len(p_list) - 1
                action_word = "Would auto-dedup" if dry_run else "Auto-deduped"
                print(
                    f"  {CLR_GREEN}[EXACT DUPLICATE FIXED]{CLR_RESET} {node.breadcrumb} -> "
                    f"`{p_list[0].raw_key}` appeared {len(p_list)}x (lines {', '.join(str(x.start_line + 1) for x in p_list)}): "
                    f"{action_word} keeping line {p_list[0].start_line + 1}."
                )
                continue

            # Differing duplicate property (like defaultHierarchy with two different LocalDateTables!)
            stats.diff_prop_dups_found += 1
            ensure_header()

            scored = [score_variation_candidate(p, catalog) for p in p_list]
            rec_idx: Optional[int] = next((idx for idx, (ok, _) in enumerate(scored) if ok), None)

            print(
                f"\n  {CLR_RED}[DUPLICATED PROPERTY]{CLR_RESET} {node.breadcrumb}\n"
                f"    Property `{p_list[0].raw_key}` appears {len(p_list)} times with DIFFERENT values:"
            )
            for idx_p, (p_obj, (ok, note)) in enumerate(zip(p_list, scored), 1):
                badge = f" {CLR_GREEN}[RECOMMENDED: {note}]{CLR_RESET}" if ok else (f" {CLR_RED}[{note}]{CLR_RESET}" if note else "")
                val_disp = " ".join(l.strip() for l in p_obj.lines)
                print(f"      {idx_p} - Line {p_obj.start_line + 1}: {val_disp}{badge}")

            if dry_run:
                continue

            keep_idx: Optional[int] = None
            if global_choice == "recommended" and rec_idx is not None:
                keep_idx = rec_idx
                print(f"    {CLR_GREEN}[AUTO-RECOMMENDED]{CLR_RESET} Keeping option {keep_idx + 1} (line {p_list[keep_idx].start_line + 1}).")
            elif global_choice == "first":
                keep_idx = 0
                print(f"    {CLR_GREEN}[AUTO-FIRST]{CLR_RESET} Keeping option 1 (line {p_list[0].start_line + 1}).")
            elif global_choice == "last":
                keep_idx = len(p_list) - 1
                print(f"    {CLR_GREEN}[AUTO-LAST]{CLR_RESET} Keeping option {keep_idx + 1} (line {p_list[keep_idx].start_line + 1}).")
            elif global_choice == "recommended":
                keep_idx = 0
                print(f"    {CLR_GREEN}[AUTO-FIRST]{CLR_RESET} Keeping option 1 (line {p_list[0].start_line + 1}).")
            else:
                rec_hint = f", r = Recommended (#{rec_idx + 1})" if rec_idx is not None else ""
                while True:
                    ans = input(
                        f"    Choose which to KEEP (1-{len(p_list)}{rec_hint}, 1A = Always 1st, 2A = Always 2nd, rA = Always Recommended, s = Skip): "
                    ).strip().lower()
                    if ans in ("s", "skip"):
                        keep_idx = None
                        break
                    if ans == "r" and rec_idx is not None:
                        keep_idx = rec_idx
                        break
                    if ans == "ra":
                        global_choice = "recommended"
                        keep_idx = rec_idx if rec_idx is not None else 0
                        break
                    if ans == "1a":
                        global_choice = "first"
                        keep_idx = 0
                        break
                    if ans == "2a":
                        global_choice = "last"
                        keep_idx = len(p_list) - 1
                        break
                    if ans.isdigit() and 1 <= int(ans) <= len(p_list):
                        keep_idx = int(ans) - 1
                        break
                    print(f"    Invalid input. Enter 1-{len(p_list)}, r, 1A, 2A, rA, or s.")

            if keep_idx is None:
                stats.diff_prop_dups_skipped += 1
                print(f"    {CLR_YELLOW}Skipped.{CLR_RESET}")
                continue

            for idx_p, p_obj in enumerate(p_list):
                if idx_p != keep_idx:
                    for li in range(p_obj.start_line, p_obj.end_line):
                        lines_to_delete.add(li)
            stats.diff_prop_dups_fixed += 1
            print(f"    {CLR_GREEN}[FIXED]{CLR_RESET} Kept line {p_list[keep_idx].start_line + 1} and removed {len(p_list) - 1} duplicate(s).")

        # 2. Validate variation references if enabled (single non-duplicated broken refs)
        if validate_variations and node.obj_type == "variation":
            for p in node.properties:
                if p.key[1] in ("defaulthierarchy", "relationship"):
                    # Only report if not already scheduled for deletion
                    if p.start_line not in lines_to_delete:
                        ok, note = score_variation_candidate(p, catalog)
                        if not ok and note.startswith("MISSING"):
                            stats.broken_variation_refs += 1
                            ensure_header()
                            print(
                                f"  {CLR_YELLOW}[BROKEN VARIATION REF]{CLR_RESET} {node.breadcrumb} (line {p.start_line + 1}): "
                                f"`{p.raw_key}: {p.value}` -> {note}"
                            )

        # 3. Check duplicate sibling child objects (e.g. two `variation Variation`, two `column Foo`, two `level Year`)
        children_by_key: Dict[Tuple[str, str], List[ScopeNode]] = {}
        for ch in node.children:
            if ch.name:
                children_by_key.setdefault((ch.obj_type.lower(), ch.name.lower()), []).append(ch)

        for (c_type, _), ch_list in children_by_key.items():
            if len(ch_list) <= 1:
                continue
            stats.dup_objects_found += 1
            ensure_header()
            bodies = [tuple(l.strip() for l in lines[c.start_line : c.end_line] if l.strip()) for c in ch_list]
            if len(set(bodies)) == 1:
                for dup_c in ch_list[1:]:
                    for li in range(dup_c.start_line, dup_c.end_line):
                        lines_to_delete.add(li)
                stats.dup_objects_fixed += 1
                print(
                    f"  {CLR_GREEN}[EXACT DUPLICATE OBJECT FIXED]{CLR_RESET} {node.breadcrumb} -> "
                    f"{c_type} '{ch_list[0].name}' appeared {len(ch_list)}x (identical): kept lines {ch_list[0].start_line + 1}-{ch_list[0].end_line}."
                )
            else:
                print(
                    f"\n  {CLR_RED}[DUPLICATE OBJECT]{CLR_RESET} {node.breadcrumb} -> "
                    f"{c_type} '{ch_list[0].name}' appears {len(ch_list)} times:"
                )
                for idx_c, ch_obj in enumerate(ch_list, 1):
                    print(f"      {idx_c} - Lines {ch_obj.start_line + 1}-{ch_obj.end_line}")
                if dry_run:
                    continue
                if auto_fix:
                    keep_c = 0 if keep_pref != "last" else len(ch_list) - 1
                else:
                    while True:
                        ans = input(f"    Choose which {c_type} '{ch_list[0].name}' to KEEP (1-{len(ch_list)}, or s = Skip): ").strip().lower()
                        if ans in ("s", "skip"):
                            keep_c = -1
                            break
                        if ans.isdigit() and 1 <= int(ans) <= len(ch_list):
                            keep_c = int(ans) - 1
                            break
                        print(f"    Invalid input. Enter 1-{len(ch_list)} or s.")
                if keep_c < 0:
                    stats.dup_objects_skipped += 1
                else:
                    for idx_c, ch_obj in enumerate(ch_list):
                        if idx_c != keep_c:
                            for li in range(ch_obj.start_line, ch_obj.end_line):
                                lines_to_delete.add(li)
                    stats.dup_objects_fixed += 1
                    print(f"    {CLR_GREEN}[FIXED]{CLR_RESET} Kept occurrence #{keep_c + 1} of {c_type} '{ch_list[0].name}'.")

        for ch in node.children:
            walk_scope(ch)

    walk_scope(root)

    if lines_to_delete and not dry_run:
        new_lines = [line for idx, line in enumerate(lines) if idx not in lines_to_delete]
        cleaned = collapse_excessive_blank_lines(new_lines, eol)
        write_utf8_lines(file_path, cleaned, has_bom)
        stats.files_modified += 1
        print(f"  {CLR_GREEN}[SAVED]{CLR_RESET} {file_path}")


def run_health_pass(
    tmdl_files: List[Path],
    dry_run: bool,
    auto_fix: bool,
    keep_pref: str,
    validate_variations: bool,
) -> HealthStats:
    catalog = build_project_catalog(tmdl_files)
    stats = HealthStats()

    print("\n" + CLR_CYAN + "=" * 80 + CLR_RESET)
    mode_lbl = "DRY-RUN HEALTH SCAN" if dry_run else "TMDL DUPLICATE PROPERTY & HEALTH FIXER"
    print(f"{CLR_BOLD}  {mode_lbl}{CLR_RESET}")
    print(f"  Indexed {len(tmdl_files)} .tmdl file(s) | {len(catalog.table_names)} table(s) | {len(catalog.relationship_ids)} relationship(s)")
    print(CLR_CYAN + "=" * 80 + CLR_RESET)

    for fp in tmdl_files:
        fix_tmdl_file_health(
            fp,
            catalog=catalog,
            dry_run=dry_run,
            auto_fix=auto_fix,
            keep_pref=keep_pref,
            validate_variations=validate_variations,
            stats=stats,
        )

    print("\n" + CLR_CYAN + "=" * 80 + CLR_RESET)
    print(CLR_BOLD + ("  DRY-RUN SUMMARY" if dry_run else "  FINAL SUMMARY") + CLR_RESET)
    print(CLR_CYAN + "=" * 80 + CLR_RESET)
    print(f"  TMDL files scanned               : {stats.files_scanned}")
    print(f"  TMDL files modified              : {stats.files_modified}")
    print(f"  Files skipped (Git conflicts)    : {stats.files_with_git_conflicts}")
    print(f"  Exact duplicate properties fixed : {stats.exact_dups_auto_fixed}")
    print(f"  Differing duplicate props found  : {stats.diff_prop_dups_found}")
    if not dry_run:
        print(f"  Differing duplicate props fixed  : {stats.diff_prop_dups_fixed}")
        print(f"  Differing duplicate props skipped: {stats.diff_prop_dups_skipped}")
    print(f"  Duplicate sibling objects found  : {stats.dup_objects_found}")
    if not dry_run:
        print(f"  Duplicate sibling objects fixed  : {stats.dup_objects_fixed}")
        print(f"  Duplicate sibling objects skipped: {stats.dup_objects_skipped}")
    if validate_variations:
        print(f"  Broken variation refs found      : {stats.broken_variation_refs}")
    return stats


def choose_menu_option() -> Optional[str]:
    print("\n" + CLR_CYAN + "=" * 80 + CLR_RESET)
    print(CLR_BOLD + "  Power BI PBIP TMDL DuplicatedProperty & Format Error Fixer" + CLR_RESET)
    print(CLR_CYAN + "=" * 80 + CLR_RESET)
    print("  1 - Fix All Duplicated Properties & Duplicate Objects (defaultHierarchy, relationship, isHidden, etc.)")
    print("  2 - Fix Duplicated Properties + Validate Variation References (check LocalDateTable & relationships)")
    print("  3 - Dry-Run Full Health Scan (Report all TMDL parsing/duplication issues without modifying files)")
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
        description="Fix TMDL DuplicatedProperty and DuplicatedObject parsing errors across Power BI PBIP .tmdl files."
    )
    parser.add_argument("path", nargs="?", help="Path to PBIP project folder, definition folder, or .tmdl file.")
    parser.add_argument(
        "--auto-fix",
        action="store_true",
        help="Automatically fix exact and differing duplicate properties/objects without prompting.",
    )
    parser.add_argument(
        "--keep",
        choices=["recommended", "first", "last"],
        default="recommended",
        help="Which duplicate to keep in --auto-fix mode (default: recommended, which prefers valid disk/relationship matches).",
    )
    parser.add_argument(
        "--validate-variations",
        action="store_true",
        help="Also report single broken variation defaultHierarchy/relationship references.",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Scan and report all issues without modifying any files.",
    )
    args = parser.parse_args()

    path_str = args.path or input("Enter PBIP folder or .tmdl file path: ").strip()
    path_str = path_str.strip("\"'")
    if not path_str:
        print("Error: No path provided.", file=sys.stderr)
        sys.exit(1)

    target_path = Path(path_str)
    if not target_path.exists():
        print(f"Error: Path '{path_str}' does not exist.", file=sys.stderr)
        sys.exit(1)

    tmdl_files = collect_tmdl_files(target_path)
    if not tmdl_files:
        print(f"No .tmdl files found under '{target_path}'.")
        return

    if args.dry_run or args.auto_fix or args.validate_variations:
        run_health_pass(
            tmdl_files,
            dry_run=args.dry_run,
            auto_fix=args.auto_fix,
            keep_pref=args.keep,
            validate_variations=args.validate_variations,
        )
        return

    while True:
        sel = choose_menu_option()
        if sel is None:
            print("\nExiting. Goodbye!")
            return
        tmdl_files = collect_tmdl_files(target_path)
        if sel == "1":
            run_health_pass(tmdl_files, dry_run=False, auto_fix=False, keep_pref="recommended", validate_variations=False)
        elif sel == "2":
            run_health_pass(tmdl_files, dry_run=False, auto_fix=False, keep_pref="recommended", validate_variations=True)
        elif sel == "3":
            run_health_pass(tmdl_files, dry_run=True, auto_fix=False, keep_pref="recommended", validate_variations=True)


if __name__ == "__main__":
    main()
