#!/usr/bin/env python3
"""
Power BI PBIP Duplicate TMDL Object Merger (PBIP-DuplicateObjectMerger.py).

Fixes Power BI Desktop deserialization / merge errors such as:
  "TMDL objects cannot be merged because both declare the same property: dataType
   AdditionalInformation:
     1st object: type=Column, name='COST_CENTER_SS', path='./tables/COST_CENTER_LEGACY'
     2nd object: type=Column, name='COST_CENTER_SS', path='./tables/COST_CENTER_LEGACY'"

How it resolves duplicate sibling TMDL declarations (`column`, `measure`, `partition`,
`hierarchy`, `level`, `variation`, `role`, `calculationItem`, `expression`, `relationship`, etc.):
1. Parses every `.tmdl` file into an object/property tree (preserving leading `///` doc comments,
   header DAX/M expression blocks, metadata properties, annotations, flags, and nested children,
   while ignoring DAX/M code bodies and safely skipping files with Git `<<<<<<<` conflict markers).
2. Finds any duplicate sibling objects sharing the same `(type, name)` within the same parent scope
   (such as two `column COST_CENTER_SS` blocks in `COST_CENTER_LEGACY.tmdl`).
3. Smartly MERGES all duplicate declarations into ONE unified object:
   - Identical properties (e.g. matching `dataType`, `sourceColumn`, `isHidden`) -> auto-deduped.
   - Disjoint additions present on only one declaration -> BOTH kept!
   - Conflicting values on the same property (e.g. different `dataType`, `lineageTag`, `formatString`,
     or DAX/M expressions) -> prompts you clearly (with `1`, `2`, `1A`, `2A`, `r` for valid
     `LocalDateTable_*` / `relationship`, `s`, `q`) or uses `--auto-merge --keep first|last`.
   - Recursively merges duplicate nested child objects (like `variation Variation` or `level`).
4. Preserves UTF-8 BOM, CRLF/LF line endings, and clean TMDL indentation.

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
    r"cultureInfo|culture|calendar|model|queryGroup|tablePermission|database)(?:\s+(?P<header>.+))?$",
    re.IGNORECASE,
)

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
    "fromcardinality",
    "tocardinality",
    "crossfilteringbehavior",
    "securityfilteringbehavior",
    "joinondatedbehavior",
    "relyonreferentialintegrity",
    "isactive",
    "directlakebehavior",
    "defaultpowerbidatasourceversion",
    "culturerelationship",
    "compatibilitylevel",
    "discourageimplicitmeasures",
    "alternatesourceprecedence",
    "datagroup",
    "contenttype",
    "resulttype",
    "order",
    "ordinal",
    "column",
    "precedence",
    "source",
    "dataview",
}

KNOWN_TMDL_EQ_PROPS = {"source", "expression", "filterexpression", "linguisticmetadata"}

PROP_COLON_RE = re.compile(r"^(?P<key>[A-Za-z_][A-Za-z0-9_]*)\s*:\s*(?P<val>.*)$")
PROP_EQ_RE = re.compile(r"^(?P<key>[A-Za-z_][A-Za-z0-9_]*)\s*=\s*(?P<val>.*)$")
CHANGED_PROP_RE = re.compile(r"^changedProperty\s*=\s*(?P<name>.+)$", re.IGNORECASE)
ANNOTATION_RE = re.compile(r"^annotation\s+(?P<name>[^=\s]+)(?:\s*=\s*(?P<val>.*))?$", re.IGNORECASE)
EXT_PROP_RE = re.compile(r"^extendedProperty\s+(?P<name>[^=\s]+)(?:\s*=\s*(?P<val>.*))?$", re.IGNORECASE)
REF_RE = re.compile(r"^ref\s+(?P<kind>table|cultureInfo|role|expression|perspective)\s+(?P<name>.+)$", re.IGNORECASE)


@dataclass
class MemberProperty:
    key: Tuple[str, str]
    raw_key: str
    norm_val: str
    lines: List[str]
    start_line: int
    end_line: int


@dataclass
class ObjectNode:
    obj_type: str
    name: str
    norm_name: str
    indent: int
    indent_str: str
    start_line: int
    header_line_idx: int
    end_line: int
    doc_comments: List[str] = field(default_factory=list)
    header_lines: List[str] = field(default_factory=list)
    properties: List[MemberProperty] = field(default_factory=list)
    children: List["ObjectNode"] = field(default_factory=list)
    parent: Optional["ObjectNode"] = None

    @property
    def breadcrumb(self) -> str:
        parts: List[str] = []
        cur: Optional[ObjectNode] = self
        while cur is not None and cur.obj_type != "file":
            lbl = f"{cur.obj_type} '{cur.name}'" if cur.name else cur.obj_type
            parts.append(lbl)
            cur = cur.parent
        return " -> ".join(reversed(parts)) if parts else "(file root)"


@dataclass
class ProjectCatalog:
    tables_and_hierarchies: Dict[str, Set[str]] = field(default_factory=dict)
    table_names: Set[str] = field(default_factory=set)
    relationship_ids: Set[str] = field(default_factory=set)
    top_tables_across_files: Dict[str, List[Path]] = field(default_factory=dict)


@dataclass
class MergeStats:
    files_scanned: int = 0
    files_modified: int = 0
    files_skipped_git_conflicts: int = 0
    dup_groups_found: int = 0
    dup_groups_merged: int = 0
    dup_groups_skipped: int = 0
    dup_objects_collapsed: int = 0
    cross_file_dup_tables: int = 0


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


def _parse_tmdl_dot_ref(ref_str: str) -> Tuple[Optional[str], Optional[str]]:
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


def _is_valid_tmdl_obj_match(m_obj: Optional[re.Match]) -> bool:
    if not m_obj:
        return False
    otype = m_obj.group("type").lower()
    hdr = (m_obj.group("header") or "").strip()
    if hdr.startswith(("=", ":")):
        return False
    if otype not in ("model", "calendar", "database") and not hdr:
        return False
    return True


def _looks_like_tmdl_prop(stripped: str, strict_for_expr_exit: bool = False) -> bool:
    if (
        CHANGED_PROP_RE.match(stripped)
        or ANNOTATION_RE.match(stripped)
        or EXT_PROP_RE.match(stripped)
        or REF_RE.match(stripped)
    ):
        return True
    if re.match(r"^[A-Za-z_][A-Za-z0-9_]*$", stripped) and stripped.lower() in KNOWN_BOOL_FLAGS:
        return True
    m_col = PROP_COLON_RE.match(stripped)
    if m_col:
        if not strict_for_expr_exit:
            return True
        kr = m_col.group("key")
        return kr[0].islower() and kr.lower() in KNOWN_TMDL_COLON_PROPS
    m_eq = PROP_EQ_RE.match(stripped)
    if m_eq:
        kr = m_eq.group("key")
        return kr[0].islower() and kr.lower() in KNOWN_TMDL_EQ_PROPS
    return False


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
    cat = ProjectCatalog()
    for fp in tmdl_files:
        try:
            raw = fp.read_bytes()
            text = (raw[3:] if raw.startswith(b"\xef\xbb\xbf") else raw).decode("utf-8")
            lines = text.splitlines(keepends=True)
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
            if not _is_valid_tmdl_obj_match(m):
                continue
            otype = m.group("type").lower()
            oname, _ = extract_tmdl_name(m.group("header") or "")
            if otype == "table" and oname:
                cur_table = oname.lower()
                cat.table_names.add(cur_table)
                cat.tables_and_hierarchies.setdefault(cur_table, set())
                cat.top_tables_across_files.setdefault(cur_table, [])
                if fp not in cat.top_tables_across_files[cur_table]:
                    cat.top_tables_across_files[cur_table].append(fp)
            elif otype == "hierarchy" and oname and cur_table:
                cat.tables_and_hierarchies.setdefault(cur_table, set()).add(oname.lower())
            elif otype == "relationship" and oname:
                cat.relationship_ids.add(oname.lower())
    return cat


def parse_tmdl_object_tree(lines: List[str]) -> Tuple[ObjectNode, bool]:
    """
    Parses a .tmdl file into a tree of ObjectNodes preserving leading `///` doc comments,
    DAX/M expression bodies in `header_lines`, structured `properties`, and nested `children`.
    """
    n = len(lines)
    root = ObjectNode(obj_type="file", name="", norm_name="", indent=-1, indent_str="", start_line=0, header_line_idx=-1, end_line=n)
    stack: List[ObjectNode] = [root]

    has_conflicts = any(l.strip().startswith(("<<<<<<<", "=======", ">>>>>>>")) for l in lines)
    if has_conflicts:
        return root, True

    in_fence = False
    in_expr_body = False
    expr_owner_node: Optional[ObjectNode] = None
    in_multiline_prop: Optional[MemberProperty] = None
    multiline_prop_indent = -1
    pending_docs: List[Tuple[int, str]] = []

    i = 0
    while i < n:
        line = lines[i]
        stripped = line.strip()

        if "```" in stripped:
            if stripped.count("```") % 2 == 1:
                in_fence = not in_fence
            if in_expr_body and expr_owner_node is not None:
                expr_owner_node.header_lines.append(line)
            elif in_multiline_prop is not None:
                in_multiline_prop.lines.append(line)
                in_multiline_prop.end_line = i + 1
            i += 1
            continue

        if in_fence:
            if in_expr_body and expr_owner_node is not None:
                expr_owner_node.header_lines.append(line)
            elif in_multiline_prop is not None:
                in_multiline_prop.lines.append(line)
                in_multiline_prop.end_line = i + 1
            i += 1
            continue

        if not stripped:
            pending_docs = []
            if in_expr_body and expr_owner_node is not None:
                k = i + 1
                keeps_expr = False
                while k < n:
                    ks = lines[k].strip()
                    if ks:
                        kws = lines[k][: len(lines[k]) - len(lines[k].lstrip())]
                        kind = get_indent_level(kws)
                        m_no = TMDL_OBJ_PATTERN.match(lines[k])
                        if _is_valid_tmdl_obj_match(m_no) and kind <= expr_owner_node.indent:
                            keeps_expr = False
                        elif _looks_like_tmdl_prop(ks, strict_for_expr_exit=True) and kind <= expr_owner_node.indent + 4:
                            keeps_expr = False
                        else:
                            keeps_expr = True
                        break
                    k += 1
                if keeps_expr:
                    expr_owner_node.header_lines.append(line)
                else:
                    in_expr_body = False
                    expr_owner_node = None
            elif in_multiline_prop is not None:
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
            if in_expr_body and expr_owner_node is not None:
                expr_owner_node.header_lines.append(line)
            else:
                pending_docs.append((i, line))
            i += 1
            continue

        ws = line[: len(line) - len(line.lstrip())]
        ind = get_indent_level(ws)

        if in_multiline_prop is not None:
            if ind > multiline_prop_indent:
                in_multiline_prop.lines.append(line)
                in_multiline_prop.end_line = i + 1
                i += 1
                continue
            in_multiline_prop = None

        if in_expr_body and expr_owner_node is not None:
            m_next_obj = TMDL_OBJ_PATTERN.match(line)
            if _is_valid_tmdl_obj_match(m_next_obj) and ind <= expr_owner_node.indent:
                in_expr_body = False
                expr_owner_node = None
            elif _looks_like_tmdl_prop(stripped, strict_for_expr_exit=True) and ind <= expr_owner_node.indent + 4:
                in_expr_body = False
                expr_owner_node = None
            else:
                expr_owner_node.header_lines.append(line)
                i += 1
                continue

        close_at = pending_docs[0][0] if pending_docs else i
        m_obj_peek = TMDL_OBJ_PATTERN.match(line)
        close_line = close_at if _is_valid_tmdl_obj_match(m_obj_peek) else i
        while len(stack) > 1 and stack[-1].indent >= ind:
            closed = stack.pop()
            closed.end_line = close_line

        m_obj = TMDL_OBJ_PATTERN.match(line)
        if _is_valid_tmdl_obj_match(m_obj):
            otype = m_obj.group("type").lower()
            hdr = m_obj.group("header") or ""
            oname, has_eq = extract_tmdl_name(hdr)
            doc_start = pending_docs[0][0] if pending_docs else i
            doc_lines = [dl for _, dl in pending_docs]
            pending_docs = []

            node = ObjectNode(
                obj_type=otype,
                name=oname,
                norm_name=oname.lower(),
                indent=ind,
                indent_str=ws,
                start_line=doc_start,
                header_line_idx=i,
                end_line=n,
                doc_comments=doc_lines,
                header_lines=[line],
                parent=stack[-1],
            )
            stack[-1].children.append(node)
            stack.append(node)

            if has_eq and otype in ("measure", "column", "expression", "calculationitem", "partition"):
                in_expr_body = True
                expr_owner_node = node
            i += 1
            continue

        pending_docs = []
        parent_node = stack[-1]
        entry: Optional[MemberProperty] = None
        is_multiline_start = False

        if (m_ch := CHANGED_PROP_RE.match(stripped)):
            pname = m_ch.group("name").strip()
            entry = MemberProperty(("changedproperty", pname.lower()), f"changedProperty = {pname}", stripped.lower(), [line], i, i + 1)
        elif (m_an := ANNOTATION_RE.match(stripped)):
            aname = unquote_tmdl_name(m_an.group("name"))
            aval = (m_an.group("val") or "").strip()
            entry = MemberProperty(("annotation", aname.lower()), f"annotation {aname}", aval, [line], i, i + 1)
            is_multiline_start = True
        elif (m_ex := EXT_PROP_RE.match(stripped)):
            ename = unquote_tmdl_name(m_ex.group("name"))
            eval_s = (m_ex.group("val") or "").strip()
            entry = MemberProperty(("extendedproperty", ename.lower()), f"extendedProperty {ename}", eval_s, [line], i, i + 1)
            is_multiline_start = True
        elif (m_ref := REF_RE.match(stripped)):
            rk = m_ref.group("kind").lower()
            rn = unquote_tmdl_name(m_ref.group("name"))
            entry = MemberProperty(("ref", f"{rk}:{rn.lower()}"), f"ref {rk}", rn.lower(), [line], i, i + 1)
        elif (m_col := PROP_COLON_RE.match(stripped)) and parent_node.obj_type != "file":
            kr = m_col.group("key")
            vr = m_col.group("val").strip()
            entry = MemberProperty(("prop", kr.lower()), kr, vr, [line], i, i + 1)
            is_multiline_start = True
        elif (m_eq := PROP_EQ_RE.match(stripped)) and parent_node.obj_type != "file":
            kr = m_eq.group("key")
            kl = kr.lower()
            if kr[0].islower() and kl in KNOWN_TMDL_EQ_PROPS:
                if kl != "source" or parent_node.obj_type == "partition":
                    entry = MemberProperty(("prop", kl), kr, m_eq.group("val").strip(), [line], i, i + 1)
                    is_multiline_start = True
        elif re.match(r"^[A-Za-z_][A-Za-z0-9_]*$", stripped) and stripped.lower() in KNOWN_BOOL_FLAGS and parent_node.obj_type != "file":
            entry = MemberProperty(("flag", stripped.lower()), stripped, stripped.lower(), [line], i, i + 1)

        if entry is not None:
            parent_node.properties.append(entry)
            if is_multiline_start:
                in_multiline_prop = entry
                multiline_prop_indent = ind

        i += 1

    while len(stack) > 1:
        closed = stack.pop()
        closed.end_line = n

    return root, False


def _score_candidate(key: Tuple[str, str], lines: List[str], catalog: ProjectCatalog) -> Tuple[bool, str]:
    joined = " ".join(l.strip() for l in lines)
    if key == ("prop", "defaulthierarchy"):
        val = joined.split(":", 1)[1].strip() if ":" in joined else joined
        t_name, h_name = _parse_tmdl_dot_ref(val)
        if t_name and t_name.lower() in catalog.tables_and_hierarchies:
            if h_name and h_name.lower() in catalog.tables_and_hierarchies[t_name.lower()]:
                return True, f"EXISTS on disk ({t_name}.tmdl -> hierarchy '{h_name}')"
            return True, f"table '{t_name}' exists on disk"
        if t_name and catalog.table_names:
            return False, f"MISSING table '{t_name}' on disk"
    elif key == ("prop", "relationship"):
        val = joined.split(":", 1)[1].strip() if ":" in joined else joined
        rid = unquote_tmdl_name(val).lower()
        if rid in catalog.relationship_ids:
            return True, "EXISTS in relationships.tmdl"
        if catalog.relationship_ids:
            return False, "MISSING in relationships.tmdl"
    return False, ""


def _prop_norm_signature(p: MemberProperty) -> Tuple[str, ...]:
    return tuple(l.strip() for l in p.lines if l.strip())


def _render_object_node(node: ObjectNode, eol: str) -> List[str]:
    out: List[str] = []
    out.extend(node.doc_comments)
    out.extend(node.header_lines)

    core_props = [p for p in node.properties if p.key[0] in ("prop", "flag", "ref")]
    changed_props = [p for p in node.properties if p.key[0] == "changedproperty"]
    meta_props = [p for p in node.properties if p.key[0] in ("annotation", "extendedproperty")]

    for p in core_props:
        out.extend(p.lines)

    if changed_props:
        if core_props and out and out[-1].strip():
            out.append(eol)
        for p in changed_props:
            out.extend(p.lines)

    if meta_props:
        if (core_props or changed_props) and out and out[-1].strip():
            out.append(eol)
        for p in meta_props:
            out.extend(p.lines)

    for child in node.children:
        if out and out[-1].strip():
            out.append(eol)
        out.extend(_render_object_node(child, eol))

    return out


class ChoiceState:
    def __init__(self, auto_merge: bool, keep_pref: str) -> None:
        self.auto_merge = auto_merge
        self.global_keep: Optional[str] = keep_pref if auto_merge else None
        self.quit_requested = False


def _prompt_collision_choice(
    num_opts: int,
    rec_idx: Optional[int],
    choice_state: ChoiceState,
    item_desc: str,
) -> Optional[int]:
    if choice_state.global_keep == "recommended" and rec_idx is not None:
        print(f"      {CLR_GREEN}[AUTO-RECOMMENDED]{CLR_RESET} Keeping #{rec_idx + 1} for `{item_desc}`.")
        return rec_idx
    if choice_state.global_keep == "first" or choice_state.global_keep == "recommended":
        print(f"      {CLR_GREEN}[AUTO-FIRST]{CLR_RESET} Keeping #1 for `{item_desc}`.")
        return 0
    if choice_state.global_keep == "last":
        print(f"      {CLR_GREEN}[AUTO-LAST]{CLR_RESET} Keeping #{num_opts} for `{item_desc}`.")
        return num_opts - 1

    rec_hint = f", r = Recommended (#{rec_idx + 1})" if rec_idx is not None else ""
    while True:
        ans = input(
            f"      Choose which value to KEEP for `{item_desc}` "
            f"(1-{num_opts}{rec_hint}, 1A = Always 1st, 2A = Always last, s = Skip object, q = Save & quit): "
        ).strip().lower()
        if ans in ("s", "skip"):
            return None
        if ans in ("q", "quit"):
            choice_state.quit_requested = True
            return None
        if ans == "r" and rec_idx is not None:
            return rec_idx
        if ans == "1a":
            choice_state.global_keep = "first"
            return 0
        if ans in ("2a", "la"):
            choice_state.global_keep = "last"
            return num_opts - 1
        if ans.isdigit() and 1 <= int(ans) <= num_opts:
            return int(ans) - 1
        print(f"      Invalid choice. Enter 1-{num_opts}, 1A, 2A, s, or q.")


def _merge_object_nodes(
    nodes: List[ObjectNode],
    catalog: ProjectCatalog,
    eol: str,
    dry_run: bool,
    choice_state: ChoiceState,
) -> Optional[ObjectNode]:
    first = nodes[0]
    label = first.breadcrumb

    merged_docs: List[str] = []
    seen_docs: Set[str] = set()
    for nd in nodes:
        for dl in nd.doc_comments:
            k = dl.strip()
            if k not in seen_docs:
                seen_docs.add(k)
                merged_docs.append(dl)

    hdr_sigs = [tuple(l.strip() for l in nd.header_lines if l.strip()) for nd in nodes]
    chosen_hdr = list(first.header_lines)
    if len(set(hdr_sigs)) > 1:
        print(f"    {CLR_YELLOW}[EXPRESSION / HEADER COLLISION]{CLR_RESET} on {label}:")
        for idx_n, nd in enumerate(nodes, 1):
            preview = " ".join(l.strip() for l in nd.header_lines[:4])
            if len(nd.header_lines) > 4:
                preview += " ..."
            print(f"      {idx_n} - Line {nd.header_line_idx + 1}: {preview}")
        if not dry_run:
            pick = _prompt_collision_choice(len(nodes), rec_idx=None, choice_state=choice_state, item_desc="header/expression")
            if pick is None:
                return None
            chosen_hdr = list(nodes[pick].header_lines)

    by_key: Dict[Tuple[str, str], List[Tuple[int, MemberProperty]]] = {}
    ordered_keys: List[Tuple[str, str]] = []
    for occ_idx, nd in enumerate(nodes):
        for prop in nd.properties:
            if prop.key not in by_key:
                ordered_keys.append(prop.key)
            by_key.setdefault(prop.key, []).append((occ_idx, prop))

    merged_props: List[MemberProperty] = []
    for pkey in ordered_keys:
        items = by_key[pkey]
        unique_props: List[Tuple[int, MemberProperty]] = []
        seen_sigs: Set[Tuple[str, ...]] = set()
        for occ_idx, prop in items:
            sig = _prop_norm_signature(prop)
            if sig not in seen_sigs:
                seen_sigs.add(sig)
                unique_props.append((occ_idx, prop))

        if len(unique_props) == 1:
            merged_props.append(unique_props[0][1])
            continue

        scored = [_score_candidate(pkey, p.lines, catalog) for _, p in unique_props]
        rec_idx: Optional[int] = next((i for i, (ok, _) in enumerate(scored) if ok), None)
        print(
            f"    {CLR_RED}[OVERLAPPING PROPERTY]{CLR_RESET} `{unique_props[0][1].raw_key}` "
            f"differs across declarations of {label}:"
        )
        for idx_u, ((occ_idx, prop), (ok, note)) in enumerate(zip(unique_props, scored), 1):
            badge = f" {CLR_GREEN}[RECOMMENDED: {note}]{CLR_RESET}" if ok else (f" {CLR_RED}[{note}]{CLR_RESET}" if note else "")
            val_disp = " ".join(l.strip() for l in prop.lines)
            print(f"      {idx_u} - (Object #{occ_idx + 1}, line {prop.start_line + 1}): {val_disp}{badge}")

        if dry_run:
            merged_props.append(unique_props[0][1])
            continue

        pick = _prompt_collision_choice(len(unique_props), rec_idx=rec_idx, choice_state=choice_state, item_desc=unique_props[0][1].raw_key)
        if pick is None:
            return None
        merged_props.append(unique_props[pick][1])

    children_by_key: Dict[Tuple[str, str], List[ObjectNode]] = {}
    ordered_child_keys: List[Tuple[str, str]] = []
    unnamed_children: List[ObjectNode] = []
    for nd in nodes:
        for ch in nd.children:
            if not ch.norm_name:
                unnamed_children.append(ch)
                continue
            ck = (ch.obj_type.lower(), ch.norm_name)
            if ck not in children_by_key:
                ordered_child_keys.append(ck)
            children_by_key.setdefault(ck, []).append(ch)

    merged_children: List[ObjectNode] = []
    for ck in ordered_child_keys:
        ch_group = children_by_key[ck]
        if len(ch_group) == 1:
            merged_children.append(ch_group[0])
        else:
            mc = _merge_object_nodes(ch_group, catalog, eol, dry_run, choice_state)
            if mc is None:
                return None
            merged_children.append(mc)
    merged_children.extend(unnamed_children)

    return ObjectNode(
        obj_type=first.obj_type,
        name=first.name,
        norm_name=first.norm_name,
        indent=first.indent,
        indent_str=first.indent_str,
        start_line=first.start_line,
        header_line_idx=first.header_line_idx,
        end_line=first.end_line,
        doc_comments=merged_docs,
        header_lines=chosen_hdr,
        properties=merged_props,
        children=merged_children,
        parent=first.parent,
    )


def _find_duplicate_groups_recursive(
    node: ObjectNode,
    out_groups: List[List[ObjectNode]],
) -> None:
    by_key: Dict[Tuple[str, str], List[ObjectNode]] = {}
    order: List[Tuple[str, str]] = []
    for ch in node.children:
        if not ch.norm_name:
            continue
        k = (ch.obj_type.lower(), ch.norm_name)
        if k not in by_key:
            order.append(k)
        by_key.setdefault(k, []).append(ch)

    for k in order:
        grp = by_key[k]
        if len(grp) > 1:
            out_groups.append(grp)
        else:
            _find_duplicate_groups_recursive(grp[0], out_groups)


def _apply_range_replacements(
    lines: List[str],
    replacements: Dict[Tuple[int, int], List[str]],
    eol: str,
) -> List[str]:
    if not replacements:
        return lines
    out: List[str] = []
    n = len(lines)
    by_start = sorted(replacements.items(), key=lambda kv: kv[0][0])
    cursor = 0
    for (start, end), new_block in by_start:
        if start < cursor:
            continue
        out.extend(lines[cursor:start])
        out.extend(new_block)
        cursor = end
    out.extend(lines[cursor:n])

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


def process_duplicate_objects(
    target_path: Path,
    dry_run: bool,
    auto_merge: bool,
    keep_pref: str,
) -> MergeStats:
    tmdl_files = collect_tmdl_files(target_path)
    stats = MergeStats()

    if not tmdl_files:
        print(f"\nNo .tmdl files found under '{target_path}'.")
        return stats

    catalog = build_project_catalog(tmdl_files)
    choice_state = ChoiceState(auto_merge=auto_merge, keep_pref=keep_pref)

    print("\n" + CLR_CYAN + "=" * 80 + CLR_RESET)
    title = "DRY-RUN DUPLICATE OBJECT MERGE SCAN" if dry_run else "PBIP DUPLICATE TMDL OBJECT MERGER"
    print(f"{CLR_BOLD}  {title}{CLR_RESET}")
    print(f"  Indexed {len(tmdl_files)} .tmdl file(s) | {len(catalog.table_names)} table(s) | {len(catalog.relationship_ids)} relationship(s)")
    print(CLR_CYAN + "=" * 80 + CLR_RESET)

    for tname, paths in sorted(catalog.top_tables_across_files.items()):
        if len(paths) > 1:
            stats.cross_file_dup_tables += 1
            print(
                f"  {CLR_YELLOW}[CROSS-FILE DUPLICATE TABLE]{CLR_RESET} table '{tname}' is declared in {len(paths)} files: "
                + ", ".join(str(p) for p in paths)
            )

    for fp in tmdl_files:
        if choice_state.quit_requested:
            break

        try:
            raw_bytes = fp.read_bytes()
            has_bom = raw_bytes.startswith(b"\xef\xbb\xbf")
            text = (raw_bytes[3:] if has_bom else raw_bytes).decode("utf-8")
        except Exception:
            continue

        stats.files_scanned += 1
        lines = text.splitlines(keepends=True)
        eol = detect_eol(lines)
        root, has_conflicts = parse_tmdl_object_tree(lines)

        if has_conflicts:
            stats.files_skipped_git_conflicts += 1
            print(
                f"\n{CLR_YELLOW}[SKIPPED - GIT CONFLICTS]{CLR_RESET} {fp} "
                f"(resolve <<<<<<< markers first with PBIP-IdConflictResolver.py)."
            )
            continue

        dup_groups: List[List[ObjectNode]] = []
        _find_duplicate_groups_recursive(root, dup_groups)
        if not dup_groups:
            continue

        print(f"\n{CLR_BOLD}File: {fp}{CLR_RESET} — found {len(dup_groups)} duplicate object group(s)")
        replacements: Dict[Tuple[int, int], List[str]] = {}
        file_modified = False

        for g_idx, grp in enumerate(dup_groups, 1):
            if choice_state.quit_requested:
                break

            stats.dup_groups_found += 1
            first = grp[0]
            print(
                f"\n  {CLR_RED}[DUPLICATE OBJECT #{g_idx}/{len(dup_groups)}]{CLR_RESET} "
                f"{first.breadcrumb} appears {len(grp)} times:"
            )
            for idx_o, obj in enumerate(grp, 1):
                props_summary = ", ".join(p.raw_key for p in obj.properties[:5])
                if len(obj.properties) > 5:
                    props_summary += ", ..."
                print(
                    f"    #{idx_o} - Lines {obj.start_line + 1}-{obj.end_line}"
                    + (f"  [{props_summary}]" if props_summary else "")
                )

            merged = _merge_object_nodes(grp, catalog, eol, dry_run, choice_state)
            if dry_run:
                continue

            if merged is None:
                stats.dup_groups_skipped += 1
                if not choice_state.quit_requested:
                    print(f"    {CLR_YELLOW}Skipped.{CLR_RESET}")
                continue

            rendered = _render_object_node(merged, eol)
            if first.end_line > first.start_line and not lines[first.end_line - 1].strip():
                if not rendered or rendered[-1].strip():
                    rendered.append(eol)
            elif rendered and not rendered[-1].endswith(("\n", "\r")):
                rendered[-1] += eol
            replacements[(first.start_line, first.end_line)] = rendered
            for extra in grp[1:]:
                replacements[(extra.start_line, extra.end_line)] = []

            stats.dup_groups_merged += 1
            stats.dup_objects_collapsed += len(grp) - 1
            file_modified = True
            print(
                f"    {CLR_GREEN}[MERGED]{CLR_RESET} Combined {len(grp)} declarations of `{first.obj_type} {first.name}` "
                f"into lines {first.start_line + 1}-{first.end_line}."
            )

        if file_modified and not dry_run and replacements:
            final_lines = _apply_range_replacements(lines, replacements, eol)
            encoded = "".join(final_lines).encode("utf-8")
            if has_bom:
                encoded = b"\xef\xbb\xbf" + encoded
            fp.write_bytes(encoded)
            stats.files_modified += 1
            print(f"  {CLR_GREEN}[SAVED]{CLR_RESET} {fp}")

    print("\n" + CLR_CYAN + "=" * 80 + CLR_RESET)
    print(CLR_BOLD + ("  DRY-RUN SUMMARY" if dry_run else "  FINAL SUMMARY") + CLR_RESET)
    print(CLR_CYAN + "=" * 80 + CLR_RESET)
    print(f"  TMDL files scanned               : {stats.files_scanned}")
    print(f"  TMDL files modified              : {stats.files_modified}")
    print(f"  Files skipped (Git conflicts)    : {stats.files_skipped_git_conflicts}")
    print(f"  Duplicate object groups found    : {stats.dup_groups_found}")
    if not dry_run:
        print(f"  Duplicate object groups merged   : {stats.dup_groups_merged}")
        print(f"  Duplicate object groups skipped  : {stats.dup_groups_skipped}")
        print(f"  Duplicate declarations collapsed : {stats.dup_objects_collapsed}")
    print(f"  Cross-file duplicate table alerts: {stats.cross_file_dup_tables}")

    return stats


def choose_menu_option() -> Optional[str]:
    print("\n" + CLR_CYAN + "=" * 80 + CLR_RESET)
    print(CLR_BOLD + "  Power BI PBIP Duplicate TMDL Object Merger" + CLR_RESET)
    print(CLR_CYAN + "=" * 80 + CLR_RESET)
    print("  1 - Find & Smart-Merge Duplicate Objects Interactively (merge properties, resolve overlaps)")
    print("  2 - Auto-Merge All Duplicate Objects (preserve all props, keep 1st on value collisions)")
    print("  3 - Dry-Run Scan Only (report duplicate objects & overlapping properties without editing)")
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
        description="Smart-merge duplicate sibling TMDL objects (e.g. two `column COST_CENTER_SS` blocks declaring `dataType`)."
    )
    parser.add_argument("path", nargs="?", help="Path to PBIP folder, SemanticModel, definition folder, or .tmdl file.")
    parser.add_argument(
        "--auto-merge",
        action="store_true",
        help="Automatically merge duplicate objects keeping --keep preference on conflicting property values.",
    )
    parser.add_argument(
        "--keep",
        choices=["recommended", "first", "last"],
        default="first",
        help="Which value to keep on property collisions during --auto-merge (default: first).",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Scan and report duplicate objects without modifying files.",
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

    if args.dry_run or args.auto_merge:
        process_duplicate_objects(
            target_path=target_path,
            dry_run=args.dry_run,
            auto_merge=args.auto_merge,
            keep_pref=args.keep,
        )
        return

    while True:
        sel = choose_menu_option()
        if sel is None:
            print("\nExiting. Goodbye!")
            return
        if sel == "1":
            process_duplicate_objects(target_path, dry_run=False, auto_merge=False, keep_pref="first")
        elif sel == "2":
            process_duplicate_objects(target_path, dry_run=False, auto_merge=True, keep_pref="first")
        elif sel == "3":
            process_duplicate_objects(target_path, dry_run=True, auto_merge=False, keep_pref="first")


if __name__ == "__main__":
    main()

