#!/usr/bin/env python3
"""
Power BI PBIP TMDL Relationship Comparison Tool (PBIP-TmdlRelationshipDiff.py).

Parses relationships exported from Power BI Desktop TMDL View (`createOrReplace ...`)
or `relationships.tmdl` files (`1.txt` and `2.txt`), ignores `relationship <ID>` GUIDs,
matches strictly on normalized `(fromColumn, toColumn)` pairs, and writes all
relationships present in `1.txt` that are MISSING from `2.txt` into `output.txt`.

Features:
1. Handles `createOrReplace` scripts from Power BI Desktop TMDL View as well as raw
   `relationships.tmdl` files cleanly (regardless of tab/space indentation depth).
2. Normalizes quoted & bracketed identifiers cleanly (`'FS BASIS EXPENSES'.'Join Column'`,
   `EXPENSES.COMPANY_CODE`, `'EXPENSES'[COMPANY_CODE]`) and compares case-insensitively
   by default (`--case-sensitive` optional).
3. Ignores `relationship <id>` GUIDs completely when matching `fromColumn -> toColumn`.
4. Preserves the exact properties of each missing relationship (`isActive: false`,
   `crossFilteringBehavior`, `fromCardinality`, `toCardinality`, `joinOnDateBehavior`, etc.)
   and writes a clear summary + ready-to-apply `createOrReplace` TMDL blocks to `output.txt`.
5. Also reports duplicate `(fromColumn, toColumn)` pairs within each file and any
   extra relationships present in `2.txt` that are not in `1.txt` (with optional `--reverse`).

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

REL_HDR_RE = re.compile(r"^(?P<indent>\s*)relationship\s+(?P<id>.+?)\s*$", re.IGNORECASE)
PROP_COLON_RE = re.compile(r"^(?P<indent>\s*)(?P<key>[A-Za-z_][A-Za-z0-9_]*)\s*:\s*(?P<val>.*?)\s*$")
_BLOCK_TERMINATOR_RE = re.compile(
    r"^\s*(?:createOrReplace\b|create\b|alter\b|delete\b|relationship\s+|"
    r"table\s+|expression\s+|model\b|role\s+|perspective\s+|cultureInfo\s+|ref\s+)",
    re.IGNORECASE,
)
_KNOWN_REL_PROPS = {
    "fromcolumn",
    "tocolumn",
    "fromcardinality",
    "tocardinality",
    "crossfilteringbehavior",
    "securityfilteringbehavior",
    "joinondatedbehavior",
    "joinondatebehavior",
    "relyonreferentialintegrity",
    "isactive",
    "lineagetag",
    "sourcelineagetag",
}


@dataclass
class ParsedRelationship:
    rel_id: str
    start_line: int           # 1-indexed for display
    from_raw: str
    to_raw: str
    from_table: str
    from_col: str
    to_table: str
    to_col: str
    block_lines: List[str]    # raw lines without trailing newline
    is_active: str = "true"
    extra_props: Dict[str, str] = field(default_factory=dict)

    def match_key(self, case_sensitive: bool = False) -> Tuple[str, str, str, str]:
        if case_sensitive:
            return (self.from_table, self.from_col, self.to_table, self.to_col)
        return (
            self.from_table.lower(),
            self.from_col.lower(),
            self.to_table.lower(),
            self.to_col.lower(),
        )

    @property
    def display_endpoint(self) -> str:
        f = self.from_raw or f"{self.from_table}.{self.from_col}"
        t = self.to_raw or f"{self.to_table}.{self.to_col}"
        return f"{f} -> {t}"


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


def parse_tmdl_member_ref(ref_str: str) -> Tuple[str, str]:
    """
    Parses `Table.Column`, `'Table Name'.'Col Name'`, or `'Table Name'[Col Name]`.
    Returns `(table_name, column_name)` (empty strings if unparseable).
    """
    s = ref_str.strip()
    if not s:
        return "", ""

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
        return left, right

    m_brk = re.match(r"^(?P<tbl>.+?)\[(?P<col>(?:[^\[\]]|\]\])+)\]$", s)
    if m_brk:
        left = unquote_tmdl_name(m_brk.group("tbl"))
        right = m_brk.group("col").replace("]]", "]").strip()
        return left, right

    return "", ""


def _read_text_auto(file_path: Path) -> str:
    """Decodes UTF-8 (with/without BOM) or UTF-16 LE/BE files cleanly."""
    raw = file_path.read_bytes()
    if raw.startswith(b"\xef\xbb\xbf"):
        return raw[3:].decode("utf-8", errors="replace")
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        return raw.decode("utf-16", errors="replace")
    if b"\x00" in raw[:400]:
        return raw.decode("utf-16-le", errors="replace")
    return raw.decode("utf-8", errors="replace")


def parse_relationships_from_file(file_path: Path) -> List[ParsedRelationship]:
    """Extracts all `relationship ...` blocks from a TMDL View text file or `relationships.tmdl`."""
    text = _read_text_auto(file_path)
    lines = text.splitlines()

    rels: List[ParsedRelationship] = []
    n = len(lines)
    i = 0
    in_fence = False

    while i < n:
        line = lines[i]
        st = line.strip()
        if st.startswith("```"):
            if st.count("```") % 2 == 1:
                in_fence = not in_fence
            i += 1
            continue
        if in_fence or not st or st.startswith("///"):
            i += 1
            continue

        m = REL_HDR_RE.match(line)
        if not m:
            i += 1
            continue

        rel_ind = get_indent_level(m.group("indent"))
        rel_id = unquote_tmdl_name(m.group("id"))
        start_idx = i
        j = i + 1
        while j < n:
            nxt = lines[j]
            ns = nxt.strip()
            if ns and not ns.startswith("///"):
                # Always end at another relationship or top-level TMDL statement
                if _BLOCK_TERMINATOR_RE.match(nxt):
                    break
                # Check if this is a relationship property (allow mixed tabs/spaces indentation)
                pm_chk = PROP_COLON_RE.match(nxt)
                is_rel_prop = (
                    (pm_chk is not None and pm_chk.group("key").lower() in _KNOWN_REL_PROPS)
                    or bool(re.match(r"^(?:annotation\s|changedProperty\s*=|extendedProperty\s)", ns, re.IGNORECASE))
                )
                n_ind = get_indent_level(nxt[: len(nxt) - len(nxt.lstrip())])
                if not is_rel_prop and n_ind <= rel_ind:
                    break
            j += 1

        # Trim trailing blank lines from this block
        block_end = j
        while block_end > start_idx + 1 and not lines[block_end - 1].strip():
            block_end -= 1

        raw_block = lines[start_idx:block_end]
        # Normalize block indentation to start with `\trelationship ...` for clean TMDL View paste
        base_ws = m.group("indent")
        norm_block: List[str] = []
        for bl in raw_block:
            if not bl.strip():
                norm_block.append("")
            elif bl.startswith(base_ws):
                norm_block.append("\t" + bl[len(base_ws):])
            else:
                norm_block.append("\t" + bl.lstrip())

        from_raw = ""
        to_raw = ""
        is_active = "true"
        extras: Dict[str, str] = {}

        rel_body_lines = raw_block[1:]
        for idx_b, bl in enumerate(rel_body_lines):
            pm = PROP_COLON_RE.match(bl)
            if not pm:
                continue
            pk = pm.group("key").lower()
            pv = pm.group("val").strip()
            if not pv and idx_b + 1 < len(rel_body_lines):
                pv = rel_body_lines[idx_b + 1].strip()
            if pk == "fromcolumn":
                from_raw = pv
            elif pk == "tocolumn":
                to_raw = pv
            elif pk == "isactive":
                is_active = pv.lower()
            else:
                extras[pk] = pv

        if not from_raw and not to_raw:
            print(
                f"  {CLR_YELLOW}[WARNING]{CLR_RESET} {file_path.name}:{start_idx + 1}: "
                f"`relationship {rel_id}` has no fromColumn/toColumn — skipped."
            )
            i = j
            continue

        ft, fc = parse_tmdl_member_ref(from_raw)
        tt, tc = parse_tmdl_member_ref(to_raw)

        if not ft or not fc or not tt or not tc:
            print(
                f"  {CLR_YELLOW}[WARNING]{CLR_RESET} {file_path.name}:{start_idx + 1}: "
                f"`relationship {rel_id}` could not split endpoints (`{from_raw}` -> `{to_raw}`)."
            )

        rels.append(
            ParsedRelationship(
                rel_id=rel_id,
                start_line=start_idx + 1,
                from_raw=from_raw,
                to_raw=to_raw,
                from_table=ft,
                from_col=fc,
                to_table=tt,
                to_col=tc,
                block_lines=norm_block,
                is_active=is_active,
                extra_props=extras,
            )
        )
        i = j

    return rels


def compare_relationship_files(
    file1: Path,
    file2: Path,
    output_file: Path,
    case_sensitive: bool = False,
    tmdl_only: bool = False,
    reverse: bool = False,
    bidirectional_match: bool = False,
) -> Tuple[List[ParsedRelationship], List[ParsedRelationship]]:
    """
    Compares `file1` vs `file2` by `(fromColumn, toColumn)` (ignoring relationship IDs).
    If `reverse` is False (default): writes relationships in `file1` that are MISSING from `file2` to `output_file`.
    If `reverse` is True: writes relationships in `file2` that are MISSING from `file1`.
    Returns `(missing_from_target, extras_in_target)`.
    """
    rels1 = parse_relationships_from_file(file1)
    rels2 = parse_relationships_from_file(file2)

    source_rels = rels2 if reverse else rels1
    target_rels = rels1 if reverse else rels2
    source_name = file2.name if reverse else file1.name
    target_name = file1.name if reverse else file2.name

    # Build lookup sets for target & source
    target_keys: Set[Tuple[str, str, str, str]] = set()
    target_by_key: Dict[Tuple[str, str, str, str], ParsedRelationship] = {}
    target_dups: Dict[Tuple[str, str, str, str], int] = {}
    for r in target_rels:
        k = r.match_key(case_sensitive)
        target_dups[k] = target_dups.get(k, 0) + 1
        target_keys.add(k)
        target_by_key.setdefault(k, r)
        if bidirectional_match:
            rev_k = (k[2], k[3], k[0], k[1])
            target_keys.add(rev_k)

    source_keys: Set[Tuple[str, str, str, str]] = set()
    source_dups: Dict[Tuple[str, str, str, str], int] = {}
    for r in source_rels:
        k = r.match_key(case_sensitive)
        source_dups[k] = source_dups.get(k, 0) + 1
        source_keys.add(k)

    missing_list: List[ParsedRelationship] = []
    matched_count = 0
    for r in source_rels:
        k = r.match_key(case_sensitive)
        if k in target_keys:
            matched_count += 1
        else:
            missing_list.append(r)

    reversed_matches: Dict[int, ParsedRelationship] = {}
    for idx_m, r in enumerate(missing_list):
        k = r.match_key(case_sensitive)
        rev_k = (k[2], k[3], k[0], k[1])
        if rev_k in target_by_key:
            reversed_matches[idx_m] = target_by_key[rev_k]

    other_side_list: List[ParsedRelationship] = [
        r for r in target_rels if r.match_key(case_sensitive) not in source_keys
    ]

    print("\n" + CLR_CYAN + "=" * 80 + CLR_RESET)
    print(f"{CLR_BOLD}  TMDL RELATIONSHIP COMPARISON REPORT (Ignoring Relationship IDs){CLR_RESET}")
    print(CLR_CYAN + "=" * 80 + CLR_RESET)
    print(f"  {source_name:24s} : {len(source_rels)} relationship(s)")
    print(f"  {target_name:24s} : {len(target_rels)} relationship(s)")
    print(f"  Matched (from -> to)     : {matched_count}")
    print(
        f"  {CLR_RED if missing_list else CLR_GREEN}"
        f"Missing from {target_name:12s}: {len(missing_list)}{CLR_RESET}"
    )
    print(f"  In {target_name} but not {source_name}: {len(other_side_list)}")

    dup_src = [(k, cnt) for k, cnt in source_dups.items() if cnt > 1]
    dup_tgt = [(k, cnt) for k, cnt in target_dups.items() if cnt > 1]
    if dup_src:
        print(f"  {CLR_YELLOW}[NOTE]{CLR_RESET} {source_name} has {len(dup_src)} duplicate (from -> to) pair(s).")
    if dup_tgt:
        print(f"  {CLR_YELLOW}[NOTE]{CLR_RESET} {target_name} has {len(dup_tgt)} duplicate (from -> to) pair(s).")

    if missing_list:
        print(f"\n  {CLR_BOLD}Missing from {target_name} (present in {source_name}):{CLR_RESET}")
        for idx, r in enumerate(missing_list, 1):
            extra_note = " [isActive: false]" if r.is_active == "false" else ""
            rev_hit = reversed_matches.get(idx - 1)
            rev_note = f"  {CLR_YELLOW}[REVERSED IN {target_name} line {rev_hit.start_line}: {rev_hit.display_endpoint}]{CLR_RESET}" if rev_hit else ""
            print(f"    {idx:3d}. {r.display_endpoint}{extra_note}  (line {r.start_line}, ID: {r.rel_id}){rev_note}")
    else:
        print(f"\n  {CLR_GREEN}All relationships in {source_name} exist in {target_name}!{CLR_RESET}")

    # Build output.txt content
    lines_out: List[str] = []
    if not tmdl_only:
        lines_out.extend([
            "=" * 80,
            f"TMDL RELATIONSHIPS MISSING FROM {target_name} (Present in {source_name})",
            f"Compared by: fromColumn -> toColumn (Relationship IDs ignored)",
            f"Total in {source_name} : {len(source_rels)}",
            f"Total in {target_name} : {len(target_rels)}",
            f"Matched               : {matched_count}",
            f"Missing from {target_name}: {len(missing_list)}",
            "=" * 80,
            "",
        ])
        if missing_list:
            for idx, r in enumerate(missing_list, 1):
                extra_note = "  [isActive: false]" if r.is_active == "false" else ""
                rev_hit = reversed_matches.get(idx - 1)
                rev_note = f"  [EXISTS REVERSED in {target_name} line {rev_hit.start_line}]" if rev_hit else ""
                lines_out.append(f"{idx:3d}. {r.display_endpoint}{extra_note}{rev_note}   (ID in {source_name}: {r.rel_id})")
            lines_out.extend(["", "=" * 80, "TMDL VIEW SCRIPT (Copy below into Power BI TMDL View)", "=" * 80, ""])
        else:
            lines_out.append(f"(None missing — all {len(source_rels)} relationships in {source_name} are present in {target_name}.)")

    if missing_list:
        lines_out.append("createOrReplace")
        lines_out.append("")
        for r in missing_list:
            lines_out.extend(r.block_lines)
            lines_out.append("")

    output_file.write_text("\n".join(lines_out) + ("\n" if lines_out else ""), encoding="utf-8")
    print(f"\n  {CLR_GREEN}[SAVED]{CLR_RESET} Written {len(missing_list)} missing relationship(s) to: {output_file}")

    return missing_list, other_side_list


def _prompt_path(label: str, default_name: str) -> Path:
    entered = input(f"{label} [{default_name}]: ").strip().strip("\"'")
    return Path(entered if entered else default_name)


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Compare relationships in two Power BI TMDL View files (`1.txt` vs `2.txt`) by `fromColumn -> toColumn`, ignoring relationship IDs, and write missing relationships to `output.txt`."
    )
    parser.add_argument("file1", nargs="?", help="First TMDL file (default: 1.txt).")
    parser.add_argument("file2", nargs="?", help="Second TMDL file to check against (default: 2.txt).")
    parser.add_argument("-o", "--output", default=None, help="Output file path (default: output.txt).")
    parser.add_argument("--case-sensitive", action="store_true", help="Compare table/column names case-sensitively.")
    parser.add_argument("--tmdl-only", action="store_true", help="Write only raw `createOrReplace` TMDL blocks to output file without text summary header.")
    parser.add_argument("--reverse", action="store_true", help="Report relationships in file2 missing from file1 instead.")
    parser.add_argument("--bidirectional", action="store_true", help="Also consider A->B matched if B->A exists in target file.")
    args = parser.parse_args()

    if args.file1 or args.file2 or args.output:
        f1 = Path((args.file1 or "1.txt").strip("\"'"))
        f2 = Path((args.file2 or "2.txt").strip("\"'"))
        out = Path((args.output or "output.txt").strip("\"'"))
    elif Path("1.txt").exists() and Path("2.txt").exists():
        f1 = Path("1.txt")
        f2 = Path("2.txt")
        out = Path("output.txt")
    else:
        f1 = _prompt_path("Enter first TMDL file path (source)", "1.txt")
        f2 = _prompt_path("Enter second TMDL file path (compare against)", "2.txt")
        out = _prompt_path("Enter output file path", "output.txt")

    if not f1.exists():
        print(f"Error: File '{f1}' does not exist.", file=sys.stderr)
        sys.exit(1)
    if not f2.exists():
        print(f"Error: File '{f2}' does not exist.", file=sys.stderr)
        sys.exit(1)

    compare_relationship_files(
        file1=f1,
        file2=f2,
        output_file=out,
        case_sensitive=args.case_sensitive,
        tmdl_only=args.tmdl_only,
        reverse=args.reverse,
        bidirectional_match=args.bidirectional,
    )


if __name__ == "__main__":
    main()
