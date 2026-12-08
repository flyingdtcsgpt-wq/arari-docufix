"""편집 모델: 문서를 블록(제목·문단·표·그림·구분)으로

모든 형식(HWP·HWPX·DOCX·PPTX)이 같은 모델을 쓰고, 저장은 형식별 백엔드가 한다.
HWP·HWPX 는 kordoc 의 서식 보존 Markdown 을 블록으로 나누고 다시 합친다.
"""
import difflib
import html
import re
from dataclasses import dataclass, field
from html.parser import HTMLParser


@dataclass
class Cell:
    text: str = ""
    rs: int = 1
    cs: int = 1
    header: bool = False
    covered: bool = False      # 병합으로 가려진 칸 (편집 불가)
    ref: object = None         # 백엔드용 (DOCX tc 등)


@dataclass(eq=False)
class Block:
    kind: str                  # heading | para | table | image | label
    text: str = ""
    level: int = 0
    rows: list = field(default_factory=list)     # 표: [[Cell]] 격자 (가려진 칸 포함)
    ref: object = None         # 백엔드용
    raw: str = ""              # 원래 원문 (HWPX Markdown)
    orig: object = None        # 비교용 원래 값
    editable: bool = True
    new: bool = False          # 새로 넣은 문단
    deleted: bool = False
    clone_of: "Block" = None   # 새 문단의 서식 견본
    image_path: str = ""
    note: str = ""             # 그림 바꾸기 등

    def changed(self):
        if self.new or self.deleted:
            return True
        if self.kind == "table":
            return table_texts(self.rows) != self.orig
        if self.kind == "image":
            return bool(self.note)
        return self.text != self.orig

    def snapshot(self):
        self.orig = table_texts(self.rows) if self.kind == "table" else self.text


def table_texts(rows):
    return [[c.text for c in r] for r in rows]


# ====================================================================== 글자 단위 서식 유지
def rewrite_runs(run_texts, new_text):
    """여러 run(글자 서식 조각)에 나뉜 글을 새 글로 바꿀 때, 안 바뀐 글자는 원래 run 에 두고
    바뀐·새 글자는 이웃 run 에 붙여 굵게·색 등 부분 서식을 최대한 유지한다. → run 별 새 글 목록"""
    old = "".join(run_texts)
    if old == new_text:
        return list(run_texts)
    owner = []
    for i, t in enumerate(run_texts):
        owner += [i] * len(t)
    out = [""] * len(run_texts)
    if not run_texts:
        return out
    sm = difflib.SequenceMatcher(None, old, new_text, autojunk=False)
    for op, a0, a1, b0, b1 in sm.get_opcodes():
        if op == "equal":
            for k in range(a1 - a0):
                out[owner[a0 + k]] += new_text[b0 + k]
        elif op in ("replace", "insert"):
            if a0 < len(owner):
                r = owner[a0]
            elif owner:
                r = owner[-1]
            else:
                r = 0
            if op == "insert" and a0 > 0 and a0 == len(owner):
                r = owner[-1]
            elif op == "insert" and a0 > 0:
                r = owner[a0 - 1]       # 앞 글자 서식을 따름 (이어 쓰기)
            out[r] += new_text[b0:b1]
        # delete: 아무것도 안 넣음
    return out


# ====================================================================== Markdown (kordoc) ↔ 블록
_IMG = re.compile(r"^!\[[^\]]*\]\(([^)]+)\)\s*$")


def md_to_blocks(md: str):
    lines = md.replace("\r\n", "\n").split("\n")
    blocks, i, n = [], 0, len(lines)
    while i < n:
        ln = lines[i]
        s = ln.strip()
        if not s:
            i += 1
            continue
        if s.lower().startswith("<table"):
            j = i
            depth = 0
            buf = []
            while j < n:
                buf.append(lines[j])
                depth += lines[j].lower().count("<table") - lines[j].lower().count("</table>")
                j += 1
                if depth <= 0:
                    break
            raw = "\n".join(buf)
            rows = html_table_to_rows(raw)
            b = Block("table", rows=rows, raw=raw, ref="html")
            if _nested_table(raw):
                b.editable = False
                b.note = "표 안에 표가 있어 여기서는 고칠 수 없습니다 (그대로 저장됩니다)"
            blocks.append(b)
            i = j
            continue
        if s.startswith("|"):
            buf = []
            while i < n and lines[i].strip().startswith("|"):
                buf.append(lines[i])
                i += 1
            blocks.append(Block("table", rows=pipe_to_rows(buf), raw="\n".join(buf), ref="pipe"))
            continue
        m = _IMG.match(s)
        if m:
            blocks.append(Block("image", text=s, raw=ln, image_path=m.group(1), editable=False))
            i += 1
            continue
        buf = []
        while i < n and lines[i].strip() and not lines[i].strip().startswith("|") \
                and not lines[i].strip().lower().startswith("<table") and not _IMG.match(lines[i].strip()):
            buf.append(lines[i])
            i += 1
        raw = "\n".join(buf)
        hm = re.match(r"^(#{1,6})\s+(.*)$", raw, re.S)
        if hm:
            blocks.append(Block("heading", text=hm.group(2), level=len(hm.group(1)), raw=raw))
        else:
            blocks.append(Block("para", text=raw, raw=raw))
    for b in blocks:
        b.snapshot()
    return blocks


def blocks_to_md(blocks):
    out = []
    for b in blocks:
        if b.deleted:
            continue
        if not b.changed() and b.raw:
            out.append(b.raw)
        elif b.kind == "heading":
            out.append("#" * max(1, b.level) + " " + b.text)
        elif b.kind == "para":
            out.append(b.text)
        elif b.kind == "table":
            out.append(rows_to_pipe(b.rows) if b.ref == "pipe" else rows_to_html(b.rows))
        elif b.kind == "image":
            out.append(f"![image]({b.image_path})")
        else:
            out.append(b.raw or b.text)
    return "\n\n".join(out) + "\n"


def _nested_table(raw):
    return raw.lower().count("<table") > 1


# ---------------------------------------------------------------- 파이프 표
def _split_pipe(line):
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|") and not s.endswith("\\|"):
        s = s[:-1]
    cells, cur, esc = [], "", False
    for ch in s:
        if esc:
            cur += ch if ch == "|" else "\\" + ch
            esc = False
        elif ch == "\\":
            esc = True
        elif ch == "|":
            cells.append(cur)
            cur = ""
        else:
            cur += ch
    cells.append(cur + ("\\" if esc else ""))
    return [c.strip().replace("<br>", "\n").replace("<br/>", "\n") for c in cells]


def pipe_to_rows(lines):
    rows = []
    for k, ln in enumerate(lines):
        cells = _split_pipe(ln)
        if k == 1 and all(re.fullmatch(r":?-{2,}:?", c) for c in cells if c):
            continue
        rows.append([Cell(t, header=(k == 0)) for t in cells])
    return rows


def rows_to_pipe(rows):
    def esc(t):
        return t.replace("|", "\\|").replace("\n", "<br>")
    lines = []
    for k, r in enumerate(rows):
        lines.append("| " + " | ".join(esc(c.text) for c in r) + " |")
        if k == 0:
            lines.append("| " + " | ".join("---" for _ in r) + " |")
    return "\n".join(lines)


# ---------------------------------------------------------------- HTML 표
class _TP(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.rows, self.cur, self.cell, self.depth = [], None, None, 0

    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        if tag == "table":
            self.depth += 1
        if self.depth > 1:
            if self.cell is not None and tag == "br":
                self.cell["t"] += "\n"
            return
        if tag == "tr":
            self.cur = []
        elif tag in ("td", "th") and self.cur is not None:
            self.cell = {"t": "", "rs": int(a.get("rowspan", 1) or 1), "cs": int(a.get("colspan", 1) or 1),
                         "h": tag == "th"}
        elif tag == "br" and self.cell is not None:
            self.cell["t"] += "\n"

    def handle_endtag(self, tag):
        if tag == "table":
            self.depth -= 1
            return
        if self.depth > 1:
            return
        if tag in ("td", "th") and self.cell is not None:
            self.cur.append(self.cell)
            self.cell = None
        elif tag == "tr" and self.cur is not None:
            self.rows.append(self.cur)
            self.cur = None

    def handle_data(self, data):
        if self.cell is not None:
            self.cell["t"] += data


def html_table_to_rows(raw):
    p = _TP()
    p.feed(raw)
    # 병합을 펼친 격자
    grid, occupied = [], {}
    for r, row in enumerate(p.rows):
        line = []
        c = 0
        for cell in row:
            while (r, c) in occupied:
                line.append(Cell(covered=True))
                c += 1
            line.append(Cell(cell["t"].strip("\n"), cell["rs"], cell["cs"], cell["h"]))
            for dr in range(cell["rs"]):
                for dc in range(cell["cs"]):
                    if dr or dc:
                        occupied[(r + dr, c + dc)] = True
            c += 1
            for _ in range(cell["cs"] - 1):
                line.append(Cell(covered=True))
                c += 1
        while (r, c) in occupied:
            line.append(Cell(covered=True))
            c += 1
        grid.append(line)
    w = max((len(r) for r in grid), default=0)
    for r in grid:
        r += [Cell(covered=True) for _ in range(w - len(r))]
    return grid


def rows_to_html(rows):
    out = ["<table>"]
    for r in rows:
        cells = []
        for c in r:
            if c.covered:
                continue
            tag = "th" if c.header else "td"
            attr = (f' rowspan="{c.rs}"' if c.rs > 1 else "") + (f' colspan="{c.cs}"' if c.cs > 1 else "")
            cells.append(f"<{tag}{attr}>{html.escape(c.text, quote=False).replace(chr(10), '<br>')}</{tag}>")
        out.append("<tr>" + "".join(cells) + "</tr>")
    out.append("</table>")
    return "\n".join(out)


def add_table_row(rows, after=None):
    """마지막(또는 after) 행을 본뜬 빈 행 추가 - 병합이 없는 행일 때만"""
    if not rows:
        return False
    k = len(rows) - 1 if after is None else after
    src = rows[k]
    if any(c.covered or c.rs > 1 for c in src):
        return False
    rows.insert(k + 1, [Cell("", 1, c.cs, False) if not c.covered else Cell(covered=True) for c in src])
    return True


# ====================================================================== 찾기·바꾸기
def find_all(blocks, needle, case=False):
    """[(블록 번호, 칸(r,c) 또는 None, 개수)]"""
    if not needle:
        return []
    flags = 0 if case else re.I
    pat = re.compile(re.escape(needle), flags)
    hits = []
    for i, b in enumerate(blocks):
        if b.deleted or not b.editable:
            continue
        if b.kind == "table":
            for r, row in enumerate(b.rows):
                for c, cell in enumerate(row):
                    if not cell.covered:
                        k = len(pat.findall(cell.text))
                        if k:
                            hits.append((i, (r, c), k))
        elif b.kind in ("para", "heading"):
            k = len(pat.findall(b.text))
            if k:
                hits.append((i, None, k))
    return hits


def replace_all(blocks, needle, repl, case=False):
    flags = 0 if case else re.I
    pat = re.compile(re.escape(needle), flags)
    total = 0
    for i, cell_pos, k in find_all(blocks, needle, case):
        b = blocks[i]
        if cell_pos:
            c = b.rows[cell_pos[0]][cell_pos[1]]
            c.text = pat.sub(lambda m: repl, c.text)
        else:
            b.text = pat.sub(lambda m: repl, b.text)
        total += k
    return total
