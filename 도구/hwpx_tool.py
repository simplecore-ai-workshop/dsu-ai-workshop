#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""hwpx_tool.py : 한글(hwpx) 문서를 읽고, 채우고, 새로 만들고, 미리 보는 도구.
파이썬 표준 라이브러리만 씁니다. (한글 프로그램이 없어도 동작)

  python hwpx_tool.py text    문서.hwpx                    표 번호와 칸 좌표를 붙여 글자로 출력
  python hwpx_tool.py fill    양식.hwpx 값.json -o 결과.hwpx  양식의 칸을 채움
  python hwpx_tool.py build   내용.json -o 새문서.hwpx        공문 서식의 새 문서를 만듦
  python hwpx_tool.py preview 문서.hwpx -o 미리보기.html      브라우저로 볼 미리보기를 만듦
  python hwpx_tool.py check   문서.hwpx                    파일 구조가 온전한지 검사

fill 값.json 예:
  {"fields":  {"과제명": "…", "회의 일시": "…"},
   "tables":  [{"table": 4, "start_row": 1, "rows": [["1", "응급구조학과", "교수", "홍길동", ""]]}],
   "replace": {"2026년    월    일": "2026년 12월 9일"}}
  - fields : 이름표 칸(예: '과제명')을 찾아 바로 오른쪽 칸을 채웁니다.
  - tables : text 명령이 보여 주는 표 번호와 행 번호(0부터)로 여러 칸을 채웁니다. 행이 모자라면 마지막 행을 복제합니다.
  - replace: 문서 안의 글자를 그대로 찾아 바꿉니다.
  - 값 안의 줄바꿈(\\n)은 칸 안의 줄바꿈이 됩니다.

build 내용.json 예:
  {"blocks": [{"type": "title", "text": "문서 제목"}, {"type": "summary", "text": "안내 상자 글"},
              {"type": "section", "num": "Ⅰ", "text": "장 제목"}, {"type": "para", "text": "본문"},
              {"type": "item", "text": "□ 목록 항목"}, {"type": "kv", "rows": [["항목", "내용"]]},
              {"type": "grid", "header": ["연번", "성명"], "rows": [["1", "홍길동"]], "ratios": [1, 3], "align": ["C", "L"]},
              {"type": "right", "text": "작성자 :            (인)"}]}
"""
import sys, os, json, zipfile, copy, math, argparse, html, time
import xml.etree.ElementTree as ET

HP = "http://www.hancom.co.kr/hwpml/2011/paragraph"
HS = "http://www.hancom.co.kr/hwpml/2011/section"
ET.register_namespace("hp", HP)
ET.register_namespace("hs", HS)
P, RUN, T, TBL, TR, TC, SUB, ADDR, SPAN, CSZ, SZ = (
    "{%s}%s" % (HP, n) for n in ("p", "run", "t", "tbl", "tr", "tc", "subList", "cellAddr", "cellSpan", "cellSz", "sz"))
DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes" ?>\n'
BASE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "hwpx_base")
REQUIRED = ["mimetype", "META-INF/container.xml", "Contents/content.hpf", "Contents/header.xml", "Contents/section0.xml"]

for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass


# ---------------------------------------------------------------- 읽기·쓰기
def load(path):
    with zipfile.ZipFile(path) as z:
        order = [i.filename for i in z.infolist()]
        files = {n: z.read(n) for n in order}
    return files, order, ET.fromstring(files["Contents/section0.xml"])


def write_zip(path, files, order):
    d = os.path.dirname(os.path.abspath(path))
    os.makedirs(d, exist_ok=True)
    now = time.localtime()[:6]
    with zipfile.ZipFile(path, "w") as z:
        names = ["mimetype"] + [n for n in order if n != "mimetype"]
        for n in names:
            info = zipfile.ZipInfo(n, date_time=now)
            info.compress_type = zipfile.ZIP_STORED
            data = files[n]
            z.writestr(info, data if isinstance(data, bytes) else data.encode("utf-8"))


def save(path, files, order, root):
    files["Contents/section0.xml"] = (DECL + ET.tostring(root, encoding="unicode")).encode("utf-8")
    if "Preview/PrvText.txt" in files:
        files["Preview/PrvText.txt"] = plain_text(root)[:1000].encode("utf-8")
    write_zip(path, files, order)


def t_text(t):
    s = t.text or ""
    for ch in t:
        s += ("\t" if ch.tag.endswith("}tab") else "") + (ch.tail or "")
    return s


def par_text(p):
    return "".join(t_text(t) for run in p.findall(RUN) for t in run.findall(T))


def cell_text(tc):
    sub = tc.find(SUB)
    return "\n".join(par_text(p) for p in sub.findall(P)) if sub is not None else ""


def top_tables(root):
    return [e for p in root.findall(P) for run in p.findall(RUN) for e in run.findall(TBL)]


def plain_text(root):
    out = []
    for p in root.findall(P):
        tbls = [e for run in p.findall(RUN) for e in run.findall(TBL)]
        if tbls:
            for tbl in tbls:
                for tr in tbl.findall(TR):
                    out.append(" ".join(cell_text(tc).replace("\n", " ") for tc in tr.findall(TC)))
        elif par_text(p).strip():
            out.append(par_text(p).replace("\t", " "))
    return "\n".join(out)


def set_cell_text(tc, value):
    sub = tc.find(SUB)
    ps = sub.findall(P)
    attrs = dict(ps[0].attrib) if ps else {"paraPrIDRef": "0", "styleIDRef": "0"}
    run0 = ps[0].find(RUN) if ps else None
    cp = run0.get("charPrIDRef", "0") if run0 is not None else "0"
    for p in ps:
        sub.remove(p)
    for line in str(value).split("\n"):
        p = ET.SubElement(sub, P, attrs)
        r = ET.SubElement(p, RUN, {"charPrIDRef": cp})
        ET.SubElement(r, T).text = line


def norm(s):
    return "".join(str(s).split())


# ---------------------------------------------------------------- text
def cmd_text(a):
    _, _, root = load(a.file)
    n = 0
    for p in root.findall(P):
        tbls = [e for run in p.findall(RUN) for e in run.findall(TBL)]
        if not tbls:
            s = par_text(p).replace("\t", " ").strip()
            if s:
                print("[문단] " + s)
            continue
        for tbl in tbls:
            n += 1
            trs = tbl.findall(TR)
            print("[표 %d] %d행 x %s열" % (n, len(trs), tbl.get("colCnt", "?")))
            for r, tr in enumerate(trs):
                cells = ["[열%d] %s" % (c, cell_text(tc).replace("\n", " / ")) for c, tc in enumerate(tr.findall(TC))]
                print("  행%d: %s" % (r, " | ".join(cells)))


# ---------------------------------------------------------------- fill
LAST2MID = {"23": "21", "24": "22", "17": "15", "16": "14"}


def add_row(tbl):
    trs = tbl.findall(TR)
    last = trs[-1]
    new = copy.deepcopy(last)
    for tc in new.findall(TC):
        set_cell_text(tc, "")
        tc.find(ADDR).set("rowAddr", str(len(trs)))
    if len(trs) >= 3:
        for tc in last.findall(TC):
            bf = tc.get("borderFillIDRef")
            if bf in LAST2MID:
                tc.set("borderFillIDRef", LAST2MID[bf])
    tbl.append(new)
    tbl.set("rowCnt", str(len(trs) + 1))
    sz, csz = tbl.find(SZ), new.find(TC).find(CSZ)
    if sz is not None and csz is not None:
        sz.set("height", str(int(sz.get("height", "0")) + int(csz.get("height", "0"))))


def cmd_fill(a):
    with open(a.spec, encoding="utf-8-sig") as f:
        spec = json.load(f)
    files, order, root = load(a.file)
    tbls = top_tables(root)
    for key, val in (spec.get("fields") or {}).items():
        hit = 0
        for tbl in tbls:
            two_col = tbl.get("colCnt") == "2"
            for tr in tbl.findall(TR):
                tcs = tr.findall(TC)
                for i, tc in enumerate(tcs[:-1]):
                    if norm(cell_text(tc)) == norm(key) and (two_col or not cell_text(tcs[i + 1]).strip()):
                        set_cell_text(tcs[i + 1], val)
                        hit += 1
        print("fields  %-14s %s" % (key, "채움" if hit else "!! 이름표 칸을 찾지 못함 (text 명령으로 이름 확인)"))
    for t in spec.get("tables") or []:
        idx = int(t["table"])
        if not 1 <= idx <= len(tbls):
            print("tables  표 %d 없음 (문서의 표는 %d개)" % (idx, len(tbls)))
            continue
        tbl, start, added = tbls[idx - 1], int(t.get("start_row", 1)), 0
        for k, row in enumerate(t["rows"]):
            while start + k >= len(tbl.findall(TR)):
                add_row(tbl)
                added += 1
            tcs = tbl.findall(TR)[start + k].findall(TC)
            for c, v in enumerate(row):
                if c < len(tcs) and v is not None:
                    set_cell_text(tcs[c], v)
        print("tables  표 %d: %d행 채움%s" % (idx, len(t["rows"]), (" (행 %d개 추가)" % added) if added else ""))
    for old, new in (spec.get("replace") or {}).items():
        cnt = 0
        for t in root.iter(T):
            if t.text and old in t.text:
                t.text = t.text.replace(old, str(new))
                cnt += 1
        print("replace '%s' : %s" % (old, "%d곳 바꿈" % cnt if cnt else "!! 찾지 못함"))
    save(a.out, files, order, root)
    print("저장: " + a.out)


# ---------------------------------------------------------------- check
def cmd_check(a):
    errs = []
    try:
        z = zipfile.ZipFile(a.file)
    except Exception as e:
        print("실패: zip으로 열 수 없음 (%s)" % e)
        return 1
    infos = z.infolist()
    names = [i.filename for i in infos]
    if not names or names[0] != "mimetype":
        errs.append("mimetype이 맨 앞에 있지 않음")
    elif infos[0].compress_type != zipfile.ZIP_STORED or z.read("mimetype").strip() != b"application/hwp+zip":
        errs.append("mimetype이 무압축이 아니거나 내용이 다름")
    for n in REQUIRED:
        if n not in names:
            errs.append("필수 파일 없음: " + n)
    root = None
    for n in names:
        if n.endswith((".xml", ".hpf")):
            try:
                e = ET.fromstring(z.read(n))
                if n == "Contents/section0.xml":
                    root = e
            except Exception as ex:
                errs.append("XML 오류 %s: %s" % (n, ex))
    ntbl = 0
    if root is not None:
        for ti, tbl in enumerate(root.iter(TBL), 1):
            ntbl += 1
            trs = tbl.findall(TR)
            if str(len(trs)) != tbl.get("rowCnt"):
                errs.append("표 %d: rowCnt=%s 인데 실제 행은 %d" % (ti, tbl.get("rowCnt"), len(trs)))
            for r, tr in enumerate(trs):
                width = 0
                for tc in tr.findall(TC):
                    sp, ad = tc.find(SPAN), tc.find(ADDR)
                    width += int(sp.get("colSpan", "1")) if sp is not None else 1
                    if ad is not None and ad.get("rowAddr") != str(r):
                        errs.append("표 %d 행%d: rowAddr=%s" % (ti, r, ad.get("rowAddr")))
                if all((tc.find(SPAN) is None or tc.find(SPAN).get("rowSpan", "1") == "1") for tr2 in trs for tc in tr2.findall(TC)) \
                        and str(width) != tbl.get("colCnt"):
                    errs.append("표 %d 행%d: 칸 수 %d, colCnt=%s" % (ti, r, width, tbl.get("colCnt")))
    if errs:
        print("문제 %d건: %s" % (len(errs), a.file))
        for e in errs:
            print("  - " + e)
        return 1
    print("정상: %s (파일 %d개, 표 %d개)" % (a.file, len(names), ntbl))
    return 0


# ---------------------------------------------------------------- preview
CSS = """
body{margin:0;background:#eceae4;font-family:'Malgun Gothic','Apple SD Gothic Neo','Noto Sans KR',sans-serif;color:#1b1b1b}
.bar{background:#003366;color:#fff;padding:8px 16px;font-size:13px}
.page{background:#fff;max-width:760px;margin:18px auto 40px;padding:44px 52px;box-shadow:0 2px 10px rgba(0,0,0,.18);box-sizing:border-box}
.title{border-top:3px solid #1b1b1b;border-bottom:3px solid #1b1b1b;text-align:center;font-size:25px;font-weight:800;padding:13px 6px;margin:0 0 12px}
.summary{background:#DFE6F7;border:2px solid #003366;padding:10px 14px;margin:0 0 14px;font-size:14.5px;line-height:1.6}
.sec{display:flex;align-items:stretch;margin:20px 0 9px;font-size:19px;font-weight:700}
.sec .num{background:#003366;color:#fff;min-width:38px;text-align:center;padding:5px 4px;margin-right:6px}
.sec .name{flex:1;border-bottom:2px solid #003366;padding:5px 6px}
table{border-collapse:collapse;width:100%;margin:0 0 16px;font-size:14px;table-layout:fixed}
td,th{border:1px solid #777;padding:6px 8px;vertical-align:middle;word-break:keep-all;overflow-wrap:anywhere;line-height:1.5;font-weight:400}
th.hd{background:#DFE6F7;font-weight:700;text-align:center}
th.lb{background:#F2F2F2;font-weight:700;text-align:center}
.c{text-align:center}.l{text-align:left}
table{border-top:2px solid #1b1b1b;border-bottom:2px solid #1b1b1b}
p.para{font-size:15px;line-height:1.7;margin:6px 0}
p.item{font-size:15px;line-height:1.7;margin:4px 0 4px 8px;padding-left:1.4em;text-indent:-1.4em}
p.right{font-size:15px;line-height:1.7;margin:8px 0;text-align:right}
@media(max-width:600px){.page{padding:22px 16px;margin:8px}}
"""


def esc(s):
    return html.escape(s).replace("\n", "<br>")


def render_table(tbl):
    trs = tbl.findall(TR)
    first = trs[0].findall(TC)
    bf0 = first[0].get("borderFillIDRef")
    if len(trs) == 1 and len(first) == 1:
        cls = "title" if bf0 == "5" else "summary"
        return '<div class="%s">%s</div>' % (cls, esc(cell_text(first[0])))
    if len(trs) == 1 and len(first) == 3 and bf0 == "7":
        return '<div class="sec"><span class="num">%s</span><span class="name">%s</span></div>' % (
            esc(cell_text(first[0])), esc(cell_text(first[2])))
    total = float(tbl.find(SZ).get("width", "1")) if tbl.find(SZ) is not None else 1.0
    out = ["<table>"]
    for r, tr in enumerate(trs):
        out.append("<tr>")
        for tc in tr.findall(TC):
            bf = tc.get("borderFillIDRef")
            tag, cls = ("th", "hd") if bf in ("10", "18", "11") else (("th", "lb") if bf in ("12", "14", "16") else ("td", ""))
            sp, cs = tc.find(SPAN), tc.find(CSZ)
            attr = ""
            if sp is not None:
                if sp.get("colSpan", "1") != "1":
                    attr += ' colspan="%s"' % sp.get("colSpan")
                if sp.get("rowSpan", "1") != "1":
                    attr += ' rowspan="%s"' % sp.get("rowSpan")
            if r == 0 and cs is not None:
                attr += ' style="width:%.1f%%"' % (100 * float(cs.get("width", "0")) / total)
            p0 = tc.find(SUB).find(P) if tc.find(SUB) is not None else None
            if tag == "td":
                cls = "l" if (p0 is not None and p0.get("paraPrIDRef") == "10") else "c"
            out.append('<%s class="%s"%s>%s</%s>' % (tag, cls, attr, esc(cell_text(tc)), tag))
        out.append("</tr>")
    out.append("</table>")
    return "".join(out)


def preview_html(path):
    _, _, root = load(path)
    body = []
    for p in root.findall(P):
        tbls = [e for run in p.findall(RUN) for e in run.findall(TBL)]
        if tbls:
            body += [render_table(t) for t in tbls]
            continue
        s = par_text(p).replace("\t", " ")
        if not s.strip():
            continue
        cls = "right" if p.get("paraPrIDRef") == "11" else ("item" if s.lstrip().startswith("□") else "para")
        body.append('<p class="%s">%s</p>' % (cls, esc(s)))
    name = html.escape(os.path.basename(path))
    return ('<!DOCTYPE html>\n<html lang="ko"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">'
            '<title>%s 미리보기</title><style>%s</style></head><body><div class="bar">미리보기 · %s · 한글 파일의 내용을 브라우저로 옮긴 화면입니다. '
            '글꼴과 줄바꿈은 한글에서 열었을 때와 조금 다를 수 있습니다.</div><div class="page">%s</div></body></html>') % (name, CSS, name, "\n".join(body))


def cmd_preview(a):
    out = a.out or (os.path.splitext(a.file)[0] + "_미리보기.html")
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    with open(out, "w", encoding="utf-8") as f:
        f.write(preview_html(a.file))
    print("저장: " + out)


# ---------------------------------------------------------------- build (새 문서)
W_DATA, W_TITLE, W_BAR = 47523, 48757, 49323


def X(s):
    return html.escape(str(s), quote=False)


class Gen:
    def __init__(self):
        self.tid, self.out, self.first, self.sec = 9400000, [], True, 0

    def _open(self, rows, cols, width, height, bottom, outer=None):
        self.tid += 1
        bf = outer if outer is not None else (2 if cols > 1 or rows > 1 else 1)
        return ('<hp:tbl id="%d" zOrder="0" numberingType="TABLE" textWrap="TOP_AND_BOTTOM" textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" '
                'pageBreak="CELL" repeatHeader="1" rowCnt="%d" colCnt="%d" cellSpacing="0" borderFillIDRef="%s" noAdjust="1">'
                '<hp:sz width="%d" widthRelTo="ABSOLUTE" height="%d" heightRelTo="ABSOLUTE" protect="0"/>'
                '<hp:pos treatAsChar="1" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="PARA" '
                'vertAlign="TOP" horzAlign="LEFT" vertOffset="0" horzOffset="0"/>'
                '<hp:outMargin left="0" right="0" top="0" bottom="%d"/><hp:inMargin left="140" right="140" top="140" bottom="140"/>'
                % (self.tid, rows, cols, bf, width, height, bottom))

    @staticmethod
    def _cell(col, row, width, height, bf, paras):
        ps = "".join('<hp:p paraPrIDRef="%s" styleIDRef="0"><hp:run charPrIDRef="%s"><hp:t>%s</hp:t></hp:run></hp:p>' % (pp, cp, X(t))
                     for pp, cp, t in paras)
        return ('<hp:tc name="" header="0" hasMargin="0" protect="0" editable="1" dirty="0" borderFillIDRef="%s">'
                '<hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" linkListIDRef="0" linkListNextIDRef="0" '
                'textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">%s</hp:subList>'
                '<hp:cellAddr colAddr="%d" rowAddr="%d"/><hp:cellSpan colSpan="1" rowSpan="1"/>'
                '<hp:cellSz width="%d" height="%d"/><hp:cellMargin left="141" right="141" top="141" bottom="141"/></hp:tc>'
                % (bf, ps, col, row, width, height))

    def _wrap(self, pp, cp, inner):
        sec = ""
        if self.first:
            self.first = False
            with open(os.path.join(BASE, "secpr.xml"), encoding="utf-8") as f:
                sec = f.read()
        return '  <hp:p paraPrIDRef="%s" styleIDRef="0"><hp:run charPrIDRef="%s">%s%s</hp:run></hp:p>' % (pp, cp, sec, inner)

    @staticmethod
    def _lines(text, width):
        per = max(4, int((width / 283.5 - 2) * 0.9))
        return sum(max(1, math.ceil(len(part) / per)) for part in str(text).split("\n"))

    def title(self, text):
        self.out.append(self._wrap(12, 19, self._open(1, 1, W_TITLE, 4084, 600) + "<hp:tr>" + self._cell(0, 0, W_TITLE, 4084, 5, [(9, 19, text)]) + "</hp:tr></hp:tbl>"))

    def summary(self, text):
        paras = [(13, 20, t) for t in str(text).split("\n")]
        h = max(2400 + 900 * (self._lines(text, W_TITLE) - 1), 1500 + 900 * len(paras))
        self.out.append(self._wrap(12, 21, self._open(1, 1, W_TITLE, h, 600) + "<hp:tr>" + self._cell(0, 0, W_TITLE, h, 6, paras) + "</hp:tr></hp:tbl>"))

    def section(self, num, text):
        pp = 15 if self.sec == 0 else 16
        self.sec += 1
        cells = self._cell(0, 0, 3100, 2600, 7, [(9, 22, num)]) + self._cell(1, 0, 400, 2600, 8, [(9, 22, "")]) + self._cell(2, 0, 45823, 2600, 9, [(14, 23, text)])
        self.out.append(self._wrap(pp, 23, self._open(1, 3, W_BAR, 2600, 1000, outer=1) + "<hp:tr>" + cells + "</hp:tr></hp:tbl>"))

    def _plain(self, pp, text):
        inner = "<hp:t>%s</hp:t>" % X(text)
        if self.first:
            self.out.append(self._wrap(pp, 24, inner))
        else:
            self.out.append('  <hp:p paraPrIDRef="%s" styleIDRef="0"><hp:run charPrIDRef="24">%s</hp:run></hp:p>' % (pp, inner))

    def para(self, text):
        for line in str(text).split("\n"):
            self._plain(17, line)

    def right(self, text):
        self._plain(11, text)

    def item(self, text, first):
        text = str(text).lstrip("□ ").strip()
        self.out.append('  <hp:p paraPrIDRef="%d" styleIDRef="0"><hp:run charPrIDRef="24"><hp:t>□<hp:tab width="850" leader="0" type="1"/></hp:t></hp:run>'
                        '<hp:run charPrIDRef="24"><hp:t>%s</hp:t></hp:run></hp:p>' % (18 if first else 19, X(text)))

    def table(self, header, rows, widths, label_col=False, align=None):
        ncol, trs, heights, r0 = len(widths), [], [], 0
        if header:
            cells = [self._cell(c, 0, w, 2202, 10 if c == 0 else (11 if c == ncol - 1 else 18), [(9, 18, t)]) for c, (t, w) in enumerate(zip(header, widths))]
            trs.append("<hp:tr>" + "".join(cells) + "</hp:tr>")
            heights.append(2202)
            r0 = 1
        for i, row in enumerate(rows):
            row = list(row) + [""] * (ncol - len(row))
            first, last = i == 0, i == len(rows) - 1
            rh = max([2202] + [1300 + 900 * self._lines(t, w) for t, w in zip(row, widths)])
            cells = []
            for c, (t, w) in enumerate(zip(row, widths)):
                paras = None
                if label_col and c == 0:
                    bf = 12 if (first and header) else (16 if last else 14)
                    paras = [(9, 18, x) for x in str(t).split("\n")]
                elif c == ncol - 1:
                    bf = 13 if (first and header) else (17 if last else 15)
                elif c == 0:
                    bf = 19 if (first and header) else (23 if last else 21)
                else:
                    bf = 20 if (first and header) else (24 if last else 22)
                if paras is None:
                    al = align[c] if align and c < len(align) else ("L" if label_col else "C")
                    paras = [(10 if al == "L" else 9, 17, x) for x in str(t).split("\n")]
                cells.append(self._cell(c, r0 + i, w, rh, bf, paras))
            trs.append("<hp:tr>" + "".join(cells) + "</hp:tr>")
            heights.append(rh)
        self.out.append(self._wrap(11, 0, self._open(len(trs), ncol, W_DATA, sum(heights), 1920) + "".join(trs) + "</hp:tbl>"))

    def xml(self):
        return (DECL + '<hs:sec xmlns:hs="%s" xmlns:hp="%s">\n' % (HS, HP) + "\n".join(self.out) + "\n</hs:sec>")


def build_doc(blocks, path):
    g, first_item = Gen(), True
    for b in blocks:
        k = b.get("type")
        if k != "item":
            first_item = True
        if k == "title":
            g.title(b["text"])
        elif k == "summary":
            g.summary(b["text"])
        elif k == "section":
            g.section(b.get("num", ""), b["text"])
        elif k == "para":
            g.para(b["text"])
        elif k == "right":
            g.right(b["text"])
        elif k == "item":
            g.item(b["text"], first_item)
            first_item = False
        elif k == "kv":
            w0 = int(W_DATA * float(b.get("ratio", 0.26)))
            hd = b.get("header", ["항목", "내용"])
            g.table(list(hd) if hd else None, b["rows"], [w0, W_DATA - w0], label_col=True)
        elif k == "grid":
            ratios = b.get("ratios") or [1] * len(b["header"])
            widths = [int(W_DATA * r / sum(ratios)) for r in ratios]
            widths[-1] += W_DATA - sum(widths)
            g.table(b.get("header"), b["rows"], widths, align=b.get("align"))
        else:
            raise SystemExit("알 수 없는 블록 type: %r" % k)

    def rd(n):
        with open(os.path.join(BASE, n), encoding="utf-8") as f:
            return f.read()
    files = {"mimetype": b"application/hwp+zip", "META-INF/container.xml": rd("container.xml"),
             "Contents/content.hpf": rd("content.hpf").replace('content="kordoc"', 'content="hwpx_tool"'),
             "Contents/header.xml": rd("header.xml"), "Contents/section0.xml": g.xml(), "Preview/PrvText.txt": ""}
    files["Preview/PrvText.txt"] = plain_text(ET.fromstring(files["Contents/section0.xml"]))[:1000]
    write_zip(path, files, list(files))


def cmd_build(a):
    with open(a.spec, encoding="utf-8-sig") as f:
        spec = json.load(f)
    build_doc(spec["blocks"] if isinstance(spec, dict) else spec, a.out)
    print("저장: " + a.out)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    s = sub.add_parser("text"); s.add_argument("file"); s.set_defaults(fn=cmd_text)
    s = sub.add_parser("fill"); s.add_argument("file"); s.add_argument("spec"); s.add_argument("-o", "--out", required=True); s.set_defaults(fn=cmd_fill)
    s = sub.add_parser("build"); s.add_argument("spec"); s.add_argument("-o", "--out", required=True); s.set_defaults(fn=cmd_build)
    s = sub.add_parser("preview"); s.add_argument("file"); s.add_argument("-o", "--out"); s.set_defaults(fn=cmd_preview)
    s = sub.add_parser("check"); s.add_argument("file"); s.set_defaults(fn=cmd_check)
    a = ap.parse_args()
    sys.exit(a.fn(a) or 0)


if __name__ == "__main__":
    main()
