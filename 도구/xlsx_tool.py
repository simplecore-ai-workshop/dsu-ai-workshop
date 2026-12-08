#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""xlsx_tool.py : 엑셀(xlsx) 파일을 읽고 만드는 도구. Python 표준 라이브러리만 씁니다. (엑셀·openpyxl 없이 동작)

  python xlsx_tool.py read  파일.xlsx            모든 시트를 행 번호와 함께 글자로 출력 (--json 을 붙이면 JSON)
  python xlsx_tool.py write 내용.json -o 결과.xlsx  JSON으로 적은 표를 엑셀 파일로 저장

write 내용.json 예:
  {"sheets": [{"name": "성적",
               "rows": [["학번", "성명", "1번", "총점", "비고"],
                        ["20263101", "홍길동", 10, "=SUM(C2:C2)", ""]],
               "widths": [12, 10, 6, 8, 40]}]}
  - 첫 행은 머리글로 꾸밉니다(굵게, 연파랑, 틀 고정).
  - 숫자는 숫자로, "="로 시작하는 글자는 수식으로, 나머지는 글자로 들어갑니다.
  - 학번처럼 숫자로 보이지만 글자로 두고 싶은 값은 따옴표로 감싼 문자열로 적으세요.
  - 50.0처럼 소수점을 붙여 적은 숫자는 소수 첫째 자리까지 보이게 저장합니다.
  - "bold_rows": [10, 11] 처럼 적으면 그 행(1부터 셈)의 글자를 굵게 합니다. 소계·합계 행에 씁니다.
  - 수식은 엑셀에서 열 때 계산됩니다. 이 도구의 read로는 수식 글자만 보이므로, 확인이 필요한 합계는 숫자로도 적으세요.
"""
import sys, os, json, zipfile, argparse, re, time
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape

M = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PR = "http://schemas.openxmlformats.org/package/2006/relationships"

for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass


def col_index(ref):
    n = 0
    for ch in re.match(r"[A-Z]+", ref).group(0):
        n = n * 26 + ord(ch) - 64
    return n - 1


def col_name(i):
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def read_book(path):
    z = zipfile.ZipFile(path)
    names = z.namelist()
    shared = []
    if "xl/sharedStrings.xml" in names:
        for si in ET.fromstring(z.read("xl/sharedStrings.xml")).findall("{%s}si" % M):
            shared.append("".join(t.text or "" for t in si.iter("{%s}t" % M)))
    rels = {r.get("Id"): r.get("Target") for r in ET.fromstring(z.read("xl/_rels/workbook.xml.rels")).findall("{%s}Relationship" % PR)}
    book = []
    for sh in ET.fromstring(z.read("xl/workbook.xml")).iter("{%s}sheet" % M):
        target = rels[sh.get("{%s}id" % R)].lstrip("/")
        target = target if target.startswith("xl/") else "xl/" + target
        rows = []
        for row in ET.fromstring(z.read(target)).iter("{%s}row" % M):
            vals = []
            for c in row.findall("{%s}c" % M):
                i, t = col_index(c.get("r")), c.get("t")
                v, f, is_ = c.find("{%s}v" % M), c.find("{%s}f" % M), c.find("{%s}is" % M)
                if t == "s" and v is not None:
                    val = shared[int(v.text)]
                elif t == "inlineStr" and is_ is not None:
                    val = "".join(x.text or "" for x in is_.iter("{%s}t" % M))
                elif v is not None and v.text is not None:
                    val = v.text
                    if t in (None, "n"):
                        try:
                            num = float(val)
                            val = int(num) if num.is_integer() else num
                        except ValueError:
                            pass
                elif f is not None:
                    val = "=" + (f.text or "")
                else:
                    val = ""
                while len(vals) < i:
                    vals.append("")
                vals.append(val)
            rows.append((int(row.get("r")), vals))
        book.append((sh.get("name"), rows))
    return book


def cmd_read(a):
    book = read_book(a.file)
    if a.json:
        print(json.dumps({"sheets": [{"name": n, "rows": [v for _, v in rows]} for n, rows in book]}, ensure_ascii=False, indent=1))
        return 0
    for name, rows in book:
        print("[시트] %s (%d행)" % (name, len(rows)))
        for r, vals in rows:
            print("  %d행: %s" % (r, " | ".join(str(v).replace("\n", " / ") for v in vals)))
    return 0


STYLES = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="%s">'
          '<numFmts count="1"><numFmt numFmtId="164" formatCode="0.0"/></numFmts>'
          '<fonts count="2"><font><sz val="11"/><name val="맑은 고딕"/></font><font><b/><sz val="11"/><name val="맑은 고딕"/></font></fonts>'
          '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
          '<fill><patternFill patternType="solid"><fgColor rgb="FFDFE6F7"/><bgColor indexed="64"/></patternFill></fill></fills>'
          '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border>'
          '<border><left style="thin"><color auto="1"/></left><right style="thin"><color auto="1"/></right>'
          '<top style="thin"><color auto="1"/></top><bottom style="thin"><color auto="1"/></bottom><diagonal/></border></borders>'
          '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
          '<cellXfs count="6"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
          '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
          '<alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
          '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>'
          '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>'
          '<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>'
          '<xf numFmtId="0" fontId="1" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>'
          '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>') % M


def sheet_xml(sh):
    rows = sh.get("rows") or []
    ncol = max([len(r) for r in rows] + [1])
    widths = sh.get("widths") or []
    cols = "".join('<col min="%d" max="%d" width="%s" customWidth="1"/>' % (i + 1, i + 1, widths[i] if i < len(widths) else 14) for i in range(ncol))
    out = []
    bold = set(int(x) for x in (sh.get("bold_rows") or []))
    for r, row in enumerate(rows, 1):
        cells = []
        for c, v in enumerate(row):
            ref = "%s%d" % (col_name(c), r)
            if r == 1:
                cells.append('<c r="%s" s="1" t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>' % (ref, escape("" if v is None else str(v))))
            elif v is None or v == "":
                cells.append('<c r="%s" s="2"/>' % ref)
            elif isinstance(v, bool):
                cells.append('<c r="%s" s="3" t="b"><v>%d</v></c>' % (ref, int(v)))
            elif isinstance(v, (int, float)):
                cells.append('<c r="%s" s="%d"><v>%s</v></c>' % (ref, 4 if isinstance(v, float) else 3, repr(v)))
            elif isinstance(v, str) and v.startswith("=") and len(v) > 1:
                cells.append('<c r="%s" s="3"><f>%s</f></c>' % (ref, escape(v[1:])))
            else:
                cells.append('<c r="%s" s="%d" t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>' % (ref, 5 if r in bold else 2, escape(str(v))))
        out.append('<row r="%d">%s</row>' % (r, "".join(cells)))
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="%s"><sheetViews><sheetView workbookViewId="0">'
            '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
            '<sheetFormatPr defaultRowHeight="18"/><cols>%s</cols><sheetData>%s</sheetData></worksheet>') % (M, cols, "".join(out))


def write_book(spec, path):
    sheets = spec["sheets"] if isinstance(spec, dict) and "sheets" in spec else [{"name": "Sheet1", "rows": spec}]
    files = {"[Content_Types].xml": '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
             '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
             '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
             '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
             + "".join('<Override PartName="/xl/worksheets/sheet%d.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' % (i + 1) for i in range(len(sheets)))
             + "</Types>",
             "_rels/.rels": '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="%s"><Relationship Id="rId1" '
             'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>' % PR,
             "xl/styles.xml": STYLES}
    wb = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="%s" xmlns:r="%s"><sheets>' % (M, R)]
    rel = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="%s">' % PR]
    for i, sh in enumerate(sheets, 1):
        name = re.sub(r"[\[\]\*\?/\\:]", " ", str(sh.get("name") or "Sheet%d" % i))[:31]
        wb.append('<sheet name="%s" sheetId="%d" r:id="rId%d"/>' % (escape(name, {'"': "&quot;"}), i, i))
        rel.append('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet%d.xml"/>' % (i, i))
        files["xl/worksheets/sheet%d.xml" % i] = sheet_xml(sh)
    rel.append('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>' % (len(sheets) + 1))
    files["xl/workbook.xml"] = "".join(wb) + "</sheets></workbook>"
    files["xl/_rels/workbook.xml.rels"] = "".join(rel)
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    now = time.localtime()[:6]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in files.items():
            info = zipfile.ZipInfo(n, date_time=now)
            info.compress_type = zipfile.ZIP_DEFLATED
            z.writestr(info, data.encode("utf-8"))


def cmd_write(a):
    with open(a.spec, encoding="utf-8-sig") as f:
        write_book(json.load(f), a.out)
    print("저장: " + a.out)
    return 0


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    s = sub.add_parser("read"); s.add_argument("file"); s.add_argument("--json", action="store_true"); s.set_defaults(fn=cmd_read)
    s = sub.add_parser("write"); s.add_argument("spec"); s.add_argument("-o", "--out", required=True); s.set_defaults(fn=cmd_write)
    a = ap.parse_args()
    sys.exit(a.fn(a) or 0)


if __name__ == "__main__":
    main()
