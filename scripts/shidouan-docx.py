#!/usr/bin/env python3
# shidouan-docx.py — 指導案（略案様式・資料3準拠）専用のWordビルダー
#
# 使い方: python3 scripts/shidouan-docx.py <01_指導案.md>
#
# md-to-docx.py（汎用）との違い＝様式の見た目まで再現する:
# - タイトル中央揃え／日付・指導者は右寄せ
# - 学習過程表: 列幅固定（段階・時間は細幅）、段階セルは文字を縦に積む、
#   【】で囲んだ学習課題は枠線ボックスで表示
# - フォント: タイトル/見出し/表ヘッダ=游ゴシック(14/11pt)、本文=游明朝11pt（2026-07-07 FB）
import re, sys
from pathlib import Path
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

GOTHIC, MINCHO = "游ゴシック", "游明朝"

def compact(par):
    # 2ページに収めるため、行間1.0・段落後余白0で統一（2026-07-07 FB）
    par.paragraph_format.line_spacing = 1.0
    par.paragraph_format.space_after = Pt(0)
    return par

def style_run(run, font, size, bold=False, color=None):
    run.font.name = font
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font)
    run.font.size = Pt(size)
    run.bold = bold
    if color:
        run.font.color.rgb = color

def add_runs(par, text, font=MINCHO, size=11, base_bold=False, color=None):
    compact(par)
    for si, seg in enumerate(text.split("<br>")):
        if si > 0:
            br = par.add_run(); style_run(br, font, size); br.add_break()
        for i, part in enumerate(re.split(r"\*\*(.+?)\*\*", seg)):
            if part == "":
                continue
            run = par.add_run(part)
            style_run(run, font, size, bold=base_bold or (i % 2 == 1), color=color)

def set_para_box(par):
    # 段落の四辺に枠線（学習課題ボックス用）
    pPr = par._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    for side in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "single"); el.set(qn("w:sz"), "8")
        el.set(qn("w:space"), "4"); el.set(qn("w:color"), "000000")
        pBdr.append(el)
    pPr.append(pBdr)

def fill_activity_cell(cell, lines):
    # 学習活動セル: 【】行は枠線ボックス、その他はそのまま
    first = True
    for line in lines:
        par = cell.paragraphs[0] if first else cell.add_paragraph()
        first = False
        m = re.match(r"^【(.+)】$", line.strip())
        if m:
            add_runs(par, m.group(1), font=GOTHIC, size=11)
            par.alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_para_box(par)
        else:
            add_runs(par, line, size=11)

def fill_vertical_cell(cell, text, bold=False):
    # 段階・時間の細幅セル: 1文字ずつ縦に積んで中央揃え
    par = cell.paragraphs[0]
    par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_runs(par, "<br>".join(list(text.replace(" ", ""))), font=GOTHIC if bold else MINCHO, size=11, base_bold=bold)
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

def build_table(doc, rows):
    body = [r for r in rows if not re.match(r"^\s*\|[\s:|-]+\|\s*$", r)]
    cells_rows = [[c.strip() for c in r.strip().strip("|").split("|")] for r in body]
    table = doc.add_table(rows=len(cells_rows), cols=4)
    table.style = "Table Grid"
    table.autofit = False
    # 表は自然に流し込む（行の途中でのページまたぎを許可。様式も「またぐ場合は両方に書く」と
    # 想定している。1ページ目の空きを作らないため cantSplit は付けない。2026-07-07 FB）
    trPr = table.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))  # ヘッダ行は次ページに自動再表示
    widths = [Cm(1.1), Cm(9.0), Cm(1.0), Cm(6.9)]
    for row in table.rows:
        for ci, w in enumerate(widths):
            row.cells[ci].width = w
    for ri, row in enumerate(cells_rows):
        cells = table.rows[ri].cells
        if ri == 0:  # ヘッダ行
            for ci, text in enumerate(row[:4]):
                t = text.replace("　", "").replace(" ", "")
                if ci in (0, 2):  # 段階・時間は縦積み
                    fill_vertical_cell(cells[ci], t, bold=True)
                else:
                    par = cells[ci].paragraphs[0]
                    par.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    add_runs(par, "　".join(list(t)), font=GOTHIC, size=11, base_bold=True)
            continue
        fill_vertical_cell(cells[0], row[0])                      # 段階（縦書き）
        fill_activity_cell(cells[1], row[1].split("<br>"))        # 学習活動
        tpar = cells[2].paragraphs[0]                             # 時間
        tpar.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_runs(tpar, row[2], size=11)
        cells[2].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        fill_activity_cell(cells[3], row[3].split("<br>"))        # 留意事項

def convert(md_path: Path):
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = sec.bottom_margin = Cm(1.5)
    sec.left_margin = sec.right_margin = Cm(1.5)
    lines = md_path.read_text(encoding="utf-8").splitlines()
    table_buf, seen_title, header_zone = [], False, False
    for line in lines:
        if line.strip().startswith("|"):
            table_buf.append(line)
            continue
        if table_buf:
            build_table(doc, table_buf); table_buf = []
        s = line.rstrip()
        if not s.strip():
            continue
        if s.startswith("# ") and not seen_title:          # タイトル: 中央揃え
            par = doc.add_paragraph()
            add_runs(par, re.sub(r"\*\*", "", s[2:]), font=GOTHIC, size=14, base_bold=True)
            par.alignment = WD_ALIGN_PARAGRAPH.CENTER
            seen_title, header_zone = True, True
        elif s.startswith("### "):
            par = doc.add_paragraph()
            add_runs(par, re.sub(r"\*\*", "", s[4:]), font=GOTHIC, size=11, base_bold=True)
            par.paragraph_format.space_before = Pt(3)
            header_zone = False
        elif s.startswith("## "):
            par = doc.add_paragraph()
            add_runs(par, re.sub(r"\*\*", "", s[3:]), font=GOTHIC, size=11, base_bold=True)
            par.paragraph_format.space_before = Pt(6)
            header_zone = False
        elif s.startswith("※"):                            # たたき台宣言: 小さくグレー
            par = doc.add_paragraph()
            add_runs(par, s, size=9, color=RGBColor(0x60, 0x60, 0x60))
        else:
            par = doc.add_paragraph()
            add_runs(par, s)
            if header_zone:                                 # 日付・指導者: 右寄せ
                par.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    if table_buf:
        build_table(doc, table_buf)
    out = md_path.with_suffix(".docx")
    doc.save(out)
    return out

if __name__ == "__main__":
    for arg in sys.argv[1:]:
        print("→", convert(Path(arg)).name, "[略案様式レイアウト]")
