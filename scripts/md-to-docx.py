#!/usr/bin/env python3
# md-to-docx.py — jugyou-prep等の成果物Markdown（見出し/表/引用/太字）をWord(docx)に変換する
#
# 使い方: python3 scripts/md-to-docx.py <mdファイルのあるフォルダ or 単一mdファイル>
#
# 仕様:
# - 行頭に「・」等の箇条書き記号を付けない（md の "- " は普通の段落として出力）
# - 連続する本文行は1つの段落に結合する
# - Wordの見出しスタイル(Heading)は使わない（編集記号の黒四角■が出るため）。
#   見出しは通常段落＋太字＋サイズ差で表現する
# - 文書の種類ごとにフォントプロファイルを自動適用する:
#     指導案・計画・提案系: タイトル/見出し=游ゴシック14pt/11pt、本文=游明朝11pt
#     プリント・テスト系:   全体=BIZ UDGothic（UDフォント。Mac/Windows両方に標準搭載）
#   ※HG丸ゴシック・UDデジタル教科書体はWindows専用のためMacで文字化けする→BIZ UDで代替
import re, sys
from pathlib import Path
from docx import Document
from docx.shared import Pt, RGBColor
from docx.oxml.ns import qn

PROFILES = {
    #            本文フォント      見出しフォント     タイトルpt 見出しpt 本文pt 表pt
    "formal": {"body": "游明朝",       "head": "游ゴシック",   "title": 14, "h": 11, "body_pt": 11, "table": 11},
    "soft":   {"body": "BIZ UDGothic", "head": "BIZ UDGothic", "title": 14, "h": 11, "body_pt": 11, "table": 11},
}

def pick_profile(md_path: Path) -> dict:
    name = md_path.stem
    if any(k in name for k in ["プリント", "ワークシート", "テスト"]):
        return PROFILES["soft"]
    return PROFILES["formal"]  # 指導案・単元計画・授業計画・ICT提案など

def style_run(run, font, size, bold=False, color=None):
    run.font.name = font
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font)
    run.font.size = Pt(size)
    run.bold = bold
    if color:
        run.font.color.rgb = color

def add_runs(par, text, prof, font=None, size=None, base_bold=False, color=None):
    font = font or prof["body"]
    size = size if size is not None else prof["body_pt"]
    # "<br>" はセル内・段落内の改行として扱う（指導案の学習過程表の階層表示用）
    for si, seg in enumerate(text.split("<br>")):
        if si > 0:
            br = par.add_run()
            style_run(br, font, size)
            br.add_break()
        for i, part in enumerate(re.split(r"\*\*(.+?)\*\*", seg)):
            if part == "":
                continue
            run = par.add_run(part)
            style_run(run, font, size, bold=base_bold or (i % 2 == 1), color=color)

def add_plain_heading(doc, text, level, prof):
    par = doc.add_paragraph()
    size = prof["title"] if level == 1 else prof["h"]
    add_runs(par, text, prof, font=prof["head"], size=size, base_bold=True)
    par.paragraph_format.space_before = Pt(14 if level <= 2 else 8)
    par.paragraph_format.space_after = Pt(4)

def flush_table(doc, rows, prof):
    if not rows:
        return
    body = [r for r in rows if not re.match(r"^\s*\|[\s:|-]+\|\s*$", r)]
    cells_rows = [[c.strip() for c in r.strip().strip("|").split("|")] for r in body]
    ncols = max(len(r) for r in cells_rows)
    table = doc.add_table(rows=len(cells_rows), cols=ncols)
    table.style = "Table Grid"
    for ri, row in enumerate(cells_rows):
        for ci in range(ncols):
            par = table.rows[ri].cells[ci].paragraphs[0]
            # 表のヘッダ行は見出しと同じフォントで太字に
            font = prof["head"] if ri == 0 else prof["body"]
            add_runs(par, row[ci] if ci < len(row) else "", prof,
                     font=font, size=prof["table"], base_bold=(ri == 0))

def flush_text(doc, buf, prof, quote=False):
    if not buf:
        return
    par = doc.add_paragraph()
    if quote:
        add_runs(par, "".join(buf), prof, size=9, color=RGBColor(0x60, 0x60, 0x60))
    else:
        add_runs(par, "".join(buf), prof)

def convert(md_path: Path):
    prof = pick_profile(md_path)
    doc = Document()
    table_buf, text_buf, quote_buf = [], [], []
    for line in md_path.read_text(encoding="utf-8").splitlines():
        if line.strip().startswith("|"):
            flush_text(doc, text_buf, prof); text_buf = []
            flush_text(doc, quote_buf, prof, quote=True); quote_buf = []
            table_buf.append(line)
            continue
        flush_table(doc, table_buf, prof); table_buf = []
        s = line.rstrip()
        if not s.strip():
            flush_text(doc, text_buf, prof); text_buf = []
            flush_text(doc, quote_buf, prof, quote=True); quote_buf = []
        elif s.startswith("#"):
            flush_text(doc, text_buf, prof); text_buf = []
            flush_text(doc, quote_buf, prof, quote=True); quote_buf = []
            level = len(s) - len(s.lstrip("#"))
            add_plain_heading(doc, re.sub(r"\*\*", "", s[level:].strip()), level, prof)
        elif s.strip() == "---":
            flush_text(doc, text_buf, prof); text_buf = []
        elif s.startswith("> "):
            quote_buf.append(s[2:])
        elif s.startswith("- "):
            flush_text(doc, text_buf, prof); text_buf = []
            flush_text(doc, [s[2:]], prof)
        else:
            text_buf.append(s)
    flush_table(doc, table_buf, prof)
    flush_text(doc, text_buf, prof)
    flush_text(doc, quote_buf, prof, quote=True)
    out = md_path.with_suffix(".docx")
    doc.save(out)
    return out

if __name__ == "__main__":
    # 引数は「複数のmdファイル」または「1つのフォルダ」を受け付ける
    files = []
    for arg in sys.argv[1:]:
        target = Path(arg)
        files += [target] if target.is_file() else sorted(target.glob("*.md"))
    for p in files:
        prof_name = "soft(UD)" if pick_profile(p) is PROFILES["soft"] else "formal(明朝+ゴシック)"
        print(f"→ {convert(p).name} [{prof_name}]")
