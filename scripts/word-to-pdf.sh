#!/bin/bash
# word-to-pdf.sh — docxをMicrosoft Word経由でPDFに変換する（ロイロノート配布用など）
#
# 使い方: bash scripts/word-to-pdf.sh "<docxの絶対パス>" ["<出力PDFの絶対パス>"]
#         出力パス省略時は同フォルダに <元名>.pdf
#
# 注意（mistakes.md 2026-07-07）:
# - 入出力とも ~/Documents 配下のみ（/tmp等はサンドボックスWordの許可ダイアログで自動化が全滞留する）
# - Wordが同名文書を開いたままだと古い版が変換されるため、必ず close→open してから変換する
DOCX="$1"
PDF="${2:-${DOCX%.docx}.pdf}"
if [ -z "${DOCX}" ] || [ ! -f "${DOCX}" ]; then
  echo "使い方: bash scripts/word-to-pdf.sh <docxの絶対パス> [出力PDFの絶対パス]" >&2; exit 1
fi
for path in "${DOCX}" "${PDF}"; do
  case "${path}" in
    "$HOME/Documents/"*) ;;
    *) echo "エラー: ~/Documents 配下のパスのみ対応（Wordサンドボックス制約）: ${path}" >&2; exit 1 ;;
  esac
done
BASENAME=$(basename "${DOCX}")
osascript << APPLESCRIPT
with timeout of 90 seconds
	tell application "Microsoft Word"
		try
			close document "${BASENAME}" saving no
		end try
		open POSIX file "${DOCX}"
		delay 2
		set d to active document
		save as d file name "${PDF}" file format format PDF
		close d saving no
	end tell
end timeout
APPLESCRIPT
if [ -f "${PDF}" ]; then
  echo "→ ${PDF}"
else
  echo "エラー: PDFが生成されませんでした（Wordのダイアログ滞留を疑う）" >&2; exit 1
fi
