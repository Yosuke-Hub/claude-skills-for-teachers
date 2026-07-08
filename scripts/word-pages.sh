#!/bin/bash
# word-pages.sh — docxの実ページ数をMicrosoft Wordで実測する
#
# 使い方: bash scripts/word-pages.sh "<docxの絶対パス>"
# 出力:   pages=N
#
# 注意（mistakes.md 2026-07-07）:
# - 対象は ~/Documents 配下のファイルのみ（/tmp等はサンドボックスWordの許可ダイアログで自動化が全滞留する）
# - Wordは開きっぱなしの古い版を測ってしまうため、必ず close→open してから測る
# - 「missing value」エラーが出たらWordにダイアログが滞留している。文書0件を確認してから killall "Microsoft Word"
DOCX="$1"
if [ -z "${DOCX}" ] || [ ! -f "${DOCX}" ]; then
  echo "使い方: bash scripts/word-pages.sh <docxの絶対パス>" >&2; exit 1
fi
case "${DOCX}" in
  "$HOME/Documents/"*) ;;
  *) echo "エラー: ~/Documents 配下のファイルのみ対応（Wordサンドボックス制約）" >&2; exit 1 ;;
esac
BASENAME=$(basename "${DOCX}")
osascript << APPLESCRIPT
with timeout of 60 seconds
	tell application "Microsoft Word"
		try
			close document "${BASENAME}" saving no
		end try
		open POSIX file "${DOCX}"
		delay 2
		set d to active document
		set pc to compute statistics d statistic statistic pages
		close d saving no
		return "pages=" & pc
	end tell
end timeout
APPLESCRIPT
