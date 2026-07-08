# Claude Skills for Teachers

> Open-source [Claude Code](https://claude.com/claude-code) / agent skills that let **non-engineer schoolteachers** generate real classroom materials from a single plain-language request — no coding required.
>
> 非エンジニアの先生が、**一言の自然文**から授業教材（指導案・小テスト・ワークシート・単元計画・ICT活用提案）を生成できる、オープンソースのスキル集です。

日本語の説明は [下部](#日本語) にあります。

---

## What it does

Tell the assistant what lesson you want to teach — e.g. *"I want to introduce percentages to 5th graders starting from a shopping scene"* — and pick which of these you need. Only the selected ones are generated:

| | Output | Notes |
|---|---|---|
| 📋 | **Lesson plan** (本時案) | Follows your school's own format if you provide one |
| ✏️ | **Test / quiz** (テスト・小テスト) | Objective-based, with answer key; student sheet is auto-separated so answers never leak |
| 📄 | **Worksheet** (プリント) | In-class activity sheet |
| 🗓 | **Unit plan** (単元計画) | The full sequence of lessons |
| 📱 | **ICT / tablet app ideas** (ICT提案) | With 3-step how-to |

### The core idea: content vs. layout, split cleanly

The model writes **only the pedagogical content** in Markdown. Deterministic Python builders then lay it out into your required document format (`.docx`) — centered titles, boxed learning goals, vertical-text columns, fixed column widths — **the same way every time**. So the wording can change freely while the printed page always matches the format. This is what makes the output classroom-ready instead of "AI-looking."

## Quality guards (built in)

- 🚫 **Copyright-safe** — never reproduces textbook / commercial-test / past-exam text or artwork. All problems and materials are original. Only public documents (national curriculum standards, government-published materials) may be quoted.
- 🔒 **Privacy** — no real student or colleague names in outputs.
- 📐 **Three-perspective assessment** — evaluation criteria written to the Japanese national standard (knowledge & skills / thinking, judgment & expression / attitude toward learning).
- ✍️ **Draft honesty** — every artifact ends with a line stating it is an AI-generated draft to be adjusted for the actual class.

## Install

Copy the `jugyou-prep` skill into your Claude Code skills directory:

```bash
cp -r skills/jugyou-prep ~/.claude/skills/
```

For `.docx` output, install the one Python dependency:

```bash
pip install -r requirements.txt   # python-docx
```

Then just say **"授業準備して"** (help me prep a lesson) / **"make a lesson plan"** to Claude Code.

> The `.docx` converters are pure `python-docx` and cross-platform. The optional PDF / page-count helpers (`word-to-pdf.sh`, `word-pages.sh`) drive Microsoft Word via AppleScript and are **macOS-only**.

## Repository layout

```
skills/jugyou-prep/
  SKILL.md              # the skill definition (workflow + guards)
  references/           # per-artifact format contracts (lesson plan, test, worksheet, ...)
scripts/
  md-to-docx.py         # generic Markdown → .docx (no bullet glyphs, table-aware)
  shidouan-docx.py      # lesson-plan-specific .docx layout builder
  word-to-pdf.sh        # .docx → PDF (macOS + Word)
  word-pages.sh         # measure real page count (macOS + Word)
```

## License

MIT — see [LICENSE](LICENSE). Use it, fork it, adapt it for your school or district.

---

<a name="日本語"></a>
## 日本語

### これは何？

先生が「やりたい授業」を一言伝えるだけ（例：*「小5に、割合の導入を身近な買い物の場面から入りたい」*）で、必要なものを**選択式**で一括生成します。選ばれたものだけ作ります。

| | 成果物 | 補足 |
|---|---|---|
| 📋 | **指導案**（本時案） | お使いの学校様式があればそれに合わせる |
| ✏️ | **テスト・小テスト** | 観点別・解答つき。児童用（問題のみ）を自動分離し答え漏れを防ぐ |
| 📄 | **プリント** | 授業内ワークシート |
| 🗓 | **単元計画** | 全○時間の流れ |
| 📱 | **ICT・iPadアプリ提案** | 使い方3ステップつき |

### 核心：中身と見た目の分業

AIは**授業の中身だけ**をMarkdownで書き、レイアウトは決定論的なPythonビルダーが様式どおり（中央揃え・枠囲み・縦書き列・固定列幅）に**毎回同じ形**で`.docx`へ組み立てます。文面が変わっても紙面は必ず様式どおり。だから「いかにもAI」ではなく、そのまま教室で使える形になります。

### 品質ガード（内蔵）

- 🚫 **著作権配慮** — 教科書・市販テスト・過去問の本文/挿絵を転載しない。問題も題材も全てオリジナル。引用可は公開文書（学習指導要領・公的資料）のみ
- 🔒 **個人情報** — 児童生徒・同僚の実名を成果物に書かない
- 📐 **3観点評価** — 「知識・技能／思考・判断・表現／主体的に学習に取り組む態度」で評価規準を書く
- ✍️ **たたき台宣言** — 各成果物の末尾に「AIが作成したたたき台。学級の実態に合わせて調整を」の一文

### 使い方

```bash
cp -r skills/jugyou-prep ~/.claude/skills/
pip install -r requirements.txt   # docx出力に python-docx が必要
```

あとはClaude Codeに **「授業準備して」** と言うだけ。PDF/ページ数の補助スクリプトはmacOS＋Word専用です（`.docx`変換は全OS対応）。

### ライセンス

MIT。自校・自治体向けに自由に使い、改変してください。
