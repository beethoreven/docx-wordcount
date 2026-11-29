# 中文

## docx-wordcount — .docx 字數統計工具

算 `.docx` 的字數、字元數、段落數，數字跟 Microsoft Word「校閱 → 字數統計」對話框一樣（唯一刻意的例外是手動換行與選擇性連字號，工具會把它們列出來，見[已知限制](#已知限制)），不需要開 Word。有零依賴的命令列版，也有單一 `.exe`、不需安裝不需網路的 Windows GUI 版。這份文件分成兩個獨立的部分，請依需求閱讀:

- **[專案報告](#專案報告)**：為什麼要自己重新算、Word 的計數規則有哪些不直覺的地方。
- **[架設 SOP](#架設-sop)**：跑命令列版、打包 GUI 版、跟 Word 交叉驗證的步驟。

這兩部分刻意分開，不要交叉閱讀；報告是背景知識，SOP 是操作手冊。

---

## 專案報告

### 這是什麼

劇本殺文本常按文本量報價，需要一次查好幾個檔案的字數。從 Word 一個一個開太慢；請 LLM 讀檔估字數則永遠是估的，不會跟 Word 一樣。這個工具把 Word 的字數統計規則實作成一支零依賴的 Python 腳本，一份檔案約 0.02 秒，數字跟 Word 一致；文件裡如果有手動換行或選擇性連字號這兩種肉眼不易察覺的排版標記，會把每一處標出來，讓使用者回文件修掉。

### 系統架構

這個 repo 掛在 `zh-cn-to-tw` meta-repo 底下，但跟那個產品無關，只是放在一起管理：

```
zh-cn-to-tw/                     ← meta-repo，本機開發統一入口，本身不部署
├── zh-cn-to-tw-backend/         ← 產品的後端 API（跟本 repo 無關）
├── zh-cn-to-tw-web/             ← 產品的前端（跟本 repo 無關）
├── zh-cn-to-tw-mac/             ← 產品的 macOS 桌面殼（跟本 repo 無關）
├── zh-cn-to-tw-ocr-service/     ← 產品的本機 OCR 服務（跟本 repo 無關）
├── zh-cn-to-tw-windows/         ← 產品的 Windows 桌面殼（跟本 repo 無關）
└── docx-wordcount/              ← 本 repo，獨立的工具
    ├── docx_wordcount.py        ← 核心計數引擎，零依賴
    ├── verify_against_word.ps1  ← 透過 COM 拿 Word 的數字交叉驗證
    └── gui/wordcount_gui.py     ← Windows GUI，重用同一套計數邏輯
```

### Word 的計數規則是量出來的

Microsoft 沒有公開 `ComputeStatistics()` 的規則，網路上的說明也大多含糊或彼此矛盾。這個工具的規則全部來自對 Word 14.0（Office 2010）的直接量測：用 COM 開啟 Word，寫一批每份只隔離一個變數的測試檔（例如單一符號夾在兩個字母中間），讀 Word 回傳的數字反推規則。幾條不直覺的結果：

- **算字元但不算字、而且會斷開字串的符號只有三個**：en dash（`–`）、em dash（`—`）、項目符號（`•`）。長得幾乎一樣的中點 `·`、水平線 `─`、實心圓 `●` 都只是普通的字串成員，用 Unicode 類別去推會全部推錯。
- **歧義寬度字元**（例如 `·`、`“”`、`①`、`Ⅰ`）算中文還是英文，取決於它所在的 `<w:r>` 有沒有 `w:rFonts w:hint="eastAsia"`，同一個字元在不同 run 裡可能算法不同。只看那個 run 自己的屬性，段落標記與 docDefaults 的 hint 都不繼承。
- **零寬字元完全隱形**：`U+200B`、`U+200C`、`U+200D`、`U+FEFF` 不算字元、不算字，也不斷開字串。從別處複製貼上的文字常夾帶這些字元。長得很像的軟連字號 `U+00AD`、`U+200E`／`U+200F`、`U+2060` 則照算成普通字元。
- **只有空白的段落不算一段**：劇本常用一整段全形空格當視覺留白，判定條件是「扣掉空白之後還有字元」。
- **自製測試檔的相容模式要跟真實檔案一致**：沒有 `settings.xml` 的測試檔會以 2007 相容模式開啟，有些規則（例如分頁符號算不算字）跟 2010 模式不同。

### 輸出編碼自己指定，不交給執行環境

CLI 會印出檔名，Windows 主控台預設的碼頁是 cp950（Big5），印不出 Big5 沒有的簡體字，程式會當場中止。這是簡轉繁專案的配套工具，簡體檔名是常態，所以程式進入點明確設定 `sys.stdout.reconfigure(encoding="utf-8", errors="replace")`，不依賴每台機器的環境設定。

### 手動換行與選擇性連字號：刻意不跟著 Word 算，改成標出來

- **手動換行**（Shift+Enter，Word 編輯標記顯示成 ↵，XML 是不帶 type 的 `<w:br/>` 或 `<w:cr/>`）：Word 算成 1 個空白字元，只進「含空白」，而且會斷字。分頁與分欄符號 Word 不算。
- **選擇性連字號**（Ctrl+-，顯示成 ¬，XML 是 `<w:softHyphen/>`）：Word 完全不算，也不斷字。直接打在文字裡的 U+00AD 字元則會算，兩者不同。

**決定：計算不跟著 Word，改成標出來。** 在劇本裡，這兩種標記都是排版疏失：段落一律該用 Enter，選擇性連字號平常肉眼看不到。該修的是文件，不是讓字數遷就它。所以 GUI 逐一列出每一處的檔案、類型、第幾段、前後文，讓使用者回 Word 修掉。偵測邏輯是獨立的 `find_hidden_marks()`，不碰計算函式。代價是含這兩種標記的檔案，數字會跟 Word 差那幾個字元，這是刻意的。

如果之後要用在「Shift+Enter／Ctrl+- 是刻意使用」的文件上，就照 Word 的算法調整 `_paragraph_segments()`（換行算 1 個空白、選擇性連字號不算），標出功能保留成選項。

### GUI 的設計

- 全部用系統預設字體，不指定字體家族；「總計」那一列的粗體是用 `tkinter.font` 取當下預設字型再加 `bold`，不另外指定字體名稱。
- 會影響正確性的邏輯，例如產生報價文字（`build_quote_text`）、解析單價（`parse_rate`），都寫成不依賴 Tk 元件的模組層級純函式，可以不開視窗直接測試。

### 檔案結構

```
docx_wordcount.py          核心計數引擎（zipfile + xml.etree，零依賴），也是 CLI 入口
verify_against_word.ps1    透過 COM 開啟 Word，逐檔跟 Python 的結果比對
gui/
  wordcount_gui.py          tkinter GUI，import docx_wordcount 重用同一套計數邏輯
  dist/                     PyInstaller 打包輸出（不進版控）
```

### 已知限制

- **東亞字元的 Unicode 區段大多是推論的**：逐字元實測過的只有 CJK 統一表意、常見 CJK 標點、平假名、片假名、諺文音節、全形區與半寬區的代表字元；其餘同類區段（注音、康熙部首、CJK 相容字等）是「同區段應該同類」的推論。
- **編號格式只驗證過兩種**：真實檔案只出現過 `decimal` 與 `bullet`，中文數字、羅馬數字、圈碼數字等沒有跟 Word 對照過；`lvlRestart` 沒有實作，多層清單的重新編號時機可能跟 Word 不同。
- **`--include-deleted`（追蹤修訂）沒有跟 Word 對照過。**
- **`--include-notes`／`--include-boxes` 只對照過一份合成測試檔。**
- 隱藏文字只認直接格式的 `<w:vanish/>`，不解析樣式繼承來的隱藏。
- 只支援 `.docx`／`.dotx` 這類 OOXML，不支援舊的 `.doc`。
- **含手動換行或選擇性連字號的檔案，數字會跟 Word 不同（刻意的）**：每個手動換行讓「含空白」少 1；每個選擇性連字號讓字元多 1，落在中文格式文字裡時字數、中文字元也各多 1。

---

# 架設 SOP / Setup Guide

## Part A. 命令列版

只用標準函式庫，不需要 `pip install` 任何套件。

單檔、整個資料夾：

```bash
python docx_wordcount.py "劇本.docx"
```

```bash
python docx_wordcount.py -r "D:\劇本"
```

貼進試算表（`--tsv` 印完整路徑，同名檔案也分得出來）：

```bash
python docx_wordcount.py --tsv -r "D:\劇本"
```

對齊 Word 對話框「包含文字方塊、註腳及章節附註」那個勾選項：

```bash
python docx_wordcount.py --include-notes --include-boxes a.docx
```

> PowerShell 與 cmd 不會替外部程式展開萬用字元，`*.docx` 會原樣傳進來。要指定一批檔案就直接給資料夾，或自己展開：`python docx_wordcount.py (Get-ChildItem *.docx).FullName`

## Part B. GUI 版

### 1. 直接用原始碼跑

```bash
cd gui
python wordcount_gui.py
```

需要 `tkinter`（Windows 版 Python 的官方安裝檔預設就有）。

### 2. 打包成單一 exe

```bash
pip install pyinstaller
cd gui
python -m PyInstaller --onefile --windowed --clean --name ScriptWordCount --paths .. wordcount_gui.py
```

輸出在 `gui/dist/ScriptWordCount.exe`，單一檔案、不需安裝、不需網路，可以直接複製到別台機器使用。`build/`、`dist/`、`*.spec` 不進版控。

### 3. 畫面

選資料夾（算第一層的所有 `.docx`，不進子資料夾）或單一檔案之後，下方由上到下三個區塊，中間的分隔線可以拖曳：

1. **字數表格**：每個檔案的字數、字元（不計／含空白）、中文字元、段落，最後一列是總計。可選取多列按 Ctrl+C 複製。
2. **手動換行／選擇性連字號**：每一處的檔案、類型、第幾段、前後文。前後文裡 ↵ 是手動換行、¬ 是選擇性連字號、¶ 表示在段落結尾；可以複製前後文到 Word 用 Ctrl+F 定位。要一次找出所有選擇性連字號，用 Word 的「尋找及取代 → 更多 → 指定方式 → 選擇性連字號」（`^-`）。
3. **報價文字**：依每個檔案的「字元（含空白）」產生，改了單價會即時重算。

## Part C. 跟 Word 交叉驗證

改動 `docx_wordcount.py` 的計數邏輯之後，一定要跑：

```powershell
powershell -ExecutionPolicy Bypass -File verify_against_word.ps1 -Path "D:\劇本"
```

它透過 COM 開啟每個檔案、讀 Word 自己的 `ComputeStatistics()`，逐項比對五個統計數字。需要本機裝有 Microsoft Word。驗證用的檔案要是真正會處理的語料（劇本文本）：隨手找的履歷、樂譜不會出現零寬字元、空白段落這類劇本才有的內容。這支腳本每檔要幾秒，比 Python 版慢很多。

## Part D. 需求總覽

| 項目 | 需求 | 用途 |
|---|---|---|
| Python | 3.x | 執行 `docx_wordcount.py`、GUI 版 |
| Microsoft Word | 任一版本 | 只有 `verify_against_word.ps1` 交叉驗證需要 |
| PyInstaller | 任一版本 | 只有打包 GUI 版需要 |

---

# English

## docx-wordcount — .docx Word Count Tool

Counts words, characters and paragraphs in `.docx` files with the same numbers as Microsoft Word's "Review → Word Count" dialog (the one deliberate exception is manual line breaks and optional hyphens, which the tool lists instead; see [Known Limitations](#known-limitations)), without opening Word. There is a zero-dependency command-line version and a single-`.exe` Windows GUI that needs no installation or network. This document has two independent parts:

- **[Project Report](#project-report)**: why the count is reimplemented, and which of Word's counting rules are counter-intuitive.
- **[Setup Guide](#setup-guide)**: running the command-line version, building the GUI, and cross-checking against Word.

The two parts are deliberately separate; the report is background, the guide is the manual.

---

## Project Report

### What This Is

Murder-mystery scripts are often quoted by length, so the word counts of several files are needed at once. Opening each in Word is slow; asking an LLM to read a file and estimate is always an estimate and never matches Word. This tool implements Word's counting rules in a zero-dependency Python script, about 0.02 seconds per file, matching Word; if a document contains manual line breaks or optional hyphens — two layout marks that are hard to see — it lists each one so the user can fix the document.

### System Architecture

This repo sits under the `zh-cn-to-tw` meta-repo but is unrelated to that product; it is only managed alongside it:

```
zh-cn-to-tw/                     ← meta-repo, local development entry point, not deployed
├── zh-cn-to-tw-backend/         ← the product's backend API (unrelated to this repo)
├── zh-cn-to-tw-web/             ← the product's frontend (unrelated)
├── zh-cn-to-tw-mac/             ← the product's macOS shell (unrelated)
├── zh-cn-to-tw-ocr-service/     ← the product's local OCR service (unrelated)
├── zh-cn-to-tw-windows/         ← the product's Windows shell (unrelated)
└── docx-wordcount/              ← this repo, a standalone tool
    ├── docx_wordcount.py        ← core counting engine, zero dependencies
    ├── verify_against_word.ps1  ← cross-checks against Word's own numbers via COM
    └── gui/wordcount_gui.py     ← Windows GUI, reusing the same counting logic
```

### Word's Counting Rules Were Measured

Microsoft does not publish the rules behind `ComputeStatistics()`, and descriptions online are vague or contradictory. Every rule here comes from measuring Word 14.0 (Office 2010) directly: opening Word over COM, writing test files that each isolate one variable (e.g. a single symbol between two letters), and inferring the rules from the numbers Word returns. Some counter-intuitive results:

- **Only three symbols count as a character but not a word and also break a run**: en dash (`–`), em dash (`—`) and bullet (`•`). Near-identical characters such as the middle dot `·`, box-drawing line `─` and black circle `●` are ordinary run members; inferring from Unicode categories gets all of them wrong.
- **Ambiguous-width characters** (e.g. `·`, `“”`, `①`, `Ⅰ`) count as Chinese or English depending on whether their `<w:r>` has `w:rFonts w:hint="eastAsia"`, so the same character can count differently in different runs. Only the run's own properties matter; hints on the paragraph mark or in docDefaults are not inherited.
- **Zero-width characters are completely invisible**: `U+200B`, `U+200C`, `U+200D` and `U+FEFF` count as neither characters nor words and do not break a run. Text copied from elsewhere often carries them. The look-alike soft hyphen `U+00AD`, `U+200E` / `U+200F` and `U+2060` count as ordinary characters.
- **Paragraphs containing only whitespace do not count**: scripts often use a paragraph of full-width spaces as visual spacing; the rule is "characters remain after removing whitespace".
- **Hand-made test files must use the same compatibility mode as real files**: a test file without `settings.xml` opens in 2007 compatibility mode, where some rules (e.g. whether a page break counts as a word) differ from 2010 mode.

### Output Encoding Is Set Explicitly, Not Left to the Environment

The CLI prints file names, and the Windows console's default code page is cp950 (Big5), which cannot print Simplified characters missing from Big5 and stops the program. This is a companion tool for a Simplified-to-Traditional project, where Simplified file names are normal, so the entry point explicitly sets `sys.stdout.reconfigure(encoding="utf-8", errors="replace")` rather than depending on each machine's settings.

### Manual Line Breaks and Optional Hyphens: Deliberately Not Counted Word's Way, Listed Instead

- **Manual line break** (Shift+Enter, shown as ↵ with formatting marks, XML `<w:br/>` or `<w:cr/>` without a type): Word counts it as 1 whitespace character, only in "with spaces", and it breaks words. Page and column breaks are not counted.
- **Optional hyphen** (Ctrl+-, shown as ¬, XML `<w:softHyphen/>`): Word does not count it at all, and it does not break words. A U+00AD character typed directly into the text does count; the two are different.

**Decision: don't follow Word here; list them instead.** In scripts both marks are layout mistakes: paragraphs should always use Enter, and optional hyphens are normally invisible. The document should be fixed, not the count bent to it. So the GUI lists each occurrence with file, type, paragraph number and context, for the user to fix in Word. Detection is a separate `find_hidden_marks()` that does not touch the counting functions. The cost is that files containing these marks differ from Word by those few characters — deliberately.

If the tool is ever used on documents where Shift+Enter / Ctrl+- are intentional, adjust `_paragraph_segments()` to Word's rules (a line break counts as 1 whitespace, an optional hyphen not at all) and keep the listing as an option.

### GUI Design

- Everything uses the system default font with no font family specified; the bold "total" row takes the current default font from `tkinter.font` and adds `bold`, never naming another font.
- Logic that affects correctness, such as building the quote text (`build_quote_text`) and parsing the rate (`parse_rate`), is written as module-level pure functions independent of Tk widgets, testable without opening a window.

### File Layout

```
docx_wordcount.py          core counting engine (zipfile + xml.etree, zero dependencies), also the CLI entry point
verify_against_word.ps1    opens Word over COM and compares each file with the Python result
gui/
  wordcount_gui.py          tkinter GUI, imports docx_wordcount to reuse the same counting logic
  dist/                     PyInstaller output (not under version control)
```

### Known Limitations

- **Most East Asian Unicode ranges are inferred**: only representative characters of CJK Unified Ideographs, common CJK punctuation, Hiragana, Katakana, Hangul syllables, and the full-width and half-width forms were measured one by one; other ranges of the same kind (Bopomofo, Kangxi radicals, CJK compatibility ideographs, etc.) are inferred as "same range, same class".
- **Only two numbering formats are verified**: real files have only contained `decimal` and `bullet`; Chinese numerals, Roman numerals, circled numbers and so on have never been compared with Word, and `lvlRestart` is not implemented, so multi-level list renumbering may differ from Word.
- **`--include-deleted` (tracked changes) has never been compared with Word.**
- **`--include-notes` / `--include-boxes` have been compared on one synthetic test file only.**
- Hidden text is recognised only as direct `<w:vanish/>` formatting, not hidden-ness inherited from styles.
- Only OOXML such as `.docx` / `.dotx` is supported, not the old `.doc`.
- **Files with manual line breaks or optional hyphens differ from Word (deliberately)**: each manual line break makes "with spaces" 1 lower; each optional hyphen makes characters 1 higher, and inside Chinese-formatted text also words and Chinese characters 1 higher each.

---

# Setup Guide

## Part A. Command-Line Version

Uses only the standard library; nothing to `pip install`.

A single file, or a whole folder:

```bash
python docx_wordcount.py "劇本.docx"
```

```bash
python docx_wordcount.py -r "D:\劇本"
```

Paste-ready for a spreadsheet (`--tsv` prints full paths, so same-named files stay distinct):

```bash
python docx_wordcount.py --tsv -r "D:\劇本"
```

Match Word's dialog checkbox "include text boxes, footnotes and endnotes":

```bash
python docx_wordcount.py --include-notes --include-boxes a.docx
```

> PowerShell and cmd do not expand wildcards for external programs, so `*.docx` is passed through literally. To give a batch of files, pass the folder, or expand it yourself: `python docx_wordcount.py (Get-ChildItem *.docx).FullName`

## Part B. GUI Version

### 1. Run from Source

```bash
cd gui
python wordcount_gui.py
```

Needs `tkinter` (included by default in the official Windows Python installer).

### 2. Build a Single exe

```bash
pip install pyinstaller
cd gui
python -m PyInstaller --onefile --windowed --clean --name ScriptWordCount --paths .. wordcount_gui.py
```

The output is `gui/dist/ScriptWordCount.exe`: a single file, no installation or network needed, ready to copy to another machine. `build/`, `dist/` and `*.spec` are not under version control.

### 3. The Screen

After choosing a folder (counts every `.docx` at the top level, not subfolders) or a single file, three sections appear from top to bottom, with draggable dividers:

1. **Word-count table**: each file's words, characters (without / with spaces), Chinese characters and paragraphs, with a total row at the end. Select rows and press Ctrl+C to copy.
2. **Manual line breaks / optional hyphens**: each occurrence's file, type, paragraph number and context. In the context ↵ is a manual line break, ¬ an optional hyphen, ¶ marks a paragraph end; copy the context into Word's Ctrl+F to find it. To find all optional hyphens at once, use Word's "Find and Replace → More → Special → Optional Hyphen" (`^-`).
3. **Quote text**: generated from each file's "characters (with spaces)", recalculated as soon as the rate changes.

## Part C. Cross-Checking Against Word

After changing the counting logic in `docx_wordcount.py`, always run:

```powershell
powershell -ExecutionPolicy Bypass -File verify_against_word.ps1 -Path "D:\劇本"
```

It opens each file over COM, reads Word's own `ComputeStatistics()`, and compares all five statistics. Microsoft Word must be installed locally. The files used must be the material actually processed (script texts): a random résumé or score will not contain zero-width characters or whitespace-only paragraphs the way scripts do. The script takes several seconds per file, much slower than the Python version.

## Part D. Requirements

| Item | Requirement | Purpose |
|---|---|---|
| Python | 3.x | running `docx_wordcount.py` and the GUI |
| Microsoft Word | any version | only for cross-checking with `verify_against_word.ps1` |
| PyInstaller | any version | only for building the GUI exe |
