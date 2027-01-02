# Tabledown

<img src="assets/generated/tablemark_app_1024.png" width="80" alt="Tabledown icon">

**On Mac 0.6.9, copy an Excel table with ⌘C to convert it to Markdown automatically.** When the checkmark appears in the menu bar, press ⌘V in Obsidian or an AI chat. No Obsidian plugin is required.

**If you plan to paste back into Excel on Mac 0.6.9, turn off Use Tabledown (`⌘⌃T`) before copying or cutting.** After conversion, Excel may paste values in place of formulas, drop leading zeros from codes, or cancel a cut.

On Mac 0.6.7, Mac 0.6.8 and Windows 0.3.9, select a range in Excel and choose **Copy Markdown** to send a table to a note. Both platforms can automatically convert tables from Google Sheets and the web.

**To check a total** on Mac 0.6.8, Mac 0.6.9 or Windows 0.3.9, select its cell in desktop Excel and choose **Copy formulas and inputs as XML**. Tabledown follows formulas up to five levels across sheets in the same workbook. Review the result before sharing it. It can include data from hidden sheets and cells outside your selection.

[한국어](README.md) · English · [Website](https://tabledown.lazinessisthemotherof.dev/en/) · [Excel guide](https://tabledown.lazinessisthemotherof.dev/en/guides/excel-table-to-markdown/) · [Install the Excel analysis skill for Codex](#codex-excel)

## Download

The DMG link points to the [latest public release on GitHub](https://github.com/yooongZa/tabledown/releases/latest). Store and GitHub versions can differ. For automatic conversion from Excel, check that you have Mac **0.6.9**. [Windows 0.3.9](https://github.com/yooongZa/tabledown/releases/tag/windows-v0.3.9) leaves Excel’s copy and cut operations intact.

| Platform | Store | Direct download |
| --- | --- | --- |
| macOS 15 or later · Apple Silicon | [Mac App Store](https://apps.apple.com/app/id6768205551) | [DMG](https://github.com/yooongZa/tabledown/releases/latest/download/Tabledown.dmg) |
| Windows 10/11 · x64 | [Microsoft Store](https://apps.microsoft.com/detail/9NGS4C0N2Z6L) | [Windows ZIP](https://github.com/yooongZa/tabledown/releases/download/windows-v0.3.9/Tabledown-Windows-portable-0.3.9.zip) |

For macOS 12–14, download [Mac 0.6.7](https://github.com/yooongZa/tabledown/releases/tag/v0.6.7). On macOS 15 or later, you can choose [Mac 0.6.8](https://github.com/yooongZa/tabledown/releases/tag/v0.6.8) to keep Excel excluded from automatic conversion.

On Mac, open the DMG and drag the app into Applications. See the [changelog](CHANGELOG.md) for signing, notarization and release status by version.

On Windows, quit any running copy of Tabledown, extract the ZIP and run `Tabledown-Windows.exe`. The portable ZIP requires no Python installation or certificate. Windows may show an unknown publisher warning because the executable has no commercial code signature. For the optional self-signed MSIX, see the [Windows guide](windows/README.md).

## Copying tables

For automatic conversion on Mac, wait for the **checkmark** in the menu bar. When copying Markdown or XML via a menu or shortcut, wait for **Copied** before pasting. Pasting earlier may insert the previous clipboard contents.

| Task | How to copy |
| --- | --- |
| Convert an Excel table automatically (Mac 0.6.9) | Turn on **Use Tabledown** and copy a table with at least two rows and two columns. Paste when the checkmark appears. |
| Copy or cut within Excel (Mac 0.6.9) | Turn off conversion with `⌘⌃T`. Once the icon shows a slash, copy or cut from the original range. If conversion already ran, copy again. Use the same shortcut to resume conversion after pasting into Excel. |
| Copy or cut within Excel (Mac 0.6.7, Mac 0.6.8, Windows 0.3.9) | Copy or cut as usual. Tabledown leaves recognized Excel clipboard data untouched. |
| Copy Excel values as Markdown from the menu | Select a range and choose **Copy Markdown** from the menu bar or tray. No prior copy is needed. This works even with automatic conversion off. |
| Send Google Sheets or web tables as Markdown | Copy the table, wait briefly, then paste. If the destination prefers HTML, use Paste as Plain Text. |
| Paste Markdown into Excel | Copy the Markdown source, wait briefly for conversion, then paste into the first cell. |

**Earlier versions.** On macOS 0.6.6 and Windows 0.3.6, automatic conversion can cancel Excel copy or cut operations or turn formulas into fixed values. Turn off **Use Tabledown** before moving cells, then copy again from the original selection.

**Returning a table from Obsidian to Excel on Windows.** If a line break creates an extra row, turn on automatic conversion and paste the Markdown source into a blank Notepad document. Copy the table from Notepad, wait briefly, then paste into Excel.

## Share Excel tables with AI

In the Excel desktop app, select **one rectangular range including headings and item names**, then use an XML menu command or shortcut. This works with automatic conversion off and requires no prior copy. Paste the complete XML into your preferred AI yourself.

For example, if a formula on the Summary sheet directly references `Sales!B2`, the formula XML includes the value of that cell. Review the referenced values before pasting them into a chat.

| Export | Included information | Mac | Windows |
| --- | --- | --- | --- |
| General XML | Displayed values, blanks, merge structure, and source | `⌘⌃X` | `Ctrl+Alt+X` |
| Formula XML | Current values, formulas, references, calculation state and inputs | `⌃,` (Control + comma) | `Ctrl+Alt+E` |

On Mac 0.6.8, Mac 0.6.9 and Windows 0.3.9, **Copy formulas and inputs as XML** traces up to five levels in the same workbook. On Mac 0.6.7, **Copy as XML with Formulas** includes only direct references. Review the XML before sharing. It can include values, formulas and headings outside the selection, even on hidden sheets.

XML exports support up to **10,000 selected cells**, **5,000,000 cell-value characters**, and **10 MB of output**. Formula XML reads Excel’s current values without recalculating. Use general XML for displayed formatting and merge structure. Unsupported or unreadable references are marked as partial.

<a id="codex-excel"></a>

### Install the Excel analysis skill for Codex

Send this message to Codex once. Setup requires Python 3.10 or later and creates a virtual environment inside the skill folder. You can use the skill without the desktop app or an Agensi account.

```text
Use $skill-installer to install https://github.com/yooongZa/tabledown/tree/main/skills/analyze-xlsx-spreadsheet-data-and-formulas-with-tabledown and run scripts/setup.py in the installed folder with Python 3.10 or later.
```

For an existing installation, check your version first.

- Versions 1.3.0 and 1.3.1 use the same folder. Ask Codex to compare the installed files with version 1.3.2 at the URL above and update `SKILL.md` and `scripts/export.py` while preserving local edits and `.venv`.
- For version 1.2.0, install the new skill from the URL above. The previous skill remains installed as `tabledown-excel-analysis`. To keep only the new skill active, verify the installation and disable the previous skill in Codex.

In a new conversation, attach an `.xlsx` or `.xlsm` file and ask a question.

- Which product had the biggest increase in sales since last year? How was this year's total calculated?
- Which branches are below their safety stock? How many units should we send to each branch and in total?
- What formula adds up the design team's hours? Did the workbook save the result?

When Codex selects the skill, it checks sheet names and headers, chooses the relevant cells and cites the ranges it used. It reads values as Markdown and checks formulas and saved results in XML.

Codex may choose another tool. To request this skill explicitly, start your question with `$analyze-xlsx-spreadsheet-data-and-formulas-with-tabledown`. Agents connected to Agensi can also load [Tabledown Export for free](https://www.agensi.io/skills/tabledown-excel-to-markdown-and-formula-xml).

If Codex CLI often picks a different tool, start a session with `codex -c features.omit_skill_descriptions=false`. [By default](https://developers.openai.com/codex/skills/#skill-descriptions-in-codex-cli), the initial skill list shows names and paths. This option also includes descriptions for the other skills in that session. Selection can still vary.

For a direct export, try “Convert Sales!A1:D5 in orders.xlsx to Markdown and export the formula in D5 as XML.” For Google Sheets, paste the rows or supply a CSV or TSV export.

Pasted tab-separated text keeps literal quotes and row breaks. If a quoted field spans several lines, tell the agent to treat those lines as one cell. In exported Markdown, `&#32;` preserves spaces that a table parser might trim.

The script opens the file in the agent's Python environment. Selected ranges include hidden cells. XML includes the filename and formula text. Saved results can be missing or stale. The script never recalculates. See the [skill instructions](skills/analyze-xlsx-spreadsheet-data-and-formulas-with-tabledown/SKILL.md) for commands and requirements.

### Tracing calculations across sheets

Give the separate [Codex skill](skills/tabledown-formula-trace/SKILL.md) a saved `.xlsx` or `.xlsm` workbook. Ask it to explain how a total was calculated, or which cells might change if a particular rate changes.

To review a pasted range, ask “Check Sales!D2:D7 for missing formulas or references to the wrong row.” The skill flags cells that differ from the pattern on both sides. You can also request an offline HTML report and click through the formulas and their inputs.

You can supply formula XML from the same workbook. If a path stops at a value, export that cell’s formula as well. The skill rejects conflicting snapshots. Install the skill separately from the app.

### Copying a calculation as XML

Mac 0.6.8, Mac 0.6.9 and Windows 0.3.9 have three copy commands. Choose Copy Markdown, Copy as XML, or Copy formulas and inputs as XML. The last command includes direct references and the formulas behind them.

1. Once Excel finishes calculating, select the cell or range containing the result formula. Tabledown traces the inputs once, so wait until the copy finishes before editing the workbook.
2. Choose Copy formulas and inputs as XML in the Mac menu bar or Windows system tray. With Excel in front, press `⌃,` on Mac or `Ctrl+Alt+E` on Windows for the same result.
3. On Mac and Windows, wait for **Copied**. You can switch to the destination app without dismissing the confirmation. Pasting too early can insert the previous clipboard contents. If the app reports missing values, check the affected range.
4. Paste into a text editor or AI chat box. Review the formulas and inputs in the `계산흐름` section at the end of the XML.

Tabledown follows up to five levels and 200 cells including your starting formulas. It records the source addresses of inferred periods, categories and units. If months differ, it flags both cells for review.

Windows 0.3.9 exports compact XML with a shared reference list and a `계산흐름` section when you press `Ctrl+Alt+E`. Check compatibility if your software expects the per-cell XML format.

When amounts and percentages appear together, the XML records the percentage format alongside the original number. A cell showing 25% is exported as `값="0.25" 표시단위="%"`.

Ask `$tabledown-formula-trace` to explain the July budget for a sales channel, down to the quantity and unit price. Supply the workbook or the copied XML. For larger XLSX and XLSM files the skill reads the relevant sheets. XLSB requires [optional setup](skills/tabledown-formula-trace/SKILL.md). Check the freshness of saved results in Excel.

To trace the same selection as in the app, ask the skill to trace the formulas in `Report!B2:D7`. It uses `--selection 'Report!B2:D7' --xml` to start from the formulas in that range and include the values they reference.

## Settings

- **Conversion on/off** — `⌘⌃T` on Mac or `Ctrl+Alt+T` on Windows. A slash across the icon means conversion is off. Conversion turns on each time you launch the app.
- **Fill group and category blanks:** Off by default. Automatic Markdown fills merged column-group headings and left category columns; general XML fills left category columns. Original Excel cells, original HTML, and formula XML are unchanged.
- **Language and startup:** Choose Korean or English and Open at Login. Windows startup support requires an installed MSIX package.

<details>
<summary>How blank filling chooses cells</summary>

Category columns are inferred as those before the first body column with no blanks, starting from the left. Automatic Markdown fills column-group headings horizontally and category columns vertically. General XML fills category blanks from above, then fills remaining blanks from the left. Body blanks in that first complete column and columns to its right are preserved. General XML records the original A1 addresses of filled cells.

</details>

## Troubleshooting

- **An empty table appears above the data in Obsidian** — On Mac 0.6.9, pasting too early may give Obsidian the original Excel HTML. Undo the paste, wait for the checkmark, then paste again. If no checkmark appears, select the range in Excel and choose **Copy Markdown**.
- **XML copying fails:** Select one rectangular Excel range. On Mac, allow Tabledown to access Excel in Automation settings when prompted. Basic table conversion needs no Accessibility or Input Monitoring permission.
- **A large table takes too long or shows `###`:** Split the selection or widen the Excel columns. Large selections on Mac can take tens of seconds.

Markdown cannot represent colors, fonts, or merged-cell shapes. XML copying requires desktop Excel; Google Sheets and LibreOffice are not supported for these commands.

### Connecting to an open Excel workbook on Mac

If a menu command or shortcut cannot connect to Excel on Mac 0.6.8 or 0.6.9, approve the Excel reader once. No separate download or manual file placement is needed. Mac 0.6.7 does not have this option. Automatic conversion needs no connection setup.

1. If Excel is open and Tabledown can’t connect directly, click **Set Up Excel Connection…** in the alert. You can also open the same window from **Tabledown → Settings → Excel Connection…** in the menu bar.
2. Keep the suggested name and location and click **Approve and Save**. This saves one Excel reader AppleScript on your Mac. Use **View Script** to inspect the source first. If macOS requests access to Excel, review and allow it.
3. When **Excel connected** appears in the menu bar, select cells in Excel and copy with the usual commands or shortcuts.

To reconnect, check the saved reader and choose **Test and Connect**. If the file is not preselected, pick it from the list. Review any changes and select only a script you trust. **Use Direct Connection** clears the setting and leaves the file in place. [Reader compatibility](docs/development-reference.md#excel-reader)

Use **Open logs for bug report** in the menu to inspect diagnostics. [Report an issue](https://github.com/yooongZa/tabledown/issues) · [Changelog and verification records](CHANGELOG.md)

## Privacy Policy

All conversion happens on your device. Tabledown does not collect, sell, or share personal data. It has no account, ads, usage tracking, or external-server transmission.

The optional Excel reader on Mac runs with your privileges outside the app sandbox only when checking the connection or copying via a Tabledown menu or shortcut. The reader you save from Tabledown contains no workbook data. It can read values on other sheets but does not edit workbooks or transmit data. Tabledown stores the approved filename and SHA-256 digest locally. Review any custom script before using it.

Automatic conversion reads the current clipboard and writes results to the same clipboard. XML commands and Copy Markdown read the selected Excel cells. Formula XML also includes direct A1 reference values outside the selection or on other sheets. Both the formula menu command and its shortcut can include intermediate formulas, values and headings outside the selection, including hidden sheets. Review before sharing. Tabledown does not open external workbooks.

The separate skill's local tool reads the files you specify. Reports can contain cell values and formulas. Check what you share with an AI assistant.

Cell values and formulas are not written to diagnostic logs. The Mac log is stored locally at `~/Library/Logs/Tabledown.log` and can be deleted. [Windows privacy policy](windows/PRIVACY.md)

<details>
<summary>Developer guide</summary>

On Mac, use Python 3.10 or later and run these commands from the repository root.

```bash
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
.venv/bin/python run.py
```

The Mac app lives in `tablemark/`, shared conversion code in `tablemark/converter/`, and the Windows app in `windows/`.

[XML format](docs/xml-format-spec.md) · [Development, testing, and release guide](AGENTS.md) · [Mac build](scripts/build_release.sh) · [Windows development and builds](windows/README.md#개발)

</details>

[MIT License](LICENSE)
