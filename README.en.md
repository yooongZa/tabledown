# Tabledown

<img src="assets/generated/tablemark_app_1024.png" width="80" alt="Tabledown icon">

**Select a range in Excel and choose Copy Markdown in Tabledown.** Paste it into a chat or note with rows and columns intact. Tables copied from Google Sheets or the web convert automatically.

In desktop Excel, copy formulas, results and directly referenced cell values from other sheets in the same workbook together as XML. Tabledown runs in the macOS menu bar or Windows system tray.

[한국어](README.md) · English

[Install the Excel analysis skill for Codex](#codex-excel)

## Download

| Platform | Store | Direct download |
| --- | --- | --- |
| macOS 12 or later · Apple Silicon | [Mac App Store](https://apps.apple.com/app/id6768205551) | [DMG](https://github.com/yooongZa/tabledown/releases/latest/download/Tabledown.dmg) |
| Windows 10/11 · x64 | [Microsoft Store](https://apps.microsoft.com/detail/9NGS4C0N2Z6L) | [Windows ZIP](https://github.com/yooongZa/tabledown/releases/tag/windows-v0.3.7) |

On Mac, open the DMG and drag the app into Applications. The download is signed with Developer ID and notarized by Apple.
On Windows, extract the ZIP and run `Tabledown-Windows.exe`. No Python installation is needed. For the optional self-signed MSIX, see the [Windows guide](windows/README.md).

## Copying tables

Starting with macOS 0.6.7 and Windows 0.3.7, use the command that fits your destination.

| Task | How to copy |
| --- | --- |
| Keep formulas when moving cells in Excel | Copy or cut as usual. Tabledown leaves recognized Excel clipboard data untouched. |
| Send Excel values to notes or AI | Select a range, choose **Copy Markdown** from the menu bar or tray, then paste. No prior copy is needed. This works even with automatic conversion off. |
| Send Google Sheets or web tables as Markdown | Copy the table, wait briefly, then paste. If the destination prefers HTML, use Paste as Plain Text. |
| Paste Markdown into Excel | Copy the Markdown source, wait briefly for conversion, then paste into the first cell. |

**Earlier versions.** On macOS 0.6.6 and Windows 0.3.6, automatic conversion can cancel Excel copy or cut operations or turn formulas into fixed values. Turn off **Use Tabledown** before moving cells, then copy again from the original selection.

**Returning a table from Obsidian to Excel on Windows.** If a line break creates an extra row, turn on automatic conversion and paste the Markdown source into a blank Notepad document. Copy the table from Notepad, wait briefly, then paste into Excel.

## Share Excel tables with AI

In the Excel desktop app, select **one rectangular range including headings and item names**, then choose an XML copy command. You do not need to copy first. Paste the complete XML into your preferred AI yourself.

For example, if a formula on the Summary sheet directly references `Sales!B2`, the formula XML includes the value of that cell. Review the referenced values before pasting them into a chat.

| Export | Included information | Mac | Windows |
| --- | --- | --- | --- |
| General XML | Displayed values, blanks, merge structure, and source | `⌘⌃X` | `Ctrl+Alt+X` |
| Formula XML | Current values, formulas, direct reference values, and calculation state | `⌃,` (Control + comma) | `Ctrl+Alt+E` |

On Mac, **Copy as XML with Formulas** puts repeated references in a shared list. Windows offers separate **Copy cell values, formulas, and references as XML** and **Copy compact XML for AI** commands.

XML exports support up to **10,000 selected cells**, **5,000,000 cell-value characters**, and **10 MB of output**. Formula XML reads Excel’s current values without recalculating. Use general XML for displayed formatting and merge structure. Unsupported or unreadable references are marked as partial.

<a id="codex-excel"></a>

### Install the Excel analysis skill for Codex

Send this message to Codex once. Setup requires Python 3.10 or later and creates a virtual environment inside the skill folder. You can use the skill without the desktop app or an Agensi account.

```text
Use $skill-installer to install https://github.com/yooongZa/tabledown/tree/main/skills/analyze-xlsx-spreadsheet-data-and-formulas-with-tabledown and run scripts/setup.py in the installed folder with Python 3.10 or later.
```

For an existing installation, check your version first.

- Version 1.3.0 uses the same folder. Ask Codex to compare the installed files with version 1.3.1 at the URL above and update `SKILL.md` and `scripts/export.py` while preserving local edits and `.venv`.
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

For XML, supply exports of the result and its intermediate formulas from the same workbook. A referenced value alone cannot reveal its original formula. Conflicting snapshots are rejected. The skill is separate from the desktop installation.

## Settings

- **Conversion on/off:** `⌘⌃T` on Mac or `Ctrl+Alt+T` on Windows. A slash across the icon means conversion is off.
- **Fill group and category blanks:** Off by default. Automatic Markdown fills merged column-group headings and left category columns; general XML fills left category columns. Original Excel cells, original HTML, and formula XML are unchanged.
- **Language and startup:** Choose Korean or English and Open at Login. Windows startup support requires an installed MSIX package.

<details>
<summary>How blank filling chooses cells</summary>

Category columns are inferred as those before the first body column with no blanks, starting from the left. Automatic Markdown fills column-group headings horizontally and category columns vertically. General XML fills category blanks from above, then fills remaining blanks from the left. Body blanks in that first complete column and columns to its right are preserved. General XML records the original A1 addresses of filled cells.

</details>

## Troubleshooting

- **The original table pastes before conversion:** Check that Tabledown is enabled, then wait briefly after copying before pasting.
- **XML copying fails:** Select one rectangular Excel range. On Mac, allow Tabledown to access Excel in Automation settings when prompted. Basic table conversion needs no Accessibility or Input Monitoring permission.
- **A large table takes too long or shows `###`:** Split the selection or widen the Excel columns. Large selections on Mac can take tens of seconds.

Markdown cannot represent colors, fonts, or merged-cell shapes. XML copying requires desktop Excel; Google Sheets and LibreOffice are not supported for these commands.

Use **Open logs for bug report** in the menu to inspect diagnostics. [Report an issue](https://github.com/yooongZa/tabledown/issues) · [Changelog and verification records](CHANGELOG.md)

## Privacy Policy

All conversion happens on your device. Tabledown does not collect, sell, or share personal data. It has no account, ads, usage tracking, or external-server transmission.

Automatic conversion reads the current clipboard and writes results to the same clipboard. XML commands and the Copy Markdown command read the selected Excel cells. **Formula copying can also include direct A1 reference values outside the selection or on other sheets in the same workbook.** It does not open external workbooks or follow references recursively.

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
