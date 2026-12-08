---
title: "extCheck History"
author: "Jamal Mazrui"
---

# extCheck History

## 8 December 2026, late morning -- Sources typed as they are

- **Source paths reads the same way in every Homer launch app.** Separate several sources with semicolons, or put one to a line, and type each as it is: a path with spaces needs no quotes, though quotes still work. A list separated by spaces, as older versions saved it, still works when every word is a source. A folder means its files, @ and a file names a list of sources, one to a line, and Browse local source writes its picks separated by semicolons.

## 8 December 2026 -- Every default with one switch, and the version said at launch

- **Setup takes /defaults.** Run extCheck_setup.exe /defaults and it does what pressing Enter on every screen would: it installs, runs each finish-page box that is ticked by default, launches extCheck and logs the Results box. Add /verysilent to see no screens at all, or /nolaunch to install without starting extCheck.
- **extCheck says whether it is the latest version.** A few seconds after it opens, it says "F11 to elevate" when a newer release is on the web, and "Latest version" when it is the newest. Offline, it says nothing. The build now needs HomerDev 1.420.0, which has both.

## 28 November 2026 -- Front matter left open is named for what it is

- **A Markdown file whose front matter is never closed gets its own finding.** A file starting with --- and no closing --- or ... was told it had no front matter, and to add some, though the block was there. It now reports YamlFrontMatterUnclosed, an error under WCAG 2.4.2, which says to add the closing line, and the block's fields are no longer read as the document's title or language. From a pull request by accesswatch, for the GLOW Accessibility Toolkit; the rule is in the Homer kit's Markdown check, so every Homer app reports it.
- **This needs HomerDev 1.310.0.**

## 22 November 2026 -- Every box decided before the last page

- **The installer checks what is installed before its last page,** in alphabetical order, while the progress bar still shows, so each box already says Install, Update or Reinstall when the page appears.
- **This needs HomerDev 1.273.0.**

## 18 November 2026 -- Updates are called updates

- **The installer calls an update an update.** It looked for the version already installed under its AppId with a doubled brace, which Inno writes with one, so it never found it and said "Installed" on the welcome page and in the Results box for every update. It now asks the kit's homerPriorVersion, which finds it.
- **This needs HomerDev 1.261.0.**

## 18 November 2026 -- One set of dialog keys, names and words across Homer

- **Shift+F1 and Control+Slash work in every message, as in every Homer dialog.** extCheck's messages were Windows message boxes, which answer neither: the question that offers to make an output directory, its error, and the problems found in the sources. Each is now an Lbc dialog, through the kit's LbcMessage, so What This Does and Where Am I work there too, Yes is Alt+Y and No is Alt+N, and Control+Enter and Escape answer as everywhere.
- **The Hotkeys page uses the suite's names and layout,** as DbDo, EdSharp and FileDir do: By Command Name, By Key, In Tab Order, Text Box Keys and Why These Keys. F11 is Elevate Version, Shift+F1 is What This Does, and Control+Slash, Where Am I, is listed for the first time.
- **A checkbox is marked, not ticked or checked,** in the installer, the guides, the tutorials and every message, as across Homer.
- **The standard controls and switches say the kit's words.** Browse local source, Choose output directory, Use configuration and View output directory take the kit's sentence, as in every launch app, and -f, -u, -v, -d and -h have the same sentence in every app's help; help says "stop", never "exit". These were aligned on 12 November, but the change never reached the repository.
- **This needs HomerDev 1.259.0,** since kit 1.258.0's Say.cs lost a quotation mark and no C# app could build with it.

## 30 October 2026 -- fixes from an audit by another AI

- **Every report gets a name of its own.** When two documents shared a name, the second's report took a name that a third document could also want; a taken name now gets a number.
- **A report that cannot be written fails only its own document.** A locked or unwritable report ended the run, leaving the documents after it unchecked. It is now listed as that document's failure, and the run goes on.

## 24 October 2026

- **The build uses the newest Homer kit it finds,** logging each one: your HomerDev variable, C:\HomerDev and the folders above. The variable named an older installed kit, which stopped BatCon's build.
- **Its Markdown rules now live in the Homer kit,** as MarkdownCheck in Quality.cs, so every Homer app judges Markdown by the same rules extCheck reports. The rules are unchanged (HomerDev 1.92.0).
- **The build honours the HomerDev environment variable,** and accepts a kit only where HomerDev.cs is too.
- **Word, Excel and PowerPoint are marked as opened for checking, not converting,** so the kit's check no longer counts them as private conversion code.

## 23 October 2026 -- the Homer launch dialog

- **The dialog is the one every Homer launch app shows,** built by the Homer kit's LaunchDialog (kit 1.89.0). It is in rows called bands, read left to right: Source paths and Browse local source; Output directory and Choose output directory; Force replacements, Use configuration and View output directory; Default settings and Help; then OK and Cancel alone at the bottom right, as Microsoft's dialog guidance places them.
- **Insert+Tab names the Source paths box again, and the Output directory box is found again.** The kit put a band's label after the band, so the box had no name and Browse seemed to come first.
- **Control+Enter is OK and Escape is Cancel from any control, and F11 checks for a newer version from anywhere.** Help says so, and says where the logs are kept.
- **Logging is automatic.** The Log session checkbox and -l are gone; every run writes %LOCALAPPDATA%\extCheck\logs\extCheck-yyyyMMdd-HHmmss.log. The Guide button is gone too.
- **Every run ends with the Results box,** whose one OK button has the focus, so Enter, Space or Escape closes it; the output directory then opens if View output directory is checked, and extCheck closes.
- **Switches match the dialog:** a long switch is a control's label and a short one its Alt letter, written with /, - or --, in any case. New: -d, --default-settings; switches now work with /, in any case; -v is now View output directory, so the version is --version alone. The older names still work.
- **The progress window is the kit's,** LaunchProgress: "extCheck, <status>" in its title, a Status box with the focus, the percentage done and time left ("2 of 5 done, 40%, about 3 min left"), Cancel (Escape) to stop after the current file, and speech only while extCheck is the window in front.
- **Force replacements works as in every launch app:** unchecked, a source whose result is already there is skipped and kept, and the Results box says how many and how to replace them; checked, the work is done again and the old result kept until the new one is complete. Its tip is now the kit's standard one.
- **The build needs HomerDev 1.89.0 or later.**

## 14 October 2026 -- a stopped Office worker is proved stopped

- **If Office's worker is still running after Office is ended, the run ends,** with exit code 2 and the reason in the log, so nothing it writes late can reach the next document's results (from a second audit by another AI).

## 14 October 2026 -- reports say who checked, and charts are checked as they are

- **The report says extCheck made each check, and what it is modeled on.** The Source column said MSAC or AXE, which read as though Microsoft's Accessibility Checker or axe-core had run; every check is extCheck's own code. Source now always says extCheck, and a new Modeled On column names the checker a rule follows (from an audit by another AI).
- **Pie and doughnut charts are no longer asked for axes.** They have none, so asking for their axis titles failed, and since the change earlier today each such chart would have been reported twice as a place that could not be checked. Charts without axes are now skipped for that check.
- **An untitled chart axis is filed as what it is.** It was in the category "Missing table header"; it is now "Chart axis title". And the advice for an untitled chart says a title is only a start: the chart's figures or main point belong in text too (from an audit by another AI).
## 14 October 2026 -- a place it could not check is said, not guessed

- **When Office cannot report a detail, the report says so.** A rule asks Office about a document -- whether a chart has a title, whether a table's first row is a header -- and when Office could not answer, the rule took a default. For a chart's title or a table's header row that default reported a problem that might not be there; for a chart's axes, its type, a shape's text and a slide's timing it skipped the check without a word. So a report with no findings did not mean every check had run. Each of those places now writes a CouldNotInspect row, in the category "Not checked", naming what could not be read, the rule that needed it and Office's own error; it is not counted as an accessibility problem, and it is in the rule registry. The test in Office belongs to the next release check: a chart whose title cannot be read now gives CouldNotInspect where it gave ChartMissingTitle (from an audit by another AI).
## 14 October 2026 -- a report is whole or the last one stays

- **Reports are written whole or not at all.** Each report was written straight over the last one, so an interruption left half a report where a whole one had been. Reports, and the rule registry, are now written beside the old file and swapped in, through the kit's Homer.Util.writeTextSafely, so the file is always one whole report or the other (from an audit by another AI).
- **The developer guide names the kit's classes where they are,** in C:\HomerDev\exec\CSharp; it still named C:\HomerDev\CSharp, a folder the kit no longer has (from an audit by another AI).

## 14 October 2026 -- contents lists, and plainer guides

- **Every help page has a contents list.** The build ran Pandoc without --toc, so a long guide had no list of its sections. Pages are now built with one, and a page that lacks one is built again once to gain it.
- **The user guide reads at grade 8.6, down from 9.5,** with every fact kept, including the rule registry's sources and the note on 32-bit and 64-bit Office.

## 14 October 2026 -- the announcement in plainer words

- **Announce.md now reads at grade 7.4, down from 13.2,** inside the ninth-grade target for documents shared publicly. Long sentences were split and dense phrases put plainly; every fact, key and link is kept, and first-person passages keep their author's own words. The section about the companion tools reads the same in each announcement that carries it, with the tools' hotkeys in alphabetical order.

## 14 October 2026 -- the newest Pandoc for the help pages

- **The help pages are made by the newest Pandoc, not the first on the PATH.** The build took the first pandoc on the PATH, which was Pandoc 2.19 in C:\bin, while Pandoc 3.12.1 was installed in Program Files. It now asks the kit's newest.ps1, as the kit's app template has done since kit 1.56.0, and the log names every copy found and its version.

## 14 October 2026 -- an Office inspection with a deadline

- **A document Office cannot finish no longer holds the batch.** Each Word, Excel or PowerPoint inspection now runs on its own thread and has 10 minutes; past that, only the Office processes extCheck itself started are ended -- it now records which those are, as 2htm does -- and the document is reported as not inspected, never as clean, while the batch goes on to the next file. Office windows you had open are left alone (from an audit by another AI).

## 14 October 2026 -- started as you

- **Setup starts extCheck as you,** not with the installer's administrator rights, and creates its logs folder before leaving the launch marker, which a first install never wrote (from an audit by another AI).

## 8 October 2026 -- an audit by another AI, and spoken tutorials

ChatGPT audited extCheck and reported 39 findings. Checked against the code, these held and are fixed:

- **PowerPoint placeholders are recognized.** The code read IsPlaceholder, which PowerPoint's shapes do not have; the error was swallowed, so no placeholder -- slide titles included -- was ever recognized. A placeholder is now known by its type.
- **Office truth values are read correctly.** Shape.HasChart, HasTextFrame, a transition's AdvanceOnTime and Word's HeadingFormat are numbers in Office, true being -1. Cast straight to true or false they threw, the error was swallowed, and those checks did nothing. They are now read as numbers.
- **The reading-order check looks at the back.** It checked the front shape on each slide; screen readers read from the back, the first shape, which is now the one checked.
- **Real numbered lists in Markdown are not called fake.** The pattern was Markdown's own ordered-list syntax, so every real numbered list was reported. Now only numbering Markdown does not make a list -- (1), 1 -, 1: -- is.
- **One report, one source.** report.docx and report.md both wrote report.csv; a later file that would collide now takes its type into its report's name.
- **A failed file is not a success.** The run returned success whenever anything was checked; a file that could not be checked now makes it fail.
- **No cell becomes a formula.** Document text beginning = + - or @ became a live formula when a report was opened in Excel; such a cell now starts with an apostrophe. The two identical CSV writers became one.

Brought up to the current Homer practices for an app:

- **Spoken tutorials, in the pattern of ten.** Walk 0, an overview; 1, the dialog; 2, installing; 3 to 8, checking a Word handout, a slide presentation, a shared workbook, a Markdown ReadMe, a whole folder, and from File Explorer and the command line; 9, the conclusion, a glossary in two voices, and where to get help. The build speaks them; the installer ships them and their audio; the repository carries both.

Left for later, as larger changes: a report of what each check could not examine; the wording of rules that claim more than they check; and a deadline for an Office document that stops responding.

## Version 2.1.1 (September 2026)

- **Setup.** The Results box at the end of setup is titled "extCheck Setup Results", and the finish page uses the Homer wording: the verb first, no "recommended", and "Launch extCheck (desktop hotkey ...)".
- **The dialog is built with the Homer Lbc classes**, like every Homer dialog. The fields, checkboxes and their access keys are unchanged. New with Lbc: Control+Enter is OK from any control, Shift+F1 says a field's tip, F7 lists the controls, the text fields have the Lbc editing keys, and Help lists every field with its tip and ends with the version check. A **Guide** button (Alt+G) opens the full guide and returns to the dialog.
- **Built with HomerDev 1.43.19.** The build refreshes the kit's tools under their current names, and the ones that call each other now find each other; `scripts\tidy`, `scripts\check` and `scripts\release` carry the day's fixes, among them a release that publishes a draft and confirms it is GitHub's latest.
- The acceptance check that the Explorer verb runs the program from exec searched with single backslashes, which findstr reads as escapes, so it never matched; they are doubled now.

## Version 2.1.0 (September 2026)

### What's new

- **Built on the Homer Development Kit.** extCheck compiles the kit's shared classes (Elevate, Inix, Log, Paths, Say, Web) from `C:\HomerDev\CSharp` and follows the Homer layout: the program in `exec`, the documents and the rule registry in `help`, one log per run in `logs`. Its own dialog and its checking code are unchanged.
- **F11 checks for a newer version.** In the dialog, F11 asks GitHub for the latest release. Yes is the default when a newer version exists and No when this one is current; Yes downloads `extCheck_setup.exe` and starts it.
- **A session log, always.** Every run writes `%LOCALAPPDATA%\extCheck\logs\extCheck-yyyyMMdd-HHmmss.log` with the environment, every setting and every file checked; the 30 newest are kept. An error nothing else caught is recorded with its details, and the console names the log. `-l` (Log session) still also writes `extCheck.log` beside the reports.
- **Settings file moved.** Use configuration now reads and writes the `[Settings]` section of `%LOCALAPPDATA%\extCheck\configs\extCheck.inix`, keeping any comment a person adds. An `extCheck.ini` from an earlier version is read until the new file exists, and removed the first time the new one is saved.
- **Field names spoken once.** The Source files and Output directory fields no longer set an accessible name that repeats their labels. Each label now comes just before its field in tab order, which is how WinForms names the field, so a screen reader says the name once. (Version 2.0 had added the repeated names.)
- **The rule registry is written by the program.** The build runs `extCheck -rules` into `help`, so the shipped `extCheck.csv` always matches the program beside it.
- **Documents.** The ReadMe is a quick start; the full guide is `help\extCheck.md` and `.htm`, and Help opens it. New Developer, Hotkeys and this History; Announce describes the current release. The option and format tables are lists.
- **Version from one place.** The version lives in `version.txt`, which the build steps and writes into the program; nothing else carries a number to keep in step.

### Installer

- The program installs to `exec`, the documents other than ReadMe and License to `help` with the rule registry, and `extCheck.cmd` at the top runs the program from a command prompt there. The File Explorer entry, Report via extCheck, now points at `exec\extCheck.exe`.
- The finish page offers Launch (checked) and Open the user guide (unchecked). A results box says what was installed and where the logs are, and extCheck starts only after that box is closed.
- A reinstall no longer asks for the folder; it goes where the last one went.
- The uninstaller removes the logs and the File Explorer entry. Your saved settings stay, as before.

### For developers

- `buildExtCheck.cmd` is the kit's C# build template: kit version check, `version.txt` seeded and stepped, Roslyn found with vswhere or installed as the Build Tools, the program built into `exec`, the rule registry written into `help`, the kit's tools refreshed into `scripts`, documents converted, the Homer encoding applied, and every `help` file checked against the installer. It logs every command and exit code to `logs`.
- The installer script is `extCheck_setup.iss`, the name `release` and `check` look for; the build removes the old `extCheck.iss`.
- `RepoFiles.txt` and `LocalFiles.txt` decide what git carries; built programs are no longer in the repository.

## Version 2.0

This is the first release of extCheck as a 64-bit GUI/CLI hybrid program.

### What's new

- **64-bit build.** extCheck is now built `/platform:x64`. Microsoft Office's COM automation requires bitness matching between the controller and Office; modern Office (Microsoft 365, Office 2019+, Office 2024) is 64-bit by default. If a user has 32-bit Office, `com.createApp` surfaces a clear bitness-mismatch error.
- **STAThread.** `Main` is decorated with `[STAThread]`. This satisfies Office COM's single-threaded apartment requirement and is also a precondition for WinForms common dialogs.
- **Parameter dialog.** Launching extCheck without arguments from a GUI shell (Explorer double-click, Start menu, desktop hotkey) now shows a parameter dialog with controls for source files, output directory, and the option checkboxes (force replacements, view output, log session, use configuration). The dialog can also be invoked explicitly with `-g`.
- **CLI options.** New flags: `-g/--gui-mode`, `-o/--output-dir`, `-f/--force`, `-l/--log`, `-u/--use-configuration`, and `--view-output`. These mirror the dialog controls one-to-one, so a workflow prototyped in the GUI is straightforward to translate to a batch file.
- **Configuration persistence.** With the `-u` flag (or the dialog's "Use configuration" checkbox), extCheck reads and writes its settings at `%LOCALAPPDATA%\extCheck\extCheck.ini`. Without the flag, extCheck leaves no settings on disk.
- **Diagnostic log.** With `-l` (or "Log session"), extCheck writes a fresh `extCheck.log` in the output directory. The log captures program version, command-line arguments, GUI auto-detection, per-file open/check/quit events, and any errors. Each session truncates any prior log.
- **Desktop hotkey Alt+Ctrl+X.** The installer adds a desktop shortcut whose hotkey is Alt+Ctrl+X. Pressing it from anywhere in Windows opens the extCheck parameter dialog.
- **Camel Type coding standard.** All variable and identifier names follow the project's Camel Type style. The `o` prefix is reserved for COM objects (the Office automation bridge).
- **Cross-program naming.** Identifier names for shared concepts match across the three companion tools (urlCheck, extCheck, 2htm). The program-name and version constants are `sProgramName` and `sProgramVersion`; the config and log filename constants are `sConfigDirName`, `sConfigFileName`, `sLogFileName`; the source and output-directory variables are `sSource` and `sOutputDir`; the GUI layout constants are all `iLayout*`. The COM helper class is `comHelper` (was `com`). The `logger` surface is now uniform: `open`, `close`, `info`, `warn`, `error`, `debug`.
- **Picker initial directory.** The Browse source and Choose output buttons now open at the directory derived from the text-field value when that value points to an existing path (whether the user just typed it or it was loaded from a saved configuration), and at the user's Documents folder otherwise.
- **Friendlier source-field parsing.** When you supply a single path, you no longer need to put quotes around it just because the path contains spaces. extCheck tests the entire trimmed source field as a single spec first; only when it is not a usable single spec does it fall back to space-tokenization. Quotes are only required when supplying multiple specs and at least one contains a space. **Bare directory paths (e.g. `C:\Documents`) are now expanded automatically** to all supported file types in that directory — equivalent to `C:\Documents\*.*` — so the trailing wildcard is no longer required.
- **Source field accessibility.** The Source files and Output directory text boxes now have explicit `AccessibleName` properties so JAWS and NVDA reliably announce each field by its label when focus moves to it, regardless of label-textbox visual layout.
- **Cleaner result messages.** The result MessageBox in GUI mode and the matching console output in CLI mode now show only what the user needs: per-file basenames and the structured summary. The program-name-with-tagline line that used to head the help/usage output is gone (just the version is shown). The `[INFO]` / `[WARN]` / `[ERROR]` prefixes that used to appear on console diagnostic writes have been removed -- they were redundant with the log file's own level columns and made the GUI MessageBox text noisy. The same level data is still recorded in the log file when `-l` is given.
- **Output-directory create prompt.** If you press OK with an output directory that does not yet exist, extCheck asks "Create [path]?" with default Yes. Choosing No keeps the dialog open with focus on the output field.
- **Office automation alerts disabled.** Word, Excel, and PowerPoint application objects created by extCheck now have their `DisplayAlerts` property set to none, plus other prompt-suppression options including `Word.Application.Options.DoNotPromptForConvert = true` (suppresses the PDF-conversion dialog) and `AutomationSecurity = msoAutomationSecurityForceDisable` (blocks macros silently).
- **GUI progress display.** When extCheck runs in GUI mode, a small "Checking" status form now shows the current file's basename and the count of files **already completed**. When checking a single file, you see "report.docx — 0 of 1, 0%" while it is being processed (rather than no feedback while Word opens a multi-megabyte file).
- **Pre-pruning + structured results summary.** Before the check loop runs and before the progress UI opens, the file list is pruned in two passes: (1) unsupported extensions are silently dropped (logged when `-l` is on); (2) files whose CSV target already exists are dropped unless **Force replacements** is checked — these are counted as "skipped." The progress counter denominator is the post-pruning count, so percentages reflect actual work. The final summary is structured as up to three sections — `Checked N file(s):`, `Failed to check N file(s):`, and `Skipped N file(s). Check "Force replacements" to overwrite.` — each shown only when its count is non-zero, with singular "file" / plural "files" inflection. Failed entries include a short reason after the basename when one is available (`report.docx: could not open`); the full exception and stack trace go to the log when `-l` is on. The per-issue detail list is in the `<basename>.csv` file.
- **CLI vs GUI output styles.** In CLI mode (real console attached) basenames print inline as the loop runs — natural progress feedback for the console user. In GUI mode (and right-click invocations) the loop is silent on stdout; the progress status form shows the current file, and the structured summary is the final MessageBox. The structured summary is printed in both modes, but the per-name lists are suppressed in CLI mode (they would just repeat what already scrolled by).
- **Log header.** When `-l` (Log session) is enabled, the log file now begins with a clean header before the timestamped processing notifications: program name and version, a friendly run timestamp (`Run on May 1, 2026 at 2:30 PM`), and a `Parameters:` block listing each setting with both explicit and defaulted values resolved (Source, Output directory, Force replacements, View output, Use configuration, Log session, Show rules, GUI mode, Working directory, Command line). The header is followed by the normal timestamped log entries.
- **File Explorer right-click menu.** The installer now adds a "Check accessibility with extCheck" entry to the right-click menu (also reachable via Shift+F10) for `.docx`, `.xlsx`, `.pptx`, and `.md` files. Selecting a supported file and choosing this entry checks that one file and writes the CSV next to the source.

### Removed

- The `-strip-images` and `-plain-text` options from earlier versions are gone. extCheck is exclusively an accessibility checker now; it does not transform documents.

### Technical notes

- `comHelper.createApp` reports both the calling process's bitness and the likely Office bitness in its error message, so a mismatch surfaces with an actionable diagnosis.
- The icon is embedded in `extCheck.exe` at build time via `/win32icon`. Shortcuts inherit the icon; the .ico file does not need to ship with the installed program.
- The build script (`buildExtCheck.cmd`) writes `extCheck.exe` to the current working directory rather than a `dist\` subfolder, and it no longer copies `extCheck.csv` or `extCheck.ico` aside (those files already live in the working directory next to `extCheck.iss`). The script is straightforward enough that no forward `call :label` is used; it ships with CRLF line endings as defense-in-depth.

### Installer (`extCheck_setup.exe`)

- 64-bit only.
- Prompts for the installation directory on every run (default: `C:\Program Files\extCheck`). The directory page is now explicitly enabled (`DisableDirPage=no` in the .iss); previously it was at the Inno Setup default of `auto`, which silently skipped the page on reinstalls of the same `AppId`. The previous directory is pre-filled, so on a reinstall the user just presses Next to keep the same path.
- Includes a brief MIT-license summary on the welcome page.
- Installs only HTML versions of the documentation (`ReadMe.htm`, `Announce.htm`, `License.htm`); the Markdown counterparts and source/build/installer scripts live in the GitHub repository.
- The "Launch extCheck now" checkbox on the final page reminds the user that the desktop hotkey is Alt+Ctrl+X.
- Adds a "Report via e**x**tCheck" entry to the File Explorer right-click menu for all file types (registered under `HKLM\SOFTWARE\Classes\*\shell\extCheck`). The user is trusted to invoke the verb only on supported file types (`.docx`, `.xlsx`, `.pptx`, `.md`); on an unsupported file, extCheck reports that and exits. Registering once on `*` keeps the registry footprint small and matches the approach 2htm uses. The accelerator letter `x` matches the desktop hotkey accelerator. Uninstall removes the registry entries.
