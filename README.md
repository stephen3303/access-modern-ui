# Access Modern UI

A kit for building Microsoft Access front ends that look like a modern web app: forms drawn in code with a consistent look, color palettes users switch at run time (light, dark and six more), rounded cards, pills, badges and progress bars, styled tables you can print and export, and a standard error handler and log.

It holds no app-specific tables, data or business rules, so you can start any Access app from it.

## What's here

```
docs/DESIGN_GUIDE.md          how apps in this style are designed and built (read first)
docs/ADOPTION_PLAN.md         moving SABER and Submarine Program Manager onto the kit (agent task list)
kit/modules/*.bas             the reusable modules, loaded before the app's own
kit/forms/dlgAppearance.vba   code-behind for the palette picker
kit/forms/dlgColumns.vba      code-behind for the column chooser (BuildColumnsDialog, ChooseGridColumns)
kit/forms/dlgDatePick.vba     code-behind for the date picker (BuildDatePicker)
kit/forms/dlgFilter.vba       code-behind for the header filter (BuildFilterDialog, GridFilter)
kit/forms/dlgHelp.vba         code-behind for the help window (BuildHelpDialog, KitHelp)
kit/forms/dlgMenu.vba         code-behind for the dropdown menu (BuildMenuDialog, KitMenu)
kit/forms/dlgPopover.vba      code-behind for the popover (BuildPopoverDialog, KitPopover)
kit/forms/dlgPalette.vba      code-behind for the command palette (BuildPaletteDialog, KitPalette)
kit/forms/dlgMessage.vba      code-behind for the message dialog (BuildMessageDialog, KitMsgBox)
kit/forms/dlgToast.vba        code-behind for the toast (BuildToast, KitToast)
kit/forms/dlgBusy.vba         code-behind for the busy pop-up (BuildBusy, KitBusy)
kit/forms/dlgInput.vba        code-behind for the input dialog (BuildInputDialog, KitInputBox)
kit/forms/frmSplash.vba       code-behind for the splash screen (BuildSplash)
kit/forms/subGrid.vba         code-behind for BuildGrid tables
tools/make_themes.py          generates the build palette and the palette modules, checks contrast
tools/AccessWatch.ps1         makes a build script report Visual Basic and Access dialogs instead of hanging
tools/VbaLineNumbers.ps1      numbers the build copy of the code so the error log names the failing line
tools/Test-MovedBackend.ps1   an app's moved data file test: loads its code and tests\modMovedBackendTest.bas into a scratch front end, moves a copy of its data file and checks start-up asks for it and relinks (needs Access)
tools/Test-Bitness.ps1        static 32/64-bit check of the VBA (PtrSafe, LongPtr handles, LenB sizes); needs no Access, exit 1 lists each problem
tools/ReleaseDesign.ps1       release builds only: the forms as JSON designs and each database's tables as SQL Server SQL (Access SQL, rebuild-checked, on request)
tools/ReleaseLock.ps1         release builds only: locks the .accde (AllowBypassKey, StartUpShowDBWindow and AllowSpecialKeys off)
tools/review-mcp/             MCP server for visual review (also a Claude Desktop extension): opens, sizes and captures forms without the screen or mouse
examples/build.ps1            build script that loads the kit, then the app, then calls BuildAll
examples/modules/             modErrors (error handler and log), Build_dlgAppearance
examples/palette/             make_themes.py output for the 8 shipped palettes
examples/demo/                a small app that shows the kit's cards, tables and list/detail pages
```

To see the kit working, run `examples\demo\build.ps1` and open `examples\demo\KitDemo.accdb` (see [examples/demo/README.md](examples/demo/README.md)).

Requires Microsoft Access 2016 or Microsoft 365 (32- or 64-bit) and Python 3 for the palette generator.

## Modules

| Module | What it does |
|---|---|
| modTableUI | Responsive columns, matching headers, counted filters, uniform tag widths and opt-in pagination |
| modTextUI | Standalone measured single-line text fitting and header captions with full-text tooltips |
| modUIKit | Build-time form and control builders (catalog below) |
| modDarkMode | Palette engine: `ThemeForm` repaints each form on open (and, on Windows 11, colors pop-up title bars and borders through `ThemeTitleBar`), `Th()` gives runtime colors, and `SetPalette`/`ShowAppearance` switch palettes (an open help window is closed and opened again on its topic in the new colors) |
| modPng | Anti-aliased PNGs for rounded shapes: `PillPng` (pills and badges), `CardPng` (card corners), `ProgressPng` (progress capsules), `ColumnPillPng` (uniform-width pills in a table column), `RoundedCardPng` (whole resizable card backgrounds), `TogglePng` and `RingPng` (toggle switch track and focus ring), cached in `%LOCALAPPDATA%\<APP_NAME>\pills` |
| modKitUI | Run-time page helpers: `GridFit`, `GridHighlight`, `GridSort`, `SelectFirstRow`, `ShowDetail`, `ClearDetail`, `PickDate`, `MarkDate`, `FederalHoliday`, `ToggleSwitch`, `ToggleFocus`, `FocusMark`, `SegmentClick`, `SetSegment`, `SegmentValue`, `ShowAlert`, `HideAlert`, `SetBreadcrumb`, `CrumbClick`, `SetStep`, `CurrentStep`, `StepClick`, `OpenSection`, `SectionOpen`, `AccordionClick`, `ShowEmpty`, `SearchChanged`, `SearchClear`, `SearchText`, `SetSearch`, `RatingClick`, `SetRating`, `RatingValue`, `SliderClick`, `SliderStep`, `SetSlider`, `SliderValue`, `ToggleSecret`, `HideSecrets`, `KitMsgBox`, `KitToast`, `KitInputBox`, `CheckRequired`, `KitRefuseSave`, `SplashStatus`, `SetCount`, `StyleChip` (catalog below) |
| modGridOut | `PrintGrid` and `ExportGrid`: print or export a table as the user sees it |
| modGridFilter | Click-to-filter table headers: `GridFilter` (a caption funnel's click), `SetGridFilter`, `SetColumnFilter`, `ClearGridFilters`, `GridFilterWhere`, `GridColumnValues`, and `BuildFilterDialog` for `dlgFilter` |
| modMenu | Dropdown action menus: `KitMenu anchor, "key|Caption|glyph", ...` opens a short list of actions under a button and returns the picked key ("" when closed with nothing picked), and `KitMenuAt "key|Caption|glyph", ...` opens it at the mouse pointer (a table row's right-click); `BuildMenuDialog` builds `dlgMenu`. Separators (`"-"`), destructive (`!Caption`) and disabled (`~key`) items, hover and keyboard, closes on a click outside; while one menu is open, another `KitMenu` or `KitMenuAt` call returns "" at once; placed below the button, or above or right-aligned to stay on its monitor. The button's own tooltip is hidden while its menu or popover shows, so it can't cover the pop-up. `KitPopover anchor, title, text` shows a short explanation by a control in the same kind of pop-up (`BuildPopoverDialog` builds `dlgPopover`). The searchable picker: `PickBox` builds a box whose matches drop down under it as the user types, with `KitPickKey` and `KitPickShow` for the form's code (`BuildPickDialog` builds `dlgPick`) |
| modKitHelp | In-app help: `KitHelp [topic]` opens the help window (`dlgHelp`) on the topic for what the user is looking at, with a topic list and a search box that narrows it as you type and marks the matches. Topics are written in the app's `src\help\help.txt` and loaded at build time (`LoadHelpTopics`) into the local table `zz_help`; `BuildHelpKey` makes F1 open it (an `AutoKeys` macro), `BuildHelpDialog` builds `dlgHelp`. A form names its own topic with a `HelpTopic` property; otherwise frmMain's page key picks it. Optionally the admin edits help in the app with no rebuild: the topics live in a linked `help_topic` table in the shared data file (`HelpSharedTableSql`), `KitHelpSync` at start-up seeds it from the build's topics and copies it into `zz_help`, and `KitHelpSave` saves an edited topic to both |
| modKitLocks | Several users on one back end: `KitExecute sql` (an action query retried while its records are locked), `KitSaveRecord frm` (save a bound form's record, retried), `LockWait errNum, attempt` (retry pattern for your own DAO edits), `IsLockError`, `KitNoteRecord frm` and `KitNoteEdits frm` for a bound form's `Current`/`AfterUpdate` and `BeforeUpdate`, and `KitFormError frm, DataErr, Response` for its `Form_Error`, which replaces Access's Write Conflict window on a `KitSaveRecord` save with a `KitMsgBox` (keep my changes over theirs, or show theirs) and lock errors with "wait a moment, then save again" |
| modKitUser | Who is using the app and who changed each record: `WinUser()` (the Windows account, from Windows rather than the `USERNAME` variable), `WinAccount()` (DOMAIN\\user, for matching a person record), `WinSid()` (the account's SID from the process token), `WinComputer()`, `KitUser()` (the app's signed-in `TempVars("Username")`, else `WinUser()`), `StampRecord frm` (a bound form's BeforeUpdate fills `created_by`/`created_at` on a new record and `updated_by`/`updated_at` on every save), `StampSql()`, `StampColumns()`/`StampValues()` for SQL writes, and `AddStampFields table [, db]` to add the four columns at build or upgrade time |
| modKitKeys | Keyboard shortcuts: `BuildShortcutKeys` writes the `AutoKeys` macro for Ctrl+S (save), Ctrl+N (new), Ctrl+F (find), Ctrl+K (`KitPalette`) and F1 (`KitHelp`). `KitShortcut action` asks the forms the user is in, innermost first, through an optional `Public Function Shortcut(action) As Boolean` in their code-behind; when none does it, Ctrl+S saves the changed record (with `KitSaveRecord`) and Ctrl+F goes to the form's `txtSearch` |
| modKitShell | The app shell: `ShellBuild` builds `frmMain` (a sidebar of pages with glyphs, bottom links, a collapse button and the page host `sfPage`); frmMain's events call `ShellLoad`, `ShellTimer`, `ShellQueue`, `ShellReopen`, `ShellCanLeave` and `ShellPageKey`; sidebar items call `=ShellGo("key")`; `ShellRunLater frm, "OpenItem(12)"` runs an expression from frmMain's Timer once the calling event is over (the palette's picks). `ShellShowItem` hides an item and closes the gap, `ShellCollapse` folds the sidebar to a 60px rail (remembered per app). Optional frmMain hooks: `RoutePage`, `PageForm`, `PageShown`. The pattern is at the top of modKitShell |
| modKitDesigner | The form designer page: `BuildDesigner formName, x, w, h` builds a page with a palette of 22 kit elements (card, button, label, progress, text box, date, secret, toggle, segmented, slider, rating, stepper, search box, stat tile, alert, avatar, empty state, table, chips, tab strip, breadcrumb, accordion), a canvas where they are dragged in, moved and resized on an 8px grid, and a Selected panel; double-click an element or Edit opens its settings (`dlgDzProps`, built with the page), which are checked against the kit builder's rules. Its code-behind (`kit/forms/pgDesigner.vba`, `kit/forms/dlgDzProps.vba`, `kit/forms/dlgDzTabs.vba`) hands every event to the `Designer*` routines. Form sets what a layout builds: a page or a dialog, its size, and a record source whose fields the elements that hold a value (text, date, secret, toggle, segmented, slider, rating, progress, stat tile, avatar) can be bound to; on a page every element can be anchored to the window's right or bottom edge, and a card, label, text box or button can stretch. Tab order (`dlgDzTabs`) lists the elements that take the focus in reading order until they are moved. A table lists a table or query of its own that has an `id` field (its columns are its fields; Generate writes its `BuildGrid` rows form first, as `sub<Form>_<table>`); chips, the tab strip and the breadcrumb call the form's code; an accordion's bodies show a blank form (`BuildBlank`, written first too, as `sub<Form>_<accordion>`) until the app gives them forms of its own. A form takes one tab strip and one breadcrumb. Layouts save to `kit_layout` and `kit_layout_item`, made (or given the newer columns) when the page opens. Shift-click (or a box dragged over the empty canvas) selects several elements, which move together; Arrange duplicates the selection (Ctrl+D), aligns its edges or centers, and distributes three or more evenly; Undo and Redo (Ctrl+Z, Ctrl+Y) step through the last 50 changes. More holds New, Import and Export: a layout writes to and reads from a `.json` file (`"format": "kit-layout"`, version 1: the form's settings and one line per element with its kind, rectangle in px, settings, field, anchor and tab place), checked as the settings dialog checks it on the way in, so layouts move between databases or live in an app's source. Generate builds the saved layout as a real form with the kit's builders (bound, anchored and in its tab order) and shows it (`dzPreview`; a bound preview is read-only), with a toast counting its controls (a warning past 500, as Access allows 754 in a form's life), and writes the same calls as a `Build_<form>` procedure (`DesignerCode`) and a code-behind stub with a handler per button, toggle, segmented control, slider, rating, stepper, search box, chip row, tab strip and breadcrumb, `GridClick` for the tables, and a `Form_Load` that paints steppers, chips and tabs and gives each table its rows (`DesignerStub`) to a `designer` folder beside the database; it needs the editable .accdb in full Access. Access can't add controls to an open form, so the page carries a fixed pool of hidden previews (6 cards, 8 progress bars, 24 outlined boxes for the other kinds, 16 labels, 12 buttons) |
| modKitPalette | The command palette: Ctrl+K (`KitPalette`) opens a search box over the shell's pages, the user's recent records and the sidebar's commands; typing narrows the list (every word, names starting with the text first), Up/Down move, Enter opens. A page records what the user opens with `KitRecent caption, "OpenItem(12)", [glyph]` (the last 8, per user, in the registry). `BuildPaletteDialog` builds `dlgPalette` |
| modKitFiles | Windows' own file windows instead of typed paths: `KitSaveAs title, defaultName, filters [, purpose]` (asks before replacing a file, adds the chosen type's extension), `KitPickFile`, `KitPickFolder`, each starting in the folder last chosen for the same purpose and returning "" on Cancel; `ExportGridAs gridForm, baseName` picks a CSV or Excel file and runs `ExportGrid` with a toast; `KitSafeFileName`, `FileFilterText`, `WithoutFilterExtension`, `LastFolder`, `RememberFolder`. Save As drops the suggested name's extension so the type picked in the window decides it. Filters are `"CSV file\|*.csv\|Excel workbook\|*.xlsx"` |
| modKitBackend | A front end linked to a shared data file: `KitEnsureBackend probeTable, backendFile` (startup: when the data file has moved, looks next to the front end, then asks the user to find it and relinks), `KitRelinkAll bePath` (changes nothing unless the file has every table), `KitLinkTables bePath, tables`, `KitBackendPath`, `KitBackendReachable`, `KitLinkedTables`, `KitCheckBackendPath`, and `KitVersionProblem beVersion, supports, minBuild, feBuild [, advice]` for the out-of-date-copy message |
| modPersonnel | The shared Personnel directory: one encrypted `Personnel_be.accdb` (tables `kit_person`, `kit_person_app`, and `kit_person_upn` for user principal names, admins only) that every app links to. `PersonnelStatus appTable` (ready, not set up, or lost; links the file it finds in a `Personnel` folder beside the data folder), `CreatePersonnelFile` (refused while one is linked; the creator is the first admin), `LinkPersonnelFile`, `PersonnelFileProblem`, `AddPerson`, `SetPersonApp`, `PersonCanUse`, `PersonnelSignInWindows appCode` (by SID, then DOMAIN\\user), `PersonnelWindowsPersonId` (that person, with or without access), `PersonnelAdminNames` (up to three admins, for "Ask a Personnel admin"), `PersonnelWindowsWhy appCode` and `PersonnelSignInWhyText why` (modPersonnelUI: why the Windows sign-in failed, as the sign-in screen's line), `PersonnelSignIn username, password, appCode` (app password, salted hash), `PersonnelNeedsPassword`, `PersonnelSetPassword`, `PersonnelSaveWindowsAccount`, `PersonnelSignOut`, `SignedInPersonID`, `SignedInIsAdmin`; for admins `UpdatePerson` (keeps at least one active admin), `PersonnelPeopleSql term, appCode`, `PersonnelImport path, appCode` (CSV or Excel, Outlook contacts headers too; fills in people already there; links Windows accounts through `modPersonnelAD`), `PersonnelExport path` (CSV Import reads back, no password data) and `PersonnelResetPassword personId` (a one-time password: `PersonnelPasswordIsTemporary`; a password an admin types for someone else is one-time too). `PersonnelChangePassword personId, current, new` is a person changing their own. The file is locked with a site key that the first admin gets on the setup screen (a new random one, filled in, which they can replace) and that is saved as `Personnel.key` beside the file; every app reads it from there (`PersonnelKeyFor`), so nobody types it and it is never in the code. Restrict the folder: the key file and the data are protected by its permissions. A file made before site keys has no key file and keeps the old default key. Signing in sets `TempVars` PersonID, Username (what `KitUser()` stamps), PersonName and PersonIsAdmin |
| modPersonnelAD | Finding a person's Windows account in Active Directory for Import, with no RSAT: `PersonnelFindAccount who, account, sid` takes a UPN (`1234567890.A@smil.mil`), DOMAIN\\user or email (looked up in the global catalog) and returns DOMAIN\\user and the SID (`LookupAccountNameW`); `PersonnelUpnFor dodId` makes a UPN with `PERSONNEL_UPN_SUFFIX`. It saves nothing: modPersonnel keeps the UPN (and so the DoD ID) in `kit_person_upn`, read and written only by admins through `PersonnelUpn` and `PersonnelSetUpn`, never linked, exported or logged. `tools\\Resolve-PersonnelSids.ps1` does the same with `Get-ADUser` to prepare a file before import |
| modPersonnelUI | The Personnel screens: `KitPersonnelStart appTable, appCode` at startup (after `KitEnsureBackend`) finds or sets up the Personnel file in `dlgPersonnelSetup` (Find the file, Create a new one as its first admin, or I'm not the admin with a note to copy), then signs the Windows user in with no questions or shows `dlgSignIn`; `KitPersonnelSignOut appCode` for the Sign out button; `=KitPersonnelManage(appCode)` opens the Personnel page for admins (`dlgPersonnel`: search, Add person, Import, Export, Edit; `dlgPerson` adds or changes one person and resets a password (Reset password gives a one-time password the person must replace at sign-in), and stays open after Save when adding). After Create, the new admin lands on Add person. `=KitPersonnelChangePassword()` is "Change my password" for everyone, for a sidebar or menu. `BuildPersonnelDialogs` builds all four; help topics for them are in `kit\help\personnel.txt`, under the key `directory` (not `personnel`, which apps may use as a page key) |
| modReferences | The shared Reference library, the same file and tables the web kit uses (navy-web-apps `KitReferences.ps1`): `References_be.accdb` beside the Personnel file, no password, tables `kit_reference`, `kit_reference_detail` (publisher and edition), `kit_reference_editor`, `kit_reference_audit` and `kit_reference_setting`. Stephen's fields: Short Title (Publication Number), Title, Publisher, Classification, Current Edition, Current Change, Date of current Revision, one record per publication kept current. `ReferencesStatus()` links it when it is beside Personnel (and links `kit_reference_detail` for a front end linked before it came); `CreateReferencesFile` makes it (Personnel admins). `RefAdd` adds a reference or hands back the same publication already there (short titles match with case, spaces, dashes and dots ignored, whatever the edition and change; no short title matches on title); `RefUpdate` changes, retires or supersedes one (Library editors and Personnel admins, with a `row_version` stale-save check); `RefSetEditor` (Personnel admins); every change goes in the audit table with the Windows account and PC. `RefPickSql`, `RefLabel`, `RefLibrarySql`; `RefCiteText(id)` / `RefNumberOf(number, edition)` print a citation's short title with its edition (OPNAVINST 3120.32 + D = OPNAVINST 3120.32D). `RefExport path` (xlsx or csv) and `RefImportRead` / `RefImportCheck` / `RefImportApply` use the seven columns in Stephen's order, then Document, Document SHA-256, Notes, Status and Superseded by, the web's layout. `RefOpen id, page` opens the linked document: a PDF on the shared drive in Edge at `file:///...#page=N`, a web link at `link#page=N`, only document types. `RefSetMarkingCheck` hands markings to the app's own rules. No Declare, so it runs on 32-bit and 64-bit Office alike |
| modRefDocs | The fingerprint (SHA-256) of each file linked in the Reference library, in its `kit_reference_doc` table, as the web kit keeps them. `RefDocsLink` makes and links the table (modReferences calls it; best effort). The library page fills in the missing ones from its timer: `RefDocsFillStart`, `RefDocsFillStep ms`, `RefDocsFillStop`, `RefDocsFillText`; a fingerprint the library has is never replaced by that, and a file that can't be read doesn't stop the rest. `RefDocSha id, link`, `RefDocDetail id` (the whole one, or why there is none), `RefDocSameFile`. `RefDocRecheck` / `RefDocAccept` when an editor saves a reference whose file changed; `RefDocExpect` keeps one an import brought |
| modReferencesUI | The Reference library screens: `KitReferencesStart appCode` after `KitPersonnelStart`; `=KitReferencesManage()` opens the library page (`dlgReferences`: search, Show retired, Add reference, Change, Open, Export, Import, Library editors); `dlgReference` adds or changes one (status and Superseded by for editors, History); `dlgRefEditors` chooses Library editors. For citations on an app's own forms: `RefPickBox nm, keyField, x, y, w`, `KitRefAdd(title)` to add a missing publication, `=KitRefOpen([ref_id],[page])` and `RefOpenCaption(page)` ("Open p. 12"). `BuildReferenceDialogs` builds the three (after `BuildPickDialog` and `BuildDatePicker`); help topics are in `kit\help\references.txt` under the key `reflib` |
| modCsv | UTF-8 text files, RFC 4180 CSV read/write, query-to-CSV export |
| modCrypto | SHA-256 through Windows CNG (whole, or in parts with `Sha256Start` / `Sha256Add` / `Sha256Finish`), salted password hashing |
| modTrust | Startup check for an untrusted folder: `BuildTrustCheck mainForm` (build step, in place of `StartUpForm`) adds an `AutoExec` macro and `dlgTrust`, a page explaining how to add the folder as a Trusted Location (or choose Enable Content). With the code off its Close quits Access; with the code on (`ShowTrustHelp`) it closes the page and shows the folder. `TrustNeeded` and `InTrustedLocation` read the Trust Center settings (never change them), `ShowTrustHelp` opens the page. It replaces any `AutoExec` the app has |
| modKitUtil | `FileExists`, `FolderExists`, `EnsureFolder`, `IsFormOpen`, `RunDialog`, `CenterOnApp`, `SetVisible`, `SetEnabled`, `KitCopyText` (a Copy button), `KitOfficeBitness` (`x64` or `x86`, from `#If Win64`) |
| modKitUpdate | `CheckForUpdate current, folder, [advice], [frontEnd]`: at startup, tells the user when the release folder's `version.txt` names a newer version (`ReleasedVersion`, `CompareVersions`). An `.accde` opens only on the Office bitness that compiled it, so a release holds `<frontEnd>_x64.accde` and `<frontEnd>_x86.accde`; given `frontEnd` (`"SABER_FE"`), the notice names the one for this Office (`ReleasedFrontEnd`, `FrontEndAdvice`), falls back to `<frontEnd>.accde` from older releases, and says so when only the other bitness's copy is there |
| modKitEventLog | The Windows Event Log, for a site's log server: `LogError` writes each entry to the PC's Application log (`KitEventLogError`; source `APP_NAME`, event 1001; the error, procedure, page, form, control, app user and build, not the context or call trail). `KitEventLog text, [type], [id]` writes any other event (1000). Needs no admin rights; IT registers the source once per PC (`New-EventLog -LogName Application -Source "<APP_NAME>"`, or by Group Policy) and collects the events with Windows Event Forwarding |
| modKitPurge | An administrator's "delete all data": `KitPurgeData probeTable, tables, deleted, kept` refuses while another computer has the data file open (`KitDataFileUsers`), asks in `dlgConfirm`, saves a checked backup copy in a `Backups` folder beside the data file (`KitBackupDataFile`; the user may pick another folder once, and nothing is deleted without a backup), empties the app's tables, children first, in one transaction (`KitPurgeTables`: all or none) and writes a warning event (1002) to the Windows Event Log. `KitConfirmTyped heading, detail, [word], [action]` is the type-to-confirm dialog on its own: a red warning, what will happen, and an action button that stays disabled until the word (`PURGE_WORD`, DELETE) is typed exactly, as GitHub asks before deleting a repository; Enter never confirms. `BuildConfirmDialog` builds `dlgConfirm`. The shared Personnel file is purged only when the admin also ticks the dialog's Personnel box (unticked by default): then it refuses while any other computer has the Personnel file open, backs it up with its `Personnel.key`, empties its people in place, and every app's next start shows the setup screen's **Create the first admin** (`PERSONNEL_NO_ADMIN`, `AddFirstAdmin`); `KitPurgedPersonnel` tells the app |
| modBackdrop | `DimApp`/`UndimApp`: dims the app behind a modal dialog, like a web modal (`RunDialog`, `KitMsgBox` and `KitInputBox` use it) |

## Starting a new app with the kit

1. Copy `kit\` into the app's `access\` folder, and `examples\build.ps1` and `tools\VbaLineNumbers.ps1` next to it. Run `tools\Test-Bitness.ps1` before pushing VBA: a reviewer on 64-bit Office never sees a 32-bit-only compile error. Copy `tools\make_themes.py` to `access\tools\`.
2. In `make_themes.py`:
   - Set the color roles (`P`) and the palettes (`PALETTES`).
   - Set `FIXED` to the colors that must never change with the palette.
   - Run the script. It writes `src\themes\light\modTheme.bas` and `src\modules\modPalette.bas`, and prints a contrast check.
3. In the app's own modules, provide the names the kit calls (listed below).
4. For the palette picker, copy `examples\modules\modBuildAppearance.bas` to `src\modules` and `kit\forms\dlgAppearance.vba` to `src\forms`. For date fields, copy `kit\forms\dlgDatePick.vba` to `src\forms` too, for messages copy `kit\forms\dlgMessage.vba` and `kit\forms\dlgToast.vba`, for the busy pop-up copy `kit\forms\dlgBusy.vba`, for questions copy `kit\forms\dlgInput.vba`, for the type-to-confirm dialog copy `kit\forms\dlgConfirm.vba`, for the column chooser copy `kit\forms\dlgColumns.vba`, for dropdown menus copy `kit\forms\dlgMenu.vba`, for popovers copy `kit\forms\dlgPopover.vba`, for the help window copy `kit\forms\dlgHelp.vba`, for header filters copy `kit\forms\dlgFilter.vba`, for the Personnel screens copy `kit\forms\dlgPersonnelSetup.vba`, `dlgSignIn.vba`, `dlgPersonnel.vba` and `dlgPerson.vba`, for the Reference library copy `kit\forms\dlgReferences.vba`, `dlgReference.vba` and `dlgRefEditors.vba`, and for the splash screen copy `kit\forms\frmSplash.vba`: `SaveForm` attaches code-behind from `src\forms` only, so without them `dlgDatePick`, `dlgMessage`, `dlgToast`, `dlgBusy`, `dlgInput`, `dlgConfirm`, `dlgColumns`, `dlgFilter`, `dlgMenu`, `dlgPopover`, `dlgHelp`, `dlgPersonnelSetup`, `dlgSignIn`, `dlgPersonnel`, `dlgPerson`, `dlgReferences`, `dlgReference`, `dlgRefEditors` and `frmSplash` build with no code.
5. Write a `BuildAll` entry point that calls `UseBuildPalette`, sets `g_SrcRoot`, and builds the forms. The design guide (section 2) describes what it does.
6. For startup, call `BuildTrustCheck "frmMain"` (or the login form, or `frmSplash` when the app has a splash screen) last in the startup step, instead of setting `StartUpForm`. When Access would ask to enable content, users then see how to trust the folder.

### What the app must provide

| Name | Used by | Where it usually lives |
|---|---|---|
| `CLR_*` roles, `FONT_UI`, `THEME_DARK` | modUIKit | modTheme (generated) |
| `PALETTE_COUNT`, `PaletteKey`, `PaletteName`, `PaletteIsDark`, `PaletteSwatch`, `PaletteOf` | modDarkMode, dlgAppearance | modPalette (generated) |
| `APP_NAME` | modPng, modKitUI, modKitUpdate, modKitEventLog, `BuildSplash`, modDarkMode, modGridCols, modKitShell, modKitPalette (registry key for saved settings) | modGlobals |
| `HandleError`, `LogError`, `RaiseAgain` | modDarkMode, modCsv, modKitUI, modKitUpdate, modGridCols, modGridFilter, modMenu, modKitLocks, modKitShell | modErrors (`examples/modules`) |
| `MeasureText(s, size, weight)` (Segoe UI text width in twips; size in points, weight 400 normal / 700 bold) | modTextUI, modPng, modMenu, `Breadcrumb`, `TitleTip`/`PageHeader` | modWrap |
| `ShowTip(frm, nm)` | the "?" marks from `TitleTip` | modUI |
| `frmMain` with `PageKey` and `Reopen pg` | `SetPalette` (reopens the window) | frmMain (`ShellBuild` and modKitShell's pattern give it these) |
| `dlgAppearance` form | `ShowAppearance` | `Build_dlgAppearance` + dlgAppearance.vba |
| `dlgDatePick` form | `PickDate` (`DateBox` buttons) | call the kit's `BuildDatePicker` with the app's dialogs + copy `kit\forms\dlgDatePick.vba` to src\forms |
| `dlgMessage` form | `KitMsgBox` (the app's `Notify` and `HandleError`) | call the kit's `BuildMessageDialog` with the app's dialogs + copy `kit\forms\dlgMessage.vba` to src\forms |
| `dlgToast` form | `KitToast` | call the kit's `BuildToast` with the app's dialogs + copy `kit\forms\dlgToast.vba` to src\forms |
| `dlgBusy` form | `KitBusy` (and the kit's relinks, lock waits, grid export and Personnel import) | call the kit's `BuildBusy` with the app's dialogs + copy `kit\forms\dlgBusy.vba` to src\forms; without it the message goes to the status bar |
| `dlgColumns` form | `ChooseGridColumns` (a table's Columns button) | call the kit's `BuildColumnsDialog` with the app's dialogs + copy `kit\forms\dlgColumns.vba` to src\forms |
| `dlgFilter` form | `GridFilter` (a caption's funnel, `GridHeaders ..., filterSf`) | call the kit's `BuildFilterDialog` with the app's dialogs + copy `kit\forms\dlgFilter.vba` to src\forms |
| `dlgMenu` form | `KitMenu` (a button's dropdown), `GridColumnsMenu` | call the kit's `BuildMenuDialog` with the app's dialogs + copy `kit\forms\dlgMenu.vba` to src\forms |
| `dlgHelp` form, `zz_help` and `zz_help_build` tables, `AutoKeys` macro | `KitHelp` (Help in the sidebar, F1) | in BuildAll: `LoadHelpTopics g_SrcRoot & "\help\help.txt"`, `BuildHelpDialog` with the app's dialogs, `BuildHelpKey` in the startup step; copy `kit\forms\dlgHelp.vba` to src\forms. `BuildHelpKey` replaces any `AutoKeys` the app has |
| `HelpTopic` property (optional) | `KitHelp` with no topic | a form's code-behind: `Public Property Get HelpTopic() As String`, for a dialog or a page with tabs; frmMain's can name the page and tab in one place |
| `dlgPopover` form | `KitPopover` (a control's help) | call the kit's `BuildPopoverDialog` with the app's dialogs + copy `kit\forms\dlgPopover.vba` to src\forms |
| `dlgPick` form | `PickBox` and `PersonPickBox` (searchable pickers) | call the kit's `BuildPickDialog` with the app's dialogs (no code-behind to copy) |
| `dlgPalette` form | `KitPalette` (Ctrl+K) | call the kit's `BuildPaletteDialog` with the app's dialogs + copy `kit\forms\dlgPalette.vba` to src\forms; without it Ctrl+K does nothing |
| `dlgConfirm` form | `KitConfirmTyped`, `KitPurgeData` | call the kit's `BuildConfirmDialog` with the app's dialogs + copy `kit\forms\dlgConfirm.vba` to src\forms; without it nothing can be confirmed, so nothing is purged |
| `dlgInput` form | `KitInputBox` | call the kit's `BuildInputDialog` with the app's dialogs + copy `kit\forms\dlgInput.vba` to src\forms |
| `frmSplash` form (optional) | the startup form, `SplashStatus` | call the kit's `BuildSplash` + copy `kit\forms\frmSplash.vba` to src\forms; pass `frmSplash` to `BuildTrustCheck` |
| `BandLabels()`, `BandBack(label)` | `BandCF` | modUI |
| `BadgeColors(variant)` (returns `Array(back, fore)`) | `BadgeCF`, `BuildGrid` | modUI |
| `StatusVariant(value)` (a Variant, may be Null; returns a badge variant or ""; it runs on every repaint, also for a row deleted since the last requery, so trap errors and return "") | `BuildGrid` pill columns (`p`) | modUI |
| `subGrid.vba` code-behind | `BuildGrid` tables | copy `kit\forms\subGrid.vba` to src\forms |
| `Form_Current` and `Form_AfterUpdate` calling `KitNoteRecord Me`, `Form_BeforeUpdate` calling `KitNoteEdits Me` and `Form_Error` calling `KitFormError Me, DataErr, Response` (recommended) | write conflicts and locks on a bound form that edits shared data, saved with `KitSaveRecord` | that form's code-behind |
| `TempVars("Username")` (optional) | `KitUser`, the stamps | the app's sign-in; without it the Windows account is recorded |
| `Shortcut(action)` function (optional) | `KitShortcut` (Ctrl+S, Ctrl+N, Ctrl+F) | a form's or page's code-behind: return True when it did the action |
| `GridClick(grid, dbl)` on the form hosting a table | `BuildGrid` rows, `SelectFirstRow` | that form's code-behind |
| `GridRightClick(grid)` on the form hosting a table (optional) | a right-click on a `BuildGrid` row, after it is selected | that form's code-behind; open the row's actions with `KitMenuAt` |

An app that doesn't use `BandCF`, `BadgeCF` or `BuildGrid` doesn't need the names those rows list. `BandLabels`, `BandBack` and `BadgeColors` are needed to compile modUIKit, so an app without bands or badges provides small stand-ins (the demo's `modDemo` shows them).

## Rules that keep palettes working

- Build forms in the light palette only. `UseBuildPalette` makes sure of that.
- Never write a color literal (`RGB(...)` or a number). Use a `CLR_` role, or a `FIXED` constant for colors that must not change.
- Wrap colors that code sets at run time in `Th()`, for example `lbl.ForeColor = Th(CLR_MUTED_FG)`.
- Every form's `OnOpen` is `=ThemeForm([Form])`. `NewForm` and `NewDialog` set this for you. Controls given `DarkOnly` appear only in dark palettes.

## modUIKit catalog

Sizes are in twips. `px(n)` converts CSS pixels at 15 twips per pixel.

**Spacing**

The designer can choose how roomy layouts are. Call `SetSpacing` once at the start of the build, before any form is created. Without it the scale is 1 and every layout builds exactly as before.

| Helper | What it does |
|---|---|
| `SetSpacing "compact"` / `"default"` / `"comfortable"` | Scale gaps and padding by 0.75, 1 or 1.25. A number from 0.5 to 2 also works. The choice is saved in the database (property `KitSpacing`), so run-time layouts match the build. |
| `Sp(n)` | A gap or padding of `n` CSS px at the chosen spacing, in twips, rounded to whole px. Use `Sp` for space and `px` for control sizes. |
| `SP_PAGE` 32, `SP_DIALOG` 24, `SP_CARD_INSET` 16, `SP_CARD_GAP` 12, `SP_ROW_GAP` 8, `SP_ITEM_GAP` 4 | The guide's spacing tokens, for `Sp(SP_CARD_GAP)` and so on. |
| `SpacingScale()` | The scale in use. |

Control heights and font sizes never scale. `TabStrip` and `LayoutFilterRow` already space their items with `Sp(SP_ITEM_GAP)`.

**Forms**

| Builder | What it does |
|---|---|
| `NewForm recSrc, view, w, h` | Start a form. `view` is 0 for single, 1 for continuous. Sets `ThemeForm` as its Open hook. |
| `NewDialog caption, w, h` | Modal pop-up dialog that sizes to its design. Its code-behind's `Form_Load` should end with `CenterOnApp Me` (the builder can't add it). |
| `NewReport recSrc, w` | Start a report. Reports use the `PRINT_` colors and are never repainted. |
| `SaveForm name [, codeName]` | Save under the final name and attach `src\forms\<name>.vba` as the code-behind |
| `BuildSplash [nextForm, subtitle, glyph, openHidden]` | Builds `frmSplash`, a 480 x 280px splash screen (taller at a roomier `SetSpacing`) in the palette's sidebar colors: an MDL2 icon glyph, `APP_NAME`, a subtitle, the version (database property `AppVersion`, else `AppBuild`) and a status line. Pass it to `BuildTrustCheck` as the startup form. It opens `nextForm` (default `frmMain`), whose Load does the start-up work under it, then closes, after at least 1.2 seconds. `openHidden` (4th argument, default False) opens `nextForm` hidden, for a login form that shows itself only when it needs the user; `nextForm` must then show itself, or open the next window, when it is ready. |
| `HideAccessSplash` | Writes a 1 x 1 pixel `<database name>.bmp` next to the front end, which Access shows in place of its own splash. Call it last in BuildAll's startup step; ignore the .bmp in git and ship it with the front end. |
| `Trace s` / `BuildTrace` | Record build steps, so a failed build reports where it stopped |

**Controls**

| Builder | What it does |
|---|---|
| `Lbl nm, cap, x, y, w, h [, size, bold, fore]` | Label with a transparent background |
| `Txt nm, src, x, y, w, h` | Text box (a field name, or an expression starting with `=`). A text box that isn't an `=` expression shows the focus ring. |
| `BuildDatePicker` | Builds `dlgDatePick`, the month calendar `DateBox` buttons open. Call it once with the app's dialogs. |
| `BuildMessageDialog` | Builds `dlgMessage`, the dialog `KitMsgBox` opens. Call it once with the app's dialogs. |
| `BuildToast` | Builds `dlgToast`, the toast `KitToast` shows. Call it once with the app's dialogs. |
| `BuildBusy` | Builds `dlgBusy`, the busy pop-up `KitBusy` shows. Call it once with the app's dialogs. |
| `BuildInputDialog` | Builds `dlgInput`, the dialog `KitInputBox` opens. Call it once with the app's dialogs. |
| `BuildColumnsDialog` (modGridCols) | Builds `dlgColumns`, the column chooser `ChooseGridColumns` opens. Call it once with the app's dialogs. |
| `BuildFilterDialog` (modGridFilter) | Builds `dlgFilter`, the value checklist a caption's funnel opens (`GridFilter`). Call it once with the app's dialogs. |
| `DateBox nm, src, x, y, h` | Date entry: a 120px text box (dd mmm yyyy, left-aligned) and a calendar button `cal_<nm>` 4px to its right that opens the date picker. The pair is `DATEFIELD_W` (154px) wide. |
| `SecretBox nm, src, x, y, w, h` | Password or other sensitive entry: a text box that shows asterisks (input mask `Password`) and an eye button `eye_<nm>` 4px to its right, 30px wide, that shows or hides the text. The pair is `w` wide. Masking is display only, so hash passwords (`HashPassword`) before saving. Single-record forms only: on a continuous form it raises error 5. |
| `RO nm, src, x, y, w, h` | Read-only text: no border, not a tab stop |
| `Cbo` / `Lst` / `Chk` | Combo box (with the focus ring), list box, check box with its label |
| `Toggle nm, src, x, y [, w, h, onChange]` | On/off switch for a yes/no field `src` ("" for unbound): a 44 x 24px track, `CLR_PRIMARY` with the knob right when on, `CLR_MUTED_FG` with it left when off, the knob `CLR_SURFACE`. Click it, or Tab to it and press Space. The value is the hidden check box `<nm>_val`; `onChange` names a Public Sub in the form's code-behind called after each change. Hide it with `SetVisible` on `<nm>`; `SetEnabled` on `<nm>` stops clicks but doesn't dim it. Single forms only (the focus ring would show on every row of a continuous form). |
| `Segmented nm, src, x, y, w, items [, h, onChange]` | Segmented control (a web toggle group): 2 to 6 options side by side on a rounded `CLR_SECONDARY_BG` track, the picked one bold `CLR_FG` on a raised `CLR_SURFACE` thumb. `items` is `"week|Week;month|Month"`; `src` is the text or number field it shows and changes ("" for unbound, starting on the first item). The options share `w` equally; `h` is 32px by default. Click an option, or Tab to it and press Space. The value is the hidden text box `<nm>_val` (`SegmentValue`); a bound control's thumb follows the record with no code. `onChange` names a Public Sub in the form's code-behind called after the user picks another option. Single forms only (error 5 on a continuous form, a bad or repeated key, or options under 40px). |
| `Alert nm, x, y, w, h [, variant, title, msg, dismiss]` | Inline alert (a web callout) that stays on the page: a panel tinted `CLR_INFO_BG`, `CLR_SUCCESS_BG`, `CLR_WARNING_BG` or `CLR_SEVA_BG` for `info` (default), `success`, `warning` or `destructive`, with a 4px accent bar and icon in `KitToast`'s colors, a bold title and the wrapped message. 64px fits a title and two lines; an untitled alert under 48px is compact, one line centered (a page's header row). `dismiss:=True` adds a close mark that hides it. Error 5 for an unknown variant. |
| `KeyButton nm, lblName, x, y, w, h, onClick, caption [, offColor]` | Keyboard reach for a clickable label: a transparent button over it with a Tab stop, Enter and Space, named `caption` for screen readers, that turns the label `CLR_PRIMARY` (underlined unless it's an MDL2 glyph) while focused (`FocusMark`). `Alert`'s close mark, `Breadcrumb`'s crumbs, `Stepper`'s done steps and `SearchBox`'s clear mark come with one; add one to any `Link` that does something. |
| `Btn nm, cap, x, y, w, h [, kind]` | Button. `kind` is `primary`, `outline`, `ghost`, `destructive` or `nav`. |
| `Link nm, cap, x, y, w, h, onClick` | Clickable text (links and tab labels) |
| `Box nm, x, y, w, h, back [, border]` | Rectangle. Pass -1 for no fill or no border. |
| `Rule nm, x, y, w, h, color` | 1px hairline divider, flat (h = 0) or upright (w = 0). A filled 1px `Box` paints 2px, so dividers use this. |
| `Card nm, title, x, y, w, h [, parentCtl, hAnchor, vAnchor, back, square]` | Rounded card: surface, 1px border, 10pt title and a dark-only accent bar. `square:=True` keeps square corners where a subform covers a corner. |
| `Progress nm, expr, x, y, w, h` | Rounded progress capsule filled to `expr` percent (a field or a number; Null is 0) |
| `RowBack` | Row background for a continuous form that paints but never takes focus |
| `Img` | Unbound image whose picture is set at run time |
| `SubF nm, srcObj, x, y, w, h` | Subform control. Its Enter and Exit keep the focus ring right for the fields inside it. |
| `TabCtl nm, x, y, w, h, "name\|caption", ...` | Tab control |
| `Breadcrumb prefix, x, y, w, slots, handler, "key|Caption", ...` | Breadcrumb trail of links separated by chevrons, root first. Every crumb but the last calls `handler` (a Public Sub or Function on the form taking the key); the last is the current page in `CLR_FG`. Crumbs are as wide as their text (`MeasureText`); a path wider than `w` folds its middle into an ellipsis whose tooltip names the folded crumbs. Build `slots` (2 to 12) for the deepest path and change it with `SetBreadcrumb`. |
| `Stepper prefix, x, y, w, current, handler, "Caption", ...` | Step indicator for a wizard: 2 to 8 numbered circles (28px) with captions below, joined by connectors, sharing `w` (64px or more each, 56px tall). Done steps are `CLR_PRIMARY` with a check mark and a `CLR_PRIMARY` connector, the current step `CLR_PRIMARY` with its number and a bold caption, later steps a `CLR_INPUT_BORDER` ring. `current` is 1-based (steps + 1 is all done). `handler` (a Public Sub or Function taking the step number, or "") runs when the user clicks a done step. |
| `Accordion prefix, x, y, w, oneOpen, "Title|sourceObject|height px[|open]", ...` | Stacked sections, each a 40px header (title, chevron, hairline) over a body subform that a click on the header shows or hides, moving the sections below. `oneOpen:=True` keeps one open at a time. Put it last in its column: only its own parts move. The form's section is made tall enough for every body open at once. A body with no source object is white in every palette, so show a `BuildBlank` form until the app sets its own. |
| `BuildBlank finalName, w, h[, back]` | A blank form with no controls, `w` x `h` of `back` (`CLR_BG`; `CLR_DIALOG` in a dialog), painted with the palette, for a subform the app fills later. Build it before the form that shows it, as with `BuildGrid`. |
| `Avatar nm, src [, x, y, d]` | A person's initials in a circle for a name field (`owner`, `[owner]`) or expression (`=[first] & " " & [last]`), 32px by default, in a detail panel or on every row of a continuous form. Each name keeps one of five soft badge tones (`AvatarTone`: the info, success, warning and two severity badge pairs, which keep their contrast in every palette); an empty name is secondary. `AvatarInitials` gives the first letters of the first and last words. |
| `StatTile nm, label, src, x, y, w [, h, delta, caption, glyph, fmt, upIsGood]` | Dashboard stat tile: a rounded card with a muted label, a 22pt value (a field or `=` expression, formatted with `fmt`), an optional MDL2 icon top right, and an optional change badge (`delta`, a percent: an arrow and the number on a success, destructive or secondary pill, `StatDelta`/`StatTone`; `upIsGood:=False` for counts where down is good) with a caption beside it. 112px tall. Call `Recalc` when the data changes. |
| `EmptyState nm, x, y, w, glyph, title, text [, actionCap, onClick, shown]` | What an empty list shows: a muted MDL2 icon in a 48px soft circle, an 11pt title, a two-line muted explanation and an optional outline button, centered, about 180px tall. Show it in place of the list with `ShowEmpty`. |
| `PickBox nm, keyField, rowSql, x, y, w [, h, placeholder]` (modMenu) | Searchable picker for a list too long to scroll: the box `nm` the user types into, and a hidden `nm & "Key"` bound to `keyField` (`""` for an unbound dialog) holding the pick. `rowSql`'s first column is the key, its second what the box shows, and every column after the key is searched with LIKE *text*; leave ORDER BY out (raises error 5): the list is ordered by the second column. As the user types, the first 8 matches drop down under the box (`dlgPick`, `BuildPickDialog`) without taking the focus, the top one lit; Up/Down move, Enter or a click picks, Esc closes, Down opens it. Leaving the box puts back the picked row's text; leaving it empty clears the pick. The form's code adds `KitPickKey Me.nm, KeyCode` to the box's KeyDown and, on a bound form, `KitPickShow Me.nm` to Form_Current (an unbound dialog calls it after setting the key). Single forms and dialogs only: on a continuous form the list would sit under the first row. |
| `PersonPickBox nm, keyField, x, y, w [, h]` (modPersonnelUI) | A `PickBox` of the active people in the Personnel file: "Smith, John (LT)" with the sign-in name on the right; the key is `person_id`. |
| `SearchBox nm, x, y, w, handler [, placeholder, h]` | Search field with a magnifier inside its left edge, a placeholder, and a clear mark inside its right edge once there is text. `handler` (a Public Sub or Function on the form taking the text) runs as the user types and with "" when the clear mark empties it. The focus ring is on its frame. |
| `Rating nm, src, x, y [, stars, size, readOnly, onChange]` | Star rating for a number field: 3 to 10 stars (5 by default), filled `CLR_AMBER_500` up to the value and outlined `CLR_MUTED_FG` after it, each star a named Tab stop with a focus ring around the row. A click sets it; a click on the value clears it. `readOnly:=True` shows the stars only, for every row of a continuous form. |
| `Slider nm, src, x, y, w [, minV, maxV, stepV, onChange, showValue, fmt, h]` | Stepped slider for a number field: a 6px track filled `CLR_PRIMARY` to the value with a ringed knob (`SliderPng`), 2 to 41 steps; a click on the track moves to the nearest step. `showValue` adds the value at the right. Arrow keys need the form's KeyDown to call `SliderStep`. Single forms only. |
| `TabStrip x, y, w, handler, "key\|Caption", ...` | Tab strip of labels with underlines. `"key\|Caption\|n"` shows a count, "Caption (n)". Show the open tab with `SelectTab` (on load too). The tabs may be one array, as for `ChipRow`, `Breadcrumb` and `Accordion`. |
| `ChipRow prefix, x, y, handler, "Caption", ...` | Filter chips in a row, each as wide as its caption and a two-digit count (`ChipWidth`), 6px apart. A click calls `handler` (a Public Function on the form) with the chip's number from 0. Paint the one that is on with `ChipOn` (on load too). Returns the x after the last chip. |

**Page furniture**

| Builder | What it does |
|---|---|
| `PageHeader title, tip` | Page title with a "?" explanation mark |
| `TitleTip` | "?" mark placed after any title |
| `AccentBar` | Left accent bar beside section titles (dark palettes only) |
| `ContextBanner` | Inset banner showing the current record, with an optional pill |

**Tables and conditional colors**

| Builder | What it does |
|---|---|
| `BuildGrid name, cols, w [, rowLines, back, zebra, rowPx, fit]` | Styled read-only table subform. Columns are `"field\|caption\|width px\|options"`; options `r` right, `c` center, `b` bold, `m` muted, `p` status pill (`StatusVariant`), `w` wrap onto `rowLines` lines instead of cutting text off, `s` mark the text matching the page's search (`GridHighlight`). `zebra` fills every other row, `rowPx` sets the row height, `fit` lets `GridFit` scale the columns. Clicking a row selects and opens it: no open buttons. |
| `GridHeaders prefix, cols, x, y [, parentCtl, band, w, sortSf, filterSf, onFilter, fit, resizeSf]` | Column captions above a `BuildGrid` table, each as wide as its cells. Pass the table's width as `w` so the last caption reaches the table's edge, and `fit:=True` for a `fit` table. `band:=True` puts them on a filled strip. `sortSf` (the table's subform control) makes them sort the table on click, again to reverse, with an up/down arrow; a fifth column part names a different sort field. `filterSf` (the same control) adds a funnel to each field column's caption that filters the table by the column's values (`GridFilter`); `onFilter` names a Public Sub on the form called with the subform control's name after the user changes a filter. `resizeSf` (the same control, `fit` tables only) puts a thin divider in the gap after each caption; dragging it changes that column's width, saved per Windows user (`GridSizeDown`). |
| `CF c, expr, back, fore [, bold]` | Expression-based conditional format |
| `BadgeCF c, field, value, variant, ...` | Rounded badge colors keyed on a status field |
| `BandCF c, field` | Status band pill colors |
| `RoundCF` / `PillLabel` | Rounded pill image behind a control (bound, or painted in code) |

**Layout helpers**

| Builder | What it does |
|---|---|
| `Anchor c, h, v` | Anchoring. 0 is left/top, 1 is right/bottom, 2 is both. |
| `k = BuiltNames()` ... `AnchorBuilt k, h, v` | Anchor every control made since `BuiltNames`, so an element of several parts (a search box, a stepper) moves with the window as one. Stretch (2) only an element of one control; a card takes its own anchors. |
| `TabOrder Array(name, ...)` | Tab order: each element (a control, or one whose parts are named `<name>_...`) takes the next tab positions after the focus sink, its parts in the order they were made. |
| `VCenter` | Vertically center single-line text |
| `Ev c, "OnClick", ...` | Point event properties at the form module's handlers |

**Run time** (modKitUI, modGridOut, modGridCols, modGridFilter, modKitHelp, modKitLocks, modKitUtil, modBackdrop)

| Helper | What it does |
|---|---|
| `GridFit sf [, prefix]` | Scale a `fit` table's columns, and its `GridHeaders` captions, to the subform's width. Call it from the host's `Form_Resize`. |
| `ChooseGridColumns sf [, prefix]` (modGridCols) | A Columns button's click: let the user hide, show and reorder a `fit` table's columns (and its captions) in `dlgColumns`, and save the choice per Windows user and table |
| `RestoreGridColumns sf [, prefix]` (modGridCols) | Put back the user's saved column layout, widths included. Call it once the table's record source is set, and after anything that shows its captions again. |
| `GridColumnsMenu btn, sf [, prefix]` (modGridCols) | A Columns button's click on a table whose widths can be dragged: a menu with **Choose columns…** (`ChooseGridColumns`) and, once a width was changed, **Reset widths**. Needs `dlgMenu` as well as `dlgColumns` |
| `ResetGridWidths sf [, prefix]` (modGridCols) | Put a table's columns back to their design widths, keeping the order and hidden columns the user chose |
| `ResizeGridColumn sf, prefix, col, dx` (modGridCols) | Make column `col` `dx` twips wider (narrower when negative) as shown, taking the width from the shown columns to its right (at most what they have above their least width; the last shown column, whose edge is the table's, stays), and save it. Hidden columns keep their saved widths. What a grip's drag does; for code and tests. A column stops at 40px, or at its design width when that is less. |
| `GridColumnRange sf, col, less, more` (modGridCols) | How far column `col`'s right edge can be dragged, in twips: `less` (0 or negative) to the left, `more` to the right |
| `GridHighlight sf, term` | Mark `term` in a table's `s` columns, in `CLR_WARNING_FG` on `CLR_WARNING_BG`, ignoring case. Call it with the search box text whenever the search changes; `""` clears the marks. Print and export show the plain text. |
| `GridScroll g` | A `BuildGrid` table's OnCurrent (set by `BuildGrid`): show its vertical scroll bar only when its rows overflow |
| `GridScrollAll frm` | `GridScroll` for every table on a window and the forms in it. Call it from the window's `Form_Resize`. |
| `GridFilter host, sfName, prefix, col` (modGridFilter) | A caption funnel's click (set by `GridHeaders ..., filterSf`): list the column's values in `dlgFilter` (those the other filters leave, plus those the column's own filter keeps, in the column's sort order, blanks last) and show only the rows whose value the user keeps ticked. Ticking every value removes the filter. While the column is filtered the funnel shows white on a primary-color chip. |
| `SetGridFilter sf, where` (modGridFilter) | The page's own filter (search, chips) for a table with funnels: the table shows rows matching `where` and every header filter. Use it instead of setting the table's `Filter`, which would replace the header filters. |
| `SetColumnFilter sf, prefix, col, keep` / `ClearGridFilters sf` (modGridFilter) | Filter a column to the values in the array `keep` in code (`Empty` removes it), or remove every header filter. `GridFilterWhere sf` returns the header filters for counting rows. |
| `GridSort host, sfName, prefix, col` | A sortable `GridHeaders` caption's click (set by `GridHeaders ..., sortSf`): sort the table by that column (ties in id order), or reverse it, and move the arrow; a paginated table goes back to page 1. Call it to sort in code so the arrow matches. |
| `SelectFirstRow sf` | Select a table's first row and call the host's `GridClick`, as a click would. Returns the id, or Null for an empty table. |
| `ShowDetail host, detailCtl, formName, where [, emptyCtl]` | List/detail pages: show the matching record in the detail subform, saving a changed one first, and hide the empty state. Returns False, changing nothing, when the detail form refuses the save (its `BeforeUpdate` cancels, e.g. `CheckRequired`). |
| `ClearDetail host, detailCtl [, emptyCtl]` | Empty the detail subform and show the empty state. Returns False like `ShowDetail`. |
| `SaveDetail host, detailCtl` | Save the detail subform's changed record before a page change that doesn't go through `ShowDetail` (a filter chip). Returns False when the detail form refuses. |
| `PickDate frm, nm` | A `DateBox` calendar button's click: open the kit's date picker (`dlgDatePick`) for box `nm` and write the chosen date into it (not while the box is disabled or locked, or its form is read-only) |
| `SplashStatus msg` | Show what start-up is doing on the splash screen's status line, "Opening the data file...". Does nothing once the splash has closed. |
| `CloseSplash` | Close the splash screen now. `KitMsgBox` calls it, so a start-up message never opens behind the splash; call it yourself before a plain `MsgBox` or a file dialog at start-up. |
| `ToggleSwitch frm, nm` / `ToggleFocus frm, nm, hasFocus` | A `Toggle`'s click and focus handlers (set by the builder): flip the value and call `onChange` (not while its value is locked or its form is read-only); show the switch's focus ring and take an input's `FocusRing` off |
| `SegmentClick frm, nm, key` / `SetSegment frm, nm, key` / `SegmentValue(frm, nm)` | A `Segmented` option's click (set by the builder): pick `key`, move the thumb and call `onChange` (not when `key` is already picked, while `<nm>_val` is disabled or locked, or on a read-only form). `SetSegment` picks in code without calling `onChange` (error 5 for an unknown key); `SegmentValue` returns the picked key as text. The focus ring is `ToggleFocus`, as for a `Toggle`. |
| `ShowAlert frm, nm, msg [, variant, title]` / `HideAlert frm, nm` / `AlertShown(frm, nm)` | Show an `Alert` with a new message, variant and title ("" for none; the message moves to fit) in the current palette, hide it (its close mark calls `HideAlert`), or ask whether it shows. Error 5 for an unknown variant. |
| `SetBreadcrumb frm, prefix, "key|Caption", ...` / `CrumbClick frm, prefix, i` | Show a new path on a `Breadcrumb` (error 5 for more items than slots), and a crumb's click (set by the builder): call the handler with the crumb's key, except on the current page. |
| `SetStep frm, prefix, current` / `CurrentStep(frm, prefix)` / `StepClick frm, prefix, i` | Move a `Stepper` to a step (error 5 out of range), read it, and a step's click (set by the builder): call the handler for a done step. |
| `OpenSection frm, prefix, i, isOpen` / `SectionOpen(frm, prefix, i)` / `AccordionClick frm, prefix, i` | Open or close an `Accordion` section and move the ones below (in a one-open accordion, opening one closes the others; error 5 for a missing section), ask whether it is open, and a header's click (set by the builder). |
| `ShowEmpty frm, nm, isShown [, title, text]` | Show or hide an `EmptyState`, optionally with a new title and text. |
| `SearchText(frm, nm)` / `SetSearch frm, nm, text` / `SearchClear frm, nm` | A `SearchBox`'s text (what is typed so far while it has the focus), set it in code and call its handler, or empty it as its clear mark does. |
| `RatingClick frm, nm, i` / `SetRating frm, nm, v` / `RatingValue(frm, nm)` | A star's click (set by the builder), set a `Rating` in code (no `onChange`; error 5 out of range), and read it. |
| `SliderClick frm, nm, i` / `SliderStep frm, nm, delta` / `SetSlider frm, nm, v` / `SliderValue(frm, nm)` | A step's click (set by the builder), move by steps (for the form's arrow keys), set it in code rounded to a step and kept in range (no `onChange`), and read it. |
| `MarkDate d, label` / `ClearMarkedDates` | Mark an app date (a deadline, a drill) on the date picker with a tooltip label; a second label on the same day is added after "; ". Set marks before the picker opens, for example at startup from the app's deadlines table. |
| `FederalHoliday d` | The US federal holiday on day `d`, on its observed day (a Saturday holiday on Friday, a Sunday one on Monday, "(observed)" added), or "". The date picker marks these on its own. |
| `ToggleSecret frm, nm` | A `SecretBox` eye button's click: show box `nm`'s text if hidden, hide it if shown, and put the focus back in the box |
| `HideSecrets frm` | Hide every `SecretBox` on a form again. Call it from the form's `Form_Current` so the next record opens hidden. |
| `FocusRing frm, nm, isOn` | The GotFocus (`True`) and LostFocus (`False`) that `Txt` and `Cbo` set: a `CLR_PRIMARY` border on the field being typed in, and the border it had before (a required field's red outline too) when it loses the focus. Only the border color changes, so nothing moves. Not on locked fields, read-only forms or continuous-form rows. One field is ringed at a time. A form that handles a kit input's GotFocus or LostFocus itself calls it from that handler. |
| `FocusRingEnter frm, nm` / `FocusRingClear` | The Enter and Exit that `SubF` sets, so a field inside a subform loses its ring when the focus leaves the subform and gets it back on return (Access fires no LostFocus or GotFocus for it then). `FocusRingClear` is also the GotFocus of `Btn`, `Chk`, `Lst` and the focus sink. |
| `KitMsgBox msg [, style, title]` | `MsgBox` in the kit's look, centred over Access (a `MsgBox` is centred on the monitor, so on a large or second screen it opens outside Access). Takes OK, OK/Cancel, Yes/No and Yes/No/Cancel, the four icons and `vbDefaultButton2`/`3`, and returns what `MsgBox` would. Anything else, or a dialog that isn't built yet, falls back to `MsgBox`. Use it in the app's `Notify` and `HandleError`. |
| `KitInputBox prompt [, title, defaultText, masked]` | `InputBox` in the kit's look, centred over Access like `KitMsgBox`. Returns the text typed on OK ("" when left empty) or Null on Cancel or Esc. `masked:=True` shows each character as * for a PIN or password. A dialog that isn't built yet falls back to `InputBox`, except a masked question, which returns Null and is logged rather than shown in plain text. |
| `CheckRequired frm, fields` | Save check: outline every empty required input in `CLR_DESTRUCTIVE`, list them in one `KitMsgBox` and focus the first. `fields` is `"txtName=Item;txtOwner=Owner"` in tab order. Returns True when all are filled; a filled input gets its normal border back. `RequiredMissing` does the same without the message and returns the list. A `BeforeUpdate` that cancels with its own message calls `KitRefuseSave` first, so `SaveDetail` and `KitSaveRecord` treat whatever error Access raises (2465 while the focus is still in the subform) as that refusal. |
| `KitHelp [topic]` (modKitHelp) | Open the help window on `topic`, or on the topic for what the user is looking at: the active form's `HelpTopic`, then frmMain's `HelpTopic`, the page in its `sfPage`'s `HelpTopic`, frmMain's `PageKey`, else the first topic. Already open, it switches topic. Use `=KitHelp()` on a Help link; F1 calls it through `BuildHelpKey`'s macro. Over a modal dialog it opens as a dialog, so it can take the focus. In the window, typing in the search box narrows the list to the topics whose title or text contain the words (literally, ignoring case) and marks them in the topic shown; Enter opens the first match. |
| `LoadHelpTopics path` (modKitHelp) | Build step: load the help file into `zz_help`, and a copy into `zz_help_build` that `KitHelpSync` seeds the shared table from. Format: `=== key \| Title` starts a topic (a dotted key `page.tab` is indented under its parent), `# Heading`, `- bullet`, `**bold**`, other lines are paragraphs ending at a blank line, and lines above the first topic are notes. Raises error 5, naming the line, for a topic line without `\|`, an empty, repeated (ignoring case) or over-32-character key, or an over-80-character title. |
| `KitHelpSync [table]`, `KitHelpSave key, title, body [, table]`, `HelpSharedTableSql [table]` (modKitHelp) | Help the admin edits in the app. `HelpSharedTableSql` is the CREATE TABLE for the shared table (`help_topic`: zz_help's columns plus `updated_at`, `updated_by`), for the app's data file script. `KitHelpSync`, at start-up once the data file is found, adds the build's topics (from `zz_help_build`) the shared table lacks (all of them the first time; the admin's text is never replaced; delete a topic's row to take help.txt's wording again), each just after the build's topic before it, and copies the shared table into `zz_help`; it returns how many it added. `KitHelpSave` writes a topic (text in the help file's markup) to the shared table, stamped with `KitUser` and the time, and to `zz_help`, so F1 shows it at once; a new key goes after the last topic, or a key with a dot after the last topic under its parent. Error 5 for an empty or long key or a long title. Without the linked table both only touch `zz_help`. |
| `KitExecute(sql)` (modKitLocks) | Run an action query with `dbFailOnError`, retrying up to `LOCK_TRIES` (5) times, each wait longer, while its records are locked. Returns the records changed. When the locks don't clear it raises the lock error with "Another user is saving the same records right now..." for `HandleError` to show; other errors are raised unchanged. |
| `KitSaveRecord(frm)` (modKitLocks) | Save a bound form's changed record, retried while locked. True when saved or unchanged; False when the form refused, the user answered a write conflict, or the lock didn't clear (the user is told). |
| `LockWait(errNum, attempt)` (modKitLocks) | In an error handler: for a lock error with retries left, wait, count it in `attempt` and return True so the handler can `Resume` and try again. |
| `KitNoteRecord frm` (modKitLocks) | A bound form's `Current` and `AfterUpdate`: note the record as loaded or just saved (one note per open form). Without it a conflict keeps Access's own window. |
| `KitNoteEdits frm` (modKitLocks) | A bound form's `BeforeUpdate`: note which fields the user changed since `KitNoteRecord`, so a write conflict can name them and put back only those. |
| `KitFormError frm, DataErr, Response` (modKitLocks) | A bound form's `Form_Error`: a write conflict (7787, 7878) in a `KitSaveRecord` save drops the user's changes, reads the record again (the other user's saved version) and asks in a `KitMsgBox`, naming the fields the user changed, whether to put those back on top (Yes; they save again; the other user's changes to other fields stay) or keep the other user's version (No). A save Access starts itself (moving to another record, closing) keeps Access's own Write Conflict window. A lock error says to wait a moment and save again, keeping the changes. Other errors are left to Access. |
| `KitToast msg [, variant, ms]` | A message that doesn't interrupt: a toast in the bottom-right corner of `frmMain` that fades after `ms` milliseconds (default 3000) without taking the focus. `variant` is `success`, `info` (default), `warning` or `destructive` and sets the icon and accent bar. Up to 3 lines; a new toast replaces the one showing; a click closes it. Use it to confirm what the user just did ("Saved"); anything they must read or answer goes in `KitMsgBox`. If `dlgToast` isn't built, the message goes to the status bar. |
| `KitBusy msg` / `KitBusyEnd` | Show that the app is working: the app is dimmed and `msg` shows in a small pop-up in the middle of it, with a bar sliding under the text, until `KitBusyEnd`. Pair every `KitBusy` with one `KitBusyEnd`, on the error path too (`KitBusyEnd` never raises but resets `Err`: read `Err` first; the pattern is above `KitBusy` in modKitUI). Busy work inside busy work shares the pop-up and its message comes back when the inner work ends. The pop-up never takes the focus, and clicks and keys on the app are blocked until it closes (so work can't start twice while the busy work calls `DoEvents`); the bar moves while the work calls `DoEvents`. The kit calls it itself around `KitRelinkAll`, `LinkPersonnelFile`, `ExportGrid`, `PersonnelImport` and `KitExecute`'s lock retries. Without `dlgBusy` the message goes to the status bar, with no dim or block. `KitBusyDepth()` counts the `KitBusy` calls still open. |
| `RunDialog(name [, openArgs, dimBehind])` | Open a modal dialog and return True when it set `TempVars("DialogResult") = "ok"`. The app behind it is dimmed while it is open (pass `dimBehind:=False` to skip), and the dim comes off when it closes or fails to open. |
| `DimApp` / `UndimApp` | Dim the Access window with a see-through layer of `CLR_SIDEBAR`, and remove it. Pair every `DimApp` with one `UndimApp`, on the error path too; nested dialogs share one layer. Only needed for a modal form opened without `RunDialog` or `KitMsgBox`. Dialogs built with `NewDialog` call `BackdropOnClose` as they close, which removes a dim a VBA reset left behind. |
| `SetCount ctl, n` | Show a count after a tab or chip caption, "Name (n)" |
| `StyleChip lbl, isOn [, n]` | Filter chip on or off, with an optional count |
| `ChipOn frm, prefix, i` / `SelectTab frm, key` | Turn chip i of a `ChipRow` on and the others off (-1 for none), and show tab key of the form's `TabStrip` as the open one |
| `SetVisible c, v` | Show or hide a control, moving the focus away when it or a control inside it has the focus (avoids error 2165) |
| `SetEnabled c, v` | Enable or disable a control, moving the focus away when it has the focus (avoids error 2164) |
| `PrintGrid gridForm, title [, subtitle]` | Print preview of a table's rows as shown, with its captions; landscape when wide |
| `ExportGrid gridForm, path` | Write a table's rows as shown to CSV, or to Excel when `path` ends in `.xlsx`. Returns the row count. |

## Shared table policy

### Text fitting without table dependencies

`modTextUI` can be imported alone. Its only application hook is
`MeasureText(text, size, weight)`, which must measure Segoe UI text in twips.
Access's normal form/control types and `Nz` are also required.

Apps without an existing measurement hook can import the optional Windows adapter
`kit/adapters/modTextMeasure.bas`. It measures Segoe UI through GDI, supports
32-bit and 64-bit Access, and returns twips using a canonical 96 DPI font.
Import it **instead of** an existing `MeasureText` implementation to avoid a
duplicate public name. Adapters are outside `kit/modules` and are not imported
automatically. The native test's `-UseGdiMeasurement` switch imports this adapter,
removes its test stand-in, and checks proportional character widths before
running the complete fixture.

- `FitSingleLineText(value, width [, size = 9, weight = 400])` replaces line breaks
  with spaces and returns measured text with an ellipsis when it does not fit.
  Width is the available text area in twips, excluding control margins. A null
  value or a width too small for the ellipsis returns an empty string. Keep the
  original bound value intact and available in the record editor.
- `FitHeaderText(heading, fullCaption [, preferredSize = 9, minimumSize = 8])`
  fits the caption to the control's inner width, reducing the font to the supplied
  minimum before ellipsizing. Pass the original caption on every resize so a
  wider column restores its complete text and preferred font. The native tooltip
  retains up to 255 characters of the full caption. Use a Segoe UI label or button
  with margin properties.

Native `ControlTipText` is shared across repeated instances of a continuous form
control. It cannot reliably reveal each hovered row's bound value. Use header
tooltips for captions and the record editor for complete row values.

Use pills for finite categories, statuses and filter tags. Leave names, free text,
dates and numeric progress as plain text. Use TagWidth(values) or TableTagWidth(form,
field) to measure the widest category, then use ColumnPillPng with that width for every
pill in the same row or column. Text measurement comes from the app's MeasureText hook.

BuildGrid keeps read-only cells out of the tab order. Non-clickable cells are disabled
and locked; clickable cells move focus to txtFocusSink before the parent callback.
subGrid resolves its hosting control by form instance, even when reused twice.

Call ResizeGrid on resize, then AlignGridHeaders with the corresponding txtCol names.
The column option t gives Action/Description fields three shares of extra width.
CenterTableCell gives native bound values one centered line; open the record editor to
read or edit longer values. Keep multiline editors outside the continuous table.

RoundedCard / ResizeRoundedCard regenerate the background (RoundedCardPng) at the actual control size,
so corners remain rounded when a panel expands. Native image/subform borders stay off.

### Pagination is optional for each table

GridFooter subName, prefix, keyField, enabled builds the parent footer. enabled defaults
to False. A hosting subform Tag of Pagination:on enables it; unmarked tables retain
their full height and normal scrolling. SetTablePagination changes this token without
affecting other tags. Mark mainly full-height roster tables; omit it on short detail tables.

Call LayoutTableFooter from the host load/resize handler after sizing the table. It
reserves footer space only when enabled, preserves the scoped filter, and restores both
height and all matching rows when disabled. The source must have a stable ORDER BY and
a unique non-null key. Use TableFullFilter for exports and reports so every matching
record is included, regardless of the visible page.

Example build:
    SubF "sfRoster", "subRoster", px(24), px(100), px(700), px(400)
    GridFooter "sfRoster", "roster", "id", True

Example host resize:
    ResizeGrid Me.sfRoster.Form, Me.sfRoster.Width, columns
    AlignGridHeaders Me, "sfRoster", "head", Array("txtCol0", "txtCol1")
    LayoutTableFooter Me, "sfRoster", "roster", "id"

Use CountedCaption("Transfer", 5) for one-line filter captions. Give a filter group
the width of its widest measured caption and use one row when space permits.

LayoutFilterRow measures the widest counted caption and gives each filter the same width. LayoutNumberedTimeline keeps circle and number dimensions fixed while distributing labels and connector lengths across the available width. See tests/README.md for the native Access checks.

## Licence

MIT. See [LICENSE](LICENSE).
