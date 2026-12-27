# Changelog

## [Unreleased]

### Fixed

- Never remove or change the capture lock of another owner.
- Stop a guide capture that loses its lock, and keep other files.
- Clean up without an error when the capture lock file is removed.
- Keep app run output out of the guard tests.
- Remove test stubs correctly in Windows PowerShell 5.1.

## [2026.12.24.0046] - 2026-12-24

## 8 fixes for CSV export, template values and the connection change

### Changed

- Put a quote before a CSV cell that starts like a formula.
- Replace the CSV file in one step, so an interrupted export keeps the old file.

### Fixed

- Restart the tool correctly when its folder name has a space.
- Stop the rules load first when the connection changes in Options.
- Reset the rules index as a synchronized table after a connection change.
- Expand template placeholders in one pass, so a value cannot add a placeholder.
- Keep a lone minus or plus sign in a CSV cell without a quote.
- Show only the write error when a CSV export path has an illegal character.

## [2026.12.19.0045] - 2026-12-19

## The Collections subtitle stays the same after a view change

### Changed

- Write filter entries, progress titles and file types in Title Case.
- Update the guide images.
- Update the shared library.

### Fixed

- Show the same Collections subtitle at start and after a view change.

## [2026.12.13.0044] - 2026-12-13

## New collections and query rules show in the window

### Fixed

- Add a new collection to the list after its creation.
- Show the name and the query of each query rule.

### Changed

- Retake the guide images with the current application.

## [2026.12.12.0043] - 2026-12-12

## 1 change: an updated shared library

### Changed

- Update the shared library copy. It can give the text of an error code.

## [2026.12.12.0042] - 2026-12-12

## 32 tooltips reworded in Collection Manager

### Changed

- Reword 32 tooltips so every tool says the same thing in the same words.
- Say "dialog" in dialog button tips, and name ConfigMgr in ID column tips.
- Add tooltips to controls that had none.

## [2026.12.10.0041] - 2026-12-10

## 4 states shown for each pasted device name before a write

### Added

- Paste a list of device names, and see which names are ready, missing, ambiguous or already members before you add them.

### Changed

- Update the shared library copy to 2026.12.08.0134.

## [2026.12.07.0040] - 2026-12-07

## 0 internal references left in the lexicon copy

### Changed

- Remove internal references from the lexicon copy.
- Load the shared library under a portable PowerShell 7.

## [2026.12.07.0039] - 2026-12-07

## Drops 6 more secret names when site data is copied

### Changed

- Drop six more secret names from the shared site file copy.

## [2026.12.05.0038] - 2026-12-05

## 11 fixes: the connection works with a site saved twice

### Fixed

- Connect when the ConfigMgr console saved one site twice.
- Keep a drive for the other form of the server name only when confirmed.
- Name the site server in the connection log line.
- Reconnect when SUITE_CM_PROVIDER names another server and no provider is given.
- Correct the 2026.12.01.0037 note: a write dropped while connecting can have read the site.
- Refuse a connection to another site than the one asked for.
- Reconnect when the site drive names another server than the provider.
- Write the shared site file from one process at a time.
- Report a save that could not update the shared site file.
- Retry old site data after a conflict, and keep files already copied.
- Write a warning to the log when settings are not saved completely.

## [2026.12.01.0037] - 2026-12-01

## 19 changes: collection changes off the window thread, tooltips and fixes

### Changed

- Run query rule and saved query changes in the background with Cancel.
- Run new, copy, delete and evaluate collection in the background with Cancel.
- Run the reads that follow a collection change in the background.
- Wait for a running member change when Edit Membership closes.
- Log the members that were not removed.
- Make no site connection on the window thread after Connect or Refresh.

### Added

- Add tooltips to the dialog buttons and the expanded query box.
- Add a tooltip to the list of query rules.

### Fixed

- Say in the log when a delete did not delete the collection.
- Stop saying that nothing changed when a closing window drops a write.
- Reject a handoff that is too deep to check.
- Reject a handoff that is an array.
- Read and write one file for a relative handoff path.
- Report an error that a site action writes without stopping, with the finished steps.
- Enter the site drive again when an earlier action left another drive current.
- Drop a site action at once when Cancel is selected while connecting.
- Dispose an abandoned background pipeline after it stops.
- Stop the queued items of a read-only action at Cancel.
- End the background session thread so the process no longer crashes on exit.

## [2026.11.24.0036] - 2026-11-24

## 1 correction: validation runs on the site

### Fixed

- Correct the About and description text: the WQL editor is local, validation runs on the site.

## [2026.11.22.0035] - 2026-11-22

## 1 change: reports and site settings are kept per site

### Changed

- Keep reports and site settings per site under the data folder.

## [2026.11.22.0034] - 2026-11-22

## 1 fix: a site with one saved query loads

### Fixed

- Load the Saved Queries list when the site has exactly one saved query.

### Changed

- Retake 3 guide images without a stray tooltip, with a neutral lab folder name.

## [2026.11.21.0033] - 2026-11-21

## 1 fix: the rules of a collection show again

### Fixed

- Show the rules of a collection in Query Rules and in the WQL Editor.

### Changed

- Retake the guide images for the rules list and the Preview Results grid.

## [2026.11.20.0032] - 2026-11-20

## 11 changes: one-query collection list, row preview, ConfigMgr wording

### Changed

- Open a grid of the returned rows from Preview Results.
- Show at most 200 rows and a Showing N of M rows line.
- Add Cancel for a long preview query.
- Write operational and parameterized templates in full on the status line.
- Use ConfigMgr terms in window text, README and guide.
- Correct the guide text next to the WQL buttons.
- Add tooltips to buttons and fields.

### Fixed

- Load the collection list with one query, and load rules in the background.
- Stop a collection list load after 180 seconds with a message.
- Show the error, not zero rows, when a preview query fails.
- Stop only the processes the guide capture tool started.

## [2026.11.18.0031] - 2026-11-18

## 13 changes: ranged member loads, Cancel, 1080p layout

### Changed

- Retake the 56 guide images and the README screenshot at the 1080p work area.
- Compact 1080p layout: 36 px sidebar buttons, 26 px controls, 24 px grid rows.
- Open maximized on first start; the Collections detail pane shares the free height.
- Capture the guide maximized and report one verdict with the image count.

### Added

- Add density and vacant-area window tests, and a guard for uncaptured guide images.
- Add the Title Case guard (D-12) to the theme guard tests, and drop the stale inactive title bar note from the test plan.
- Add a Cancel button to the progress overlay of the load: it stops the running read without blocking the window, drops the background runspace and leaves the data of the last load as it was.

### Fixed

- Draw grid column headers in the case of their text (Title Case), not in capitals. A window test reads the drawn header text of every view in both themes.
- Vendor the SuiteCommon dialogs that take ThemedButtonStyle.
- Vendor SuiteCommon with the atomic settings save: the settings file is written to a temp file and replaced in one step, so a failed write cannot leave it truncated.
- Capture tool lock follows D-16: the lock text is owner|pid|start, a lock is stale only after 30 minutes with no running owner process, a live owner lock is never removed, a removed lock is reported, and the holder refreshes it.
- Load the members of a collection and the Edit Membership list in the background, in ResourceID ranges with a retry of transient faults, so a large collection no longer freezes the window; a range that fails gives a note and the rest still shows. The collection and folder reads retry too.
- Add and remove of direct members in the Edit Membership dialog run in the background (own runspace, one write at a time, buttons off while it runs), so the window no longer waits for the site.

## [2026.11.15.0030] - 2026-11-15

## 5 disabled controls now dim

### Fixed

- Dim disabled text boxes and combo boxes in the main window.

### Changed

- Treat disabled controls as exempt from 4.5:1 text contrast and require them to look dimmed.

## [2026.11.15.0029] - 2026-11-15

## 56 guide images retaken with pressed buttons that stay blue

### Fixed

- Keep pressed and hovered buttons blue; all button styles use the SuiteCommon templates.
- Close every window that a window test leaves open, also after a failure.

### Changed

- Sync SuiteCommon: light blue inactive title bar with dark caption text.
- Retake all guide images and the README screenshot, and map the README image to the capture.

### Added

- Check the body, inputs and title bar of every dialog against the theme.
- Test hover and pressed states of dialog buttons and add a guard for stray windows.
- Take the capture lock C:\guide\capture.lock in the guide capture tool, with a -LockWaitMinutes parameter.
- Add a guard test for the capture lock.
- Add Sync-ReadmeImages.ps1 and a guard test that the README image matches its capture.

## [2026.11.14.0028] - 2026-11-14

## 47 guide images retaken with bordered dialog buttons

### Changed

- Take the measurement of the button state and dialog chrome window tests from SuiteCommon (Get-SuiteButtonStateReport, Get-SuiteWindowChrome), and sync the vendored SuiteCommon.
- Sync SuiteCommon for dialog button borders and retake 47 guide images.

## [2026.11.14.0027] - 2026-11-14

## 1 new window test for button states

### Added

- Add a window test for the hover, focus and pressed states of buttons.

## [2026.11.14.0026] - 2026-11-14

## 1 new guard test

### Added

- Add a guard test for button styles.

## [2026.11.14.0025] - 2026-11-14

## 0 non-ASCII characters left in the PowerShell sources and the files they read

### Fixed

- Make PowerShell sources and the files they read plain ASCII, with an encoding guard.

## [2026.11.14.0024] - 2026-11-14

## 13 new version entries and 7 fixes for spacing, dialogs and buttons

### Added

- Add ConfigMgr client versions 2211, 2603 and 2609.
- Add Microsoft 365 Apps builds 2601 and 2604 to 2610.
- Add Windows 11 versions 26H1 and 26H2.
- Point the Not Latest client query at version 2609.

### Fixed

- Make the PowerShell sources and the files they read plain ASCII, and add the encoding guard.

- Fix the client build of ConfigMgr version 2309.
- Space the WQL Editor on a 4 and 8 px grid and label the query box.
- Show button borders at 1 px in gray, with no heavy black border.
- Give the Options dialog the shared title bar and chrome.
- Space the dialog labels on the 4 px grid; size New Collection to its content.
- Show the details pane in the UI font, with a Type column header.
- Add tests for the WQL spacing, the dialog chrome and the button style.
- Add guards for muted text brushes and the dialog theme call.

## [2026.11.14.0023] - 2026-11-14

## 3 fixes for contrast, shared styles and window tests

### Fixed

- Show the inactive title bar with white text at 4.5:1 contrast in both themes.
- Show text boxes, combo boxes and grid headers with the shared styles in both themes.
- Show window tests on screen when SUITE_VISIBLE_WINDOWS is 1; the default stays off screen.

## [2026.11.13.0022] - 2026-11-13

## 1 footer style for the status text and the site text

### Added

- Show the site code and the SMS Provider in the footer, for example `Site MCM`, a middle dot, and `cm01.contoso.com`. The footer shows `Site not set` while a value is empty. Select the text to open Options.
- Add a guard test for the footer: one status element, no font setting on it, the footer calls, and no editable site field outside Options.

### Changed

- Show the status text and the site text in the one footer style of SuiteCommon. The status text no longer sets its own font size.
- Refresh the vendored SuiteCommon library to release 2026.11.13.0082.
- Retake the user guide images and the README screenshot.

### Fixed

- Show page headers, status and About text in the normal weight, not bold.
- Add a guard test that fails when text other than a field title is bold.

## [2026.11.12.0021] - 2026-11-12

## 0 blue buttons with unreadable text in the light theme

### Fixed

- Show white text on blue buttons in the light theme.
- Show white text on selected grid rows and selected list, tree and filter items.
- Show the field titles in bold 14 pt. The values keep the normal style.
- Raise the dark theme button border contrast to 3:1.
- Use one short sentence for each tooltip.

### Changed

- Use one themed style for all buttons and selected states.
- Take the retaken guide images in both themes.
- Refresh the vendored SuiteCommon library to release 2026.11.11.0080.

### Added

- Add guard tests for the white text on blue, the equal fonts in both themes, the bold titles, the shared button style and the state contrast pairs.
- Add the Light theme check page and its images.
- Add the -OutDir parameter to the capture tool.

## [2026.11.07.0020] - 2026-11-07

## 1 opt-in decides the window tests

### Changed

- Run window tests only when the SUITE_ALLOW_WINDOW_TESTS opt-in is set.
- Remove the computer name check from Test-WindowTestsAllowed.
- Print one skip line in Invoke-Checks.ps1 when the opt-in is not 1.

## [2026.11.07.0019] - 2026-11-07

## 1 shared library refresh and window tests that cannot steal focus

### Added

- Add the Light theme check page with the colors that the capture read from the screen, and its images.
- Add a guard for the window tests. They open a window only when SUITE_ALLOW_WINDOW_TESTS is 1. Otherwise they report Skipped, and the console shows the reason. The CI workflow sets the variable.
- Add WindowGuard.Tests.ps1, which tests the guard and checks that every test file that can open a window carries it.
- Print one line in Invoke-Checks.ps1 when the window tests are skipped.

### Changed

- Refresh the vendored SuiteCommon library to release 2026.11.07.0075.

## [2026.11.07.0018] - 2026-11-07

## 2 fixes and a user guide

### Fixed

- Fix the start. The script called Add_Selected on a tab item, which has no such event, so the window did not open. It now loads the saved site queries when you select the Site Queries tab, with a SelectionChanged handler on the tab control.
- Show the tab headers in the theme text color, bold when selected, at size 13. The unselected headers failed the 4.5:1 contrast test and the MahApps default size of 26 made them much larger than the other text.

### Added

- Add the Light theme check page with the colors that the capture read from the screen, and its images.
- Add the user guide (docs/index.md) with images of the running window.
- Add tools/guide-capture, one command that regenerates every image of the guide on a lab computer.

## [2026.11.06.0017] - 2026-11-06

## 9 fixes in collection actions, exports and templates

### Fixed

- Fix Export CSV and Export HTML on the Collections view. The buttons called the export functions with a parameter that they did not have, so every export failed.
- Fix the Templates view. The loader passed -Path to functions that take -TemplatesPath, so no template loaded.
- Keep the old query rule when the site refuses the new one in Update Rule. The old rule was removed first and lost. It is now added back and the error says so.
- Apply the refresh type in Set-CollectionProperties. The parameter was accepted and ignored. A value other than 1, 2, 4 or 6 now throws before the site is called. Types 2 and 6 send a 7-day schedule.
- Add a device to a collection only by its exact name. A wildcard such as * matched many devices and added all of them. A name that matches no device or several devices adds nothing.
- Return the cloned collection from Copy-ManagedCollection. It returned the source collection. Read the template files as UTF-8, and stop an empty template file from giving one empty template.
- Show a message in Edit Membership when no device was added. The box was cleared and the log said it was added.
- Do not expand a token that a template parameter value introduces. The expansion is one pass over the template.
- Show the whole WQL editor button row at 1024 pixels wide. Update Rule and Remove were cut off. The row now wraps.

### Added

- Add the Light theme check page with the colors that the capture read from the screen, and its images.
- Support -WhatIf and -Confirm in every function of the module that changes the site.
- Export-CollectionCsv and Export-CollectionHtml accept -Collections and -Columns as well as -DataTable.

## [2026.10.25.0016] - 2026-10-25

## 1 fix

### Fixed

- Fix the collection picker returning a selection when closed with X.

## [2026.10.12.0015] - 2026-10-12

## 1 PowerShell 7 fix

### Fixed

- Keep the PowerShell 7 module roots when the tool runs under PowerShell 7.

## [2026.10.11.0014] - 2026-10-11

## 1 window fix

### Fixed

- Double-click the title bar to maximize or restore the window.

## [2026.10.11.0013] - 2026-10-11

## 1 suite update notice

### Added

- Add the Light theme check page with the colors that the capture read from the screen, and its images.
- Show a notice when a newer suite release is available; the launcher installs it.

All notable changes to Collection Manager are documented in this
file.

## [2026.10.07.0012] - 2026-10-07

### Changed

- Sync the shared SuiteCommon module to 2026.10.07.0049.

## [2026.10.07.0011] - 2026-10-07

### Added

- Add the Light theme check page with the colors that the capture read from the screen, and its images.
- Manage reusable site WQL queries from the WQL Editor: load, create, update, and delete saved queries, including their comments and query metadata.
- Load a saved site query into the editor and add its WQL as a membership rule on the selected collection.

## [2026.10.07.0010] - 2026-10-07

### Changed

- Add a separate Connect Site / Test Connection action so query and collection work does not require a full inventory refresh.
- Open one collection by ID in the WQL Editor and refresh its query rules without scanning the site.
- Keep new collection and query rule changes local to the affected collection instead of automatically refreshing the full inventory.
- Build the WQL collection tree only when that view is visible and use linear-time grouping for large sites.

### Fixed

- Avoid repeated array copies while parsing direct, query, include, and exclude rules during large inventory scans.

## [2026.09.21.0009] - 2026-09-21

### Fixed

- Use the site code and provider from the suite launcher when the tool has none saved.

### Changed

- Update the README screenshot.

## [2026.09.21.0008] - 2026-09-21

### Changed

- Use the product name Configuration Manager in the application and the documentation.
- Use date versions.
- Update the shared SuiteCommon module to 2026.09.21.0031.

## [1.2.3] - 2026-09-04

### Fixed

- **Version labels read the script header.** The sidebar version and the
  About panel carried literal version strings that no release updated;
  both now read the entry script's `Version` header at startup, so the
  window always names the version that is actually installed.

## [1.2.2] - 2026-09-04

### Changed

- **Vendored `SuiteCommon` 0.4.3.** The module repairs the process
  PSModulePath at import: a Windows PowerShell process launched from
  PowerShell 7 inherits the 7.x module directories, and the background
  runspace opened later autoloaded a Microsoft.PowerShell.Utility without
  Get-FileHash or ConvertFrom-Json, so background operations failed with
  an unrelated "term not recognized". A background runspace whose module
  import fails is disposed and the original error thrown instead of being
  returned as an opened but unusable worker.

## [1.2.1] - 2026-08-16

### Changed

- **Vendored `SuiteCommon` 0.3.2.** Window restore applies the saved
  geometry before maximizing, so un-maximizing returns to the saved size
  instead of the XAML defaults; background runspace bootstrap failures
  are named in the log instead of surfacing later as an unrelated
  "term not recognized".

## [1.2.0] - 2026-08-16

### Changed

- **Window chrome, theming, dialogs, background-work, and the collection
  widgets now come from the vendored `SuiteCommon` module** (0.3.0).
  The confirm dialog and collection picker/tree are the shared
  implementations (confirm call sites pass their owner explicitly).
  Behavior gains: hook state no longer leaks on window close, a
  maximized close persists the pre-maximize geometry, an off-screen
  saved position clamps into the nearest monitor, background teardown no
  longer blocks the UI thread, and the collection tree's filtered-count
  status line no longer receives a stray boolean ahead of the count.

## [1.1.0] - 2026-08-14

### Changed

- **Shared plumbing moved to the vendored `SuiteCommon` module.** Logging
  (`Initialize-Logging`, `Write-Log`) and CM site connection
  (`Connect-CMSite`, `Disconnect-CMSite`, `Test-CMConnection`) now load
  from `Lib\SuiteCommon\`, shared across the tool suite and synced from
  the suite-core repository instead of hand-edited per repo. Behavior is
  unchanged - same log format, same connection flow (globally scoped
  CMSite PSDrive, `Get-CMSite` verification) - and the connection now
  survives a stale drive whose provider connection died: `Connect-CMSite`
  tears it down and rebuilds it instead of failing.
- **Module manifest GUID corrected** to a unique value (it previously
  duplicated another tool's manifest GUID).

## [1.0.1] - 2026-05-04

### Changed

- **Operational template library expanded from 157 to 225 entries.**
  Source material (SystemCenterDudes) was last updated mid-2022 and
  did not cover incremental OS, Microsoft 365 Apps, or Configuration
  Manager releases since. Legacy entries (Windows XP/7/8, Server
  2003/2008, Windows Phone, retired Win10 builds, "CB/CBB" naming)
  are preserved for environments that still inventory them.
- **Clients Version | Not Latest** baseline updated from 2207 to 2509.

### Added

- Add the Light theme check page with the colors that the capture read from the screen, and its images.
- **Configuration Manager clients**: Clients Version | 2409, 2503,
  2509 (build prefixes 5.00.9132 / 9135 / 9141).
- **Servers**: Windows Server 2022 (build 20348) and Windows Server
  2025 (build 26100).
- **Workstations**: Windows 11 v25H2 (build 10.0.26200), Defender
  for Endpoint Onboarded / Not Onboarded (current naming for the
  same `AdvancedThreatProtectionHealthStatus` queries).
- **Systems | ARM64**: detects ARM64-based PCs via
  `SMS_G_System_COMPUTER_SYSTEM.SystemType`.
- **Microsoft 365 Apps Build Version**: monthly Current Channel
  builds 2208 through 2603 (43 entries).
- **Microsoft 365 Apps Channel**: Current Channel, Current Channel
  (Preview), Monthly Enterprise Channel, Semi-Annual Enterprise
  Channel, Semi-Annual Enterprise Channel (Preview), Beta Channel.
  These supersede the legacy "Office 365 Channel | Monthly /
  Semi-Annual" naming retired by Microsoft in September 2020.
- **Visio**: Installed (Any Edition), Subscription (Plan 1 / Plan 2),
  LTSC 2024, LTSC 2021, 2019.
- **Project**: Installed (Any Edition), Subscription (Plan 1 / Plan
  3 / Plan 5), LTSC 2024, LTSC 2021, 2019.

## [1.0.0] - 2026-05-02

Collection Manager is a MECM device collection manager with an
offline WQL editor and a 177-template library (157 operational +
20 parameterized; expanded to 225 + 20 in subsequent releases).
Extract the zip and run `start-collectionmanager.ps1`.

### Features

- **Collections view** -- master-detail grid of every device
  collection with name, ID, member count, limiting collection,
  refresh type, and comment. Text + membership-shape filters
  (Built-in / Custom / Empty / Has direct members / Has query
  rules). Detail panel tabs: Properties, Direct Members, Query
  Rules, Include Rules, Exclude Rules. Action bar: New, Copy,
  Edit Membership, Evaluate, Remove.
- **WQL Editor view** -- collection picker, query-rule list,
  monospace editor with Validate (`Invoke-CMWmiQuery`) and
  Preview Results actions. Add, Update, and Remove rules.
- **Templates view** -- Operational and Parameterized tabs over
  the shipped library; live parameter form with placeholder
  expansion; Copy to WQL Editor and Apply to Collection actions.
- **Template library**
  - 157 ready-made operational collection queries
    (`operational-collections.json`) adapted from SystemCenterDudes,
    grouped by category (Clients, Hardware Inventory, Laptops,
    Mobile Devices, Office 365, Servers, Software Inventory, System
    Health, Windows Update Agent, Workstations).
  - 20 parameterized WQL templates (`parameterized-templates.json`)
    with `{Placeholder}` substitution: Software Installed / Not
    Installed, OS Build, Client Version, Manufacturer, Model,
    HW/SW Inventory Not Reporting, AD OU, Created Within N Days,
    Chassis Type, TPM, Disk Space, RAM, IP Subnet, Domain, BIOS
    Version, BitLocker, Last Boot.
- **Modal dialogs** -- New Collection, Copy Collection, Edit
  Membership (direct add/remove with bulk confirm), Apply Template
  to Collection, themed Remove confirmations. All MetroWindow
  inline-XAML, theme-honoring, drag-fallback installed.
- **Safety** -- blocks deletion of built-in collections (SMS prefix),
  confirmation dialogs before every destructive operation, lazy
  member loads to keep refresh times bounded for large environments.
- **Export** -- CSV and HTML reports of collection metadata.
- **Core module** `CollectionManagerCommon.psm1` with 28 exported
  functions covering logging, CM connection, collection queries,
  CRUD, membership, WQL validation and preview, templates, and
  export.
- **WPF brand alignment** -- MahApps.Metro shell with sidebar
  navigation, glyph status (system-managed `...` for built-in
  collections), animated ProgressRing during refresh, log drawer,
  status bar, dark and light themes with runtime toggle, window-
  state persistence including legacy WinForms schema bridge.

### Stack

- PowerShell 5.1 + .NET Framework 4.7.2+
- WPF + MahApps.Metro 2.4.10 (vendored under `Lib/`)
- ConfigurationManager PowerShell module (CM console required on
  the host machine running this app)
