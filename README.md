# Collection Manager

[![Latest release](https://img.shields.io/github/v/release/jasonulbright/collection-manager?label=release)](https://github.com/jasonulbright/collection-manager/releases/latest)
[![Downloads](https://img.shields.io/github/downloads/jasonulbright/collection-manager/total?label=downloads)](https://github.com/jasonulbright/collection-manager/releases)
[![Platform](https://img.shields.io/badge/platform-Windows-0078D4)](#requirements)
[![License](https://img.shields.io/github/license/jasonulbright/collection-manager)](LICENSE)

Manage Configuration Manager device collections with a local WQL editor. Bypass the slow console query editor -- load all collections into a local grid, edit WQL queries in a fast monospace editor, validate and preview results (validation runs the query on the site), and apply changes in bulk.

Ships with a template library: 238 ready-made operational queries and 20 parameterized WQL templates.

![Collection Manager](screenshot.png)

The AppPackager Suite launcher chooses the site. The tool keeps its site settings and its reports per site under `%LOCALAPPDATA%\AppPackagerData\sites\<SITE>\tools\collection-manager`, copies the old data once at the first start after an update, and keeps the old files.

The [user guide](docs/index.md) walks every view, dialog and setting with images of the running window. [Capture the images again](docs/reference/capture-images.md) shows the one command that regenerates them.

## Sites

The AppPackager Suite launcher chooses the site. The tool keeps its site settings and its reports per site under `%LOCALAPPDATA%\AppPackagerData\sites\<SITE>\tools\collection-manager`, copies the old data once at the first start after an update, and keeps the old files.

## Requirements

- Windows 10 / 11
- PowerShell 5.1
- .NET Framework 4.7.2+
- Configuration Manager console installed (provides the `ConfigurationManager` PowerShell module)

## Quick Start

1. Download the release zip and extract it to a working folder.
2. Right-click `start-collectionmanager.ps1`, and then select **Run with PowerShell**. Or run it from a PowerShell prompt:

   ```powershell
   powershell -ExecutionPolicy Bypass -File start-collectionmanager.ps1
   ```
3. Select the **Options** button on the sidebar and set your Site Code and SMS Provider. When the suite launcher chose a site, the Site Code is read-only.
4. Select **Connect Site** to verify the connection without loading the collection inventory. Select **Refresh** when you want the full inventory.

## Layout

The shell uses a sidebar layout with three views and an Options dialog:

- **Collections** -- master-detail grid of every device collection: Name, ID, Member Count, Limiting Collection, Refresh Type, Comment. Detail panel tabs: Properties, Direct Members, Query Rules, Include Rules, Exclude Rules. Filter by membership shape (Built-in Only / Custom Only / Empty (Zero Members) / Has Direct Members / Has Query Rules) or free text.
- **WQL Editor** -- open one collection by ID or use the tree after a full refresh. Select a rule, edit the WQL in the monospace editor, select **Validate Query** to check the syntax by using `Invoke-CMWmiQuery`, and select **Preview Results** to see how many devices match. Select **Add Rule**, **Update Rule**, or **Remove...** to change the rules.
- The WQL Editor's **Site Queries** tab lists queries already saved in the Configuration Manager site. Load one into the editor, save a new reusable query, update the selected saved query, or delete it from the site.
- **Templates** -- two tabs (Operational, Parameterized). Select a template; for parameterized ones, fill in the parameters and watch the expanded WQL update live. Then **Copy to WQL Editor** for hand-tuning, or **Apply to Collection** to push the rule onto a target collection.
- **Footer** -- the status text on the left and the site on the right, for example `Site MCM`, a middle dot, and `cm01.contoso.com`. The footer is read-only. Select the site text to open Options. You change the site code and the SMS Provider only in **Options**.

## Workflows

### Create or copy a collection

1. Connect to the site, then select **Collections** > **New Collection**. All Systems is the default limiting collection; use Browse after opening a collection by ID or loading the full inventory to choose another. Select **Create**.
2. To clone an existing one: select the source row, select **Copy...**, name the clone, and select **Copy**.

### Edit direct membership

1. Select a collection on the **Collections** view.
2. Select **Edit Membership...** to open the dialog: add devices by name (auto-resolves Resource ID), remove selected members in bulk with confirmation.

### Author a new WQL rule

1. Connect to the site and switch to **WQL Editor** view.
2. Enter a collection ID and select **Open by ID**, or select a target from the tree after a full refresh.
3. Type or paste the WQL. Select **Validate Query** to run the query on the site and check it.
4. Select **Preview Results** to count matches.
5. Type a rule name and select **Add Rule**.

### Save and reuse a site query

1. Select **Connect Site**; this does not load the collection inventory.
2. In **WQL Editor**, open the **Site Queries** tab and select **Refresh**.
3. Select a saved query, and then select **Load to Editor**. Its WQL and site metadata fill the editor fields.
4. To use it in a collection, select the target collection on the **Collections** tab, enter a rule name, and select **Add Rule**.
5. To save a new reusable site query, enter its name and select **Save as New**. To change a saved query, load it, edit its WQL or metadata, and select **Update Saved**. **Delete** removes the selected saved query from the site after confirmation.

### Apply a ready-made template

1. Switch to **Templates** view -> **Operational** tab.
2. Select a template (for example, "Workstations | Windows 11 24H2"). The expanded WQL appears in the right pane.
3. Select **Apply to Collection...**, select a target, confirm the rule name, and select **Apply**.

### Use a parameterized template

1. **Templates** view -> **Parameterized** tab.
2. Select a template (for example, "Software Installed by Name").
3. Fill in the parameters (for example, SoftwareName = `7-Zip`). The expanded WQL updates live.
4. **Apply to Collection...** or **Copy to WQL Editor** for further tuning.

## Template Categories

**Operational**: Clients, Clients Version, Hardware Inventory, Laptops, Microsoft 365 Apps Build Version / Channel, Mobile Devices, Office 365 Build / Channel (legacy), Project, SCCM Infrastructure, Servers, Software Inventory, System Health, Systems, Visio, Windows Update Agent, Workstations.

**Parameterized**: Software (Installed / Not Installed by Name, Version), OS Build, Client Version, Manufacturer, Model, HW / SW Inventory Reporting, AD OU, Created Within N Days, Chassis Type, TPM, Disk Space, RAM, IP Subnet, Domain, BIOS Version, BitLocker, Last Boot.

## Project Structure

```
collectionmanager/
+- start-collectionmanager.ps1               # WPF shell
+- MainWindow.xaml                           # Main window layout
+- Lib/                                      # Vendored MahApps.Metro 2.4.10
|  \- SuiteCommon/                           # Vendored shared core: logging + ConfigMgr connection
+- Module/
|  +- CollectionManagerCommon.psd1           # Module manifest
|  \- CollectionManagerCommon.psm1           # Business logic (25 functions)
+- Templates/
|  +- operational-collections.json           # 238 ready-made queries
|  \- parameterized-templates.json           # 20 parameterized templates
+- CHANGELOG.md
+- LICENSE
\- README.md
```

## Safety

- Built-in collections (SMS prefix) cannot be deleted.
- Confirmation dialogs before every destructive operation (collection removal, member removal, query-rule removal).
- WQL validation before applying query rules.
- Lazy loading of direct members keeps refreshes bounded for large environments.

## License

This project is licensed under the [MIT License](LICENSE).

## Author

Jason Ulbright

## Credits

Ready-made operational collection queries adapted from [SystemCenterDudes](https://www.systemcenterdudes.com/create-operational-sccm-collection-using-powershell-script/) / [prae1809/PowerShell-Scripts](https://github.com/prae1809/PowerShell-Scripts/tree/master/OperationalCollections).
