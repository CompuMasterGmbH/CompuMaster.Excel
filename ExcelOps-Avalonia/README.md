# CompuMaster.Excel.Avalonia

`WorksheetPreviewControl` embeds a read-only Excel worksheet view in an Avalonia application. It runs on .NET 10 with Avalonia 12.1.4 and uses `CompuMaster.Excel.OpenXml` as its workbook engine.

The control displays visible worksheets, stored formula results, and basic cell formatting. It reads a bounded region for the visible grid and draws it without creating a visual control for each cell. A formula whose saved result is missing is distinguished from a blank cell. The preview leaves formula evaluation and saving to the workbook owner.

## Embed the control

```csharp
using CompuMaster.Excel.Avalonia;
using CompuMaster.Excel.ExcelOps;

var workbook = new OpenXmlExcelDataOperations(
    path,
    ExcelDataOperationsBase.OpenMode.OpenExistingFile,
    new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly));

var preview = new WorksheetPreviewControl { Workbook = workbook };
```

Open large files on a worker thread and assign the workbook on the Avalonia UI thread. The host owns the workbook for as long as it is attached. Clear `Workbook` on the UI thread before disposing the workbook. Use `SelectedWorksheet` to navigate from the host, `ActiveCellAddress` to read the current selection, and `Refresh()` after the host changes the attached workbook. Set `GridLineBrush` and `SelectionBrush` to match the host theme.

The worksheet view is intended for tabular data. It displays the used area of visible worksheets with base cell styles, merged cells, and frozen rows and columns. Set `ShowFullGrid` to navigate into unused rows and columns, and use `SelectCell(rowIndex, columnIndex)` to jump to a zero-based address. Read `SelectionKind` and `SelectedRanges` to inspect the selection. Each rectangle uses zero-based inclusive coordinates, and a disjoint selection contains separate rectangles. The host can subscribe to `WorksheetContextRequested` to provide actions for the selected areas.

The tab strip shows saved worksheet colors. Set `ShowWorksheetTabs` to `false` when the host supplies its own worksheet navigation, or set `ShowCellStatus` to `false` when the host supplies its own cell status. The host can provide add, rename, and delete commands for the tab strip. Workbook editing, embedded drawings, charts, and print layout use separate engine APIs. Set `ShowConditionalFormatting` to `true` to display styles from classic cell-value rules with literal operands. For example, a rule can color values greater than 10. The control displays base formatting by default. See the [Open XML compatibility guide](../ExcelOps-OpenXml/COMPATIBILITY.md#preview-conditional-cell-formatting) for the behavior when rules overlap.

### Restrict the available commands

The host can set an overall command allowlist and further restrict each surface. Configure `AllowedCommands` to disable a command throughout the host's configured UI. Use `MenuCommands`, `RibbonCommands`, `ToolbarCommands`, `ContextMenuCommands`, `WorksheetTabCommands`, and `ShortcutCommands` to limit a specific surface. All masks allow the supported commands by default. Use `WorkbookCommand.None` to disable every command on a surface.

```csharp
var commands = new WorkbookCommandOptions
{
    AllowedCommands = WorkbookCommand.All & ~WorkbookCommand.DeleteWorksheet,
    RibbonCommands = WorkbookCommand.OpenWorkbook | WorkbookCommand.SaveWorkbook | WorkbookCommand.Recalculate,
    ToolbarCommands = WorkbookCommand.OpenWorkbook | WorkbookCommand.SaveWorkbook,
    WorksheetKeyboardShortcuts = WorksheetKeyboardShortcut.All & ~WorksheetKeyboardShortcut.Tab,
    WorksheetMouseSelectionGestures = WorksheetMouseSelectionGesture.DragRange,
};

preview.CommandOptions = commands;
var showOpenInRibbon = commands.IsVisible(WorkbookCommand.OpenWorkbook, WorkbookCommandSurface.Ribbon);
```

`WorksheetPreviewControl` uses its options for the add button and the worksheet tab context menu. Set `ChangeWorksheetTabColorCommand` to offer a color editor in the tab's context menu. The command receives the target worksheet name, and the host can hide it with `WorkbookCommand.ChangeWorksheetTabColor`. Replace `CommandOptions` on the UI thread to update those controls after opening a workbook. Use `IsVisible` to filter host-owned menus and command buttons, and `IsAllowed` to check a host-owned command before executing it. The standalone demo applies one options profile to every workbook window. The options govern the UI commands. Workbook protection continues to determine whether a visible command can edit a worksheet or cell.

## Run CompuMaster XLSX

CompuMaster XLSX opens a blank workbook at startup. Use **File** to create, open, save, save a copy of, or close a local Open XML workbook. Each workbook can stay open in its own window. The app asks what to do with unsaved changes before closing a workbook. The Open XML engine exposes persisted edits through `HasUnsavedChanges`, and the window also accounts for unfinished input in the editor.

- Select a cell in the grid or type an address in the address box and press Enter.
- Use the input box to edit a value or a formula. Press Enter or leave the input box to commit, or press Escape to cancel. Use a leading `=` for a formula and a leading apostrophe for literal text. Formulas use the engine's invariant syntax.
- Use the tabs and arrows below the grid to change worksheets. Use **+** to add a sheet. Right-click a tab to rename or delete the sheet or change its tab color. **Tab color** provides a palette, a custom RGB hex value, and **No color**. The tab color survives saving and reopening the XLSX workbook. Workbook structure protection disables this command. **View > Worksheet tabs** controls tab visibility.
- Click a row number, column letter, or the top-left corner to select the corresponding row, column, or worksheet. Right-click a header to change the row height or column width, hide a row or column, or show a hidden row or column by its number or letter.
- Right-click a cell to copy or paste a single value or formula as text, clear its contents, or change its number format, bold, italic, wrapping, and locking. Use **Edit > Worksheet protection** to set which cells can be selected on a protected sheet. The demo follows the saved selection and cell lock settings. Changing or removing password-protected worksheet protection requires Excel.
- Use **Workbook > Workbook protection** in the ribbon or **File > Workbook protection** in the menu to protect the workbook structure. The demo disables adding, renaming, and deleting worksheets while structure protection is active. Cell selection and editing follow each worksheet's own protection settings. The demo can add or remove password-free structure protection. Use Excel to change existing password protection.
- Use **Edit** to clear the active cell or recalculate the workbook. The status bar shows when a worksheet is ready, being edited, or protected, and identifies whole-row, whole-column, and whole-sheet selections.
- Use **Window** to choose an open workbook. Press Ctrl+Tab to switch forward and Ctrl+Shift+Tab to switch backward.

The command ribbon below the menu groups the demo commands into **Workbook**, **Cells**, and **Worksheet**. Use **Workbook** for file actions, recalculation, and workbook protection. Use **Cells** for clipboard actions and formatting, and **Worksheet** for adding a sheet, worksheet protection, and tab visibility. The app and worksheet preview select their English or German interface text from the current UI culture. Numeric input follows the current format culture. Formulas and number format codes use the workbook's invariant syntax. The app enables supported conditional formatting in the worksheet grid.

The demo source accepts `WorkbookCommandOptions` when creating `WorkbookWindows`. Pass `useCompactToolbar: true` to build the compact toolbar with the toolbar mask. The default uses the ribbon mask. The demo omits empty menu groups and ribbon pages when commands are filtered.

### Keyboard and mouse selection

| Action | Input |
| --- | --- |
| Move between cells | Arrow keys, Tab or Shift+Tab, Enter or Shift+Enter |
| Switch worksheets | Ctrl+Page Up or Ctrl+Page Down |
| Go to the start or last used position | Ctrl+Home or Ctrl+End |
| Extend selection from the anchor | Shift+arrow keys, Ctrl+Shift+Home, or Ctrl+Shift+End |
| Select a row, a column, or the whole worksheet | Shift+Space, Ctrl+Space, or Ctrl+Shift+Space |
| Select a rectangle | Drag with the left mouse button across visible cells |
| Add a separate cell or rectangle | Ctrl+click or Ctrl+drag |
| Format selected cells | Ctrl+1 on Windows and Linux, Cmd+1 on macOS, or the cell context menu |

Use `WorksheetKeyboardShortcuts` and `WorksheetMouseSelectionGestures` in the command options to enable or disable navigation and selection inputs. The host can also configure Ctrl+1 through the shortcut mask for `WorkbookCommand.FormatCell`. The demo changes the number format, bold, italic, or wrapping for selections of up to 10,000 distinct cells. A range drag is confined to the visible grid. Worksheet protection can limit broad selections when only locked or only unlocked cells are selectable.

### File formats and default applications

The application accepts both the Office and CompuMaster extensions. New workbooks default to `.cmxlsx`. The CompuMaster extensions select the same Open XML package kinds as the corresponding Office extensions.

| Open XML document kind | Office | CompuMaster |
| --- | --- | --- |
| Workbook | `.xlsx` | `.cmxlsx` |
| Macro-enabled workbook | `.xlsm` | `.cmxlsm` |
| Template | `.xltx` | `.cmxltx` |
| Macro-enabled template | `.xltm` | `.cmxltm` |
| Add-in | `.xlam` | `.cmxlam` |

Use **File > Set up file associations** from the installed application, or launch its executable with `--register-file-types`. Setup applies to the five CompuMaster extensions. The app has separate application and workbook icons. Opening an associated file passes its path to the application.

- **Windows:** Setup registers the app for the current user, sets the fallback handler for unclaimed extensions, and opens **Default apps**. Use that page to confirm or change an existing selection.
- **Linux:** Setup installs per-user MIME types and a launcher with `xdg-mime`, then sets and checks the launcher for all five MIME types. Run setup in the desktop session.
- **macOS:** Move the `.app` to a permanent location before running setup. The bundle declares the custom types and uses the native default app API on macOS 12 or later. macOS can ask for confirmation.

For your own application, pass `OpenXmlWorkbookFileFormats.Office`, `.CompuMaster`, `.OfficeAndCompuMaster`, or a custom extension-to-kind mapping to `WorkbookFileDialogs` and to the engine options. Use `WindowsWorkbookFileAssociations` or `LinuxWorkbookFileAssociations` for custom per-user registrations. The icon overloads accept an ICO document icon on Windows and PNG application and document icons on Linux. On macOS, declare your extensions and UTIs in your own app bundle, package the native helper, and pass those UTIs to `MacWorkbookFileAssociations.RegisterForCurrentUserAsync`.

```csharp
var formats = new OpenXmlWorkbookFileFormats(
    new Dictionary<string, OpenXmlWorkbookFileKind> { [".acmeworkbook"] = OpenXmlWorkbookFileKind.Workbook },
    ".acmeworkbook");
var openOptions = WorkbookFileDialogs.CreateOpenOptions(formats, "Open workbook", "Acme workbook");
var engineOptions = new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
{
    OpenXmlWorkbookFileFormats = formats,
};
```

Download a self-contained `CompuMaster.XLSX` archive for Windows x64, Linux x64, or macOS 14 or later (Apple Silicon or Intel) from the [release assets](https://github.com/CompuMasterGmbH/CompuMaster.Excel/releases). Extract the archive and launch the executable on Windows or Linux, or open the app bundle on macOS. The macOS bundles are distributed without Apple notarization.

To run from source:

```console
dotnet run --project TestAndDemoSpreadsheetPreview/Avalonia/SpreadsheetPreview.Avalonia.Demo.csproj
```

## Run the Windows Forms compatibility example

On Windows, the compatibility example consumes the same bounded worksheet API from .NET Framework 4.8 and native Windows Forms. It shows a page of cells at a time.

```console
dotnet run --project TestAndDemoSpreadsheetPreview/WinForms/SpreadsheetPreview.WinForms.Demo.csproj
```

## Build and test

The Avalonia project and its headless tests use a .NET 10 SDK. The engine viewport also builds for .NET Framework 4.8.

```console
dotnet test ExcelOpsTest-Avalonia/TestExcelOps-Avalonia.csproj
dotnet pack ExcelOps-Avalonia/ExcelOps-Avalonia.csproj -c Release
```

Use the Avalonia package with an Open XML package built from a revision that includes the worksheet preview API.
