namespace CompuMaster.Excel.Avalonia;

/// <summary>Identifies the commands an application can expose for an interactive workbook.</summary>
[Flags]
public enum WorkbookCommand
{
    /// <summary>Identifies an empty command set.</summary>
    None = 0,
    /// <summary>Creates a workbook.</summary>
    NewWorkbook = 1 << 0,
    /// <summary>Opens a workbook.</summary>
    OpenWorkbook = 1 << 1,
    /// <summary>Saves the current workbook.</summary>
    SaveWorkbook = 1 << 2,
    /// <summary>Saves a workbook under a new name or location.</summary>
    SaveWorkbookAs = 1 << 3,
    /// <summary>Closes the current workbook.</summary>
    CloseWorkbook = 1 << 4,
    /// <summary>Exits the workbook application.</summary>
    Exit = 1 << 5,
    /// <summary>Recalculates the workbook.</summary>
    Recalculate = 1 << 6,
    /// <summary>Edits a cell.</summary>
    EditCell = 1 << 7,
    /// <summary>Copies worksheet cells to the clipboard.</summary>
    CopyCell = 1 << 8,
    /// <summary>Pastes clipboard data into worksheet cells.</summary>
    PasteCell = 1 << 9,
    /// <summary>Clears worksheet cells.</summary>
    ClearCell = 1 << 10,
    /// <summary>Changes the formatting of worksheet cells.</summary>
    FormatCell = 1 << 11,
    /// <summary>Adds a worksheet.</summary>
    AddWorksheet = 1 << 12,
    /// <summary>Renames a worksheet.</summary>
    RenameWorksheet = 1 << 13,
    /// <summary>Deletes a worksheet.</summary>
    DeleteWorksheet = 1 << 14,
    /// <summary>Changes worksheet protection.</summary>
    ProtectWorksheet = 1 << 15,
    /// <summary>Changes whether worksheet tabs are shown.</summary>
    ToggleWorksheetTabs = 1 << 16,
    /// <summary>Switches to another open workbook.</summary>
    SwitchWorkbook = 1 << 17,
    /// <summary>Changes the height of worksheet rows.</summary>
    ResizeRows = 1 << 18,
    /// <summary>Changes the width of worksheet columns.</summary>
    ResizeColumns = 1 << 19,
    /// <summary>Hides worksheet rows.</summary>
    HideRows = 1 << 20,
    /// <summary>Shows hidden worksheet rows.</summary>
    ShowRows = 1 << 21,
    /// <summary>Hides worksheet columns.</summary>
    HideColumns = 1 << 22,
    /// <summary>Shows hidden worksheet columns.</summary>
    ShowColumns = 1 << 23,
    /// <summary>Changes workbook structure protection.</summary>
    ProtectWorkbook = 1 << 24,
    /// <summary>Changes the display color of a worksheet tab.</summary>
    ChangeWorksheetTabColor = 1 << 25,
    /// <summary>Sets up file associations for the application.</summary>
    RegisterFileAssociations = 1 << 26,
    /// <summary>Includes every supported workbook command.</summary>
    All = NewWorkbook | OpenWorkbook | SaveWorkbook | SaveWorkbookAs | CloseWorkbook | Exit | Recalculate |
          EditCell | CopyCell | PasteCell | ClearCell | FormatCell | AddWorksheet | RenameWorksheet | DeleteWorksheet |
          ProtectWorksheet | ToggleWorksheetTabs | SwitchWorkbook | ResizeRows | ResizeColumns | HideRows | ShowRows |
          HideColumns | ShowColumns | ProtectWorkbook | ChangeWorksheetTabColor | RegisterFileAssociations,
}

/// <summary>Identifies a user interface surface that can expose workbook commands.</summary>
public enum WorkbookCommandSurface
{
    /// <summary>Identifies the application menu.</summary>
    Menu,
    /// <summary>Identifies the command ribbon.</summary>
    Ribbon,
    /// <summary>Identifies a command toolbar.</summary>
    Toolbar,
    /// <summary>Identifies a context menu.</summary>
    ContextMenu,
    /// <summary>Identifies buttons in the worksheet tab bar.</summary>
    WorksheetTabs,
    /// <summary>Identifies keyboard shortcuts.</summary>
    Shortcut,
}

/// <summary>Defines which workbook commands are allowed and where they can be exposed.</summary>
/// <remarks>Each mask defaults to all supported commands. Replace the options instance to apply a new policy at runtime.</remarks>
public sealed class WorkbookCommandOptions
{
    /// <summary>Gets the commands allowed across all surfaces.</summary>
    public WorkbookCommand AllowedCommands { get; init; } = WorkbookCommand.All;

    /// <summary>Gets the commands exposed by the application menu.</summary>
    public WorkbookCommand MenuCommands { get; init; } = WorkbookCommand.All;

    /// <summary>Gets the commands exposed by the ribbon.</summary>
    public WorkbookCommand RibbonCommands { get; init; } = WorkbookCommand.All;

    /// <summary>Gets the commands exposed by a toolbar.</summary>
    public WorkbookCommand ToolbarCommands { get; init; } = WorkbookCommand.All;

    /// <summary>Gets the commands exposed by context menus.</summary>
    public WorkbookCommand ContextMenuCommands { get; init; } = WorkbookCommand.All;

    /// <summary>Gets the commands exposed by worksheet tab bar buttons.</summary>
    public WorkbookCommand WorksheetTabCommands { get; init; } = WorkbookCommand.All;

    /// <summary>Gets the commands available through keyboard shortcuts.</summary>
    public WorkbookCommand ShortcutCommands { get; init; } = WorkbookCommand.All;

    /// <summary>Gets the navigation and selection shortcuts available in the worksheet grid.</summary>
    public WorksheetKeyboardShortcut WorksheetKeyboardShortcuts { get; init; } = WorksheetKeyboardShortcut.All;

    /// <summary>Gets the optional range selection gestures available in the worksheet grid.</summary>
    public WorksheetMouseSelectionGesture WorksheetMouseSelectionGestures { get; init; } = WorksheetMouseSelectionGesture.All;

    /// <summary>Determines whether the requested commands are allowed on any surface.</summary>
    /// <param name="command">One or more workbook commands.</param>
    /// <returns>True when the set is nonempty, contains only supported commands, and every requested command is allowed.</returns>
    public bool IsAllowed(WorkbookCommand command) => command != WorkbookCommand.None &&
        (command & ~WorkbookCommand.All) == 0 && (AllowedCommands & command) == command;

    /// <summary>Determines whether the requested commands are available through a user interface surface.</summary>
    /// <param name="command">One or more workbook commands.</param>
    /// <param name="surface">The user interface surface.</param>
    /// <returns>True when every requested command is allowed globally and included in that surface's mask.</returns>
    /// <exception cref="ArgumentOutOfRangeException">The surface is outside <see cref="WorkbookCommandSurface"/>.</exception>
    public bool IsVisible(WorkbookCommand command, WorkbookCommandSurface surface)
    {
        var commands = surface switch
        {
            WorkbookCommandSurface.Menu => MenuCommands,
            WorkbookCommandSurface.Ribbon => RibbonCommands,
            WorkbookCommandSurface.Toolbar => ToolbarCommands,
            WorkbookCommandSurface.ContextMenu => ContextMenuCommands,
            WorkbookCommandSurface.WorksheetTabs => WorksheetTabCommands,
            WorkbookCommandSurface.Shortcut => ShortcutCommands,
            _ => throw new ArgumentOutOfRangeException(nameof(surface)),
        };
        return IsAllowed(command) && (commands & command) == command;
    }
}
