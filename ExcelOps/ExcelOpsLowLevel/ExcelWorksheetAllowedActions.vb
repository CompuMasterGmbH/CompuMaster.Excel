Namespace ExcelOps

    ''' <summary>Specifies the actions users may perform in a protected worksheet.</summary>
    <Flags>
    Public Enum ExcelWorksheetAllowedActions
        ''' <summary>Allows none of the listed actions.</summary>
        None = 0
        ''' <summary>Allows selecting locked cells.</summary>
        SelectLockedCells = 1 << 0
        ''' <summary>Allows selecting unlocked cells.</summary>
        SelectUnlockedCells = 1 << 1
        ''' <summary>Allows changing cell formatting.</summary>
        FormatCells = 1 << 2
        ''' <summary>Allows changing column formatting.</summary>
        FormatColumns = 1 << 3
        ''' <summary>Allows changing row formatting.</summary>
        FormatRows = 1 << 4
        ''' <summary>Allows inserting columns.</summary>
        InsertColumns = 1 << 5
        ''' <summary>Allows inserting rows.</summary>
        InsertRows = 1 << 6
        ''' <summary>Allows inserting hyperlinks.</summary>
        InsertHyperlinks = 1 << 7
        ''' <summary>Allows deleting columns.</summary>
        DeleteColumns = 1 << 8
        ''' <summary>Allows deleting rows.</summary>
        DeleteRows = 1 << 9
        ''' <summary>Allows sorting data.</summary>
        Sort = 1 << 10
        ''' <summary>Allows using filters.</summary>
        AutoFilter = 1 << 11
        ''' <summary>Allows using PivotTables.</summary>
        PivotTables = 1 << 12
        ''' <summary>Allows editing worksheet objects.</summary>
        EditObjects = 1 << 13
        ''' <summary>Allows editing scenarios.</summary>
        EditScenarios = 1 << 14
    End Enum

End Namespace
