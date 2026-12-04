Namespace ExcelOps

    ''' <summary>Describes a changing cell and its stored scenario value.</summary>
    Public NotInheritable Class ExcelScenarioInput

        ''' <summary>Creates a scenario input with the workbook's stored value representation.</summary>
        ''' <param name="cell">Changing cell on the scenario worksheet.</param>
        ''' <param name="storedValue">Raw invariant number or literal text. Null represents an empty value.</param>
        ''' <param name="numberFormatId">Optional workbook number format for displaying the scenario value.</param>
        Public Sub New(cell As ExcelCell, storedValue As String, Optional numberFormatId As UInteger? = Nothing)
            Me.New(cell, storedValue, numberFormatId, False)
        End Sub

        Friend Sub New(cell As ExcelCell, storedValue As String, numberFormatId As UInteger?, deleted As Boolean)
            Me.Cell = cell
            Me.StoredValue = storedValue
            Me.NumberFormatId = numberFormatId
            Me.IsDeleted = deleted
        End Sub

        ''' <summary>Gets the changing cell, if its address is still available.</summary>
        Public ReadOnly Property Cell As ExcelCell
        ''' <summary>Gets the saved scenario value before conversion.</summary>
        Public ReadOnly Property StoredValue As String
        ''' <summary>Gets the optional number format used in the scenario display.</summary>
        Public ReadOnly Property NumberFormatId As UInteger?
        ''' <summary>Gets whether the workbook marks the changing cell as deleted.</summary>
        Public ReadOnly Property IsDeleted As Boolean

    End Class

    ''' <summary>Describes a saved worksheet scenario and its changing cells.</summary>
    Public NotInheritable Class ExcelWorksheetScenario

        Friend Sub New(name As String, author As String, comment As String, locked As Boolean, hidden As Boolean,
                       isCurrent As Boolean, lastShown As Boolean, inputs As IEnumerable(Of ExcelScenarioInput))
            Me.Name = name
            Me.Author = author
            Me.Comment = comment
            Me.Locked = locked
            Me.Hidden = hidden
            Me.IsCurrent = isCurrent
            Me.WasLastShown = lastShown
            Me.Inputs = Array.AsReadOnly(inputs.ToArray())
        End Sub

        ''' <summary>Gets the scenario name.</summary>
        Public ReadOnly Property Name As String
        ''' <summary>Gets the stored scenario author.</summary>
        Public ReadOnly Property Author As String
        ''' <summary>Gets the stored scenario comment.</summary>
        Public ReadOnly Property Comment As String
        ''' <summary>Gets whether the scenario is locked on a protected sheet.</summary>
        Public ReadOnly Property Locked As Boolean
        ''' <summary>Gets whether the scenario is hidden on a protected sheet.</summary>
        Public ReadOnly Property Hidden As Boolean
        ''' <summary>Gets whether the scenario is currently selected in the saved metadata.</summary>
        Public ReadOnly Property IsCurrent As Boolean
        ''' <summary>Gets whether the scenario was the last one applied in the saved metadata.</summary>
        Public ReadOnly Property WasLastShown As Boolean
        ''' <summary>Gets the saved changing cells in worksheet scenario order.</summary>
        Public ReadOnly Property Inputs As IReadOnlyList(Of ExcelScenarioInput)

    End Class

End Namespace
