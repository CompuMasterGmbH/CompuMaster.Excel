Option Explicit On
Option Strict On

Imports System.Collections.ObjectModel
Imports System.Runtime.InteropServices

Namespace ExcelOps

    ''' <summary>Identifies the package type stored in an Open XML workbook file.</summary>
    Public Enum OpenXmlWorkbookFileKind

        ''' <summary>Represents a macro-free workbook such as XLSX.</summary>
        Workbook

        ''' <summary>Represents a macro-enabled workbook such as XLSM.</summary>
        MacroEnabledWorkbook

        ''' <summary>Represents a macro-free workbook template such as XLTX.</summary>
        Template

        ''' <summary>Represents a macro-enabled workbook template such as XLTM.</summary>
        MacroEnabledTemplate

        ''' <summary>Represents an Open XML workbook add-in such as XLAM.</summary>
        AddIn

    End Enum

    ''' <summary>Maps filename extensions to the Open XML workbook package types they represent.</summary>
    Public NotInheritable Class OpenXmlWorkbookFileFormats

        Private Shared ReadOnly OfficeMappings As New Dictionary(Of String, OpenXmlWorkbookFileKind)(StringComparer.OrdinalIgnoreCase) From {
            {".xlsx", OpenXmlWorkbookFileKind.Workbook},
            {".xlsm", OpenXmlWorkbookFileKind.MacroEnabledWorkbook},
            {".xltx", OpenXmlWorkbookFileKind.Template},
            {".xltm", OpenXmlWorkbookFileKind.MacroEnabledTemplate},
            {".xlam", OpenXmlWorkbookFileKind.AddIn}
        }

        Private Shared ReadOnly CompuMasterMappings As New Dictionary(Of String, OpenXmlWorkbookFileKind)(StringComparer.OrdinalIgnoreCase) From {
            {".cmxlsx", OpenXmlWorkbookFileKind.Workbook},
            {".cmxlsm", OpenXmlWorkbookFileKind.MacroEnabledWorkbook},
            {".cmxltx", OpenXmlWorkbookFileKind.Template},
            {".cmxltm", OpenXmlWorkbookFileKind.MacroEnabledTemplate},
            {".cmxlam", OpenXmlWorkbookFileKind.AddIn}
        }

        Shared Sub New()
            Office = New OpenXmlWorkbookFileFormats(OfficeMappings, ".xlsx")
            CompuMaster = New OpenXmlWorkbookFileFormats(CompuMasterMappings, ".cmxlsx")
            OfficeAndCompuMaster = New OpenXmlWorkbookFileFormats(
                OfficeMappings.Concat(CompuMasterMappings).ToDictionary(Function(entry) entry.Key, Function(entry) entry.Value, StringComparer.OrdinalIgnoreCase),
                ".cmxlsx")
        End Sub

        ''' <summary>Gets the standard Microsoft Office extension profile with XLSX as its default.</summary>
        Public Shared ReadOnly Property Office As OpenXmlWorkbookFileFormats

        ''' <summary>Gets the CompuMaster extension profile with CMXLSX as its default.</summary>
        Public Shared ReadOnly Property CompuMaster As OpenXmlWorkbookFileFormats

        ''' <summary>Gets the combined Office and CompuMaster profile with CMXLSX as its default.</summary>
        Public Shared ReadOnly Property OfficeAndCompuMaster As OpenXmlWorkbookFileFormats

        ''' <summary>Creates a snapshot of a workbook file extension policy.</summary>
        ''' <param name="extensions">The permitted dot-prefixed extensions and their corresponding package types.</param>
        ''' <param name="defaultExtension">A registered extension used when an application needs a default.</param>
        ''' <remarks>Each suffix consists of a dot followed by letters, digits, hyphens or underscores. The policy normalizes extensions to lowercase and compares them without regard to case. Built-in Office and CompuMaster extensions keep their assigned types. The binary XLS and XLSB extensions are reserved.</remarks>
        ''' <exception cref="ArgumentNullException"><paramref name="extensions"/> or <paramref name="defaultExtension"/> is null.</exception>
        ''' <exception cref="ArgumentException">An extension or package type is invalid, an extension is duplicated, or the default extension is missing from the policy.</exception>
        Public Sub New(extensions As IReadOnlyDictionary(Of String, OpenXmlWorkbookFileKind), defaultExtension As String)
            If extensions Is Nothing Then Throw New ArgumentNullException(NameOf(extensions))
            If defaultExtension Is Nothing Then Throw New ArgumentNullException(NameOf(defaultExtension))

            Dim normalized As New Dictionary(Of String, OpenXmlWorkbookFileKind)(StringComparer.OrdinalIgnoreCase)
            For Each entry In extensions
                Dim extension = NormalizeExtension(entry.Key, NameOf(extensions))
                If Not [Enum].IsDefined(GetType(OpenXmlWorkbookFileKind), entry.Value) Then
                    Throw New ArgumentException("An extension must name a supported Open XML workbook package type.", NameOf(extensions))
                End If
                If extension = ".xls" OrElse extension = ".xlsb" Then
                    Throw New ArgumentException("Binary Excel extensions cannot identify Open XML output.", NameOf(extensions))
                End If
                Dim knownKind As OpenXmlWorkbookFileKind
                If (OfficeMappings.TryGetValue(extension, knownKind) OrElse CompuMasterMappings.TryGetValue(extension, knownKind)) AndAlso
                    entry.Value <> knownKind Then
                    Throw New ArgumentException("A built-in workbook extension must retain its package type.", NameOf(extensions))
                End If
                If normalized.ContainsKey(extension) Then
                    Throw New ArgumentException("Workbook extensions must be unique regardless of case.", NameOf(extensions))
                End If
                normalized.Add(extension, entry.Value)
            Next

            Me.DefaultExtension = NormalizeExtension(defaultExtension, NameOf(defaultExtension))
            If Not normalized.ContainsKey(Me.DefaultExtension) Then
                Throw New ArgumentException("The default extension must be configured in the policy.", NameOf(defaultExtension))
            End If
            Me.Extensions = New ReadOnlyDictionary(Of String, OpenXmlWorkbookFileKind)(normalized)
        End Sub

        ''' <summary>Gets the configured extension-to-package mapping.</summary>
        ''' <value>A read-only snapshot keyed by lowercase, dot-prefixed extensions.</value>
        Public ReadOnly Property Extensions As IReadOnlyDictionary(Of String, OpenXmlWorkbookFileKind)

        ''' <summary>Gets the preferred lowercase, dot-prefixed extension.</summary>
        Public ReadOnly Property DefaultExtension As String

        ''' <summary>Looks up the package type of a configured extension.</summary>
        ''' <param name="extension">The extension including its leading dot.</param>
        ''' <param name="kind">The mapped package type when the extension is found.</param>
        ''' <returns>True when the extension is configured, regardless of its case.</returns>
        Public Function TryGetKind(extension As String, <Out> ByRef kind As OpenXmlWorkbookFileKind) As Boolean
            If extension Is Nothing Then
                kind = Nothing
                Return False
            End If
            Return Extensions.TryGetValue(extension, kind)
        End Function

        Private Shared Function NormalizeExtension(extension As String, parameterName As String) As String
            If String.IsNullOrEmpty(extension) OrElse extension.Length = 1 OrElse extension(0) <> "."c OrElse
                extension.Skip(1).Any(Function(character) Not (Char.IsLetterOrDigit(character) OrElse character = "-"c OrElse character = "_"c)) Then
                Throw New ArgumentException("Expected a single file extension beginning with a dot.", parameterName)
            End If
            Return extension.ToLowerInvariant()
        End Function

    End Class

End Namespace
