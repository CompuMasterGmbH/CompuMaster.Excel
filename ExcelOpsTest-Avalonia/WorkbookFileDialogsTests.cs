using CompuMaster.Excel.Avalonia;
using CompuMaster.Excel.ExcelOps;
using NUnit.Framework;

namespace CompuMaster.Excel.TestAvalonia;

/// <summary>Exercises the mapping between workbook format profiles and picker options.</summary>
public sealed class WorkbookFileDialogsTests
{
    /// <summary>Verifies the first open filter includes every enabled extension.</summary>
    [Test]
    public void OpenOptionsSelectTheWholeProfile()
    {
        var formats = OpenXmlWorkbookFileFormats.OfficeAndCompuMaster;
        var options = WorkbookFileDialogs.CreateOpenOptions(formats, "Open", "Workbook files", allowMultiple: true);
        var filters = options.FileTypeFilter ?? throw new AssertionException("File type filters are missing.");
        Assert.That(options.Title, Is.EqualTo("Open"));
        Assert.That(options.AllowMultiple, Is.True);
        Assert.That(options.SuggestedFileType, Is.SameAs(filters[0]));
        Assert.That(filters[0].Patterns, Is.EquivalentTo(formats.Extensions.Keys.Select(extension => "*" + extension)));
        Assert.That(filters.Skip(1).Select(filter => filter.Patterns!.Single()),
            Is.EquivalentTo(formats.Extensions.Keys.Select(extension => "*" + extension)));
    }

    /// <summary>Verifies a host-specific profile exposes only its own extension.</summary>
    [Test]
    public void OpenOptionsUseTheSingleCustomExtension()
    {
        var formats = new OpenXmlWorkbookFileFormats(
            new Dictionary<string, OpenXmlWorkbookFileKind> { [".custom-sheet"] = OpenXmlWorkbookFileKind.Workbook },
            ".custom-sheet");
        var options = WorkbookFileDialogs.CreateOpenOptions(formats, "Open", "Workbook files");
        Assert.That(options.FileTypeFilter, Has.Count.EqualTo(1));
        Assert.That(options.SuggestedFileType!.Patterns, Is.EqualTo(new[] { "*.custom-sheet" }));
    }

    /// <summary>Verifies save options prefer a compatible suffix and show each choice separately.</summary>
    [Test]
    public void SaveOptionsPreferTheRequestedCompatibleExtension()
    {
        var formats = OpenXmlWorkbookFileFormats.OfficeAndCompuMaster;
        var options = WorkbookFileDialogs.CreateSaveOptions(formats, "Save", "Workbook files",
            suggestedFileName: "Budget", preferredExtension: "XLSX", kind: OpenXmlWorkbookFileKind.Workbook);
        var choices = options.FileTypeChoices ?? throw new AssertionException("File type choices are missing.");
        var compatible = formats.Extensions.Where(entry => entry.Value == OpenXmlWorkbookFileKind.Workbook)
            .Select(entry => "*" + entry.Key);
        Assert.That(options.Title, Is.EqualTo("Save"));
        Assert.That(options.SuggestedFileName, Is.EqualTo("Budget"));
        Assert.That(options.ShowOverwritePrompt, Is.True);
        Assert.That(options.DefaultExtension, Is.EqualTo("xlsx"));
        Assert.That(options.SuggestedFileType, Is.SameAs(choices[0]));
        Assert.That(choices[0].Patterns, Is.EqualTo(new[] { "*.xlsx" }));
        Assert.That(choices.Select(choice => choice.Patterns!.Single()), Is.EquivalentTo(compatible));
    }

    /// <summary>Verifies absent or incompatible preferences fall back to the profile default for new workbooks.</summary>
    [TestCase(null)]
    [TestCase(".not-enabled")]
    [TestCase(".xlsm")]
    public void SaveOptionsKeepTheProfileDefaultWhenThePreferenceDoesNotMatch(string? preference)
    {
        var options = WorkbookFileDialogs.CreateSaveOptions(OpenXmlWorkbookFileFormats.OfficeAndCompuMaster,
            "Save", "Workbook files", preferredExtension: preference, kind: OpenXmlWorkbookFileKind.Workbook);
        Assert.That(options.DefaultExtension, Is.EqualTo("cmxlsx"));
        Assert.That(options.SuggestedFileType!.Patterns, Is.EqualTo(new[] { "*.cmxlsx" }));
    }

    /// <summary>Verifies that no unrelated workbook format is offered when the actual kind is disabled.</summary>
    [Test]
    public void SaveOptionsRejectAnUnavailableContentKind()
    {
        var formats = new OpenXmlWorkbookFileFormats(
            new Dictionary<string, OpenXmlWorkbookFileKind> { [".custom-sheet"] = OpenXmlWorkbookFileKind.Workbook },
            ".custom-sheet");
        var error = Assert.Throws<ArgumentException>(() => WorkbookFileDialogs.CreateSaveOptions(formats, "Save", "Workbook files",
            kind: OpenXmlWorkbookFileKind.MacroEnabledWorkbook));
        Assert.That(error!.ParamName, Is.EqualTo("kind"));
    }
}
