using CompuMaster.Excel.Avalonia;
using NUnit.Framework;

namespace CompuMaster.Excel.TestAvalonia;

/// <summary>Exercises the Windows association plan against an in-memory registry.</summary>
public sealed class WindowsWorkbookFileAssociationsTests
{
    private const string Classes = @"Software\Classes";
    private const string RegisteredApplications = @"Software\RegisteredApplications";
    private const string DisplayName = "Worksheet Preview";
    private const string ApplicationId = "Example.Workbook";
    private static readonly string Executable = Path.Combine(Path.GetTempPath(), "Workbook Application.exe");

    /// <summary>Verifies both Windows discovery paths point to the quoted application command.</summary>
    [Test]
    public void RegistrationListsExtensionsForTheApplicationWithoutChoosingDefaults()
    {
        var root = new TestRegistry();
        var plan = CreatePlan(["CMXLSX", ".cmxlsx", ".cmxlsm", "department-report"]);
        root.Apply(plan);

        var capabilities = (string)root.UserValues[(RegisteredApplications, DisplayName)];
        Assert.That(root.UserValues[(capabilities, "ApplicationName")], Is.EqualTo(DisplayName));
        Assert.That(root.UserValues[(capabilities, "ApplicationDescription")], Is.Not.Empty);
        var associations = capabilities + @"\FileAssociations";
        var programId = (string)root.UserValues[(associations, ".cmxlsx")];
        foreach (var extension in new[] { ".cmxlsx", ".cmxlsm", ".department-report" })
        {
            Assert.That(root.UserValues[(associations, extension)], Is.EqualTo(programId));
            Assert.That(root.UserValues[($@"{Classes}\{extension}\OpenWithProgids", programId)], Is.Empty);
            Assert.That(root.UserValues.ContainsKey(($@"{Classes}\{extension}", string.Empty)), Is.False);
        }
        Assert.That(root.UserValues.Keys.Count(pair => pair.Key == associations), Is.EqualTo(3));
        Assert.That(root.UserValues[($@"{Classes}\{programId}\shell\open\command", string.Empty)],
            Is.EqualTo($"\"{Path.GetFullPath(Executable)}\" \"%1\""));

        var movedApplication = Path.Combine(Path.GetTempPath(), "New Location", "Workbook Application.exe");
        root.Apply(WorkbookFileAssociationRegistration.Create(movedApplication, DisplayName, ApplicationId.ToUpperInvariant(), ["cmxlsx"]));
        Assert.That(root.UserValues[(associations, ".cmxlsx")], Is.EqualTo(programId));
        Assert.That(root.UserValues[($@"{Classes}\{programId}\shell\open\command", string.Empty)],
            Is.EqualTo($"\"{Path.GetFullPath(movedApplication)}\" \"%1\""));
    }

    /// <summary>Verifies associated files can use their own icon independently of the application.</summary>
    [Test]
    public void DocumentIconIsIndependentFromTheApplicationIcon()
    {
        var root = new TestRegistry();
        var icon = Path.Combine(Path.GetTempPath(), "Workbook, document icon.ico");
        root.Apply(WorkbookFileAssociationRegistration.Create(Executable, DisplayName, ApplicationId, [".cmxlsx"], icon));

        var capabilities = (string)root.UserValues[(RegisteredApplications, DisplayName)];
        var programId = root.UserValues[(capabilities + @"\FileAssociations", ".cmxlsx")];
        var defaultIcon = ($@"{Classes}\{programId}\DefaultIcon", string.Empty);
        var applicationIcon = $"\"{Path.GetFullPath(Executable)}\",0";
        Assert.That(root.UserValues[defaultIcon], Is.EqualTo($"\"{Path.GetFullPath(icon)}\",0"));
        Assert.That(root.UserValues[(capabilities, "ApplicationIcon")], Is.EqualTo(applicationIcon));

        root.Apply(CreatePlan([".cmxlsx"]));
        Assert.That(root.UserValues[defaultIcon], Is.EqualTo(applicationIcon));
    }

    /// <summary>Verifies an icon can only be loaded from a fully qualified icon-bearing file path.</summary>
    [Test]
    public void RejectsMalformedDocumentIconPaths()
    {
        Assert.That(() => WorkbookFileAssociationRegistration.Create(Executable, DisplayName, ApplicationId, [".cmxlsx"],
            "relative.ico"), Throws.TypeOf<ArgumentException>());
        Assert.That(() => WorkbookFileAssociationRegistration.Create(Executable, DisplayName, ApplicationId, [".cmxlsx"],
            Path.Combine(Path.GetTempPath(), "Workbook.png")), Throws.TypeOf<ArgumentException>());
        Assert.That(() => WorkbookFileAssociationRegistration.Create(Executable, DisplayName, ApplicationId, [".cmxlsx"],
            Path.Combine(Path.GetTempPath(), "Workbook%1.ico")), Throws.TypeOf<ArgumentException>());
    }

    /// <summary>Verifies opt-in fallback defaults leave both registry scopes and user choices intact.</summary>
    [Test]
    public void DefaultSetupClaimsOnlyExtensionsWithoutAnotherDefault()
    {
        var root = new TestRegistry();
        var userDefault = ($@"{Classes}\.user", string.Empty);
        var systemDefault = $@"{Classes}\.system";
        var userChoice = @"Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts\.choice\UserChoice";
        root.UserValues[userDefault] = "Existing.User";
        root.MachineDefaults[systemDefault] = "Existing.System";
        root.UserValues[(userChoice, "ProgId")] = "Existing.Choice";

        root.Apply(CreatePlan(["cmxlsx", ".user", ".system", ".choice"]), setDefaultForUnclaimed: true);

        var capabilities = (string)root.UserValues[(RegisteredApplications, DisplayName)];
        var programId = root.UserValues[(capabilities + @"\FileAssociations", ".cmxlsx")];
        Assert.That(root.UserValues[($@"{Classes}\.cmxlsx", string.Empty)], Is.EqualTo(programId));
        Assert.That(root.UserValues[userDefault], Is.EqualTo("Existing.User"));
        Assert.That(root.UserValues.ContainsKey((systemDefault, string.Empty)), Is.False);
        Assert.That(root.UserValues.ContainsKey(($@"{Classes}\.choice", string.Empty)), Is.False);
        Assert.That(root.UserValues[(userChoice, "ProgId")], Is.EqualTo("Existing.Choice"));
        Assert.That(root.Writes.Any(pair => pair.Key == userChoice), Is.False);
    }

    /// <summary>Verifies an existing application registration is not replaced when its friendly name matches.</summary>
    [Test]
    public void AnotherApplicationsRegisteredNameIsNotOverwritten()
    {
        var root = new TestRegistry();
        root.UserValues[(RegisteredApplications, DisplayName)] = @"Software\OtherApplication\Capabilities";

        Assert.That(() => root.Apply(CreatePlan([".cmxlsx"]), setDefaultForUnclaimed: true),
            Throws.TypeOf<InvalidOperationException>());
        Assert.That(root.Writes, Is.Empty);
    }

    /// <summary>Verifies aliases cannot alter the plan's registry paths.</summary>
    [TestCase(@"cmxlsx\shell")]
    [TestCase(".cmxlsx.exe")]
    [TestCase(".%1")]
    [TestCase(".")]
    public void UnsafeExtensionsAreRejectedBeforePlanningRegistryWrites(string extension)
    {
        Assert.That(() => CreatePlan([".cmxlsx", extension]), Throws.TypeOf<ArgumentException>());
    }

    /// <summary>Verifies IDs and executable arguments cannot escape their intended forms.</summary>
    [Test]
    public void UnsafeIdsAndExecutablePathsAreRejectedBeforePlanningRegistryWrites()
    {
        Assert.That(() => WorkbookFileAssociationRegistration.Create(Executable, DisplayName, @"Example\Software", [".cmxlsx"]),
            Throws.TypeOf<ArgumentException>());
        Assert.That(() => WorkbookFileAssociationRegistration.Create($"{Path.GetTempPath()}Workbook\" Application.exe", DisplayName,
            ApplicationId, [".cmxlsx"]),
            Throws.TypeOf<ArgumentException>());
        Assert.That(() => WorkbookFileAssociationRegistration.Create(Path.Combine(Path.GetTempPath(), "File %1.exe"), DisplayName,
            ApplicationId, [".cmxlsx"]), Throws.TypeOf<ArgumentException>());
        Assert.That(() => WorkbookFileAssociationRegistration.Create("Workbook.exe", DisplayName, ApplicationId, [".cmxlsx"]),
            Throws.TypeOf<ArgumentException>());
    }

    private static WorkbookFileAssociationRegistration CreatePlan(IEnumerable<string> extensions) =>
        WorkbookFileAssociationRegistration.Create(Executable, DisplayName, ApplicationId, extensions);

    private sealed class TestRegistry
    {
        internal Dictionary<(string Key, string Name), object> UserValues { get; } = new();
        internal Dictionary<string, object> MachineDefaults { get; } = new();
        internal List<(string Key, string Name)> Writes { get; } = new();

        internal void Apply(WorkbookFileAssociationRegistration plan, bool setDefaultForUnclaimed = false) =>
            plan.Apply(setDefaultForUnclaimed,
                (key, name) => UserValues.GetValueOrDefault((key, name)),
                key => MachineDefaults.GetValueOrDefault(key),
                key => UserValues.Keys.Any(pair => pair.Key == key),
                (key, name, value) =>
                {
                    Writes.Add((key, name));
                    UserValues[(key, name)] = value;
                });
    }
}
