using System.Xml.Linq;
using CompuMaster.Excel.Avalonia;
using NUnit.Framework;

namespace CompuMaster.Excel.TestAvalonia;

/// <summary>Exercises the generated Linux launcher and MIME registration without invoking the desktop.</summary>
public sealed class LinuxWorkbookFileAssociationsTests
{
    private const string ApplicationId = "org.example._7_Workbook";
    private const string DesktopId = ApplicationId + ".desktop";
    private const string MimePrefix = "application/x-org.example._7_workbook-";
    private static readonly XNamespace MimeNamespace = "http://www.freedesktop.org/standards/shared-mime-info";

    /// <summary>Verifies generated content, command ordering and cleanup inside the test's own data directory.</summary>
    [Test]
    public async Task IsolatedRegistrationUsesEscapedDesktopEntryAndSpecificMimes()
    {
        const string executable = """/opt/Workbook "$`\% Viewer""";
        const string expectedExec = """Exec="/opt/Workbook \\"\\$\\`\\\\%% Viewer" %f""";
        var sandbox = Directory.CreateTempSubdirectory("workbook-association-test-");
        try
        {
            var commands = new List<string[]>();
            string? stagedPackage = null;
            XElement? mimePackage = null;
            var plan = LinuxWorkbookAssociationRegistration.Create(executable, """Workbook & Reports \ Viewer""", ApplicationId,
                [".CMXLSX", ".cmxlsx", ".team-sheets"]);
            await plan.RegisterAsync(sandbox.FullName, async arguments =>
            {
                commands.Add(arguments);
                if (arguments[0] == "install")
                {
                    stagedPackage = arguments[^1];
                    mimePackage = XElement.Parse(await File.ReadAllTextAsync(stagedPackage));
                }
                return DesktopId + "\n";
            });

            var desktopFile = Path.Combine(sandbox.FullName, "applications", DesktopId);
            Assert.That(await File.ReadAllLinesAsync(desktopFile), Does.Contain(expectedExec));
            Assert.That(await File.ReadAllLinesAsync(desktopFile), Does.Contain("""Name=Workbook & Reports \\ Viewer"""));
            Assert.That(await File.ReadAllLinesAsync(desktopFile), Does.Contain(
                $"MimeType={MimePrefix}cmxlsx;{MimePrefix}team-sheets;"));
            Assert.That(commands, Has.Count.EqualTo(4));
            Assert.That(commands[0].Take(4), Is.EqualTo(new[] { "install", "--mode", "user", "--novendor" }));
            Assert.That(commands[1], Is.EqualTo(new[] { "default", DesktopId, MimePrefix + "cmxlsx", MimePrefix + "team-sheets" }));
            Assert.That(commands[2], Is.EqualTo(new[] { "query", "default", MimePrefix + "cmxlsx" }));
            Assert.That(commands[3], Is.EqualTo(new[] { "query", "default", MimePrefix + "team-sheets" }));
            Assert.That(stagedPackage, Is.Not.Null);
            Assert.That(Directory.Exists(Path.GetDirectoryName(stagedPackage!)), Is.False);

            Assert.That(mimePackage?.Name, Is.EqualTo(MimeNamespace + "mime-info"));
            var fileTypes = mimePackage!.Elements(MimeNamespace + "mime-type").ToArray();
            Assert.That(fileTypes.Select(element => (string?)element.Attribute("type")),
                Is.EqualTo(new[] { MimePrefix + "cmxlsx", MimePrefix + "team-sheets" }));
            var globs = fileTypes.SelectMany(element => element.Elements(MimeNamespace + "glob")).ToArray();
            Assert.That(globs.Select(glob => (string?)glob.Attribute("pattern")), Is.EqualTo(new[] { "*.cmxlsx", "*.team-sheets" }));
            Assert.That(globs.Select(glob => (int?)glob.Attribute("weight")), Is.EqualTo(new int?[] { 100, 100 }));
            Assert.That(fileTypes.SelectMany(type => type.Elements(MimeNamespace + "sub-class-of"))
                .Select(element => (string?)element.Attribute("type")), Is.EqualTo(new[] { "application/zip", "application/zip" }));
        }
        finally
        {
            sandbox.Delete(recursive: true);
        }
    }

    /// <summary>Verifies the operation reports a desktop that chose another application.</summary>
    [Test]
    public void RegistrationReportsWhenTheDesktopDidNotAcceptARequestedDefault()
    {
        var sandbox = Directory.CreateTempSubdirectory("workbook-association-test-");
        try
        {
            var plan = LinuxWorkbookAssociationRegistration.Create("/opt/Workbook", "Workbook Viewer", ApplicationId, [".cmxlsx"]);
            var error = Assert.ThrowsAsync<InvalidOperationException>(async () =>
                await plan.RegisterAsync(sandbox.FullName, _ => Task.FromResult("other.Workbook.desktop")));
            Assert.That(error?.Message, Does.Contain(DesktopId).And.Contain(MimePrefix + "cmxlsx"));
        }
        finally
        {
            sandbox.Delete(recursive: true);
        }
    }

    /// <summary>Verifies malformed desktop and MIME inputs are rejected before creating registration files.</summary>
    [TestCase("/opt/Workbook=Unsafe", "org.example.Workbook", ".cmxlsx")]
    [TestCase("/opt/Workbook", "org.9example.Workbook", ".cmxlsx")]
    [TestCase("/opt/Workbook", "Workbook", ".cmxlsx")]
    [TestCase("/opt/Workbook", "org.example.Workbook", ".cm*")]
    [TestCase("/opt/Workbook", "org.example.Workbook", ".cm/mime")]
    public void InvalidDesktopInputsAreRejected(string executable, string applicationId, string extension)
    {
        Assert.That(() => LinuxWorkbookAssociationRegistration.Create(executable, "Workbook Viewer", applicationId, [extension]),
            Throws.TypeOf<ArgumentException>());
    }
}
