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
            var desktopEntry = await File.ReadAllLinesAsync(desktopFile);
            Assert.That(desktopEntry, Does.Contain(expectedExec));
            Assert.That(desktopEntry, Does.Contain("""Name=Workbook & Reports \\ Viewer"""));
            Assert.That(desktopEntry, Does.Contain($"MimeType={MimePrefix}cmxlsx;{MimePrefix}team-sheets;"));
            Assert.That(desktopEntry, Has.None.StartsWith("Icon="));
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
            Assert.That(fileTypes.SelectMany(element => element.Elements(MimeNamespace + "icon")), Is.Empty);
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

    /// <summary>Verifies the launcher and MIME database each reference the installed icon for their own context.</summary>
    [Test]
    public async Task SuppliedPngsAreInstalledAndReferencedIndependently()
    {
        var applicationPng = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAADAAAAAwCAIAAADYYG7QAAAAQklEQVR4nO3OMQ0AIBAAsR+Rh25U4YJjaFIBnbXPVyYfCAkJCdUDISEhoXogJCQkVA+EhISE6oGQkJBQPRASEnrsAhgnMpdi21y0AAAAAElFTkSuQmCC");
        var documentPng = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAIAAAACACAIAAABMXPacAAAA+UlEQVR4nO3RQQ0AIAzAwDnAGUYxiYw9ekkFNLk572qxWT+IBwBAOwAA2gEA0A4AgHYAALQDAKAdAADtAABoBwBAOwAA2gEA0A4AgHYAALQDAKAdAADtAABoBwBAOwAA2gEA0A4AgHYAALQDAKAdAADtAABoBwBAOwAA2gEA0A4AgHYAALQDAKAdAADtAABoBwBAOwAA2gEA0A4AgHYAALQDAKAdAADtAABoBwBAOwAA2gEA0A4AgHYAALQDAKAdAADtAABoBwBAOwAA2gEA0A4AgHYAALQDAKAdAADtAABoBwBAOwAA2gEA0A4AgHYAALQDAKAdAADtAABoBwBAOwAA2gEA0A4AgHYAALQDAKAdAADtPkzrA99N29/mAAAAAElFTkSuQmCC");
        var sandbox = Directory.CreateTempSubdirectory("workbook-association-test-");
        try
        {
            var applicationPath = Path.Combine(sandbox.FullName, "Application icon.png");
            var documentPath = Path.Combine(sandbox.FullName, "Document icon.png");
            await File.WriteAllBytesAsync(applicationPath, applicationPng);
            await File.WriteAllBytesAsync(documentPath, documentPng);
            var dataHome = Path.Combine(sandbox.FullName, "data");
            var plan = LinuxWorkbookAssociationRegistration.Create("/opt/Workbook", "Workbook Viewer", ApplicationId,
                [".cmxlsx", ".team-sheets"], applicationPath, documentPath);
            XElement? mimePackage = null;
            await plan.RegisterAsync(dataHome, async arguments =>
            {
                if (arguments[0] == "install")
                    mimePackage = XElement.Parse(await File.ReadAllTextAsync(arguments[^1]));
                return DesktopId + "\n";
            });

            var desktop = await File.ReadAllLinesAsync(Path.Combine(dataHome, "applications", DesktopId));
            Assert.That(desktop, Does.Contain($"Icon={ApplicationId}"));
            var icons = Path.Combine(dataHome, "icons");
            Assert.That(await File.ReadAllBytesAsync(Path.Combine(icons, "hicolor", "48x48", "apps", ApplicationId + ".png")),
                Is.EqualTo(applicationPng));
            Assert.That(await File.ReadAllBytesAsync(Path.Combine(icons, "hicolor", "128x128", "mimetypes", ApplicationId + "-document.png")),
                Is.EqualTo(documentPng));
            Assert.That(await File.ReadAllBytesAsync(Path.Combine(icons, ApplicationId + ".png")), Is.EqualTo(applicationPng));
            Assert.That(await File.ReadAllBytesAsync(Path.Combine(icons, ApplicationId + "-document.png")), Is.EqualTo(documentPng));
            var names = mimePackage!.Descendants(MimeNamespace + "icon").Select(icon => (string?)icon.Attribute("name"));
            Assert.That(names, Is.EqualTo(new[] { ApplicationId + "-document", ApplicationId + "-document" }));
        }
        finally
        {
            sandbox.Delete(recursive: true);
        }
    }

    /// <summary>Verifies an incorrectly labelled PNG is rejected before desktop registration.</summary>
    [Test]
    public void RejectsInvalidPngBeforeRegistration()
    {
        var sandbox = Directory.CreateTempSubdirectory("workbook-association-test-");
        try
        {
            var invalid = Path.Combine(sandbox.FullName, "invalid.png");
            File.WriteAllText(invalid, "This file is longer than a PNG header but is still plain text.");
            var error = Assert.Throws<ArgumentException>(() => LinuxWorkbookAssociationRegistration.Create("/opt/Workbook",
                "Workbook Viewer", ApplicationId, [".cmxlsx"], documentIconPath: invalid));
            Assert.That(error?.ParamName, Is.EqualTo("documentIconPath"));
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
