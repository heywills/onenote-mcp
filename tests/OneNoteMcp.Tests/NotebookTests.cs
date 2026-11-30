using System.Diagnostics;
using System.Text.Json;
using Microsoft.Office.Interop.OneNote;
using ModelContextProtocol;

namespace OneNoteMcp.Tests;

/// <summary>
/// Creating, opening, and closing notebooks, with <see cref="FakeOneNote"/> in place of OneNote.
/// </summary>
[Collection(OneDriveVariableCollection)]
public sealed class NotebookTests : IDisposable
{
    /// <summary>Keeps the live tests from running while a test here points OneDrive's variable at their drive.</summary>
    public const string OneDriveVariableCollection = "OneDrive variable";

    private const string Url = "https://x.test/Documents/OneNote/Work";

    private readonly FakeOneNote _oneNote = new();
    private readonly OneNoteTools _tools;
    private readonly string _folder = Path.Combine(Path.GetTempPath(), "notebook-tests-" + Guid.NewGuid().ToString("N"));

    public NotebookTests()
    {
        _tools = new(_oneNote);
        _oneNote.Hierarchy = (id, scope) => (id, scope) switch
        {
            ("", HierarchyScope.hsNotebooks) => $"""<one:Notebooks xmlns:one="{FakeOneNote.Ns}"><one:Notebook name="Old" ID="old"/></one:Notebooks>""",
            ("s1", HierarchyScope.hsSelf) => $"""<one:Section xmlns:one="{FakeOneNote.Ns}" name="S" ID="s1"/>""",
            (_, HierarchyScope.hsSelf) => $"""<one:Notebook xmlns:one="{FakeOneNote.Ns}" name="Work" nickname="My work" ID="{id}" path="{Url}/"/>""",
            _ => throw new InvalidOperationException($"Unexpected read of {id} at {scope}"),
        };
        _oneNote.Open = (_, _, _) => "new";
    }

    public void Dispose()
    {
        if (Directory.Exists(_folder))
        {
            Directory.Delete(_folder, recursive: true);
        }
    }

    [Fact]
    public void OpensAWebUrlWithoutKnowingWhetherItExisted()
    {
        var result = JsonDocument.Parse(_tools.CreateNotebook($" {Url}/ ")).RootElement;

        Assert.Equal([(Url, "", CreateFileType.cftNotebook)], _oneNote.Opened);
        Assert.Equal("created or opened", result.GetProperty("status").GetString());
        Assert.Equal("new", result.GetProperty("notebook_id").GetString());
        Assert.Equal(("My work", "Work"), (result.GetProperty("name").GetString(), result.GetProperty("folder_name").GetString()));
    }

    [Fact]
    public void TreatsAnyUrlTheParserTakesAsAUrl()
    {
        Assert.Equal("created or opened", JsonDocument.Parse(_tools.CreateNotebook("https:\\/x.test/Docs/Work")).RootElement.GetProperty("status").GetString());
    }

    [Fact]
    public void SaysWhenTheNotebookIsAlreadyOpen()
    {
        _oneNote.Open = (_, _, _) => "old";

        Assert.Equal("already open", JsonDocument.Parse(_tools.CreateNotebook(Url)).RootElement.GetProperty("status").GetString());
    }

    [Fact]
    public void CreatesALocalNotebook()
    {
        var path = Path.Combine(_folder, "Work");

        Assert.Equal("created", JsonDocument.Parse(_tools.CreateNotebook(path)).RootElement.GetProperty("status").GetString());
        Assert.Equal([(path, "", CreateFileType.cftNotebook)], _oneNote.Opened);
    }

    [Fact]
    public void OpensALocalNotebook()
    {
        Directory.CreateDirectory(_folder);
        File.WriteAllText(Path.Combine(_folder, "Open Notebook.onetoc2"), "");

        Assert.Equal("opened", JsonDocument.Parse(_tools.CreateNotebook(_folder)).RootElement.GetProperty("status").GetString());
    }

    [Fact]
    public void IgnoresHiddenSystemFiles()
    {
        Directory.CreateDirectory(_folder);
        var ini = Path.Combine(_folder, "desktop.ini");
        File.WriteAllText(ini, "");
        File.SetAttributes(ini, FileAttributes.Hidden | FileAttributes.System);

        Assert.Equal("created", JsonDocument.Parse(_tools.CreateNotebook(_folder)).RootElement.GetProperty("status").GetString());
    }

    [Fact]
    public void RefusesAFolderWithOnlyHiddenFiles()
    {
        var git = Directory.CreateDirectory(Path.Combine(_folder, ".git"));
        git.Attributes |= FileAttributes.Hidden;

        Assert.Contains("has files but no notebook", Assert.Throws<McpException>(() => _tools.CreateNotebook(_folder)).Message);
        Assert.Empty(_oneNote.Opened);
    }

    [Fact]
    public void RefusesAFolderWithOtherFiles()
    {
        Directory.CreateDirectory(_folder);
        File.WriteAllText(Path.Combine(_folder, "notes.txt"), "");

        Assert.Contains("has files but no notebook", Assert.Throws<McpException>(() => _tools.CreateNotebook(_folder)).Message);
        Assert.Empty(_oneNote.Opened);
    }

    [Fact]
    public void RefusesAFile()
    {
        Directory.CreateDirectory(_folder);
        var file = Path.Combine(_folder, "notes.txt");
        File.WriteAllText(file, "");

        Assert.Contains("is a file", Assert.Throws<McpException>(() => _tools.CreateNotebook(file)).Message);
        Assert.Empty(_oneNote.Opened);
    }

    [Fact]
    public void RefusesAFolderInOneDrive() =>
        RefusesInOneDrive(_folder, Path.Combine(_folder, "Work"));

    [Fact]
    public void RefusesALinkIntoOneDrive()
    {
        var oneDrive = Path.Combine(_folder, "OneDrive");
        var link = Path.Combine(_folder, "Link");
        Directory.CreateDirectory(oneDrive);

        // A junction needs no admin rights, unlike a symbolic link
        using (var mklink = Process.Start(new ProcessStartInfo("cmd", $"/c mklink /J \"{link}\" \"{oneDrive}\"") { CreateNoWindow = true, UseShellExecute = false })!)
        {
            mklink.WaitForExit();
            Assert.Equal(0, mklink.ExitCode);
        }

        try
        {
            RefusesInOneDrive(oneDrive, Path.Combine(link, "Work"));
        }
        finally
        {
            // A recursive delete can't remove a junction
            Directory.Delete(link);
        }
    }

    [Fact]
    public void NamesTheDeepestSyncedFolder()
    {
        var inner = Path.Combine(_folder, "Shortcut");
        var saved = Environment.GetEnvironmentVariable("OneDriveCommercial");

        // OneDriveCommercial is read first, so the outer folder would win if the first match won
        Environment.SetEnvironmentVariable("OneDriveCommercial", _folder);
        try
        {
            RefusesInOneDrive(inner, Path.Combine(inner, "Work"), $"({inner})");
        }
        finally
        {
            Environment.SetEnvironmentVariable("OneDriveCommercial", saved);
        }
    }

    [Fact]
    public void RefusesAFolderWhenOneDriveIsADriveRoot() =>
        RefusesInOneDrive(Path.GetPathRoot(_folder)!, Path.Combine(_folder, "Work"));

    [Fact]
    public void RefusesAShortNameIntoOneDrive()
    {
        var oneDrive = Path.Combine(_folder, "OneDrive Long Name");
        Directory.CreateDirectory(oneDrive);
        var shortName = ShortPath(oneDrive);
        // 8.3 names are off on this volume
        if (shortName == oneDrive)
        {
            return;
        }

        RefusesInOneDrive(shortName, Path.Combine(oneDrive, "Work"));
    }

    /// <summary>Every synced SharePoint library this machine has, which the environment variables don't name.</summary>
    [Fact]
    public void RefusesASyncedLibrary()
    {
        using var accounts = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\OneDrive\Accounts");
        var libraries = (accounts?.GetSubKeyNames() ?? [])
            .Select(name => accounts!.OpenSubKey($@"{name}\ScopeIdToMountPointPathCache"))
            .SelectMany(key => key is null ? [] : key.GetValueNames().Select(v => key.GetValue(v) as string))
            .OfType<string>()
            .ToList();
        Assert.All(libraries, library =>
            Assert.Contains("folder OneDrive syncs", Assert.Throws<McpException>(() => _tools.CreateNotebook(Path.Combine(library, "Work"))).Message));
        Assert.Empty(_oneNote.Opened);
    }

    /// <summary>Every synced team site library this machine has.</summary>
    [Fact]
    public void NamesTheWebUrlAndSiteAssetsForATeamSiteLibrary()
    {
        using var providers = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Software\SyncEngines\Providers\OneDrive");
        var libraries = (providers?.GetSubKeyNames() ?? [])
            .Select(name => providers!.OpenSubKey(name))
            .Where(key => key?.GetValue("LibraryType") as string == "teamsite")
            .Select(key => (Root: key!.GetValue("MountPoint") as string, Url: key.GetValue("UrlNamespace") as string, Site: (key.GetValue("WebUrl") as string)?.TrimEnd('/')))
            .Where(library => library is { Root: not null, Url: not null, Site: not null })
            .ToList();

        Assert.All(libraries, library =>
        {
            var message = Assert.Throws<McpException>(() => _tools.CreateNotebook(Path.Combine(library.Root!, "R&D #2", "Work 50%"))).Message;
            Assert.Contains($"Site Assets: {library.Site}/SiteAssets/Work 50%25. ", message);
            Assert.EndsWith($"Or this folder's URL: {library.Url!.TrimEnd('/')}/R&D %232/Work 50%25.", message);
        });
    }

    private static string ShortPath(string path)
    {
        var buffer = new System.Text.StringBuilder(1024);
        return GetShortPathName(path, buffer, buffer.Capacity) > 0 ? buffer.ToString() : path;
    }

    [System.Runtime.InteropServices.DllImport("kernel32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
    private static extern int GetShortPathName(string longPath, System.Text.StringBuilder shortPath, int bufferLength);

    [Theory]
    [InlineData(" ", "path is empty")]
    [InlineData("Work", "path must be an https:// OneDrive or SharePoint URL, or an absolute local folder path")]
    [InlineData("http://x.test/Work", "path must be an https:// OneDrive or SharePoint URL, or an absolute local folder path")]
    [InlineData("https://x.test/OneNote/Work?csf=1&web=1", "path must be the notebook's folder URL, without a query string such as ?web=1")]
    [InlineData("https://x.test/OneNote/Work#top", "path must be the notebook's folder URL, without a query string such as ?web=1")]
    [InlineData("https://x.test/_layouts/15/Doc.aspx", "path is a page, file, or share link. Pass the notebook's folder URL.")]
    [InlineData("https://x.test/:f:/g/personal/me/EaBcD123", "path is a page, file, or share link. Pass the notebook's folder URL.")]
    [InlineData("https://x.test/Shared%20Documents/Forms/AllItems.aspx", "path is a page or file URL. Pass the notebook's folder URL.")]
    [InlineData("https://x.test/Docs/Forms/Work", "path is a page or file URL. Pass the notebook's folder URL.")]
    [InlineData("https://x.test/OneNote/Work/Open%20Notebook.onetoc2", "path is a page or file URL. Pass the notebook's folder URL.")]
    [InlineData("https://x.test/OneNote/Work/Notes.ONE/", "path is a page or file URL. Pass the notebook's folder URL.")]
    [InlineData("https://x.test/", "path needs the notebook's folder name at the end")]
    [InlineData("C:\\", "path needs the notebook's folder name at the end")]
    [InlineData("\\\\server\\share\\", "path needs the notebook's folder name at the end")]
    [InlineData("\\\\?\\C:\\Work", "path must be a folder path, not a device path: \"\\\\?\\C:\\Work\"")]
    [InlineData("C:\\NUL", "path must be a folder path, not a device path: \"C:\\NUL\"")]
    [InlineData("C:\\a*b", "path has a character a folder name can't hold: \"C:\\a*b\"")]
    public void RefusesABadPath(string path, string error)
    {
        Assert.Equal(error, Assert.Throws<McpException>(() => _tools.CreateNotebook(path)).Message);
        Assert.Empty(_oneNote.Opened);
    }

    [Fact]
    public void ClosesANotebook()
    {
        var result = JsonDocument.Parse(_tools.CloseNotebook(" nb ")).RootElement;

        Assert.Equal(["nb"], _oneNote.Closed);
        Assert.Equal("closed", result.GetProperty("status").GetString());
        Assert.Equal($"{Url}/", result.GetProperty("path").GetString());
    }

    [Fact]
    public void SaysAlreadyOpenWhateverTheIdCase()
    {
        _oneNote.Open = (_, _, _) => "OLD";

        Assert.Equal("already open", JsonDocument.Parse(_tools.CreateNotebook(Url)).RootElement.GetProperty("status").GetString());
    }

    /// <summary>Sets OneDrive's folder for the call, so the test doesn't depend on the machine's.</summary>
    private void RefusesInOneDrive(string oneDrive, string path, string expected = "folder OneDrive syncs")
    {
        const string variable = "OneDriveConsumer";
        var saved = Environment.GetEnvironmentVariable(variable);
        Environment.SetEnvironmentVariable(variable, oneDrive);
        try
        {
            Assert.Contains(expected, Assert.Throws<McpException>(() => _tools.CreateNotebook(path)).Message);
            Assert.Empty(_oneNote.Opened);
        }
        finally
        {
            Environment.SetEnvironmentVariable(variable, saved);
        }
    }

    [Theory]
    [InlineData("s1", "Not a notebook: Section")]
    [InlineData(" ", "notebookId is empty")]
    public void RefusesABadClose(string id, string error)
    {
        Assert.Equal(error, Assert.Throws<McpException>(() => _tools.CloseNotebook(id)).Message);
        Assert.Empty(_oneNote.Closed);
    }
}
