using System.Diagnostics;
using System.Text.Json;
using Microsoft.Office.Interop.OneNote;
using ModelContextProtocol;

namespace OneNoteMcp.Tests;

/// <summary>
/// Creating, opening, and closing notebooks, with <see cref="FakeOneNote"/> in place of OneNote.
/// </summary>
public sealed class NotebookTests : IDisposable
{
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
            (_, HierarchyScope.hsSelf) => $"""<one:Notebook xmlns:one="{FakeOneNote.Ns}" name="Work" ID="{id}" path="{Url}/"/>""",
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
        Assert.Equal("Work", result.GetProperty("name").GetString());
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
        }

        try
        {
            Assert.True(Directory.Exists(link));
            RefusesInOneDrive(oneDrive, Path.Combine(link, "Work"));
        }
        finally
        {
            // A recursive delete can't remove a junction
            Directory.Delete(link);
        }
    }

    [Theory]
    [InlineData(" ", "path is empty")]
    [InlineData("Work", "path must be an https:// OneDrive or SharePoint URL, or an absolute local folder path")]
    [InlineData("http://x.test/Work", "path must be an https:// OneDrive or SharePoint URL, or an absolute local folder path")]
    [InlineData("https://x.test/OneNote/Work?csf=1&web=1", "path must be the notebook's folder URL, without a query string such as ?web=1")]
    [InlineData("https://x.test/OneNote/Work#top", "path must be the notebook's folder URL, without a query string such as ?web=1")]
    [InlineData("https://x.test/_layouts/15/Doc.aspx", "path is a page or file link. Pass the notebook's folder URL.")]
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
    private void RefusesInOneDrive(string oneDrive, string path)
    {
        const string variable = "OneDriveConsumer";
        var saved = Environment.GetEnvironmentVariable(variable);
        Environment.SetEnvironmentVariable(variable, oneDrive);
        try
        {
            Assert.Contains("OneDrive web URL", Assert.Throws<McpException>(() => _tools.CreateNotebook(path)).Message);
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
