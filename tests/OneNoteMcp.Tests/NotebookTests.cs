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
    public void RefusesAFolderInOneDrive()
    {
        const string variable = "OneDriveConsumer";
        var saved = Environment.GetEnvironmentVariable(variable);
        Environment.SetEnvironmentVariable(variable, _folder);
        try
        {
            Assert.Contains("OneDrive web URL", Assert.Throws<McpException>(() => _tools.CreateNotebook(Path.Combine(_folder, "Work"))).Message);
            Assert.Empty(_oneNote.Opened);
        }
        finally
        {
            Environment.SetEnvironmentVariable(variable, saved);
        }
    }

    [Theory]
    [InlineData(" ", "path is empty")]
    [InlineData("Work", "path must be an https:// OneDrive or SharePoint URL, or an absolute local folder path")]
    [InlineData("http://x.test/Work", "path must be an https:// OneDrive or SharePoint URL, or an absolute local folder path")]
    [InlineData("C:\\", "path needs the notebook's folder name at the end")]
    [InlineData("\\\\server\\share\\", "path needs the notebook's folder name at the end")]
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

    [Theory]
    [InlineData("s1", "Not a notebook: Section")]
    [InlineData(" ", "notebookId is empty")]
    public void RefusesABadClose(string id, string error)
    {
        Assert.Equal(error, Assert.Throws<McpException>(() => _tools.CloseNotebook(id)).Message);
        Assert.Empty(_oneNote.Closed);
    }
}
