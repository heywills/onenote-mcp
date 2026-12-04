using System.Text.Json;
using Microsoft.Office.Interop.OneNote;
using ModelContextProtocol;

namespace OneNoteMcp.Tests;

/// <summary>
/// Creating and deleting sections and section groups, with <see cref="FakeOneNote"/> in place of OneNote.
/// </summary>
public sealed class SectionTests
{
    private const string Notebook = $"""
        <one:Notebook xmlns:one="{FakeOneNote.Ns}" name="N" ID="nb" path="https://x.test/N/">
          <one:Section name="Notes" ID="s1" path="https://x.test/N/Notes.one"/>
          <one:Section name="Shown" ID="s2" path="https://x.test/N/Filed.one"/>
          <one:SectionGroup name="Archive" ID="g1" path="https://x.test/N/Archive/">
            <one:Section name="Old" ID="s3" path="https://x.test/N/Archive/Old.one"/>
            <one:SectionGroup name="Older" ID="g2" path="https://x.test/N/Archive/Older/">
              <one:Section name="Oldest" ID="s4" path="https://x.test/N/Archive/Older/Oldest.one"/>
            </one:SectionGroup>
          </one:SectionGroup>
          <one:SectionGroup name="Empty" ID="g4" path="https://x.test/N/Empty/"/>
          <one:SectionGroup name="OneNote_RecycleBin" ID="bin" path="https://x.test/N/OneNote_RecycleBin/" isRecycleBin="true">
            <one:Section name="Deleted Pages" ID="dp" isInRecycleBin="true" isDeletedPages="true"/>
            <one:Section name="Gone" ID="s5" isInRecycleBin="true"/>
            <one:SectionGroup name="Binned" ID="g3" isInRecycleBin="true"/>
          </one:SectionGroup>
        </one:Notebook>
        """;

    private readonly FakeOneNote _oneNote = new();
    private readonly OneNoteTools _tools;

    public SectionTests()
    {
        _tools = new(_oneNote);
        _oneNote.Hierarchy = (id, scope) => scope switch
        {
            HierarchyScope.hsSections => Node(id),
            HierarchyScope.hsSelf when id == "new" => $"""<one:Section xmlns:one="{FakeOneNote.Ns}" name="New_" ID="new"/>""",
            _ => throw new InvalidOperationException($"Unexpected read of {id} at {scope}"),
        };
        _oneNote.Open = (_, _, _) => "new";
    }

    [Fact]
    public void CreatesASection()
    {
        var result = JsonDocument.Parse(_tools.CreateSection(" nb ", " New ")).RootElement;

        Assert.Equal([("New.one", "nb", CreateFileType.cftSection)], _oneNote.Opened);
        Assert.Equal("new", result.GetProperty("section_id").GetString());
        // The name OneNote gave it
        Assert.Equal("New_", result.GetProperty("name").GetString());
        Assert.Equal(["nb"], _oneNote.Synced);
    }

    [Fact]
    public void CreatesASectionGroup()
    {
        var result = JsonDocument.Parse(_tools.CreateSectionGroup("g1", "New")).RootElement;

        Assert.Equal([("New", "g1", CreateFileType.cftFolder)], _oneNote.Opened);
        Assert.Equal("new", result.GetProperty("section_group_id").GetString());
    }

    [Theory]
    [InlineData("nb", "notes", false, "Section \"Notes\" already exists there: s1")]
    [InlineData("nb", "Filed", false, "Section \"Shown\" already exists there: s2")]
    [InlineData("nb", "archive", true, "Section group \"Archive\" already exists there: g1")]
    [InlineData("nb", "OneNote_RecycleBin", true, "\"OneNote_RecycleBin\" is the Recycle Bin's folder name")]
    // A notebook with no Recycle Bin yet, or a group
    [InlineData("g1", "onenote_recyclebin", true, "\"OneNote_RecycleBin\" is the Recycle Bin's folder name")]
    [InlineData("s1", "New", false, "parentId must be a notebook or section group, not a Section")]
    [InlineData("bin", "New", false, "Can't create in the Recycle Bin")]
    [InlineData("nb", " ", false, "name is empty")]
    [InlineData("nb", "a/b", false, "name can't contain \\ / : * ? \" < > | # or control characters")]
    [InlineData("nb", "a\\b", true, "name can't contain \\ / : * ? \" < > | # or control characters")]
    [InlineData("nb", "a#b", false, "name can't contain \\ / : * ? \" < > | # or control characters")]
    [InlineData("nb", "a\tb", false, "name can't contain \\ / : * ? \" < > | # or control characters")]
    [InlineData("nb", "a.", false, "name can't end with a period")]
    [InlineData(" ", "New", false, "parentId is empty")]
    public void RefusesABadCreate(string parentId, string name, bool group, string error)
    {
        var e = Assert.Throws<McpException>(() => group ? _tools.CreateSectionGroup(parentId, name) : _tools.CreateSection(parentId, name));

        Assert.Equal(error, e.Message);
        Assert.Empty(_oneNote.Opened);
    }

    [Fact]
    public void RefusesAnExistingSectionTheNameCheckMissed()
    {
        _oneNote.Open = (_, _, _) => "s1";

        Assert.Equal("Section \"Notes\" already exists there: s1", Assert.Throws<McpException>(() => _tools.CreateSection("nb", "New")).Message);
    }

    [Fact]
    public void DeletesASection()
    {
        Assert.Contains("\"name\": \"Notes\"", _tools.DeleteSection("s1"));
        Assert.Equal([("s1", false)], _oneNote.Deleted);
    }

    [Fact]
    public void DeletesASectionGroupWithItsNestedSections()
    {
        var result = JsonDocument.Parse(_tools.DeleteSectionGroup("g1")).RootElement;

        Assert.Equal(2, result.GetProperty("sections").GetInt32());
        Assert.Equal([("g1", false)], _oneNote.Deleted);
    }

    [Fact]
    public void DeletesAnEmptySectionGroup()
    {
        var result = JsonDocument.Parse(_tools.DeleteSectionGroup("g4")).RootElement;

        Assert.Equal("deleted, it had no sections", result.GetProperty("status").GetString());
        Assert.Equal([("g4", false)], _oneNote.Deleted);
    }

    [Theory]
    [InlineData("g1", false, "Not a section: SectionGroup")]
    [InlineData("s1", true, "Not a section group: Section")]
    [InlineData("nb", false, "Not a section: Notebook")]
    [InlineData("bin", true, "Can't delete the Recycle Bin")]
    [InlineData("dp", false, "Can't delete Deleted Pages")]
    [InlineData("s5", false, "The section is already in the Recycle Bin")]
    [InlineData("g3", true, "The section group is already in the Recycle Bin")]
    [InlineData(" ", false, "sectionId is empty")]
    public void RefusesABadDelete(string id, bool group, string error)
    {
        var e = Assert.Throws<McpException>(() => group ? _tools.DeleteSectionGroup(id) : _tools.DeleteSection(id));

        Assert.Equal(error, e.Message);
        Assert.Empty(_oneNote.Deleted);
    }

    /// <summary>The node with this ID in <see cref="Notebook"/>, as a scoped read returns it.</summary>
    private static string Node(string id)
    {
        var root = System.Xml.Linq.XElement.Parse(Notebook);
        return root.DescendantsAndSelf().Single(e => (string?)e.Attribute("ID") == id).ToString();
    }
}
