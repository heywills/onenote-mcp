using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Microsoft.Office.Interop.OneNote;
using ModelContextProtocol;

namespace OneNoteMcp.Tests;

/// <summary>
/// Saving a page for editing and applying the file, through the tools.
/// </summary>
public sealed class PageEditTests : IDisposable
{
    private static readonly XNamespace One = Hierarchy.One;
    private readonly FakeOneNote _oneNote = new();
    private readonly OneNoteTools _tools;
    private readonly string _folder = Path.Combine(Path.GetTempPath(), $"onenote-edit-test-{Guid.NewGuid():N}");

    /// <summary>A main outline, a margin note, and an image outside any outline.</summary>
    private string _page = $"""
        <one:Page xmlns:one="{FakeOneNote.Ns}" ID="page" name="Plan" lastModifiedTime="2026-11-28T06:02:35.000Z">
          <one:QuickStyleDef index="0" name="p" font="Calibri" fontSize="11.0"/>
          <one:Title><one:OE objectID="title"><one:T><![CDATA[Plan]]></one:T></one:OE></one:Title>
          <one:Outline objectID="main"><one:Position x="36" y="80" z="0"/><one:Size width="300" height="100"/>
            <one:OEChildren><one:OE objectID="m1"><one:T><![CDATA[Main text]]></one:T></one:OE></one:OEChildren></one:Outline>
          <one:Outline objectID="note"><one:Position x="400" y="80" z="1"/><one:Size width="100" height="20"/>
            <one:OEChildren><one:OE objectID="n1"><one:T><![CDATA[Margin note]]></one:T></one:OE></one:OEChildren></one:Outline>
          <one:Image objectID="pic"><one:Position x="36" y="300" z="2"/><one:Size width="20" height="10"/><one:CallbackID callbackID="cb"/></one:Image>
        </one:Page>
        """;

    public PageEditTests()
    {
        _tools = new(_oneNote);
        _oneNote.NoLinks();
        _oneNote.Hierarchy = (id, scope) => id == "page" && scope == HierarchyScope.hsSelf
            ? $"""<one:Page xmlns:one="{FakeOneNote.Ns}" ID="page" name="Plan"/>"""
            : throw new InvalidOperationException($"Unexpected {id} {scope}");
        _oneNote.PageContent = id => id == "page" ? _page : throw new InvalidOperationException(id);
        _oneNote.Image = (_, _) => Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==");
    }

    public void Dispose()
    {
        if (Directory.Exists(_folder))
        {
            Directory.Delete(_folder, recursive: true);
        }
    }

    /// <summary>Saves the page for editing, and returns the file's path.</summary>
    private string Save(string format = "markdown")
    {
        var path = Path.Combine(_folder, format == "html" ? "page.html" : "page.md");
        _tools.GetPage("page", path, format: format, edit: true);
        return path;
    }

    private static void Change(string path, Func<string, string> change) => File.WriteAllText(path, change(File.ReadAllText(path)));

    private JsonElement Edit(string path) => JsonDocument.Parse(_tools.EditPage("page", path)).RootElement;

    private string Refusal(string path) => Assert.Throws<McpException>(() => _tools.EditPage("page", path)).Message;

    private XElement Update() => XElement.Parse(Assert.Single(_oneNote.Updated));

    [Fact]
    public void SavesAMarkerBeforeEachOutline()
    {
        var text = File.ReadAllText(Save());

        Assert.StartsWith("# Plan\n\n<!-- onenote-edit page=\"page\" format=\"markdown\" title=\"", text);
        Assert.Matches("""\n<!-- onenote-outline id="main" text="[0-9a-f]{16}" -->\nMain text\n\n<!-- onenote-outline id="note" text="[0-9a-f]{16}" -->\nMargin note\n\n<!-- onenote-image id="pic" text="[0-9a-f]{16}" -->\n!\[Image 1\]\(page_images/image-1.png\)\n$""", text);
    }

    [Fact]
    public void ListsStackedOutlinesTopToBottomInHtml()
    {
        // The note sits above the main text, but comes after it in the XML
        _page = _page.Replace("""<one:Position x="400" y="80" z="1"/>""", """<one:Position x="36" y="40" z="1"/>""");
        var path = Save("html");
        var text = File.ReadAllText(path);

        Assert.DoesNotContain("class=\"outline\"", text);
        Assert.Contains("<style>", text);
        Assert.True(text.IndexOf("Margin note", StringComparison.Ordinal) < text.IndexOf("Main text", StringComparison.Ordinal));
        Change(path, t => t.Replace("Margin note", "Margin note changed"));
        Edit(path);
        Assert.Equal("note", Update().Element(One + "Outline")!.Attribute("objectID")!.Value);
    }

    [Fact]
    public void ChangesNothingWhenTheFileIsUnchanged()
    {
        var result = Edit(Save());

        Assert.Equal(3, result.GetProperty("unchanged").GetInt32());
        Assert.Empty(_oneNote.Updated);
        Assert.Empty(_oneNote.DeletedContent);
    }

    [Theory]
    [InlineData("markdown")]
    [InlineData("html")]
    public void ReplacesAChangedOutlineByItsId(string format)
    {
        var path = Save(format);
        Change(path, t => t.Replace("Main text", "Main text changed"));

        var result = Edit(path);

        Assert.Equal((1, 2), (result.GetProperty("changed").GetInt32(), result.GetProperty("unchanged").GetInt32()));
        var outline = Assert.Single(Update().Elements(One + "Outline"));
        Assert.Equal("main", outline.Attribute("objectID")!.Value);
        Assert.Equal("Main text changed", outline.Descendants(One + "T").Single().Value);
        Assert.Equal(new DateTime(2026, 11, 28, 6, 2, 35, DateTimeKind.Utc), Assert.Single(_oneNote.UpdateTimes));
    }

    [Fact]
    public void LeavesAPlacedOutlineWhereItIs()
    {
        var path = Save("html");
        Assert.Contains("<div class=\"outline\" style=\"position:absolute;left:400pt;top:80pt;max-width:100pt;z-index:1\">\n<p>Margin note</p>\n</div>", File.ReadAllText(path));
        Change(path, t => t.Replace("Margin note", "Margin note changed"));

        Edit(path);

        // OneNote keeps the place it has now, even if the user moved the outline since the save
        var outline = Update().Element(One + "Outline")!;
        Assert.Equal("note", outline.Attribute("objectID")!.Value);
        Assert.Null(outline.Element(One + "Position"));
    }

    [Fact]
    public void DeletesAnOutlineWhoseTextIsGone()
    {
        var path = Save();
        Change(path, t => t.Replace("Margin note", ""));

        Assert.Equal("the outline starting \"Margin note\"", Assert.Single(Edit(path).GetProperty("deleted").EnumerateArray()).GetString());
        Assert.Empty(_oneNote.Updated);
        Assert.Equal(["note"], _oneNote.DeletedContent);
    }

    [Fact]
    public void RefusesAFileThatLostAMarker()
    {
        var path = Save();
        Change(path, t => System.Text.RegularExpressions.Regex.Replace(t, "<!-- onenote-outline id=\"note\"[^\n]*\n", ""));

        Assert.Equal("The file has no marker for the outline starting \"Margin note\". Keep every marker: to delete an outline, remove its text and keep its marker.", Refusal(path));
        Assert.Empty(_oneNote.DeletedContent);
    }

    [Theory]
    [InlineData("""<one:Outline objectID="ink"><one:InkDrawing/></one:Outline>""")]
    [InlineData("""<one:Outline objectID="empty"><one:OEChildren><one:OE objectID="e1"><one:T><![CDATA[]]></one:T></one:OE></one:OEChildren></one:Outline>""")]
    public void LeavesAnOutlineSavedWithNoTextAlone(string outline)
    {
        _page = _page.Replace("</one:Page>", $"{outline}</one:Page>");
        var path = Save();
        Change(path, t => t.Replace("Main text", "Main text changed"));

        Assert.Equal(1, Edit(path).GetProperty("changed").GetInt32());
        Assert.Empty(_oneNote.DeletedContent);
    }

    [Fact]
    public void LeavesAnOutlineAloneWhenOnlyLineEndSpacesChanged()
    {
        var path = Save();
        Change(path, t => t.Replace("Main text\n", "Main text  \t\n"));

        Assert.Equal(3, Edit(path).GetProperty("unchanged").GetInt32());
        Assert.Empty(_oneNote.Updated);
    }

    [Fact]
    public void ReadsIndentedMarkers()
    {
        var path = Save("html");
        Change(path, t => t.Replace("\n<!-- onenote-outline", "\n  <!-- onenote-outline").Replace("Main text", "Main text changed"));

        Assert.Equal(1, Edit(path).GetProperty("changed").GetInt32());
    }

    [Fact]
    public void AddsNewTextAsAnOutlineAtTheBottom()
    {
        var path = Save();
        Change(path, t => t + "\n<!-- onenote-outline -->\nNew bit\n");

        Assert.Equal(1, Edit(path).GetProperty("added").GetInt32());
        var outline = Assert.Single(Update().Elements(One + "Outline"));
        Assert.Null(outline.Attribute("objectID"));
        Assert.Equal("330", outline.Element(One + "Position")!.Attribute("y")!.Value);
    }

    [Fact]
    public void RenamesThePage()
    {
        var path = Save();
        Change(path, t => t.Replace("# Plan", "# New plan"));

        var result = Edit(path);

        Assert.Equal(("New plan", true), (result.GetProperty("title").GetString(), result.GetProperty("title_changed").GetBoolean()));
        var title = Update().Element(One + "Title")!.Element(One + "OE")!;
        Assert.Equal(("title", "New plan"), (title.Attribute("objectID")!.Value, title.Element(One + "T")!.Value));
    }

    [Fact]
    public void ReportsNoTitleForAnUntitledPage()
    {
        // OneNote names an untitled page after its first line
        _page = _page.Replace("name=\"Plan\"", "name=\"Main text\"").Replace("<![CDATA[Plan]]>", "<![CDATA[]]>");
        var path = Save();
        Change(path, t => t.Replace("Main text", "Main text changed"));

        var result = Edit(path);

        Assert.Equal(("", false), (result.GetProperty("title").GetString(), result.GetProperty("title_changed").GetBoolean()));
    }

    /// <summary>OneNote moves an image paragraph's and outline's times soon after a page is created.</summary>
    [Fact]
    public void EditsAnOutlineWhoseTimesMovedSinceTheSave()
    {
        _page = _page.Replace("<one:Outline objectID=\"main\">", "<one:Outline objectID=\"main\" lastModifiedTime=\"2026-11-28T06:02:35.000Z\">")
            .Replace("<one:OE objectID=\"m1\">", "<one:OE objectID=\"m1\" lastModifiedTime=\"2026-11-28T06:02:35.000Z\">");
        var path = Save();
        _page = _page.Replace("06:02:35", "06:02:36");
        Change(path, t => t.Replace("Main text", "Main text changed"));

        Assert.Equal(1, Edit(path).GetProperty("changed").GetInt32());
    }

    [Fact]
    public void RefusesAnOutlineChangedInOneNoteSinceTheSave()
    {
        var path = Save();
        _page = _page.Replace("Main text", "Changed in OneNote");
        Change(path, t => t.Replace("Main text", "Main text changed"));

        Assert.Equal("Can't change or delete the outline starting \"Changed in OneNote\": it changed in OneNote since the file was saved. Save the page again and redo the edit.", Refusal(path));
        Assert.Empty(_oneNote.Updated);
    }

    [Fact]
    public void LeavesAnOutlineChangedInOneNoteAloneWhenTheFileDoesnt()
    {
        var path = Save();
        _page = _page.Replace("Margin note", "Changed in OneNote");
        Change(path, t => t.Replace("Main text", "Main text changed"));

        Assert.Equal(1, Edit(path).GetProperty("changed").GetInt32());
    }

    [Theory]
    [InlineData("Main text", "Main text changed")]
    [InlineData("Main text", "")]
    public void RefusesAnOutlineWithAnAttachedFile(string from, string to)
    {
        _page = _page.Replace("<one:T><![CDATA[Main text]]></one:T>", """<one:T><![CDATA[Main text]]></one:T><one:InsertedFile pathCache="x" preferredName="a.pdf"/>""");
        var path = Save();
        Change(path, t => t.Replace(from, to));

        Assert.Equal("Can't change or delete the outline starting \"Main text\": it holds ink, an attached file, audio, or video.", Refusal(path));
    }

    [Fact]
    public void RefusesAnOutlineWithAnImageThatWasntSaved()
    {
        _page = _page.Replace("<one:T><![CDATA[Main text]]></one:T>", """<one:T><![CDATA[Main text]]></one:T><one:Image><one:CallbackID callbackID="gone"/></one:Image>""");
        _oneNote.Image = (_, id) => id == "gone" ? throw new McpException("Not downloaded") : [];
        var path = Save();
        Change(path, t => t.Replace("Main text", "Main text changed"));

        Assert.Equal("Can't change or delete the outline starting \"Main text\": an image on it couldn't be saved.", Refusal(path));
    }

    [Fact]
    public void ChecksForMissingImagesWhenTheFileDoesntSay()
    {
        _page = _page.Replace("<one:T><![CDATA[Main text]]></one:T>", """<one:T><![CDATA[Main text]]></one:T><one:Image><one:CallbackID callbackID="gone"/></one:Image>""");
        _oneNote.Image = (_, id) => id == "gone" ? throw new McpException("Not downloaded") : [];
        var path = Save();
        Change(path, t => t.Replace(" locked=\"an image on it couldn't be saved\"", "").Replace("Main text", "Main text changed"));

        Assert.Equal("Can't change or delete the outline starting \"Main text\": an image on it couldn't be saved.", Refusal(path));
    }

    [Fact]
    public void DeletesAnOutlineWithAnImageThatCantBeReadNow()
    {
        _page = _page.Replace("<one:T><![CDATA[Margin note]]></one:T>", """<one:T><![CDATA[Margin note]]></one:T><one:Image><one:CallbackID callbackID="gone"/></one:Image>""");
        _oneNote.Image = (_, id) => id == "gone" ? throw new McpException("Not downloaded") : [];
        var path = Save();
        Change(path, t => System.Text.RegularExpressions.Regex.Replace(t, "(<!-- onenote-outline id=\"note\"[^\n]*\n)[^<]*", "$1"));

        Edit(path);

        Assert.Equal(["note"], _oneNote.DeletedContent);
    }

    [Theory]
    [InlineData("markdown")]
    [InlineData("html")]
    public void RefusesAChangeThatWouldTurnASavedImageIntoALink(string format)
    {
        ImageInMain("odd");
        var png = _oneNote.Image;
        _oneNote.Image = (page, id) => id == "odd" ? [1, 2, 3] : png(page, id);
        Assert.Equal(LostImage, RefusalAfter(format, t => t.Replace("Main text", "Main text changed")));
    }

    private const string LostImage = "Can't change the outline starting \"Main text\": an image on it couldn't be saved or can't be added again, so it would be lost. Leave the outline as saved.";

    private string RefusalAfter(string format, Func<string, string> change)
    {
        var path = Save(format);
        Change(path, change);
        return Refusal(path);
    }

    /// <summary>Adds an image to the main outline, with its callback ID.</summary>
    private void ImageInMain(string callbackId) =>
        _page = _page.Replace("<one:T><![CDATA[Main text]]></one:T>", $"""<one:T><![CDATA[Main text]]></one:T><one:Image><one:CallbackID callbackID="{callbackId}"/></one:Image>""");

    [Fact]
    public void RefusesAChangeToAnOutlineWhoseImageDownloadedSinceTheSave()
    {
        ImageInMain("late");
        var downloaded = false;
        var png = _oneNote.Image;
        _oneNote.Image = (page, id) => id == "late" && !downloaded ? throw new McpException("Not downloaded") : png(page, id);
        var path = Save();
        downloaded = true;
        Change(path, t => t.Replace(" locked=\"an image on it couldn't be saved\"", "").Replace("Main text", "Main text changed"));

        Assert.Equal(LostImage, Refusal(path));
    }

    [Theory]
    [InlineData("markdown", "![Image 1](page_images/image-1.png)", "[![Image 1](page_images/image-1.png)](https://x.test)")]
    [InlineData("html", "<img src=\"page_images/image-1.png\" alt=\"Image 1\">", "<a href=\"https://x.test\"><img src=\"page_images/image-1.png\" alt=\"Image 1\"></a>")]
    public void RefusesAChangeThatPutsASavedImageInALink(string format, string image, string linked)
    {
        ImageInMain("cb2");
        Assert.Equal(LostImage, RefusalAfter(format, t => t.Replace(image, linked).Replace("Main text", "Main text changed")));
    }

    [Fact]
    public void ChangesAnOutlineWithAPlainLinkToAnOldImage()
    {
        _page = _page.Replace("<![CDATA[Main text]]>", """<![CDATA[Main text <a href="old_images/image-9.png">old</a>]]>""");
        var path = Save();
        Change(path, t => t.Replace("Main text", "Main text changed"));

        Assert.Equal(1, Edit(path).GetProperty("changed").GetInt32());
    }

    private static McpException Stale() =>
        new("The page changed since it was read (0x80042010)", new System.Runtime.InteropServices.COMException("x", unchecked((int)0x80042010)));

    /// <summary>The page's time moves with no content change, as during a new page's first sync.</summary>
    private void MoveTheTime() => _page = _page.Replace("06:02:35", "06:02:40");

    [Fact]
    public void RetriesAnUpdateRefusedForAStaleTime()
    {
        _oneNote.Update = _ =>
        {
            if (_oneNote.Updated.Count == 1)
            {
                MoveTheTime();
                throw Stale();
            }
        };
        var path = Save();
        Change(path, t => t.Replace("Main text", "Main text changed"));

        Assert.Equal(1, Edit(path).GetProperty("changed").GetInt32());
        Assert.Equal([new DateTime(2026, 11, 28, 6, 2, 35, DateTimeKind.Utc), new DateTime(2026, 11, 28, 6, 2, 40, DateTimeKind.Utc)], _oneNote.UpdateTimes);
    }

    [Fact]
    public void RetriesAStaleUpdateOnlyOnce()
    {
        _oneNote.Update = _ => throw Stale();
        var path = Save();
        Change(path, t => t.Replace("Main text", "Main text changed"));

        Assert.Equal("The page changed since it was read (0x80042010)", Refusal(path));
        Assert.Equal(2, _oneNote.Updated.Count);
    }

    [Fact]
    public void DoesntRetryAStaleUpdateWhenTheOutlineChanged()
    {
        _oneNote.Update = _ =>
        {
            _page = _page.Replace("Main text", "Changed in OneNote");
            throw Stale();
        };
        var path = Save();
        Change(path, t => t.Replace("Main text", "Main text changed"));

        Assert.StartsWith("Can't change or delete the outline starting \"Changed in OneNote\": it changed in OneNote", Refusal(path));
        Assert.Single(_oneNote.Updated);
    }

    [Fact]
    public void RetriesADeleteRefusedForAStaleTime()
    {
        _oneNote.ContentDelete = _ =>
        {
            if (_oneNote.DeletedContent.Count == 1)
            {
                MoveTheTime();
                throw Stale();
            }
        };
        var path = Save();
        Change(path, t => t.Replace("Main text", "Main text changed").Replace("Margin note", ""));

        var result = Edit(path);

        Assert.Equal((1, 1), (result.GetProperty("changed").GetInt32(), result.GetProperty("deleted").GetArrayLength()));
        Assert.Equal(["note", "note"], _oneNote.DeletedContent);
    }

    [Fact]
    public void DoesntRetryAStaleDeleteWhenTheOutlineChanged()
    {
        _oneNote.ContentDelete = _ =>
        {
            _page = _page.Replace("Margin note", "Changed in OneNote");
            throw Stale();
        };
        var path = Save();
        Change(path, t => t.Replace("Margin note", ""));

        Assert.StartsWith("Part of the edit was applied (changed 0, added 0, renamed no, deleted none). Didn't delete the outline starting \"Margin note\" or anything after it: Can't change or delete the outline starting \"Changed in OneNote\"", Refusal(path));
        Assert.Single(_oneNote.DeletedContent);
    }

    /// <summary>The user types in a later outline to delete, which moves the page's time.</summary>
    [Fact]
    public void ChecksEveryDeleteLeftBeforeRetryingAStaleOne()
    {
        _oneNote.ContentDelete = _ =>
        {
            _page = _page.Replace("Margin note", "Typed in OneNote");
            MoveTheTime();
            throw Stale();
        };
        var path = Save();
        Change(path, t => t.Replace("Main text", "").Replace("Margin note", ""));

        Assert.StartsWith("Part of the edit was applied (changed 0, added 0, renamed no, deleted none). Didn't delete the outline starting \"Main text\" or anything after it: Can't change or delete the outline starting \"Typed in OneNote\"", Refusal(path));
        Assert.Equal(["main"], _oneNote.DeletedContent);
    }

    [Fact]
    public void DoesntReportAnOutlineDeletedInOneNote()
    {
        _oneNote.ContentDelete = _ =>
        {
            _page = Regex.Replace(_page, "<one:Outline objectID=\"note\">.*?</one:Outline>", "", RegexOptions.Singleline);
            MoveTheTime();
            throw Stale();
        };
        var path = Save();
        Change(path, t => t.Replace("Margin note", ""));

        Assert.Equal(0, Edit(path).GetProperty("deleted").GetArrayLength());
        Assert.Equal(["note"], _oneNote.DeletedContent);
    }

    [Fact]
    public void SaysAnEditMayHaveBeenAppliedWhenTheConnectionDrops()
    {
        _oneNote.Update = _ => throw new McpException("The remote procedure call failed.", new System.Runtime.InteropServices.COMException("x", unchecked((int)0x800706BE)));
        var path = Save();
        Change(path, t => t.Replace("Main text", "Main text changed"));

        Assert.StartsWith("The edit may have been applied, and nothing was deleted: The remote procedure call failed.", Refusal(path));
    }

    [Fact]
    public void RefusesTextAddedToAnUnsavedImagesLine()
    {
        ImageInMain("late");
        var downloaded = false;
        var png = _oneNote.Image;
        _oneNote.Image = (page, id) => id == "late" && !downloaded ? throw new McpException("Not downloaded") : png(page, id);
        var path = Save();
        downloaded = true;
        Change(path, t => System.Text.RegularExpressions.Regex.Replace(t.Replace(" locked=\"an image on it couldn't be saved\"", ""), @"(\[Image 1: [^\n]*\])", "- [ ] $1 and more"));

        Assert.Equal(LostImage, Refusal(path));
    }

    [Fact]
    public void RefusesASavedImageThatLoadsButOneNoteCantTake()
    {
        ImageInMain("cb2");
        var path = Save();
        File.WriteAllBytes(Path.Combine(_folder, "page_images", "image-1.png"), [1, 2, 3]);
        Change(path, t => t.Replace("Main text", "Main text changed"));

        Assert.Equal(LostImage, Refusal(path));
    }

    [Fact]
    public void RefusesASavedImageMovedIntoALinkInAnotherOutline()
    {
        ImageInMain("cb2");
        var path = Save();
        Change(path, t => t.Replace("\n\n![Image 1](page_images/image-1.png)", "").Replace("Margin note", "[![Image 1](page_images/image-1.png)](https://x.test)"));

        Assert.StartsWith("Can't change the outline starting \"Margin note\"", Refusal(path));
    }

    [Fact]
    public void RefusesASavedImagePutInALinkEvenWithANewImage()
    {
        ImageInMain("cb2");
        var path = Save();
        File.Copy(Path.Combine(_folder, "page_images", "image-1.png"), Path.Combine(_folder, "chart.png"));
        Change(path, t => t.Replace("![Image 1](page_images/image-1.png)", "[![Image 1](page_images/image-1.png)](https://x.test)\n\n![chart](chart.png)"));

        Assert.Equal(LostImage, Refusal(path));
    }

    [Theory]
    [InlineData("markdown", "Main text", "Main text\n\n[Image 1: overview](https://x.test)")]
    [InlineData("html", "<p>Main text</p>", "<p>Main text</p>\n<p>Image 1: overview</p>")]
    public void ChangesAnOutlineWithACaptionThatLooksLikeImageText(string format, string from, string to)
    {
        ImageInMain("cb2");
        var path = Save(format);
        Change(path, t => t.Replace(from, to));

        Assert.Equal(1, Edit(path).GetProperty("changed").GetInt32());
    }

    [Fact]
    public void RefusesAMarkerWithoutItsTextHash()
    {
        var path = Save();
        Change(path, t => System.Text.RegularExpressions.Regex.Replace(t, "(id=\"note\") text=\"[0-9a-f]+\"", "$1"));

        Assert.Equal("The marker for note has no text hash. Save the page again and redo the edit, keeping every marker as saved.", Refusal(path));
    }

    [Fact]
    public void RefusesAnImageMarkerRelabeledAsAnOutline()
    {
        var path = Save();
        Change(path, t => t.Replace("<!-- onenote-image id=\"pic\"", "<!-- onenote-outline id=\"pic\"").Replace("![Image 1]", "Text"));

        Assert.StartsWith("Can't change an image: it sits on the page outside any outline.", Refusal(path));
    }

    [Fact]
    public void SaysWhatWasAppliedWhenADeleteFails()
    {
        _oneNote.ContentDelete = _ => throw new McpException("Object not found.");
        var path = Save();
        Change(path, t => t.Replace("Main text", "Main text changed").Replace("Margin note", ""));

        Assert.Equal(
            "Part of the edit was applied (changed 1, added 0, renamed no, deleted none). Didn't delete the outline starting \"Margin note\" or anything after it: Object not found. Save the page again before another edit.",
            Refusal(path));
        Assert.Single(_oneNote.Updated);
    }

    [Fact]
    public void RefusesAChangeToAnImageOutsideAnyOutline()
    {
        var path = Save();
        Change(path, t => t.Replace("![Image 1]", "![Picture]"));

        Assert.StartsWith("Can't change an image: it sits on the page outside any outline.", Refusal(path));
    }

    [Fact]
    public void DeletesAnImageOutsideAnyOutline()
    {
        var path = Save();
        Change(path, t => t.Replace("![Image 1](page_images/image-1.png)", ""));

        Assert.Equal("an image", Assert.Single(Edit(path).GetProperty("deleted").EnumerateArray()).GetString());
        Assert.Equal(["pic"], _oneNote.DeletedContent);
    }

    [Theory]
    [InlineData("<!-- onenote-edit page=\"page\"", "<!-- onenote-edit page=\"other\"", "The file is for page other, not page")]
    [InlineData("<!-- onenote-edit", "<!-- edit", "The file has no onenote-edit marker. Save the page with onenote_get_page and edit=true, and keep the marker.")]
    [InlineData("id=\"note\"", "id=\"main\"", "The file has more than one marker for main")]
    [InlineData("id=\"note\"", "id=\"other\"", "The file has a marker for other, which wasn't on the page when it was saved")]
    public void RefusesABadFile(string from, string to, string error)
    {
        var path = Save();
        Change(path, t => t.Replace(from, to));

        Assert.Equal(error, Refusal(path));
    }

    [Fact]
    public void RefusesEditWithInline() =>
        Assert.StartsWith("edit=true saves a file", Assert.Throws<McpException>(() => _tools.GetPage("page", inline: true, edit: true)).Message);
}
