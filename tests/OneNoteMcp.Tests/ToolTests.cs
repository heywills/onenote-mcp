using System.Globalization;
using System.Text.Json;
using System.Xml.Linq;
using Microsoft.Office.Interop.OneNote;
using ModelContextProtocol;
using ModelContextProtocol.Protocol;

namespace OneNoteMcp.Tests;

/// <summary>
/// Tool behavior when OneNote or the file system fails, with <see cref="FakeOneNote"/> in place of OneNote.
/// </summary>
public sealed class ToolTests : IDisposable
{
    private static readonly byte[] Png = [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A];

    private readonly FakeOneNote _oneNote = new();
    private readonly OneNoteTools _tools;
    private readonly string _folder = Path.Combine(Path.GetTempPath(), $"onenote-mcp-test-{Guid.NewGuid():N}");

    public ToolTests() => _tools = new(_oneNote);

    public void Dispose()
    {
        if (Directory.Exists(_folder))
        {
            Directory.Delete(_folder, recursive: true);
        }
    }

    [Fact]
    public void DeletesTheNewPageWhenTheUpdateFails()
    {
        _oneNote.NewPage = _ => "new";
        _oneNote.PageContent = Only("new", FakeOneNote.Page());
        _oneNote.Update = _ => throw new McpException("Update failed");

        Assert.Equal("Update failed", Assert.Throws<McpException>(() => _tools.CreatePage("section", "<p>x</p>", "T", format: "html")).Message);
        Assert.Equal([("new", true)], _oneNote.Deleted);
    }

    [Fact]
    public void ReportsTheUpdateErrorWhenCleanupAlsoFails()
    {
        _oneNote.NewPage = _ => "new";
        _oneNote.PageContent = Only("new", FakeOneNote.Page());
        _oneNote.Update = _ => throw new McpException("Update failed");
        _oneNote.Delete = (_, _) => throw new InvalidOperationException("Delete failed");

        Assert.Equal("Update failed", Assert.Throws<McpException>(() => _tools.CreatePage("section", "<p>x</p>", "T", format: "html")).Message);
        Assert.Equal([("new", true)], _oneNote.Deleted);
    }

    [Fact]
    public void CreatesATitleOnlyPage()
    {
        _oneNote.NewPage = _ => "new";
        _oneNote.PageContent = Only("new", FakeOneNote.Page());

        Assert.Contains("\"page_id\": \"new\"", _tools.CreatePage("section", title: "Q&A"));
        var page = System.Xml.Linq.XElement.Parse(Assert.Single(_oneNote.Updated));
        Assert.Equal("Q&amp;A", page.Element(System.Xml.Linq.XName.Get("Title", FakeOneNote.Ns))!.Value);
        Assert.Empty(_oneNote.Deleted);
        Assert.Equal(["section", "new"], _oneNote.Synced);
    }

    [Theory]
    [InlineData("page.htm", "", true)]
    [InlineData("page.HTML", "", true)]
    [InlineData("page.md", "", false)]
    [InlineData("page.txt", "html", true)]
    [InlineData("page.txt", "Markdown", false)]
    public void TakesTheFormatFromTheInputPath(string name, string format, bool html)
    {
        _oneNote.NewPage = _ => "new";
        _oneNote.PageContent = Only("new", FakeOneNote.Page());
        Directory.CreateDirectory(_folder);
        var path = Path.Combine(_folder, name);
        File.WriteAllText(path, "<title>T</title>\n\n# x");

        Assert.Contains($"\"title\": \"{(html ? "T" : "x")}\"", _tools.CreatePage("section", inputPath: path, format: format));
        // HTML keeps "# x" as text; Markdown makes it the title
        Assert.Equal(html, Assert.Single(_oneNote.Updated).Contains("# x"));
    }

    [Theory]
    [InlineData("#", "markdown")]
    [InlineData("#\n\n   ", "markdown")]
    [InlineData("<!-- note -->\n\n#", "markdown")]
    [InlineData("[ref]: https://x.test\n\n#", "markdown")]
    [InlineData("<html><head><title></title></head><body><p> </p></body></html>", "html")]
    public void RefusesAPageWithNoContentOrTitle(string content, string format)
    {
        Assert.Equal("No content or title: pass content, a file with content, or a title", Assert.Throws<McpException>(() => _tools.CreatePage("section", content, format: format)).Message);
        Assert.Empty(_oneNote.Updated);
    }

    [Fact]
    public void ChecksTheFormatOfATitleOnlyPage()
    {
        Assert.Contains("format must be markdown or html", Assert.Throws<McpException>(() => _tools.CreatePage("section", title: "X", format: "xml")).Message);
        Assert.Empty(_oneNote.Updated);
    }

    [Theory]
    [InlineData("page.md", "html", "format=html doesn't match inputPath's .md extension")]
    [InlineData("page.htm", "markdown", "format=markdown doesn't match inputPath's .htm extension")]
    [InlineData("page.txt", "", "Pass format: markdown or html. Only a .md, .html, or .htm inputPath sets it.")]
    public void RefusesAFormatTheInputPathDoesntSet(string name, string format, string error)
    {
        Directory.CreateDirectory(_folder);
        var path = Path.Combine(_folder, name);
        File.WriteAllText(path, "x");

        Assert.Equal(error, Assert.Throws<McpException>(() => _tools.CreatePage("section", inputPath: path, format: format)).Message);
        Assert.Equal(error, Assert.Throws<McpException>(() => _tools.AppendToPage("page", inputPath: path, format: format)).Message);
        Assert.Empty(_oneNote.Updated);
    }

    [Fact]
    public void NeedsAFormatForInlineContent()
    {
        Assert.Equal("Pass format: markdown or html", Assert.Throws<McpException>(() => _tools.CreatePage("section", "x")).Message);
        Assert.Equal("Pass format: markdown or html", Assert.Throws<McpException>(() => _tools.AppendToPage("page", "x")).Message);
    }

    [Theory]
    [InlineData("Just text", "markdown")]
    [InlineData("<p>Just text</p>", "html")]
    public void CreatesAnUntitledPage(string content, string format)
    {
        _oneNote.NewPage = _ => "new";
        _oneNote.PageContent = Only("new", FakeOneNote.Page());

        Assert.Contains("\"title\": \"\"", _tools.CreatePage("section", content, format: format));
        var page = XElement.Parse(Assert.Single(_oneNote.Updated));
        Assert.Equal("", page.Element(XName.Get("Title", FakeOneNote.Ns))!.Value);
        Assert.Contains("Just text", page.ToString());
    }

    [Fact]
    public void SavesPagesWithImagesItCantRead()
    {
        _oneNote.NoLinks();
        _oneNote.PageContent = Only("page", FakeOneNote.Page(Image("cb1", "Rental\nOptions") + Image("cb2")));
        _oneNote.Image = ImagesOf("page", id => id == "cb1" ? throw new McpException("OneNote returned no image data.") : Png);

        var saved = Save("page.md");

        Assert.Equal((1, 1), (saved.GetProperty("images").GetInt32(), saved.GetProperty("missing_images").GetInt32()));
        var markdown = File.ReadAllText(Path.Combine(_folder, "page.md"));
        Assert.Contains("[Image 1: OneNote returned no image data. Text in image: \"Rental Options\"]", markdown);
        Assert.Contains("page_images/image-2.png", markdown);
        Assert.True(File.Exists(Path.Combine(_folder, "page_images", "image-2.png")));
    }

    [Fact]
    public void SavesPagesWhenAnImageCantBeWritten()
    {
        _oneNote.NoLinks();
        _oneNote.PageContent = Only("page", FakeOneNote.Page(Image("cb1", "Q&A")));
        _oneNote.Image = ImagesOf("page", _ => Png);
        // A file where the image folder goes
        Directory.CreateDirectory(_folder);
        File.WriteAllText(Path.Combine(_folder, "page_images"), "");

        var saved = Save("page.html", format: "html");

        Assert.Equal((0, 1), (saved.GetProperty("images").GetInt32(), saved.GetProperty("missing_images").GetInt32()));
        var html = File.ReadAllText(Path.Combine(_folder, "page.html"));
        Assert.Contains("[Image 1: Can&#39;t save", html);
        Assert.Contains("Text in image: &quot;Q&amp;A&quot;]", html);
    }

    [Fact]
    public void SearchesTextWhenThePagesCantBeListed()
    {
        _oneNote.Hierarchy = (_, _) => throw new McpException("Notebook offline");
        _oneNote.Find = (_, _) => Pages(("text", "Notes"));

        var found = Search("project");

        Assert.Equal((false, true), (found.GetProperty("title_search").GetBoolean(), found.GetProperty("text_search").GetBoolean()));
        Assert.Equal(["text"], Ids(found));
    }

    [Fact]
    public void SearchesTitlesWhenWindowsSearchFails()
    {
        _oneNote.Hierarchy = (_, _) => Pages(("title", "Project plan"), ("other", "Notes"));
        _oneNote.Find = (_, _) => throw new McpException("Windows Search is off");

        var found = Search("project");

        Assert.Equal((true, false), (found.GetProperty("title_search").GetBoolean(), found.GetProperty("text_search").GetBoolean()));
        Assert.Equal(["title"], Ids(found));
    }

    [Theory]
    [InlineData("s1", """<one:Section xmlns:one="{0}" name="S" ID="s1">{1}</one:Section>""")]
    [InlineData("g1", """<one:SectionGroup xmlns:one="{0}" name="G" ID="g1"><one:Section name="S" ID="s1">{1}</one:Section></one:SectionGroup>""")]
    public void SearchesASectionOrGroupAndNamesItsNotebook(string scope, string scoped)
    {
        const string page = """<one:Page ID="p" name="Project plan" lastModifiedTime="2026-01-01T00:00:00.000Z"/>""";
        var xml = string.Format(scoped, FakeOneNote.Ns, page);
        _oneNote.Hierarchy = (id, kind) => kind == HierarchyScope.hsSections
            ? $"""<one:Notebooks xmlns:one="{FakeOneNote.Ns}"><one:Notebook name="Work" ID="nb">{string.Format(scoped, FakeOneNote.Ns, "")}</one:Notebook></one:Notebooks>"""
            : id == scope ? xml : throw new InvalidOperationException($"Listed {id}, expected {scope}");
        _oneNote.Find = (_, id) => id == scope ? xml : throw new InvalidOperationException($"Searched {id}, expected {scope}");

        var result = Assert.Single(JsonDocument.Parse(_tools.SearchInScope(scope, "project")).RootElement.GetProperty("results").EnumerateArray());

        Assert.Equal(("Work", "S", true), (result.GetProperty("notebook").GetString(), result.GetProperty("section").GetString(), result.GetProperty("in_title").GetBoolean()));
    }

    [Fact]
    public void RefusesABlankSearchScope() =>
        Assert.StartsWith("scopeId is empty", Assert.Throws<McpException>(() => _tools.SearchInScope(" ", "project")).Message);

    [Fact]
    public void RefusesAPageAsSearchScope()
    {
        _oneNote.Hierarchy = (id, scope) => scope == HierarchyScope.hsSelf
            ? $"""<one:Page xmlns:one="{FakeOneNote.Ns}" ID="{id}" name="P"/>"""
            : throw new InvalidOperationException("Searched a page");

        Assert.Equal("scopeId must be a notebook, section group, or section", Assert.Throws<McpException>(() => _tools.SearchInScope(" p ", "project")).Message);
    }

    [Fact]
    public void FailsWhenNoSearchWorks()
    {
        _oneNote.Hierarchy = (_, _) => throw new McpException("Notebook offline");
        _oneNote.Find = (_, _) => throw new McpException("Windows Search is off");

        Assert.Equal("Windows Search is off", Assert.Throws<McpException>(() => _tools.Search("project")).Message);
    }

    /// <summary>Text search only, so there's no page listing and nothing to fall back on.</summary>
    [Fact]
    public void FailsWhenWindowsSearchFailsForAnOperatorQuery()
    {
        _oneNote.Find = (_, _) => throw new McpException("Windows Search is off");

        Assert.Equal("Windows Search is off", Assert.Throws<McpException>(() => _tools.Search("project OR plan")).Message);
    }

    [Fact]
    public void FindsALinkedPageInALaterSection()
    {
        var looked = new List<string>();
        _oneNote.Hierarchy = (id, scope) => scope == HierarchyScope.hsSections ? Sections("s1", "s2") : Pages((id + "-page", "P"));
        _oneNote.Hyperlink = id =>
        {
            looked.Add(id);
            return PageLink(id == "s2-page" ? Target : Other);
        };
        _oneNote.WebHyperlink = _ => "";
        _oneNote.PageContent = Only("s2-page", FakeOneNote.Page());

        Assert.StartsWith("page_id: `s2-page`", _tools.GetPageByLink(Link, inline: true, format: "markdown"));
        // Then once more for the result's link
        Assert.Equal(["s1-page", "s2-page", "s2-page"], looked);
    }

    [Fact]
    public void ReportsALinkedPageItCantFind()
    {
        _oneNote.Hierarchy = (id, scope) => scope == HierarchyScope.hsSections ? Sections("s1", "s2") : Pages((id + "-page", "P"));
        var looked = new List<string>();
        _oneNote.Hyperlink = id =>
        {
            looked.Add(id);
            return PageLink(Other);
        };

        Assert.Contains("Page not found in its section (s1, s2)", Assert.Throws<McpException>(() => _tools.GetPageByLink(Link, inline: true, format: "markdown")).Message);
        Assert.Equal(["s1-page", "s2-page"], looked);
    }

    [Fact]
    public void HeadsAnInlinePageWithItsIdAndLinks()
    {
        _oneNote.PageContent = Only("page", FakeOneNote.Page());
        _oneNote.WebHyperlink = _ => "https://x.test/_layouts/Doc.aspx?wd=target(S.one|A/P--Q|B/)";
        _oneNote.Hyperlink = _ => "onenote:https://x.test/S.one#P--Q&page-id={B}&end";

        Assert.StartsWith("page_id: `page`\nweb_link: `https://x.test/_layouts/Doc.aspx?wd=target(S.one|A/P--Q|B/)`\nlink: `onenote:https://x.test/S.one#P--Q&page-id={B}&end`\n\n# P",
            _tools.GetPage("page", inline: true, format: "markdown"));
    }

    [Fact]
    public void RefusesALongPageInline()
    {
        _oneNote.Hierarchy = (id, scope) => scope == HierarchyScope.hsSections ? Sections("s1") : Pages((id + "-page", "P"));
        _oneNote.Hyperlink = _ => PageLink(Target);
        _oneNote.WebHyperlink = _ => "";
        string Page(int length) => FakeOneNote.Page($"<one:OE><one:T><![CDATA[{new string('x', length)}]]></one:T></one:OE>");

        // Text that makes the whole result, header included, exactly the limit
        _oneNote.PageContent = Only("s1-page", Page(100));
        var length = 100 + OneNoteTools.MaxInlineChars - _tools.GetPage("s1-page", inline: true).Length;
        _oneNote.PageContent = Only("s1-page", Page(length));
        Assert.Equal(OneNoteTools.MaxInlineChars, _tools.GetPage("s1-page", inline: true).Length);

        _oneNote.PageContent = Only("s1-page", Page(length + 1));
        const string Error = "The result is 10,001 characters, over the 10,000 inline limit. Pass outputPath ending in .md, then Grep or Read the file.";
        Assert.Equal(Error, Assert.Throws<McpException>(() => _tools.GetPage("s1-page", inline: true)).Message);
        Assert.Equal(Error, Assert.Throws<McpException>(() => _tools.GetPageByLink(Link, inline: true)).Message);
    }

    [Fact]
    public void ReturnsMarkdownOnlyInline()
    {
        const string Error = "inline=true returns Markdown only. Pass outputPath for HTML.";
        Assert.Equal(Error, Assert.Throws<McpException>(() => _tools.GetPage("page", inline: true, format: "html")).Message);
        Assert.Equal(Error, Assert.Throws<McpException>(() => _tools.GetPageByLink(Link, inline: true, format: "HTML")).Message);
    }

    [Fact]
    public void StatesTheInlineLimitAsItIs() =>
        Assert.Equal(OneNoteTools.MaxInlineText, OneNoteTools.MaxInlineChars.ToString("N0", CultureInfo.InvariantCulture));

    [Fact]
    public void FencesALinkWithBackticksInItsTitle()
    {
        _oneNote.PageContent = Only("page", FakeOneNote.Page());
        _oneNote.WebHyperlink = _ => "";
        _oneNote.Hyperlink = _ => "onenote:x#Run `dotnet test`&end";

        Assert.StartsWith("page_id: `page`\nlink: ``onenote:x#Run `dotnet test`&end``\n\n# P", _tools.GetPage("page", inline: true, format: "markdown"));
    }

    [Fact]
    public void ReadsAPageWhoseLinkOneNoteCantGive()
    {
        _oneNote.PageContent = Only("page", FakeOneNote.Page());
        _oneNote.WebHyperlink = _ => throw new McpException("No web link");
        _oneNote.Hyperlink = _ => "onenote:x";

        Assert.StartsWith("page_id: `page`\nlink: `onenote:x`\n\n# P", _tools.GetPage("page", inline: true, format: "markdown"));
        var saved = Save("page.md");
        Assert.Equal(JsonValueKind.Null, saved.GetProperty("web_link").ValueKind);
        Assert.Equal("onenote:x", saved.GetProperty("link").GetString());
    }

    [Fact]
    public void ListsImageCallbackIdsInline()
    {
        _oneNote.NoLinks();
        _oneNote.PageContent = Only("page", FakeOneNote.Page(Image("cb1") + Image("cb2", "a[1] *b*")));

        Assert.EndsWith("**Image References:**\n- [Image 1]: callback_id=`cb1`\n- [Image 2]: callback_id=`cb2` text: \"a[1\\] \\*b\\*\"\n",
            _tools.GetPage("page", inline: true, format: "markdown"));
        // Only a read may start OneNote to sync
        Assert.Equal(["page"], _oneNote.SyncedWithConnect);
    }

    [Fact]
    public void ReturnsTheImagesItCanRead()
    {
        _oneNote.PageContent = Only("page", FakeOneNote.Page(Image("cb1", "Demo SI") + Image("cb2")));
        _oneNote.Image = ImagesOf("page", id => id == "cb1" ? throw new McpException("Not downloaded") : PngImage());

        var blocks = _tools.GetPageImages("page").ToList();

        Assert.Collection(blocks,
            b => Assert.Equal("[Image 1] Error: Not downloaded. Text in image: \"Demo SI\"", Assert.IsType<TextContentBlock>(b).Text),
            b => Assert.Equal("[Image 2] (callback_id: cb2)", Assert.IsType<TextContentBlock>(b).Text),
            b => Assert.IsType<ImageContentBlock>(b));
    }

    [Theory]
    [InlineData("""<one:Section xmlns:one="{0}" ID="x" name="S"/>""", "Not a page: Section")]
    [InlineData("""<one:Page xmlns:one="{0}" ID="x" name="P" isInRecycleBin="true"/>""", "already in Deleted Pages")]
    public void DeletesPagesOnly(string self, string error)
    {
        _oneNote.Hierarchy = (_, _) => string.Format(self, FakeOneNote.Ns);

        Assert.Contains(error, Assert.Throws<McpException>(() => _tools.DeletePage("x")).Message);
        Assert.Empty(_oneNote.Deleted);
    }

    // Page IDs start with their section's, as OneNote's do
    private const string From = "{F}{1}{B0}", To = "{T}{1}{B0}";
    private const string A = "{F}{1}{E1}", A1 = "{F}{1}{E2}", X = "{T}{1}{E9}";
    private const string NewA = "{T}{1}{E5}", NewA1 = "{T}{1}{E6}", Synced = "{T}{1}{E7}";

    /// <summary>A section's hierarchy XML with its pages.</summary>
    private static string SectionXml(string id, string name, string pages, string attributes = "") =>
        $"""<one:Section xmlns:one="{FakeOneNote.Ns}" name="{name}" ID="{id}" {attributes}>{pages}</one:Section>""";

    /// <summary>Links that give each page a link page-id, which survives a move.</summary>
    private static string LinkOf(string pageId) => pageId switch
    {
        A or NewA => "onenote:x#A&page-id={11111111-1111-1111-1111-111111111111}&end",
        A1 or NewA1 => "onenote:x#A1&page-id={22222222-2222-2222-2222-222222222222}&end",
        _ => "onenote:x#Other&page-id={99999999-9999-9999-9999-999999999999}&end",
    };

    [Fact]
    public void MovesAPageWithItsSubpagesAndMatchesTheirNewIds()
    {
        var moved = false;
        const string fromPages = $"""<one:Page ID="{A}" name="A" pageLevel="1"/><one:Page ID="{A1}" name="A1" pageLevel="2"/>""";
        _oneNote.Hierarchy = (id, scope) => (id, scope) switch
        {
            (A, HierarchyScope.hsSelf) => $"""<one:Page xmlns:one="{FakeOneNote.Ns}" ID="{A}" name="A"/>""",
            (From, HierarchyScope.hsPages) => SectionXml(From, "From", fromPages),
            (To, HierarchyScope.hsSelf) => SectionXml(To, "To", ""),
            // After the move, a page that sync added comes first and has no link yet, so the new IDs must come from the links
            (To, HierarchyScope.hsPages) => SectionXml(To, "To", moved
                ? $"""<one:Page ID="{X}" name="X"/><one:Page ID="{Synced}" name="Synced"/><one:Page ID="{NewA}" name="A"/><one:Page ID="{NewA1}" name="A1"/>"""
                : $"""<one:Page ID="{X}" name="X" pageLevel="1"/>"""),
            _ => throw new InvalidOperationException($"Unexpected {id} {scope}"),
        };
        _oneNote.Hyperlink = id => id == Synced ? throw new McpException("Not synced yet") : LinkOf(id);
        _oneNote.HierarchyUpdate = _ => moved = true;

        var result = JsonDocument.Parse(_tools.MovePage($" {A} ", To)).RootElement;

        Assert.Equal(NewA, result.GetProperty("page_id").GetString());
        Assert.Equal([(A, NewA), (A1, NewA1)],
            result.GetProperty("moved").EnumerateArray().Select(m => (m.GetProperty("old_id").GetString(), m.GetProperty("new_id").GetString())));
        Assert.Equal([X, A, A1], System.Xml.Linq.XElement.Parse(Assert.Single(_oneNote.HierarchyUpdates))
            .Elements(System.Xml.Linq.XName.Get("Page", FakeOneNote.Ns)).Select(p => p.Attribute("ID")!.Value));
        Assert.Equal([To, From], _oneNote.Synced);
    }

    [Theory]
    [InlineData(SectionKind.DeletedSource, "is in Deleted Pages")]
    [InlineData(SectionKind.DeletedTarget, "into Deleted Pages")]
    [InlineData(SectionKind.PageAsTarget, "sectionId must be a section")]
    public void RefusesMovesOutOfOrIntoDeletedPages(SectionKind kind, string error)
    {
        _oneNote.Hierarchy = (id, scope) => (id, scope) switch
        {
            (A, HierarchyScope.hsSelf) => $"""<one:Page xmlns:one="{FakeOneNote.Ns}" ID="{A}" name="A"/>""",
            (From, HierarchyScope.hsPages) => SectionXml(From, "From", $"""<one:Page ID="{A}" name="A"/>""",
                kind == SectionKind.DeletedSource ? "isDeletedPages=\"true\"" : ""),
            (To, HierarchyScope.hsSelf) => kind == SectionKind.PageAsTarget
                ? $"""<one:Page xmlns:one="{FakeOneNote.Ns}" ID="{To}" name="P"/>"""
                : SectionXml(To, "Deleted Pages", "", "isDeletedPages=\"true\""),
            _ => throw new InvalidOperationException($"Unexpected {id} {scope}"),
        };

        Assert.Contains(error, Assert.Throws<McpException>(() => _tools.MovePage(A, To)).Message);
        Assert.Empty(_oneNote.HierarchyUpdates);
    }

    public enum SectionKind { DeletedSource, DeletedTarget, PageAsTarget }

    [Theory]
    [InlineData("onenote:x#A&section-id={1}&end", "no unique link page-id")]
    [InlineData(null, "no unique link page-id")]
    public void RefusesAMoveItCouldntTrackBeforeMoving(string? link, string error)
    {
        _oneNote.Hierarchy = (id, scope) => (id, scope) switch
        {
            (A, HierarchyScope.hsSelf) => $"""<one:Page xmlns:one="{FakeOneNote.Ns}" ID="{A}" name="A"/>""",
            (From, HierarchyScope.hsPages) => SectionXml(From, "From", $"""<one:Page ID="{A}" name="A"/><one:Page ID="{A1}" name="A1" pageLevel="2"/>"""),
            (To, HierarchyScope.hsSelf) => SectionXml(To, "To", ""),
            (To, HierarchyScope.hsPages) => SectionXml(To, "To", ""),
            _ => throw new InvalidOperationException($"Unexpected {id} {scope}"),
        };
        // No page-id, or the same one on the page and its subpage
        _oneNote.Hyperlink = id => link ?? "onenote:x#A&page-id={11111111-1111-1111-1111-111111111111}&end";

        Assert.Contains(error, Assert.Throws<McpException>(() => _tools.MovePage(A, To)).Message);
        Assert.Empty(_oneNote.HierarchyUpdates);
    }

    [Theory]
    [InlineData(" ", To, "pageId is empty")]
    [InlineData(A, null, "sectionId is empty")]
    public void RefusesEmptyIds(string? pageId, string? sectionId, string error) =>
        Assert.Equal(error, Assert.Throws<McpException>(() => _tools.MovePage(pageId!, sectionId!, null!)).Message);

    /// <summary>A page with one outline, as OneNote reads it.</summary>
    private const string AppendPage = $"""
        <one:Page xmlns:one="{FakeOneNote.Ns}" ID="page" name="P" lastModifiedTime="2026-11-28T06:02:35.000Z">
          <one:Title><one:OE><one:T><![CDATA[P]]></one:T></one:OE></one:Title>
          <one:Outline objectID="main"><one:Position x="36" y="80" z="0"/><one:Size width="300" height="100"/>
            <one:OEChildren><one:OE objectID="oe"><one:T><![CDATA[Old]]></one:T></one:OE></one:OEChildren></one:Outline>
        </one:Page>
        """;

    private void AppendablePage(string attributes = "")
    {
        _oneNote.Hierarchy = (id, scope) => id == "page" && scope == HierarchyScope.hsSelf
            ? $"""<one:Page xmlns:one="{FakeOneNote.Ns}" ID="page" name="P" {attributes}/>"""
            : throw new InvalidOperationException($"Unexpected {id} {scope}");
        _oneNote.PageContent = Only("page", AppendPage);
    }

    [Fact]
    public void AppendsMarkdownToTheBottomOutline()
    {
        AppendablePage();
        var result = JsonDocument.Parse(_tools.AppendToPage(" page ", "- [ ] New task", format: "markdown")).RootElement;

        Assert.Equal("end of the bottom outline", result.GetProperty("placed").GetString());
        var update = XElement.Parse(Assert.Single(_oneNote.Updated));
        Assert.Equal(["Old", "New task"], update.Descendants(XName.Get("T", FakeOneNote.Ns)).Select(t => t.Value));
        // Guarded by the page's last-modified time, in UTC
        Assert.Equal(new DateTime(2026, 11, 28, 6, 2, 35, DateTimeKind.Utc), Assert.Single(_oneNote.UpdateTimes));
    }

    [Fact]
    public void AppendsAnUntitledPageWithoutTheMarker()
    {
        AppendablePage();
        // OneNote names an untitled page after its first line
        _oneNote.PageContent = Only("page", AppendPage.Replace("<![CDATA[P]]>", "<![CDATA[]]>").Replace("name=\"P\"", "name=\"Old\""));

        var result = JsonDocument.Parse(_tools.AppendToPage("page", "#\n\nNew", format: "markdown")).RootElement;

        Assert.Equal("", result.GetProperty("title").GetString());
        var update = XElement.Parse(Assert.Single(_oneNote.Updated));
        Assert.Equal(["Old", "New"], update.Element(XName.Get("Outline", FakeOneNote.Ns))!.Descendants(XName.Get("T", FakeOneNote.Ns)).Select(t => t.Value));
        Assert.Equal("Pass content or inputPath", Assert.Throws<McpException>(() => _tools.AppendToPage("page", "#", format: "markdown")).Message);
    }

    [Fact]
    public void CreatesATitledPageWithoutTheMarker()
    {
        _oneNote.NewPage = _ => "new";
        _oneNote.PageContent = Only("new", FakeOneNote.Page());

        _tools.CreatePage("section", "#\n\nFirst line", "Copy", format: "markdown");

        var page = XElement.Parse(Assert.Single(_oneNote.Updated));
        Assert.Equal(["Copy", "First line"], page.Descendants(XName.Get("T", FakeOneNote.Ns)).Select(t => t.Value));
    }

    [Theory]
    [InlineData("added.html", true)]
    [InlineData("added.md", false)]
    public void AppendsInTheInputPathsFormat(string name, bool html)
    {
        AppendablePage();
        Directory.CreateDirectory(_folder);
        var path = Path.Combine(_folder, name);
        File.WriteAllText(path, "# New");

        _tools.AppendToPage("page", inputPath: path);

        // HTML keeps "# New" as text; Markdown makes it a heading
        var update = XElement.Parse(Assert.Single(_oneNote.Updated));
        Assert.Equal(html, update.Descendants(XName.Get("T", FakeOneNote.Ns)).Last().Value.Contains("# New"));
    }

    [Fact]
    public void AppendsANewOutlineWhenThePageHasNoLastModifiedTime()
    {
        AppendablePage();
        _oneNote.PageContent = Only("page", AppendPage.Replace("lastModifiedTime=\"2026-11-28T06:02:35.000Z\"", ""));

        var result = JsonDocument.Parse(_tools.AppendToPage("page", "New", format: "markdown")).RootElement;

        Assert.Equal("new outline at the bottom", result.GetProperty("placed").GetString());
        Assert.Null(XElement.Parse(Assert.Single(_oneNote.Updated)).Element(XName.Get("Outline", FakeOneNote.Ns))!.Attribute("objectID"));
    }

    /// <summary>Fails the joined update with a OneNote error, as <see cref="OneNoteClient"/> reports it, after the outline grew to 200 pt.</summary>
    private void FailJoin(uint hresult) => _oneNote.Update = xml =>
    {
        if (xml.Contains("objectID=\"main\""))
        {
            _oneNote.PageContent = Only("page", AppendPage.Replace("height=\"100\"", "height=\"200\""));
            throw new McpException(OneNoteErrors.Describe((int)hresult), new System.Runtime.InteropServices.COMException("x", (int)hresult));
        }
    };

    [Theory]
    [InlineData(0x80042001u)]
    [InlineData(0x80042010u)]
    public void AppendsANewOutlineWhenOneNoteRefusesTheJoinedOne(uint hresult)
    {
        AppendablePage();
        FailJoin(hresult);

        var result = JsonDocument.Parse(_tools.AppendToPage("page", "<p>New</p>", format: "html")).RootElement;

        Assert.Equal("new outline at the bottom", result.GetProperty("placed").GetString());
        Assert.Equal(2, _oneNote.Updated.Count);
        var outline = XElement.Parse(_oneNote.Updated[1]).Element(XName.Get("Outline", FakeOneNote.Ns))!;
        Assert.Null(outline.Attribute("objectID"));
        // Placed below the outline as it is now, not as first read
        Assert.Equal("300", outline.Element(XName.Get("Position", FakeOneNote.Ns))!.Attribute("y")!.Value);
        // A new outline overwrites nothing, so it needs no guard
        Assert.Equal(default, _oneNote.UpdateTimes[1]);
    }

    [Theory]
    [InlineData(0x800706BEu, "remote procedure call failed")]
    [InlineData(0x8004200Cu, "read-only")]
    public void DoesntAppendTwiceWhenANewOutlineWouldFailToo(uint hresult, string error)
    {
        AppendablePage();
        FailJoin(hresult);

        Assert.Contains(error, Assert.Throws<McpException>(() => _tools.AppendToPage("page", "New", format: "markdown")).Message);
        Assert.Single(_oneNote.Updated);
    }

    [Fact]
    public void RefusesToAppendToAPageInDeletedPages()
    {
        AppendablePage("isInRecycleBin=\"true\"");

        Assert.Contains("is in Deleted Pages", Assert.Throws<McpException>(() => _tools.AppendToPage("page", "x", format: "markdown")).Message);
        Assert.Empty(_oneNote.Updated);
    }

    [Theory]
    [InlineData("page", "", "", "Pass content or inputPath")]
    [InlineData(" ", "x", "markdown", "pageId is empty")]
    [InlineData("page", "x", "text", "format must be markdown or html, not \"text\"")]
    public void RefusesABadAppend(string pageId, string content, string format, string error) =>
        Assert.Equal(error, Assert.Throws<McpException>(() => _tools.AppendToPage(pageId, content, format: format)).Message);

    [Fact]
    public void MovesPagesToDeletedPages()
    {
        _oneNote.Hierarchy = (_, scope) => scope == HierarchyScope.hsSelf
            ? $"""<one:Page xmlns:one="{FakeOneNote.Ns}" ID="{A}" name="P"/>""" : throw new McpException("Unexpected scope");

        Assert.Contains("moved to Deleted Pages", _tools.DeletePage(A));
        Assert.Equal([(A, false)], _oneNote.Deleted);
        // The section the page ID names
        Assert.Equal([From], _oneNote.Synced);
    }

    private const string SectionPath = "https://x.test/Notes/S.one";
    private const string Target = "11111111-2222-3333-4444-555555555555";
    private const string Other = "66666666-7777-8888-9999-000000000000";
    private static readonly string Link = PageLink(Target);

    private static string PageLink(string pageGuid) => $"onenote:{SectionPath}#P&section-id={{{Other}}}&page-id={{{pageGuid}}}&end";

    private static string Sections(params string[] ids) => $"""
        <one:Notebooks xmlns:one="{FakeOneNote.Ns}"><one:Notebook name="N" ID="nb">
        {string.Concat(ids.Select(id => $"""<one:Section name="S" ID="{id}" path="{SectionPath}"/>"""))}
        </one:Notebook></one:Notebooks>
        """;

    /// <summary>A real 1x1 PNG, which the image tools can decode.</summary>
    private static byte[] PngImage()
    {
        using var bitmap = new System.Drawing.Bitmap(1, 1);
        using var stream = new MemoryStream();
        bitmap.Save(stream, System.Drawing.Imaging.ImageFormat.Png);
        return stream.ToArray();
    }

    /// <summary>Returns <paramref name="xml"/> for <paramref name="pageId"/>, and fails the test for any other page.</summary>
    private static Func<string, string> Only(string pageId, string xml) =>
        id => id == pageId ? xml : throw new InvalidOperationException($"Read page {id}, expected {pageId}");

    /// <summary>The images of <paramref name="pageId"/> by callback ID. Fails the test for any other page.</summary>
    private static Func<string, string, byte[]> ImagesOf(string pageId, Func<string, byte[]> image) =>
        (id, callbackId) => id == pageId ? image(callbackId) : throw new InvalidOperationException($"Read an image of page {id}, expected {pageId}");

    /// <param name="text">The text OneNote recognized in the image</param>
    private static string Image(string callbackId, string? text = null) =>
        $"""<one:OE><one:Image>{(text is null ? "" : $"<one:OCRData lang=\"en-US\"><one:OCRText><![CDATA[{text}]]></one:OCRText></one:OCRData>")}<one:CallbackID callbackID="{callbackId}"/></one:Image></one:OE>""";

    private static string Pages(params (string Id, string Name)[] pages) => $"""
        <one:Notebooks xmlns:one="{FakeOneNote.Ns}"><one:Notebook name="N" ID="nb"><one:Section name="S" ID="s">
        {string.Concat(pages.Select(p => $"""<one:Page ID="{p.Id}" name="{p.Name}" lastModifiedTime="2026-01-01T00:00:00.000Z"/>"""))}
        </one:Section></one:Notebook></one:Notebooks>
        """;

    private JsonElement Save(string name, string format = "markdown") =>
        JsonDocument.Parse(_tools.GetPage("page", Path.Combine(_folder, name), format: format)).RootElement;

    private JsonElement Search(string query) => JsonDocument.Parse(_tools.Search(query)).RootElement;

    private static List<string?> Ids(JsonElement found) =>
        [.. found.GetProperty("results").EnumerateArray().Select(r => r.GetProperty("page_id").GetString())];
}
