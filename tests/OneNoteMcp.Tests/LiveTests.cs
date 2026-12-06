using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Microsoft.Office.Interop.OneNote;
using ModelContextProtocol;
using ModelContextProtocol.Protocol;

namespace OneNoteMcp.Tests;

/// <summary>
/// Runs only when <c>ONENOTE_LIVE_FOLDER</c> is set.
/// </summary>
public sealed class LiveFactAttribute : FactAttribute
{
    public LiveFactAttribute()
    {
        if (!Enabled)
        {
            Skip = $"Set {LiveNotebook.FolderVariable} to a OneDrive or SharePoint folder URL to run tests against OneNote desktop";
        }
    }

    public static bool Enabled => !string.IsNullOrEmpty(Environment.GetEnvironmentVariable(LiveNotebook.FolderVariable));
}

/// <summary>
/// Tests against OneNote desktop, in a <see cref="LiveNotebook"/>. They create pages and delete them.
/// </summary>
[Collection(NotebookTests.OneDriveVariableCollection)]
public class LiveTests : IClassFixture<LiveNotebook>
{
    private const string TabIndentedCode = "```\nfunc f() {\n\treturn 1\n}\n```";

    private const string OnePixelPng = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";

    private readonly LiveNotebook _notebook;
    private readonly OneNoteClient _client;
    private readonly OneNoteTools _tools;

    public LiveTests(LiveNotebook notebook) => (_notebook, _client, _tools) = (notebook, notebook.Client, new OneNoteTools(notebook.Client));

    [LiveFact]
    public void RoundTripsMarkdownThroughOneNote()
    {
        var markdown = $"""
            # Live round trip test (deleting now)

            {MarkdownTests.Sample}

            > Quoted line

            3. Starts at three
            4. Four

            Literal \*stars\*, a # hash, snake_case, and 2 < 3 & 4

            \# Not a heading

            `npm install`

            ```
            first block
            ```

            ```
            second block
            ```

            > - quoted item
            > - another

            > First quoted paragraph with *a* and *b*
            >
            > Second quoted paragraph

            ---

            \>note and a ---

            \---

            [A link](https://x.test/a%20b)

            #### Four

            ###### Six

            ## Ticket \#

            - item

              > quote in the item

            - next

            ````
            ```
            nested fence
            ```
            ````

            [1\]: <https://example.com>

            - a

              > - b
              >   - c

            Use \&nbsp; but keep R&D, and see <https://x.test/_x_/a>

            [Spec](\\\\fileserver\\share\\spec.docx)

            ```

            leading blank line
            ```

            1. one
            2. two

            1) adjacent list

            - bullets

            * adjacent bullets

            `x  =  1` and > *whole quote italic* stays text

            > *whole quote italic*

            - before
            - ![screenshot](https://x.test/s.png)
            - after

            func<strong>(x)</strong> and [`a[0]`](https://x.test/code)

            Paths OneNote links: `\\server\my share`, `\\?\Volume{"{GUID}"}\`, and `onenote://host/%E2%80%A6`

            - nested code

              ```
              a
              ```

            ```
            b
            ```

            - x
              - a

              * b

            > - quoted a
            >
            > * quoted b

            {TabIndentedCode}
            """.Replace("\r\n", "\n");

        // OneNote numbers each list itself, from 1
        // Images become links, and OneNote stores a \\server\share link as file://server/share
        var expected = markdown.Replace("3. Starts at three\n4. Four", "1. Starts at three\n2. Four").Replace("- ![screenshot]", "- [screenshot]")
            .Replace(@"(\\\\fileserver\\share\\spec.docx)", "(file://fileserver/share/spec.docx)")
            .Replace("\treturn 1", "        return 1"); // OneNote stores a tab in code as 8 spaces
        WithPage(markdown, pageId => Assert.Equal(expected, PageText(pageId)));
    }

    // What OneNote shows, not what the reader prints: each list restarts at 1, in Arabic numerals.
    [LiveFact]
    public void RestartsEachNumberedListInOneNote() =>
        // c nests under Text. e follows code at the top level, so it takes 1) to restart after a.
        WithPage("# Live numbering test (deleting now)\n\n1. a\n2. b\n\nText\n\n1. c\n2. d\n\n```\ncode\n```\n\n1. e\n   1. nested", pageId =>
            Assert.Equal(["1.", "2.", "1.", "2.", "1)", "1."], System.Xml.Linq.XElement.Parse(_client.GetPageContent(pageId))
                .Descendants(Hierarchy.One + "Number").Select(n => (string?)n.Attribute("text"))));

    [LiveFact]
    public void KeepsMarkdownSpacingAndListsUnderHeadingsAndParagraphs() =>
        WithPage("# Live layout test (deleting now)\n\nDate\n\n## Tasks\n\n- a\n- b\n\nText\n\n1. c", pageId =>
        {
            var oes = XElement.Parse(_client.GetPageContent(pageId)).Element(Hierarchy.One + "Outline")!.Descendants(Hierarchy.One + "OE")
                .Select(oe => $"{oe.Ancestors(Hierarchy.One + "OE").Count()} {(string?)oe.Element(Hierarchy.One + "T")} {(string?)oe.Attribute("spaceAfter")}");
            Assert.Equal(["0 Date 12.0", "0 Tasks 12.0", "1 a ", "1 b 12.0", "0 Text 12.0", "1 c 12.0"], oes);
            // So an edit from the HTML keeps it
            Assert.Contains("<li style=\"margin-bottom:12pt\">b", PageText(pageId, "html"));
        });

    [LiveFact]
    public void KeepsListsUnderTables() =>
        WithPage("# Live table list test (deleting now)\n\n| A | B |\n| --- | --- |\n| 1 | 2 |\n\n- a\n- b", pageId =>
        {
            var outline = XElement.Parse(_client.GetPageContent(pageId)).Element(Hierarchy.One + "Outline")!;
            var table = outline.Descendants(Hierarchy.One + "Table").Single().Parent!;
            Assert.Equal(["a", "b"], table.Element(Hierarchy.One + "OEChildren")!.Elements(Hierarchy.One + "OE").Select(oe => (string?)oe.Element(Hierarchy.One + "T")));
            Assert.EndsWith("| 1 | 2 |\n\n- a\n- b", PageText(pageId));
        });

    [LiveFact]
    public void OpensPageByLink() =>
        WithPage("# Live link -- test (deleting now)\n\nBody", pageId =>
        {
            var (webLink, link) = (_client.GetWebHyperlink(pageId), _client.GetHyperlink(pageId));
            Assert.Matches(@"^https://[^ ]+/_layouts/[^ ]*Doc\.aspx\?", webLink);
            Assert.StartsWith($"page_id: `{pageId}`\nweb_link: `{webLink}`\nlink: `{link}`\n\n# Live link -- test", _tools.GetPageByLink(webLink, inline: true, format: "markdown"));
            Assert.StartsWith($"page_id: `{pageId}`", _tools.GetPageByLink(link, inline: true));
        });

    [LiveFact]
    public void SavesPagesToFiles() =>
        WithPage("# Live file test (deleting now)\n\nBody", pageId =>
        {
            var folder = Path.Combine(Path.GetTempPath(), $"onenote-mcp-test-{Guid.NewGuid():N}");
            var raw = Path.Combine(folder, "page.xml");
            try
            {
                var page = Path.Combine(folder, "new", "page.md");
                var saved = JsonDocument.Parse(_tools.GetPage(pageId, page)).RootElement;
                Assert.Equal(page, saved.GetProperty("path").GetString());
                Assert.Equal(pageId, saved.GetProperty("page_id").GetString());
                Assert.Equal(_client.GetWebHyperlink(pageId), saved.GetProperty("web_link").GetString());
                Assert.Equal(_client.GetHyperlink(pageId), saved.GetProperty("link").GetString());
                Assert.Equal(PageText(pageId), File.ReadAllText(page));

                var byLink = Path.Combine(folder, "by-link.md");
                _tools.GetPageByLink(_client.GetHyperlink(pageId), byLink);
                Assert.Equal(File.ReadAllText(page), File.ReadAllText(byLink));

                _tools.GetPageRaw(pageId, raw);
                Assert.Contains("Live file test", File.ReadAllText(raw));

                File.SetAttributes(raw, FileAttributes.ReadOnly);
                Assert.Contains("Can't save", Assert.Throws<McpException>(() => _tools.GetPageRaw(pageId, raw)).Message);
            }
            finally
            {
                if (File.Exists(raw))
                {
                    File.SetAttributes(raw, FileAttributes.Normal);
                }

                if (Directory.Exists(folder))
                {
                    Directory.Delete(folder, recursive: true);
                }
            }
        });

    [LiveFact]
    public void CreatesATitleOnlyPageFromMarkdown() =>
        WithCreated(_tools.CreatePage(SectionId(), title: "Live title-only test (deleting now)"), pageId =>
            Assert.Equal("# Live title-only test (deleting now)", PageText(pageId)));

    [LiveFact]
    public void CreatesAnUntitledPage() =>
        WithCreated(_tools.CreatePage(SectionId(), "Live untitled test (deleting now)", format: "markdown"), pageId =>
        {
            const string untitled = "#\n\nLive untitled test (deleting now)";
            Assert.Equal(untitled, PageText(pageId));
            var folder = Path.Combine(Path.GetTempPath(), $"onenote-mcp-test-{Guid.NewGuid():N}");
            try
            {
                // A copy from the saved file stays untitled
                var saved = Path.Combine(folder, "page.md");
                _tools.GetPage(pageId, saved);
                WithCreated(_tools.CreatePage(SectionId(), inputPath: saved), copyId =>
                    Assert.Equal(untitled, PageText(copyId)));

                var edit = Path.Combine(folder, "edit.md");
                _tools.GetPage(pageId, edit, edit: true);
                File.WriteAllText(edit, "# Live titled test" + File.ReadAllText(edit)[1..]);
                _tools.EditPage(pageId, edit);
                Assert.Equal("# Live titled test\n\nLive untitled test (deleting now)", PageText(pageId));

                // An empty <title> removes it again
                var html = Path.Combine(folder, "edit.html");
                _tools.GetPage(pageId, html, edit: true);
                File.WriteAllText(html, File.ReadAllText(html).Replace("<title>Live titled test</title>", "<title></title>"));
                _tools.EditPage(pageId, html);
                Assert.Equal(untitled, PageText(pageId));
            }
            finally
            {
                if (Directory.Exists(folder))
                {
                    Directory.Delete(folder, recursive: true);
                }
            }
        });

    /// <summary>A page moves to another section and back, with a new ID in each, and keeps its content.</summary>
    [LiveFact]
    public void MovesPagesBetweenSections()
    {
        var (sectionId, tempSection) = (_notebook.SectionId, _notebook.OtherSectionId);
        string? pageId = null;
        try
        {
            const string markdown = "# Live move test (deleting now)\n\nBody";
            pageId = JsonDocument.Parse(_tools.CreatePage(sectionId, markdown, format: "markdown")).RootElement.GetProperty("page_id").GetString()!;
            var first = pageId;

            pageId = JsonDocument.Parse(_tools.MovePage(pageId, tempSection)).RootElement.GetProperty("page_id").GetString()!;
            Assert.NotEqual(first, pageId);
            Assert.Contains(pageId, _tools.ListPages(tempSection));
            Assert.DoesNotContain(first, _tools.ListPages(sectionId));
            Assert.Equal(markdown, PageText(pageId));

            pageId = JsonDocument.Parse(_tools.MovePage(pageId, sectionId)).RootElement.GetProperty("page_id").GetString()!;
            Assert.Contains(pageId, _tools.ListPages(sectionId));
        }
        finally
        {
            // Not hiding a test failure behind a cleanup one
            if (pageId is not null)
            {
                try { _client.DeleteHierarchy(pageId, permanently: true); } catch (McpException) { }
            }
        }
    }

    /// <summary>A margin note beside the main text keeps its place through HTML.</summary>
    [LiveFact]
    public void RoundTripsPositionedOutlines()
    {
        const string html = """
            <div class="outline" style="position:absolute;left:36pt;top:86.4pt;width:400pt"><p>Main text</p></div>
            <div class="outline" style="position:absolute;left:500pt;top:120pt;width:200pt"><p>Margin note</p></div>
            """;
        WithCreated(_tools.CreatePage(SectionId(), html, "Live outline test (deleting now)", format: "html"), pageId =>
        {
            var first = PageText(pageId, "html");
            Assert.Matches("left:36pt;top:86.4pt;width:400pt;z-index:\\d+\">\n<p>Main text</p>", first);
            Assert.Matches("left:500pt;top:120pt;width:200pt;z-index:\\d+\">\n<p>Margin note</p>", first);

            static string Collapse(string text) => System.Text.RegularExpressions.Regex.Replace(text, @"\s+", " ");
            WithCreated(_tools.CreatePage(SectionId(), first, format: "html"), copyId =>
                Assert.Equal(Collapse(first), Collapse(PageText(copyId, "html"))));
        });
    }

    /// <summary>Stacked outlines read back as one flow, top to bottom, and a page made from it has one outline.</summary>
    [LiveFact]
    public void FlowsStackedOutlines()
    {
        // The lower one comes first. One line ends near 100pt, well above 200pt.
        const string html = """
            <div class="outline" style="position:absolute;left:36pt;top:200pt"><p>Lower</p></div>
            <div class="outline" style="position:absolute;left:36pt;top:86.4pt"><p>Upper</p></div>
            """;
        WithCreated(_tools.CreatePage(SectionId(), html, "Live stacked test (deleting now)", format: "html"), pageId =>
        {
            Assert.Equal(2, XElement.Parse(_client.GetPageContent(pageId)).Elements(XName.Get("Outline", Hierarchy.One.NamespaceName)).Count());
            var first = PageText(pageId, "html");
            Assert.DoesNotContain("class=\"outline\"", first);
            Assert.Contains("<p>Upper</p>\n<p>Lower</p>", first);

            WithCreated(_tools.CreatePage(SectionId(), first, format: "html"), copyId =>
                Assert.Single(XElement.Parse(_client.GetPageContent(copyId)).Elements(XName.Get("Outline", Hierarchy.One.NamespaceName))));
        });
    }

    /// <summary>Appended content joins the bottom outline, and the content already in it survives the re-send.</summary>
    [LiveFact]
    public void AppendsToTheBottomOutline()
    {
        const string markdown = "Intro\n\n| A | B |\n| --- | --- |\n| 1 | 2 |\n\n- item\n  - nested";
        WithCreated(_tools.CreatePage(SectionId(), markdown, "Live append test (deleting now)", format: "markdown"), pageId =>
        {
            var before = PageText(pageId);
            var result = JsonDocument.Parse(_tools.AppendToPage(pageId, "## Added\n\n- [ ] New task", format: "markdown")).RootElement;

            Assert.Equal("end of the bottom outline", result.GetProperty("placed").GetString());
            Assert.Equal($"{before}\n\n## Added\n\n- [ ] New task", PageText(pageId));
            var content = XElement.Parse(_client.GetPageContent(pageId));
            Assert.Single(content.Elements(XName.Get("Outline", Hierarchy.One.NamespaceName)));
            // The list nested under the table survives too
            Assert.Equal("item", (string?)content.Descendants(Hierarchy.One + "Table").Single().Parent!
                .Element(Hierarchy.One + "OEChildren")!.Element(Hierarchy.One + "OE")!.Element(Hierarchy.One + "T"));
        });
    }

    /// <summary>OneNote accepts a sync of a page, its section, its section by the ID the page ID starts with, and the notebook.</summary>
    [LiveFact]
    public void SyncsPagesSectionsAndNotebooks()
    {
        WithCreated(_tools.CreatePage(SectionId(), "Main text", "Live sync test (deleting now)", format: "markdown"), pageId =>
        {
            Assert.True(_client.SyncHierarchy(pageId));
            Assert.True(_client.SyncHierarchy(SectionId()));
            Assert.True(_client.SyncHierarchy(Hierarchy.PageSectionId(pageId)!));
            Assert.True(_client.SyncHierarchy(_notebook.NotebookId));
        });
    }

    /// <summary>OneNote refuses an update whose last-modified time is older than the page's, so the append guard works in this time zone.</summary>
    [LiveFact]
    public void RefusesAnUpdateWithAStaleTime()
    {
        // Tried twice: a background change, such as sync, between the read and the updates refuses both
        WithCreated(_tools.CreatePage(SectionId(), "Main text", "Live stale time test (deleting now)", format: "markdown"), pageId =>
            Assert.True(RefusesOnlyTheStaleTime(pageId) || RefusesOnlyTheStaleTime(pageId)));

        bool RefusesOnlyTheStaleTime(string pageId)
        {
            var one = Hierarchy.One;
            var page = XElement.Parse(_client.GetPageContent(pageId));
            var read = PageAppender.LastModified(page);
            var update = new XElement(one + "Page", page.Attribute("ID"), page.Element(one + "Outline")).ToString();

            var refused = Assert.Throws<McpException>(() => _client.UpdatePageContent(update, read.AddSeconds(-1)));
            Assert.Equal(0x80042010, (uint)refused.InnerException!.HResult);
            try
            {
                _client.UpdatePageContent(update, read);
                return true;
            }
            catch (McpException e) when ((uint)e.InnerException!.HResult == 0x80042010)
            {
                return false;
            }
        }
    }

    /// <summary>A page saved for editing, changed, and applied: one outline changed, one deleted, one added, and the title renamed, in place.</summary>
    [LiveFact]
    public void EditsAPageInPlace()
    {
        WithEditFile("Live edit test (deleting now)", "md", (pageId, path) =>
        {
            var one = Hierarchy.One;
            var before = XElement.Parse(_client.GetPageContent(pageId)).Elements(one + "Outline").ToList();
            Assert.Contains("changed\": 0", _tools.EditPage(pageId, path));

            File.WriteAllText(path, File.ReadAllText(path).Replace("- item", "- item\n- added").Replace("Margin note", "")
                .Replace("# Live edit test", "# Live edit test renamed") + "<!-- onenote-outline -->\nNew bit\n");

            var result = JsonDocument.Parse(_tools.EditPage(pageId, path)).RootElement;

            Assert.Equal((1, 1, 1, true), (result.GetProperty("changed").GetInt32(), result.GetProperty("deleted").GetArrayLength(), result.GetProperty("added").GetInt32(), result.GetProperty("title_changed").GetBoolean()));
            var outlines = XElement.Parse(_client.GetPageContent(pageId)).Elements(one + "Outline").ToList();
            Assert.Equal(2, outlines.Count);
            Assert.Equal(before[0].Attribute("objectID")!.Value, outlines[0].Attribute("objectID")!.Value);
            Assert.Equal("# Live edit test renamed (deleting now)\n\nMain text\n\n- item\n- added\n\nNew bit", PageText(pageId));
        });
    }

    /// <summary>An outline with an image hashes the same on the next read, and keeps the image when its text changes.</summary>
    [LiveFact]
    public void EditsAnOutlineWithAnImage()
    {
        var folder = Path.Combine(Path.GetTempPath(), $"onenote-edit-{Guid.NewGuid():N}");
        try
        {
            Directory.CreateDirectory(folder);
            File.WriteAllBytes(Path.Combine(folder, "a.png"), Convert.FromBase64String(OnePixelPng));
            var source = Path.Combine(folder, "source.md");
            File.WriteAllText(source, "# Live edit image test (deleting now)\n\nBefore\n\n![x](a.png)\n\nAfter");
            WithCreated(_tools.CreatePage(SectionId(), inputPath: source), pageId =>
            {
                var path = Path.Combine(folder, "page.md");
                _tools.GetPage(pageId, path, edit: true);
                Assert.Equal(1, JsonDocument.Parse(_tools.EditPage(pageId, path)).RootElement.GetProperty("unchanged").GetInt32());

                File.WriteAllText(path, File.ReadAllText(path).Replace("After", "After changed"));
                var result = JsonDocument.Parse(_tools.EditPage(pageId, path)).RootElement;

                Assert.Equal((1, 1), (result.GetProperty("changed").GetInt32(), result.GetProperty("images").GetInt32()));
                Assert.Equal("# Live edit image test (deleting now)\n\nBefore\n\n[Image 1]\n\nAfter changed", PageText(pageId).Split("\n\n---\n")[0]);
            });
        }
        finally
        {
            Directory.Delete(folder, recursive: true);
        }
    }

    /// <summary>An outline changed in OneNote after the save isn't overwritten.</summary>
    [LiveFact]
    public void RefusesAnEditAfterAChangeInOneNote()
    {
        WithEditFile("Live edit conflict test (deleting now)", "html", (pageId, path) =>
        {
            var one = Hierarchy.One;
            var page = XElement.Parse(_client.GetPageContent(pageId));
            var main = page.Elements(one + "Outline").First(o => o.Value.Contains("Main text", StringComparison.Ordinal));
            main.Descendants(one + "T").First().ReplaceNodes(new XCData("Changed in OneNote"));
            _client.UpdatePageContent(new XElement(one + "Page", page.Attribute("ID"), main).ToString());
            File.WriteAllText(path, File.ReadAllText(path).Replace("Main text", "Main text changed"));

            Assert.Contains("changed in OneNote since the file was saved", Assert.Throws<McpException>(() => _tools.EditPage(pageId, path)).Message);
            Assert.Contains("Changed in OneNote", PageText(pageId));
        });
    }

    /// <summary>A page with a main outline and a margin note, saved for editing as page.<paramref name="extension"/>.</summary>
    private void WithEditFile(string title, string extension, Action<string, string> test)
    {
        var folder = Path.Combine(Path.GetTempPath(), $"onenote-edit-{Guid.NewGuid():N}");
        try
        {
            WithCreated(_tools.CreatePage(SectionId(), "Main text\n\n- item", title, format: "markdown"), pageId =>
            {
                var one = Hierarchy.One;
                var page = XElement.Parse(_client.GetPageContent(pageId));
                _client.UpdatePageContent(new XElement(one + "Page", page.Attribute("ID"),
                    new XElement(one + "Outline", new XElement(one + "Position", new XAttribute("x", 500), new XAttribute("y", 100), new XAttribute("z", 5)),
                        new XElement(one + "OEChildren", new XElement(one + "OE", new XElement(one + "T", new XCData("Margin note")))))).ToString());

                var path = Path.Combine(folder, $"page.{extension}");
                _tools.GetPage(pageId, path, format: extension == "md" ? "markdown" : "html", edit: true);
                test(pageId, path);
            });
        }
        finally
        {
            if (Directory.Exists(folder))
            {
                Directory.Delete(folder, recursive: true);
            }
        }
    }

    /// <summary>An attached file isn't re-sent: the content goes in a new outline below it.</summary>
    [LiveFact]
    public void AppendsANewOutlineBelowAnAttachedFile()
    {
        var file = Path.Combine(Path.GetTempPath(), $"onenote-append-{Guid.NewGuid():N}.txt");
        File.WriteAllText(file, "attached");
        try
        {
            WithCreated(_tools.CreatePage(SectionId(), "Main text", "Live append file test (deleting now)", format: "markdown"), pageId =>
            {
                var one = Hierarchy.One;
                var page = XElement.Parse(_client.GetPageContent(pageId));
                var outline = page.Element(one + "Outline")!;
                outline.Element(one + "OEChildren")!.Add(new XElement(one + "OE",
                    new XElement(one + "InsertedFile", new XAttribute("pathSource", file), new XAttribute("preferredName", "a.txt"))));
                _client.UpdatePageContent(new XElement(one + "Page", page.Attribute("ID"), outline).ToString());

                var result = JsonDocument.Parse(_tools.AppendToPage(pageId, "Added", format: "markdown")).RootElement;

                Assert.Equal("new outline at the bottom", result.GetProperty("placed").GetString());
                var outlines = XElement.Parse(_client.GetPageContent(pageId)).Elements(one + "Outline").ToList();
                Assert.Equal(2, outlines.Count);
                Assert.NotNull(outlines[0].Descendants(one + "InsertedFile").SingleOrDefault());
                Assert.Equal("Added", outlines[1].Descendants(one + "T").Single().Value);
                static double Number(XElement e, string name) => double.Parse((string)e.Attribute(name)!, System.Globalization.CultureInfo.InvariantCulture);
                var top = outlines[0].Element(one + "Position")!;
                var size = outlines[0].Element(one + "Size")!;
                Assert.True(Number(outlines[1].Element(one + "Position")!, "y") >= Number(top, "y") + Number(size, "height"));
            });
        }
        finally
        {
            File.Delete(file);
        }
    }

    /// <summary>OneNote takes the To Do tags that Markdown task items become, and they read back the same.</summary>
    [LiveFact]
    public void RoundTripsTaskItemsThroughOneNote() =>
        WithPage($"# Live tag test (deleting now)\n\n{TagTests.TaskMarkdown}", pageId =>
            Assert.Equal($"# Live tag test (deleting now)\n\n{TagTests.TaskMarkdown}", PageText(pageId)));

    // Windows Search hasn't indexed a new page, so only title search finds it
    [LiveFact]
    public void FindsNewPagesByTitle()
    {
        var token = $"zq{Guid.NewGuid():N}"[..12];
        WithCreated(_tools.CreatePage(SectionId(), title: $"Live search {token} (deleting now)"), pageId =>
        {
            var found = JsonDocument.Parse(_tools.Search(token.ToUpperInvariant())).RootElement;
            var result = Assert.Single(found.GetProperty("results").EnumerateArray());
            Assert.Equal((pageId, true), (result.GetProperty("page_id").GetString(), result.GetProperty("in_title").GetBoolean()));

            // Scoped to the notebook or the section, with the notebook still named
            foreach (var scope in new[] { _notebook.NotebookId, _notebook.SectionId })
            {
                var scoped = Assert.Single(JsonDocument.Parse(_tools.SearchInScope(scope, token)).RootElement.GetProperty("results").EnumerateArray());
                Assert.Equal((pageId, LiveNotebook.NotebookName), (scoped.GetProperty("page_id").GetString(), scoped.GetProperty("notebook").GetString()));
            }
        });
    }

    // A page saved to a file comes back as the same Markdown when created from that file
    [LiveFact]
    public void CreatesPagesFromFiles() =>
        WithPage($"# Live input test (deleting now)\n\n{MarkdownTests.Sample}", pageId =>
        {
            var folder = Path.Combine(Path.GetTempPath(), $"onenote-mcp-test-{Guid.NewGuid():N}");
            try
            {
                var markdown = Path.Combine(folder, "page.md");
                _tools.GetPage(pageId, markdown);
                WithCreated(_tools.CreatePage(SectionId(), inputPath: markdown), copyId =>
                    Assert.Equal(PageText(pageId), PageText(copyId)));

                var html = Path.Combine(folder, "page.html");
                File.WriteAllText(html, "<p><b>Bold</b> from a file</p>");
                WithCreated(_tools.CreatePage(SectionId(), title: "Live HTML input test (deleting now)", inputPath: html), copyId =>
                    Assert.Contains("**Bold** from a file", PageText(copyId)));
            }
            finally
            {
                if (Directory.Exists(folder))
                {
                    Directory.Delete(folder, recursive: true);
                }
            }
        });

    // OneNote stores a page link in its own relative form; the reader turns it back into one get_page_by_link opens.
    // The title has & # % : "Copy link to page" drops & and #, and the link still opens.
    [LiveFact]
    public void FollowsAPageLinkReadFromAPage() =>
        WithPage("# Live link target Q&A #1 50% (deleting now)\n\nTarget", targetId =>
            WithPage($"# Live link source (deleting now)\n\n[Target](<{_client.GetHyperlink(targetId)}>)", sourceId =>
            {
                var line = PageText(sourceId).Split('\n').Single(l => l.StartsWith("[Target]("));
                var link = line["[Target](<".Length..^2];
                Assert.StartsWith($"page_id: `{targetId}`", _tools.GetPageByLink(link, inline: true, format: "markdown"));
            }));

    /// <remarks>
    /// - Leaves the page in the test notebook's Deleted Pages: OneNote refuses to delete from there through the API
    /// </remarks>
    [LiveFact]
    public void DeletesPagesOnly()
    {
        var (notebookId, sectionId) = (_notebook.NotebookId, _notebook.SectionId);
        Assert.Contains("Not a page: Section", Assert.Throws<McpException>(() => _tools.DeletePage(sectionId)).Message);

        var token = Guid.NewGuid().ToString("N");
        var title = $"Live delete test {token} (in Deleted Pages)";
        var pageId = JsonDocument.Parse(_tools.CreatePage(sectionId, $"# {title}\n\nx", format: "markdown"))
            .RootElement.GetProperty("page_id").GetString()!;
        try
        {
            Assert.Contains("moved to Deleted Pages", _tools.DeletePage(pageId));
        }
        catch
        {
            try { _client.DeleteHierarchy(pageId, permanently: true); } catch (McpException) { }
            throw;
        }

        Assert.DoesNotContain(pageId, _tools.ListPages(sectionId));

        var deleted = System.Xml.Linq.XElement.Parse(_client.GetHierarchy(notebookId, Microsoft.Office.Interop.OneNote.HierarchyScope.hsPages))
            .Descendants(Hierarchy.One + "Page")
            .Single(p => (bool?)p.Attribute("isInRecycleBin") == true && (string?)p.Attribute("name") == title);
        Assert.Contains("already in Deleted Pages", Assert.Throws<McpException>(() => _tools.DeletePage((string)deleted.Attribute("ID")!)).Message);

        // Title search would find it, but search skips Deleted Pages
        Assert.Equal(0, JsonDocument.Parse(_tools.Search(token)).RootElement.GetProperty("total").GetInt32());
    }

    /// <remarks>
    /// - Leaves the sections in the test notebook's Recycle Bin, for <see cref="LiveNotebook"/> to delete on a later run
    /// </remarks>
    [LiveFact]
    public void CreatesAndDeletesSections()
    {
        var notebookId = _notebook.NotebookId;
        var token = Guid.NewGuid().ToString("N")[..8];
        var groupId = JsonDocument.Parse(_tools.CreateSectionGroup(notebookId, $"Live group {token}")).RootElement.GetProperty("section_group_id").GetString()!;
        var deleted = false;
        try
        {
            Assert.Contains("already exists", Assert.Throws<McpException>(() => _tools.CreateSectionGroup(notebookId, $"LIVE GROUP {token}")).Message);
            // CreateSection syncs its parent, which can be a group
            Assert.True(_client.SyncHierarchy(groupId));
            var section = $"Live section {token}";
            var sectionId = JsonDocument.Parse(_tools.CreateSection(groupId, section)).RootElement.GetProperty("section_id").GetString()!;
            Assert.Contains("already exists", Assert.Throws<McpException>(() => _tools.CreateSection(groupId, section.ToUpperInvariant())).Message);
            Assert.Contains("not a Section", Assert.Throws<McpException>(() => _tools.CreateSection(sectionId, "Under a section")).Message);

            // The same name in a nested group, to clash in the Recycle Bin
            var nestedId = JsonDocument.Parse(_tools.CreateSectionGroup(groupId, "Nested")).RootElement.GetProperty("section_group_id").GetString()!;
            _tools.CreateSection(nestedId, section);
            _tools.CreatePage(sectionId, "# Kept page\n\nx", format: "markdown");

            Assert.Contains("moved to the Recycle Bin", _tools.DeleteSection(sectionId));
            Assert.Contains("already in the Recycle Bin", Assert.Throws<McpException>(() => _tools.DeleteSection(sectionId)).Message);
            Assert.Equal(1, JsonDocument.Parse(_tools.DeleteSectionGroup(groupId)).RootElement.GetProperty("sections").GetInt32());
            deleted = true;

            var notebook = XElement.Parse(_client.GetHierarchy(notebookId, Microsoft.Office.Interop.OneNote.HierarchyScope.hsPages));
            Assert.DoesNotContain(notebook.Descendants(), e => (string?)e.Attribute("ID") == groupId);
            var bin = notebook.Elements(Hierarchy.One + "SectionGroup").Single(g => (string?)g.Attribute("isRecycleBin") == "true");
            var binned = bin.Elements(Hierarchy.One + "Section").Where(s => ((string?)s.Attribute("name"))!.StartsWith(section, StringComparison.Ordinal)).ToList();
            Assert.Equal(2, binned.Count);
            Assert.Contains(binned, s => s.Elements(Hierarchy.One + "Page").Any(p => (string?)p.Attribute("name") == "Kept page"));

            Assert.Equal("Can't delete the Recycle Bin", Assert.Throws<McpException>(() => _tools.DeleteSectionGroup((string)bin.Attribute("ID")!)).Message);
            var deletedPages = bin.Elements(Hierarchy.One + "Section").Single(s => (string?)s.Attribute("isDeletedPages") == "true");
            Assert.Equal("Can't delete Deleted Pages", Assert.Throws<McpException>(() => _tools.DeleteSection((string)deletedPages.Attribute("ID")!)).Message);
        }
        finally
        {
            // To the Recycle Bin: a section deleted for good before it uploads comes back
            if (!deleted)
            {
                try { _client.DeleteHierarchy(groupId); } catch (McpException) { }
            }
        }
    }

    [LiveFact]
    public void ReadsALocalPageWithoutAWebLink()
    {
        var folder = Path.Combine(Path.GetTempPath(), "onenote-mcp-live-" + Guid.NewGuid().ToString("N")[..8]);
        string? id = null;
        try
        {
            id = JsonDocument.Parse(_tools.CreateNotebook(Path.Combine(folder, "Live local"))).RootElement.GetProperty("notebook_id").GetString()!;
            var sectionId = JsonDocument.Parse(_tools.CreateSection(id, "Local")).RootElement.GetProperty("section_id").GetString()!;
            var pageId = JsonDocument.Parse(_tools.CreatePage(sectionId, "# Local page\n\nBody", format: "markdown")).RootElement.GetProperty("page_id").GetString()!;

            // OneNote gives no web link, without an error
            Assert.Equal("", _client.GetWebHyperlink(pageId));
            Assert.StartsWith($"page_id: `{pageId}`\nlink: `onenote:///", _tools.GetPage(pageId, inline: true, format: "markdown"));
            var saved = JsonDocument.Parse(_tools.GetPage(pageId, Path.Combine(folder, "page.md"))).RootElement;
            Assert.Equal(JsonValueKind.Null, saved.GetProperty("web_link").ValueKind);
        }
        finally
        {
            if (id is not null)
            {
                try { _client.CloseNotebook(id); } catch (McpException) { }
            }

            try { Directory.Delete(folder, recursive: true); } catch (Exception e) when (e is IOException or UnauthorizedAccessException) { }
        }
    }

    /// <remarks>
    /// - A local folder, since COM can't delete a notebook
    /// </remarks>
    [LiveFact]
    public void CreatesAndClosesNotebooks()
    {
        var folder = Path.Combine(Path.GetTempPath(), "onenote-mcp-live-" + Guid.NewGuid().ToString("N")[..8]);
        var path = Path.Combine(folder, "Live notebook");
        string? id = null;
        try
        {
            var created = JsonDocument.Parse(_tools.CreateNotebook(path)).RootElement;
            id = created.GetProperty("notebook_id").GetString()!;
            Assert.Equal("created", created.GetProperty("status").GetString());
            Assert.Equal(("Live notebook", "Live notebook"), (created.GetProperty("name").GetString(), created.GetProperty("folder_name").GetString()));

            // Renaming in OneNote changes the nickname, not the folder name
            var self = XElement.Parse(_client.GetHierarchy(id, HierarchyScope.hsSelf));
            self.SetAttributeValue("nickname", "Renamed notebook");
            _client.UpdateHierarchy(self.ToString());
            var listed = JsonDocument.Parse(_tools.ListNotebooks()).RootElement.EnumerateArray().Single(nb => nb.GetProperty("id").GetString() == id);
            Assert.Equal(("Renamed notebook", "Live notebook"), (listed.GetProperty("name").GetString(), listed.GetProperty("folder_name").GetString()));

            var again = JsonDocument.Parse(_tools.CreateNotebook(path + "\\")).RootElement;
            Assert.Equal(("already open", "Renamed notebook", "Live notebook"),
                (again.GetProperty("status").GetString(), again.GetProperty("name").GetString(), again.GetProperty("folder_name").GetString()));
            _tools.CreateSection(id, "Kept");
            Assert.NotEmpty(Directory.EnumerateFiles(path, "*.onetoc2"));

            var closed = JsonDocument.Parse(_tools.CloseNotebook(id)).RootElement;
            Assert.Equal(("closed", "Renamed notebook", "Live notebook"),
                (closed.GetProperty("status").GetString(), closed.GetProperty("name").GetString(), closed.GetProperty("folder_name").GetString()));
            Assert.DoesNotContain(id, _tools.ListNotebooks(), StringComparison.Ordinal);
            var closedId = id;
            id = null;

            var reopened = JsonDocument.Parse(_tools.CreateNotebook(path)).RootElement;
            id = reopened.GetProperty("notebook_id").GetString()!;
            // Reopening drops the nickname
            Assert.Equal(("opened", "Live notebook", "Live notebook"),
                (reopened.GetProperty("status").GetString(), reopened.GetProperty("name").GetString(), reopened.GetProperty("folder_name").GetString()));
            Assert.NotEqual(closedId, id);
        }
        finally
        {
            if (id is not null)
            {
                try { _client.CloseNotebook(id); } catch (McpException) { }
            }

            try { Directory.Delete(folder, recursive: true); } catch (Exception e) when (e is IOException or UnauthorizedAccessException) { }
        }
    }

    [LiveFact]
    public void ReportsOneNoteErrors()
    {
        var e = Assert.Throws<McpException>(() => PageText("{bogus}"));
        Assert.Contains("Page not found (0x80042005)", e.Message);
    }

    [LiveFact]
    public void ReturnsImages() =>
        WithImagePage(link =>
        {
            var pageId = _tools.GetPageByLink(link, inline: true, format: "markdown").Split('`')[1];
            var image = _tools.GetPageImages(pageId, maxImages: 1, maxSizeKb: 64).OfType<ImageContentBlock>().First();
            Assert.StartsWith("image/", image.MimeType);
            Assert.InRange(image.DecodedData.Length, 1, 64 * 1024);
        });

    [LiveFact]
    public void SavesImagesNextToThePage() => WithImagePage(link =>
    {
        var folder = Path.Combine(Path.GetTempPath(), $"onenote-mcp-test-{Guid.NewGuid():N}");
        try
        {
            // '#' and spaces in the name: the link must still resolve
            var page = Path.Combine(folder, "Sprint #4.md");
            var saved = JsonDocument.Parse(_tools.GetPageByLink(link, page)).RootElement;
            Assert.Equal(2, saved.GetProperty("images").GetInt32());

            var markdown = File.ReadAllText(page);
            Assert.Contains("![Image 1](Sprint%20%234_images/image-1.", markdown);
            Assert.DoesNotContain("Image References", markdown);

            var image = Assert.Single(Directory.GetFiles(Path.Combine(folder, "Sprint #4_images"), "image-1.*"));
            Assert.StartsWith("image/", Images.MimeType(File.ReadAllBytes(image)));

            // Created again from the saved file, the page has the same images in the same places
            static string Body(string inline) => inline.Split("\n\n---\n**Image References:**")[0];
            var created = _tools.CreatePage(SectionId(), inputPath: page);
            WithCreated(created, copyId =>
            {
                Assert.Equal(saved.GetProperty("images").GetInt32(), JsonDocument.Parse(created).RootElement.GetProperty("images").GetInt32());
                Assert.Equal(Body(PageText(saved.GetProperty("page_id").GetString()!)), Body(PageText(copyId)));
            });
        }
        finally
        {
            if (Directory.Exists(folder))
            {
                Directory.Delete(folder, recursive: true);
            }
        }
    });

    // A page created from onenote_get_page's HTML reads back as the same HTML
    [LiveFact]
    public void RoundTripsHtmlThroughOneNote()
    {
        const string html = """
            <p style="font-family:Calibri;font-size:12.0pt;color:#14324D;text-align:center">Centered</p>
            <p>Text with <span style="color:#FF0000">red</span>, <span style="background:yellow">highlight</span>, and a<br>line break</p>
            <p>Parent</p>
            <div class="indent"><p>Indented child</p></div>
            <p></p>
            <h2>Heading</h2>
            <ul><li>Bullet<ol><li>Number</li></ol></li></ul>
            <table><tr><th>Head</th></tr><tr><td style="background-color:#DDEBF7">Shaded</td></tr></table>
            <pre>A
            B</pre><div class="indent"><p>Under B</p></div><pre>C</pre>
            <p><input type="checkbox" checked data-tag="Attendance" data-tag-type="106" data-tag-symbol="94"> Attended</p>
            <p><span class="tag" data-tag="Important" data-tag-type="1" data-tag-symbol="13">[Important]</span> Key point</p>
            """;
        WithCreated(_tools.CreatePage(SectionId(), html, "Live HTML round trip (deleting now)", format: "html"), pageId =>
        {
            var first = PageText(pageId, "html");
            // One code block, split to show the indent, with no blank line added
            Assert.Contains("</div>\n<pre>\nC</pre>", first);
            Assert.Contains("<input type=\"checkbox\" disabled checked data-tag=\"Attendance\" data-tag-type=\"106\" data-tag-symbol=\"94\"> Attended", first);
            Assert.Contains(">[Important]</span> Key point", first);
            // OneNote writes #FF0000 as red, and copies the alignment into the style
            Assert.Contains("text-align:center\"", first);
            Assert.DoesNotContain("text-align:center;text-align", first);
            Assert.Contains("color:red", first);
            Assert.Contains("<br", first);
            Assert.Contains("class=\"indent\"", first);
            Assert.Contains("<th>", first);
            Assert.Contains("background-color:#DDEBF7", first);

            // OneNote line-wraps its own markup differently each time
            static string Collapse(string text) => System.Text.RegularExpressions.Regex.Replace(text, @"\s+", " ");
            WithCreated(_tools.CreatePage(SectionId(), first, format: "html"), copyId =>
                Assert.Equal(Collapse(first), Collapse(PageText(copyId, "html"))));
        });
    }

    [LiveFact]
    public void SavesHtmlWithImagesAndCreatesItAgain() => WithImagePage(link =>
    {
        var folder = Path.Combine(Path.GetTempPath(), $"onenote-mcp-test-{Guid.NewGuid():N}");
        try
        {
            var page = Path.Combine(folder, "page.html");
            var saved = JsonDocument.Parse(_tools.GetPageByLink(link, page, format: "html")).RootElement;
            Assert.Contains("<img src=\"page_images/image-1.", File.ReadAllText(page));

            var created = _tools.CreatePage(SectionId(), inputPath: page);
            WithCreated(created, copyId =>
                Assert.Equal(saved.GetProperty("images").GetInt32(), JsonDocument.Parse(created).RootElement.GetProperty("images").GetInt32()));
        }
        finally
        {
            if (Directory.Exists(folder))
            {
                Directory.Delete(folder, recursive: true);
            }
        }
    });

    [LiveFact]
    public void SavesNoImageFolderForPagesWithoutImages() =>
        WithPage("# Live no-images test (deleting now)\n\nBody", pageId =>
        {
            var folder = Path.Combine(Path.GetTempPath(), $"onenote-mcp-test-{Guid.NewGuid():N}");
            try
            {
                var saved = JsonDocument.Parse(_tools.GetPage(pageId, Path.Combine(folder, "page.md"))).RootElement;
                Assert.Equal(0, saved.GetProperty("images").GetInt32());
                Assert.False(Directory.Exists(Path.Combine(folder, "page_images")));
            }
            finally
            {
                if (Directory.Exists(folder))
                {
                    Directory.Delete(folder, recursive: true);
                }
            }
        });

    private void WithPage(string markdown, Action<string> test) => WithCreated(_tools.CreatePage(SectionId(), markdown, format: "markdown"), test);

    /// <param name="created">A create tool's result</param>
    private void WithCreated(string created, Action<string> test)
    {
        var pageId = JsonDocument.Parse(created).RootElement.GetProperty("page_id").GetString()!;
        try
        {
            test(pageId);
        }
        finally
        {
            _client.DeleteHierarchy(pageId, permanently: true);
        }
    }

    /// <summary>A page with two images, passed as its "Copy link to page" link.</summary>
    private void WithImagePage(Action<string> test)
    {
        var folder = Path.Combine(Path.GetTempPath(), $"onenote-image-{Guid.NewGuid():N}");
        try
        {
            Directory.CreateDirectory(folder);
            File.WriteAllBytes(Path.Combine(folder, "a.png"), Convert.FromBase64String(OnePixelPng));
            var source = Path.Combine(folder, "source.md");
            File.WriteAllText(source, "# Live image test (deleting now)\n\nBefore\n\n![a](a.png)\n\nBetween\n\n![b](a.png)\n\nAfter");
            WithCreated(_tools.CreatePage(SectionId(), inputPath: source), pageId => test(_client.GetHyperlink(pageId)));
        }
        finally
        {
            if (Directory.Exists(folder))
            {
                Directory.Delete(folder, recursive: true);
            }
        }
    }

    private string SectionId() => _notebook.SectionId;

    /// <summary>The page from onenote_get_page, without the inline ID and link header, so pages compare by content.</summary>
    /// <remarks>HTML is saved to a file and read back: inline is Markdown only.</remarks>
    private string PageText(string pageId, string format = "markdown")
    {
        if (format != "html")
        {
            return Regex.Replace(_tools.GetPage(pageId, inline: true, format: format), @"\A((page_id|web_link|link): [^\n]*\n)+\n", "");
        }

        var folder = Path.Combine(Path.GetTempPath(), $"onenote-mcp-test-{Guid.NewGuid():N}");
        try
        {
            var page = Path.Combine(folder, "page.html");
            _tools.GetPage(pageId, page);
            return File.ReadAllText(page);
        }
        finally
        {
            if (Directory.Exists(folder))
            {
                Directory.Delete(folder, recursive: true);
            }
        }
    }
}
