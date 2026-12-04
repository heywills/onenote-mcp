using System.ComponentModel;
using System.Globalization;
using System.Text.Json;
using System.Xml.Linq;
using Microsoft.Office.Interop.OneNote;
using ModelContextProtocol;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;
using static OneNoteMcp.Hierarchy;

namespace OneNoteMcp;

[McpServerToolType]
internal sealed class OneNoteTools(IOneNoteClient oneNote)
{
    private const int DefaultMaxImageKb = 512;
    private const string OutputPathDescription = "Absolute path of the file to save, such as C:\\work\\page.md. Overwrites it. Required unless inline is true.";
    private const string GetPageDescription = """
        Save a page as Markdown or HTML to outputPath, with its images in a folder next to it, linked from the page: page.md or page.html gets page_images.
        Or return Markdown with inline=true, where images are listed as [Image N] with callback IDs for onenote_get_image.
        Pass format, unless outputPath ends in .md, .html, or .htm.
        """ + SyncDescription + PageLinksDescription;

    private const string SyncDescription = "\nRight after OneNote starts, a read can miss changes from other devices. Read again after a few seconds when that matters.";

    private const string PageLinksDescription = """

        The result has the page ID and the "Copy link to page" pair: web_link, for OneNote for the web, and link, the onenote: link. Give the user web_link first. A link OneNote can't give is null, or left out inline.
        Inline, these head the text as lines: remove them before reusing the text, such as in onenote_create_page.
        """;

    private const string ImagesDescription = """

        Local PNG, JPEG, GIF, BMP, and TIFF images are embedded. From inputPath: only images inside its folder, by relative path. Inline content: absolute paths.
        Web URLs, network shares and drives, unsafe symbolic links, files over 50 MB, images that would push the page past 50 MB, images inside headings, table headers, links, or formatting, and missing or other files stay links. The result counts both.
        """;

    private const string FormatDescription = """
        markdown or html. Required unless inline is true or outputPath ends in .md, .html, or .htm, and must match it. HTML keeps what Markdown drops: colors, highlights, fonts, sizes, alignment, indents, cell shading, image sizes.
        onenote_create_page reads it back, with the title from <title>.
        """;

    private const string InputFormatDescription = "markdown or html. Required unless inputPath ends in .md, .html, or .htm, and must match it.";
    private const string InputFormatRule = "\nPass format, unless inputPath ends in .md, .html, or .htm.";

    private const int DefaultMaxResults = 20;
    private const string SearchDescription = """
        Matches page titles that contain every query word, then page text through Windows Search, which finds indexed pages only.
        Title matches come first (in_title), then text matches, each newest first. Skips Deleted Pages. total counts all matches.
        title_search is false for a query with OR, NOT, -word, +word, or a property filter such as author:x, which is text search only, when the query has no words to match, such as *, or when OneNote couldn't list the pages.
        text_search is false when Windows Search failed and only title matches came back.
        """;

    private const string MaxResultsDescription = "Most results to return";

    private const string SectionNameDescription = """The name. Can't contain control characters or \ / : * ? " < > | #, or end with a period.""";

    /// <summary>Most characters an inline result can hold, about 2,500 tokens of English text.</summary>
    /// <remarks>Keeps a long page out of the agent's context: the agent can Grep or Read a saved file instead.</remarks>
    internal const int MaxInlineChars = 10_000;

    /// <summary><see cref="MaxInlineChars"/> as the descriptions show it. A test keeps them matching.</summary>
    internal const string MaxInlineText = "10,000";

    private const string InlineDescription = "Return Markdown in the response instead of saving a file, only for short pages: results over " + MaxInlineText + " characters fail. Don't pass outputPath with it.";

    /// <summary>The MCP server instructions.</summary>
    internal const string ServerInstructions =
        "Access OneNote desktop notebooks through COM. Read, search, create, edit, append to, move, and delete pages, create and delete sections and section groups, and see embedded images. " +
        "onenote_get_page and onenote_get_page_by_link save to a file you name unless you pass inline=true, which returns Markdown for short pages: results over " + MaxInlineText + " characters fail. " +
        "onenote_get_page_raw saves to a file only. " +
        "onenote_create_page and onenote_append_to_page read the body from inputPath, an absolute file path, or inline. Pass format=markdown or format=html, unless the path ends in .md, .html, or .htm. " +
        "onenote_edit_page applies changes to a file onenote_get_page saved with edit=true.";

    private static readonly JsonSerializerOptions Json = new()
    {
        WriteIndented = true,
        PropertyNamingPolicy = JsonNamingPolicy.SnakeCaseLower,
    };

    // Navigation

    [McpServerTool(Name = "onenote_list_notebooks", ReadOnly = true)]
    [Description("List all open notebooks with their IDs, names, folder names, paths, and last modified times. name is what OneNote shows. Match a notebook the user names against name and folder_name, then use its id.")]
    public string ListNotebooks() =>
        ToJson(ParseNotebooks(oneNote.GetHierarchy("", HierarchyScope.hsNotebooks))
            .Select(nb => new { nb.Id, nb.Name, nb.FolderName, nb.Path, nb.LastModified }));

    [McpServerTool(Name = "onenote_list_sections", ReadOnly = true)]
    [Description("List all sections in a notebook, including sections inside section groups.")]
    public string ListSections([Description("The notebook ID, from onenote_list_notebooks")] string notebookId)
    {
        var notebook = ParseNotebooks(oneNote.GetHierarchy(notebookId, HierarchyScope.hsPages)).FirstOrDefault()
            ?? throw new McpException("Notebook not found");
        return ToJson(FlattenSections(notebook.Sections, notebook.SectionGroups, null));
    }

    [McpServerTool(Name = "onenote_list_pages", ReadOnly = true)]
    [Description("List all pages in a section with titles and last modified times.")]
    public string ListPages([Description("The section ID, from onenote_list_sections")] string sectionId)
    {
        var section = ParseNotebooks(oneNote.GetHierarchy(sectionId, HierarchyScope.hsPages))
            .SelectMany(nb => AllSections(nb.Sections, nb.SectionGroups))
            .FirstOrDefault(s => s.Id == sectionId)
            ?? throw new McpException("Section not found");
        return ToJson(section.Pages);
    }

    [McpServerTool(Name = "onenote_get_notebook_tree", ReadOnly = true)]
    [Description("Get the full hierarchy: notebooks, section groups, sections, and page titles.")]
    public string GetNotebookTree([Description("Notebook ID to scope the tree. Empty for all notebooks.")] string notebookId = "") =>
        ToJson(ParseNotebooks(oneNote.GetHierarchy(notebookId, HierarchyScope.hsPages)).Select(nb => new
        {
            nb.Id,
            nb.Name,
            nb.FolderName,
            Sections = nb.Sections.Select(SectionTree),
            SectionGroups = nb.SectionGroups.Select(GroupTree),
        }));

    // Content

    [McpServerTool(Name = "onenote_get_page", ReadOnly = false, Destructive = true)]
    [Description(GetPageDescription)]
    public string GetPage(
        [Description("The page ID, from onenote_list_pages or a search")] string pageId,
        [Description(OutputPathDescription)] string outputPath = "",
        [Description(InlineDescription)] bool inline = false,
        [Description(FormatDescription)] string format = "",
        [Description("Mark each outline so onenote_edit_page can apply your changes to the file. Needs outputPath.")] bool edit = false)
    {
        if (edit && inline)
        {
            throw new McpException("edit=true saves a file for onenote_edit_page: pass outputPath, not inline=true");
        }

        var html = PageFormat(outputPath, inline, format);
        return inline ? InlinePage(pageId) : SavePage(pageId, outputPath, html, edit);
    }

    /// <summary>Saves the page as Markdown or HTML, with its images in a folder next to it: <c>page.md</c> gets <c>page_images</c>.</summary>
    /// <remarks>
    /// - An image that can't be saved stays as text with the reason, such as <c>[Image N: OneNote hasn't downloaded this image yet…]</c>, so one image doesn't fail the save.
    /// - Images are saved full size. Saving again overwrites them.
    /// </remarks>
    /// <param name="edit">Mark each outline for onenote_edit_page</param>
    private string SavePage(string pageId, string outputPath, bool html, bool edit = false)
    {
        var xml = ReadSyncedPage(pageId);
        (string Content, IReadOnlyList<ImageRef> Images) Render(Func<ImageRef, string>? markup, Func<string, bool>? missing = null) =>
            edit ? PageEditFile.Write(xml, html, markup, missing) : html ? PageHtml.Convert(xml, markup) : PageMarkdown.Convert(xml, markup);

        var images = Render(null).Images;
        var folder = Path.GetFileNameWithoutExtension(outputPath) + "_images";
        var saved = images.ToDictionary(img => img.CallbackId, img => SaveImage(pageId, img, outputPath, folder));
        string Markup(ImageRef img) => saved[img.CallbackId] switch
        {
            { Problem: { } problem } => html ? PageHtml.ImageProblem(img.Index, problem, img.Text) : PageMarkdown.ImageProblem(img.Index, problem, img.Text),
            { Extension: var extension } => html ? PageHtml.ImageLink(img, folder, extension) : PageMarkdown.ImageLink(img.Index, folder, extension),
        };

        var content = Render(Markup, id => saved[id].Problem is not null).Content;
        var path = PageFiles.Write(outputPath, content);
        var (webLink, link) = PageLinks(pageId);
        return ToJson(new
        {
            Status = "saved",
            Path = path,
            PageId = pageId,
            WebLink = webLink,
            Link = link,
            Images = saved.Values.Count(s => s.Problem is null),
            MissingImages = saved.Values.Count(s => s.Problem is not null),
        });
    }

    /// <summary>Saves one image to the page's image folder.</summary>
    /// <returns>The saved file's extension, or why it couldn't be saved</returns>
    private (string Extension, string? Problem) SaveImage(string pageId, ImageRef img, string outputPath, string folder)
    {
        byte[] data;
        try
        {
            data = oneNote.GetBinaryPageContent(pageId, img.CallbackId);
        }
        catch (McpException e)
        {
            return ("", e.Message);
        }

        var extension = Images.Extension(data);
        try
        {
            PageFiles.Write(Path.Combine(Path.GetDirectoryName(Path.GetFullPath(outputPath))!, folder, $"image-{img.Index}.{extension}"), data);
        }
        catch (McpException e)
        {
            return ("", e.Message);
        }

        return (extension, null);
    }

    /// <summary>Whether the content is HTML: from <paramref name="format"/>, or from <paramref name="path"/>'s extension when format is empty. Checked before any OneNote call.</summary>
    /// <remarks>
    /// - No default: a wrong guess costs a page read twice, or a page created from mangled content.
    /// - A format that disagrees with the extension is refused: one of them is wrong.
    /// </remarks>
    /// <param name="pathName">The path parameter's name, for errors</param>
    private static bool IsHtml(string? format, string? path, string pathName)
    {
        var extension = Path.GetExtension(path ?? "").ToLowerInvariant();
        bool? fromPath = extension switch { ".md" => false, ".html" or ".htm" => true, _ => null };
        format = (format ?? "").Trim().ToLowerInvariant();
        if (format.Length == 0)
        {
            return fromPath ?? throw new McpException(string.IsNullOrWhiteSpace(path)
                ? "Pass format: markdown or html"
                : $"Pass format: markdown or html. Only a .md, .html, or .htm {pathName} sets it.");
        }

        var html = format switch
        {
            "markdown" => false,
            "html" => true,
            _ => throw new McpException($"format must be markdown or html, not \"{format}\""),
        };
        return fromPath is null || fromPath == html ? html : throw new McpException($"format={format} doesn't match {pathName}'s {extension} extension");
    }

    private string PageText(string pageId)
    {
        var (markdown, images) = PageMarkdown.Convert(ReadSyncedPage(pageId));
        if (images.Count == 0)
        {
            return markdown;
        }

        var refs = images.Select(img =>
        {
            var dims = img is { Width: { } w, Height: { } h } ? $" ({w:0}x{h:0})" : "";
            var text = img.Text is { } t ? $" text: \"{PageMarkdown.EscapeBracketed(t)}\"" : "";
            return $"- [Image {img.Index}]: callback_id=`{img.CallbackId}`{dims}{text}";
        });
        return $"{markdown}\n\n---\n**Image References:**\n{string.Join("\n", refs)}\n";
    }

    [McpServerTool(Name = "onenote_get_page_by_link", ReadOnly = false, Destructive = true)]
    [Description("""
        Get a page as Markdown or HTML from its OneNote "Copy link to page" link.
        Accepts the onenote: link, the https://.../_layouts/Doc.aspx web link, or both pasted together.
        The notebook must be open in OneNote desktop. Saves to outputPath with its images, like onenote_get_page, or returns Markdown with inline=true.
        Pass format, unless outputPath ends in .md, .html, or .htm.
        """ + SyncDescription + PageLinksDescription)]
    public string GetPageByLink(
        [Description("The link, or both links, from \"Copy link to page\"")] string link,
        [Description(OutputPathDescription)] string outputPath = "",
        [Description(InlineDescription)] bool inline = false,
        [Description(FormatDescription)] string format = "")
    {
        var html = PageFormat(outputPath, inline, format);
        var pageId = FindPageByLink(link);
        return inline ? InlinePage(pageId) : SavePage(pageId, outputPath, html);
    }

    /// <summary>Checks a page read's output options, and returns whether it saves HTML. Checked before any OneNote call.</summary>
    /// <remarks>Inline is Markdown only: HTML's stylesheet alone takes about half of <see cref="MaxInlineChars"/>.</remarks>
    private static bool PageFormat(string outputPath, bool inline, string format)
    {
        CheckPageOutput(outputPath, inline);
        if (!inline)
        {
            return IsHtml(format, outputPath, nameof(outputPath));
        }

        if (!string.IsNullOrWhiteSpace(format) && IsHtml(format, outputPath, nameof(outputPath)))
        {
            throw new McpException("inline=true returns Markdown only. Pass outputPath for HTML.");
        }

        return false;
    }

    /// <summary>The page's Markdown, headed by its ID and links.</summary>
    /// <exception cref="McpException">The result is over <see cref="MaxInlineChars"/></exception>
    private string InlinePage(string pageId)
    {
        var text = PageText(pageId);
        var (webLink, link) = PageLinks(pageId);
        (string Name, string? Value)[] fields = [("page_id", pageId), ("web_link", webLink), ("link", link)];
        var result = string.Concat(fields.Where(f => f.Value is not null).Select(f => $"{f.Name}: {PageMarkdown.CodeSpan(f.Value!)}\n")) + $"\n{text}";
        return result.Length <= MaxInlineChars
            ? result
            : throw new McpException(string.Create(CultureInfo.InvariantCulture,
                $"The result is {result.Length:N0} characters, over the {MaxInlineText} inline limit. Pass outputPath ending in .md, then Grep or Read the file."));
    }

    /// <summary>The page's "Copy link to page" pair. Each is null when OneNote can't give it, so a missing link doesn't fail a read.</summary>
    private (string? WebLink, string? Link) PageLinks(string pageId) =>
        (TryLink(oneNote.GetWebHyperlink, pageId), TryLink(oneNote.GetHyperlink, pageId));

    private static string? TryLink(Func<string, string> getLink, string objectId)
    {
        try
        {
            var link = getLink(objectId);
            return string.IsNullOrEmpty(link) ? null : link;
        }
        catch (McpException)
        {
            return null;
        }
    }

    private string FindPageByLink(string link)
    {
        var pageLink = PageLink.Parse(link) ?? throw new McpException("Not a OneNote page link");

        var sectionIds = XElement.Parse(oneNote.GetHierarchy("", HierarchyScope.hsSections))
            .Descendants(One + "Section")
            .Where(s => pageLink.MatchesSection((string?)s.Attribute("path") ?? ""))
            .Select(s => (string)s.Attribute("ID")!)
            .ToList();
        if (sectionIds.Count == 0)
        {
            throw new McpException("Section not found. Is the notebook open in OneNote desktop?");
        }

        var marker = $"page-id={{{pageLink.PageGuid}}}";
        foreach (var sectionId in sectionIds)
        {
            var pageId = XElement.Parse(oneNote.GetHierarchy(sectionId, HierarchyScope.hsPages))
                .Descendants(One + "Page")
                .Select(p => (string)p.Attribute("ID")!)
                .FirstOrDefault(id => oneNote.GetHyperlink(id).Contains(marker, StringComparison.OrdinalIgnoreCase));
            if (pageId is not null)
            {
                return pageId;
            }
        }

        throw new McpException($"Page not found in its section ({string.Join(", ", sectionIds)})");
    }

    [McpServerTool(Name = "onenote_get_page_raw", ReadOnly = false, Destructive = true)]
    [Description("Save a page's raw OneNote XML to outputPath. For debugging.")]
    public string GetPageRaw(
        [Description("The page ID")] string pageId,
        [Description("Absolute path of the file to save, such as C:\\work\\page.xml. Overwrites it.")] string outputPath)
    {
        if (string.IsNullOrWhiteSpace(outputPath))
        {
            throw new McpException("Pass outputPath, an absolute file path such as C:\\work\\page.xml");
        }

        PageFiles.Check(outputPath, nameof(outputPath));
        return ToJson(new { Status = "saved", Path = PageFiles.Write(outputPath, ReadSyncedPage(pageId)), PageId = pageId });
    }

    [McpServerTool(Name = "onenote_get_page_images", ReadOnly = true)]
    [Description("Get the images on a page, so you can see them.")]
    public IEnumerable<ContentBlock> GetPageImages(
        [Description("The page ID")] string pageId,
        [Description("Maximum number of images")] int maxImages = 10,
        [Description("Maximum size per image in KB. Larger images are shrunk.")] int maxSizeKb = DefaultMaxImageKb)
    {
        var (_, images) = PageMarkdown.Convert(ReadSyncedPage(pageId));
        if (images.Count == 0)
        {
            yield return Text("No images found on this page.");
            yield break;
        }

        foreach (var img in images.Take(maxImages))
        {
            ContentBlock block;
            try
            {
                block = Image(pageId, img.CallbackId, maxSizeKb);
            }
            catch (McpException e)
            {
                block = Text($"[Image {img.Index}] Error: {PageMarkdown.ProblemText(e.Message, img.Text)}");
            }

            if (block is ImageContentBlock)
            {
                yield return Text($"[Image {img.Index}] (callback_id: {img.CallbackId})");
            }

            yield return block;
        }
    }

    [McpServerTool(Name = "onenote_get_image", ReadOnly = true)]
    [Description("Get one image by its callback ID, so you can see it.")]
    public ContentBlock GetImage(
        [Description("The page ID")] string pageId,
        [Description("The image's callback ID, from onenote_get_page with inline=true, or onenote_get_page_images")] string callbackId,
        [Description("Maximum size in KB. Larger images are shrunk.")] int maxSizeKb = DefaultMaxImageKb) =>
        Image(pageId, callbackId, maxSizeKb);

    // Search

    [McpServerTool(Name = "onenote_search", ReadOnly = true)]
    [Description("Search all open notebooks. " + SearchDescription)]
    public string Search(
        [Description("Search query")] string query,
        [Description(MaxResultsDescription)] int maxResults = DefaultMaxResults) => RunSearch(query, "", maxResults);

    [McpServerTool(Name = "onenote_search_in", ReadOnly = true)]
    [Description("Search one notebook, section group, or section. " + SearchDescription)]
    public string SearchInScope(
        [Description("""
            A notebook, section group, or section ID, from onenote_list_notebooks, onenote_get_notebook_tree, or onenote_list_sections.
            Deleted Pages and the Recycle Bin return nothing.
            """)] string scopeId,
        [Description("Search query")] string query,
        [Description(MaxResultsDescription)] int maxResults = DefaultMaxResults) =>
        // A blank scope would search every notebook, as if scoped
        string.IsNullOrWhiteSpace(scopeId) ? throw new McpException("scopeId is empty. Use onenote_search to search all notebooks.") : RunSearch(query, scopeId, maxResults);

    // Write

    [McpServerTool(Name = "onenote_create_page", Destructive = false)]
    [Description("""
        Create a new page in a section from Markdown or HTML, such as a page onenote_get_page saved.
        Markdown: headings, paragraphs, nested bullet and numbered lists, pipe tables, fenced code, blockquotes, rules, bold, italic, strikethrough, inline code, links, and images.
        HTML:
        - Block: <p>, <div>, <br>, <h1>-<h6>, <ul>/<ol>/<li> (nested OK), <table>/<tr>/<th>/<td>, <pre>, <blockquote>, <hr>.
        - Inline: <b>, <i>, <u>, <s>, <sup>, <sub>, <code>, <a href>, <img>, <span style>.
        - Kept: colors, highlights, fonts, and sizes on spans; font, color, and text-align on paragraphs and headings; td background colors; img width and height in pt.
        - A top-level <div class="outline"> with left and top in points becomes a note container at that place. On such a page, add text inside a div: text outside them lands at OneNote's default spot, over the main text.
        """ + InputFormatRule + ImagesDescription)]
    public string CreatePage(
        [Description("The section ID")] string sectionId,
        [Description("The page body. Required unless inputPath or title is given.")] string content = "",
        [Description("""
            Page title. Empty to use the Markdown's leading "# " heading, which is then left out of the body, or the HTML's <title>. A given title leaves that heading in the body.
            With neither, the page has no title, and OneNote lists it by its first line.
            """)] string title = "",
        [Description("Absolute path of a file for the page body, instead of content")] string inputPath = "",
        [Description(InputFormatDescription)] string format = "")
    {
        var body = Input(content, inputPath, nameof(content));
        // A title-only page needs no format, but one given is still checked
        var html = (!string.IsNullOrWhiteSpace(body) || !string.IsNullOrWhiteSpace(format)) && IsHtml(format, inputPath, nameof(inputPath));
        if (string.IsNullOrWhiteSpace(title))
        {
            if (html)
            {
                title = HtmlToOneNote.Title(body) ?? "";
            }
            else
            {
                (var heading, body) = MarkdownToOneNote.SplitTitle(body);
                title = heading ?? "";
            }
        }
        else if (!html)
        {
            body = MarkdownToOneNote.WithoutUntitledMarker(body);
        }

        // Checked after the title comes off, so "#" alone is refused too. As HTML, so a lone comment counts as empty.
        var bodyHtml = html ? body : MarkdownToOneNote.ToHtml(body);
        var empty = !HtmlToOneNote.HasContent(bodyHtml);
        if (empty && string.IsNullOrWhiteSpace(title))
        {
            throw new McpException("No content or title: pass content, a file with content, or a title");
        }

        return CreatePageFromHtml(sectionId, title, empty ? "" : bodyHtml, ImageFolder(inputPath), fromMarkdown: !html);
    }

    [McpServerTool(Name = "onenote_append_to_page", Destructive = false, Idempotent = false)]
    [Description("""
        Add content to the bottom of a page, keeping its ID.
        The content joins the end of the outline that reaches furthest down, which is re-sent as read. It goes in a new outline below instead when something else on the page reaches lower, when that outline holds something unsafe to re-send, such as an attached file, or when OneNote refuses it, such as when the page's last-modified time changed since the read.
        Placed outlines in HTML, such as margin notes, flatten into the content.
        Markdown or HTML as onenote_create_page takes, without the title: a leading "# " heading stays a heading, and a bare "#" is dropped.
        """ + InputFormatRule + ImagesDescription)]
    public string AppendToPage(
        [Description("The page ID")] string pageId,
        [Description("The content to add. Required unless inputPath is given.")] string content = "",
        [Description("Absolute path of a file with the content, instead of content")] string inputPath = "",
        [Description(InputFormatDescription)] string format = "")
    {
        var body = Input(content, inputPath, nameof(content));
        if (string.IsNullOrWhiteSpace(body))
        {
            throw new McpException("Pass content or inputPath");
        }

        var html = IsHtml(format, inputPath, nameof(inputPath));
        if (!html)
        {
            body = MarkdownToOneNote.WithoutUntitledMarker(body);
            if (string.IsNullOrWhiteSpace(body))
            {
                throw new McpException("Pass content or inputPath");
            }
        }

        var folder = ImageFolder(inputPath);
        return ToJson(new PageAppender(oneNote).Append(Required(pageId, nameof(pageId)), html ? body : MarkdownToOneNote.ToHtml(body), fromMarkdown: !html,
            (src, maxBytes) => PageFiles.ReadImage(src, folder, maxBytes)));
    }

    [McpServerTool(Name = "onenote_edit_page", Destructive = true, Idempotent = false)]
    [Description("""
        Apply your changes to a file onenote_get_page saved with edit=true, keeping the page's ID.
        Markers split the file into the page's outlines. Change the text under an outline's marker to replace that outline. Remove the text and keep the marker to delete the outline: every marker must stay. An outline saved with no text, such as ink, stays. Edits don't move outlines. Text before the first marker, or under a bare <!-- onenote-outline -->, goes in a new outline at the bottom. Change the title to rename the page. Keep the onenote-edit marker.
        Only changed outlines are rewritten. Their paragraphs are recreated, so links to them break, and from Markdown they lose what Markdown can't hold, such as colors.
        Refuses outlines with ink, attached files, audio, or video, and outlines changed in OneNote since the save. Outlines with images that couldn't be saved, or can't be added again, can be deleted but not changed. Save the page again before another edit.
        """ + ImagesDescription)]
    public string EditPage(
        [Description("The page ID")] string pageId,
        [Description("Absolute path of the file onenote_get_page saved with edit=true")] string inputPath)
    {
        var text = Input("", Required(inputPath, nameof(inputPath)), "content");
        var folder = ImageFolder(inputPath);
        return ToJson(new PageEditor(oneNote).Edit(Required(pageId, nameof(pageId)), text, (src, maxBytes) => PageFiles.ReadImage(src, folder, maxBytes)));
    }

    [McpServerTool(Name = "onenote_delete_page", Destructive = true, Idempotent = false)]
    [Description("Move a page to its notebook's Deleted Pages, where OneNote keeps it for 60 days. Its subpages stay in the section. Deletes pages only, never sections or notebooks.")]
    public string DeletePage([Description("The page ID")] string pageId)
    {
        var page = XElement.Parse(oneNote.GetHierarchy(pageId, HierarchyScope.hsSelf));
        if (page.Name != One + "Page")
        {
            throw new McpException($"Not a page: {page.Name.LocalName}");
        }

        // OneNote's own error for this is "The page is read-only"
        if ((bool?)page.Attribute("isInRecycleBin") == true)
        {
            throw new McpException("The page is already in Deleted Pages");
        }

        oneNote.DeleteHierarchy(pageId);
        if (PageSectionId(pageId) is { } sectionId)
        {
            oneNote.SyncHierarchy(sectionId);
        }

        // No page ID: the page gets a new one in Deleted Pages
        return ToJson(new { Status = "moved to Deleted Pages", Title = (string?)page.Attribute("name") });
    }

    [McpServerTool(Name = "onenote_move_page", Destructive = true, Idempotent = false)]
    [Description("""
        Move a page and its subpages to a section in any notebook, or to another place in its own section.
        Pages that change section get new IDs: use the page_id and moved list in the result. Their "Copy link to page" page-id stays the same.
        """)]
    public string MovePage(
        [Description("The page ID")] string pageId,
        [Description("The target section ID, from onenote_list_sections. The page's own section to reorder it.")] string sectionId,
        [Description("A page in the target section to place it after, as its sibling, after that page's subpages. Empty for the end of the section.")] string afterPageId = "") =>
        ToJson(new PageMover(oneNote).Move(Required(pageId, nameof(pageId)), Required(sectionId, nameof(sectionId)), (afterPageId ?? "").Trim()));

    [McpServerTool(Name = "onenote_create_notebook", Destructive = false, Idempotent = true)]
    [Description("""
        Create a notebook, or open the one already at the path.
        status is created, opened, already open, or "created or opened" for a web URL, where OneNote doesn't say. A local notebook that never had a section reopens as created. For a web URL, the notebook lists no sections until it syncs, within seconds: one that looks empty right away may not be new, so check again with onenote_get_notebook_tree before adding sections or treating it as new.
        """)]
    public string CreateNotebook(
        [Description("""
            The notebook's folder, ending in its name: an https:// OneDrive or SharePoint URL, or an absolute local path.
            OneNote's own locations: https://contoso-my.sharepoint.com/personal/me/Documents/OneNote/Work in a work OneDrive, https://d.docs.live.net/1A2B3C4D5E6F7A8B/Documents/Work in a personal OneDrive, and https://contoso.sharepoint.com/sites/Team/SiteAssets/Team Notebook on a team site. onenote_list_notebooks shows where open notebooks are.
            A local folder must be new, empty, or a notebook, and not one OneDrive syncs, such as a SharePoint library.
            """)] string path)
    {
        var notebook = new Notebooks(oneNote).Open(path);
        return ToJson(new { notebook.Status, NotebookId = notebook.Id, notebook.Name, notebook.FolderName, notebook.Path });
    }

    [McpServerTool(Name = "onenote_close_notebook", Destructive = false, Idempotent = false)]
    [Description("Remove a notebook from OneNote's list, such as one created by mistake. Its files stay: onenote_create_notebook with its path opens it again, with a new ID.")]
    public string CloseNotebook([Description("The notebook ID, from onenote_list_notebooks")] string notebookId)
    {
        var notebook = new Notebooks(oneNote).Close(Required(notebookId, nameof(notebookId)));
        return ToJson(new { notebook.Status, notebook.Name, notebook.FolderName, notebook.Path });
    }

    [McpServerTool(Name = "onenote_create_section", Destructive = false, Idempotent = false)]
    [Description("Create an empty section at the end of a notebook or section group. Refuses a name already used there.")]
    public string CreateSection(
        [Description("The notebook or section group ID, from onenote_list_notebooks or onenote_get_notebook_tree")] string parentId,
        [Description(SectionNameDescription)] string name)
    {
        var created = new Sections(oneNote).Create(Required(parentId, nameof(parentId)), name, group: false);
        return ToJson(new { Status = "created", SectionId = created.Id, created.Name });
    }

    [McpServerTool(Name = "onenote_create_section_group", Destructive = false, Idempotent = false)]
    [Description("Create an empty section group in a notebook or section group. Refuses a name already used there.")]
    public string CreateSectionGroup(
        [Description("The notebook or section group ID, from onenote_list_notebooks or onenote_get_notebook_tree")] string parentId,
        [Description(SectionNameDescription)] string name)
    {
        var created = new Sections(oneNote).Create(Required(parentId, nameof(parentId)), name, group: true);
        return ToJson(new { Status = "created", SectionGroupId = created.Id, created.Name });
    }

    [McpServerTool(Name = "onenote_delete_section", Destructive = true, Idempotent = false)]
    [Description("Move a section and its pages to its notebook's Recycle Bin, where OneNote keeps it for 60 days. Deletes sections only.")]
    public string DeleteSection([Description("The section ID, from onenote_list_sections")] string sectionId)
    {
        var deleted = new Sections(oneNote).Delete(Required(sectionId, nameof(sectionId)), group: false);
        return ToJson(new { Status = "moved to the Recycle Bin", deleted.Name });
    }

    [McpServerTool(Name = "onenote_delete_section_group", Destructive = true, Idempotent = false)]
    [Description("""
        Move a section group's sections, nested ones too, to its notebook's Recycle Bin, where OneNote keeps them for 60 days. Deletes section groups only.
        The group itself goes: restored sections come back loose. OneNote renames one whose name is already in the Recycle Bin.
        """)]
    public string DeleteSectionGroup([Description("The section group ID, from onenote_get_notebook_tree")] string sectionGroupId)
    {
        var deleted = new Sections(oneNote).Delete(Required(sectionGroupId, nameof(sectionGroupId)), group: true);
        // A group with no sections leaves nothing in the Recycle Bin
        var status = deleted.Sections == 0 ? "deleted, it had no sections" : "moved to the Recycle Bin";
        return ToJson(new { Status = status, deleted.Name, deleted.Sections });
    }

    private static string Required(string? value, string name) =>
        string.IsNullOrWhiteSpace(value) ? throw new McpException($"{name} is empty") : value.Trim();

    // Helpers

    /// <summary>A page's XML for the agent, after starting a sync so it's fresher.</summary>
    /// <remarks>
    /// - Only reads that return a page sync. A sync can still land during a later edit: the edit's stale-time checks refuse or retry.
    /// </remarks>
    private string ReadSyncedPage(string pageId)
    {
        oneNote.SyncHierarchy(pageId, connect: true);
        return oneNote.GetPageContent(pageId);
    }

    /// <summary>Checks the output options before any OneNote call.</summary>
    private static void CheckOutput(string outputPath, bool inline)
    {
        var hasPath = !string.IsNullOrWhiteSpace(outputPath);
        if (inline)
        {
            if (hasPath)
            {
                throw new McpException("Pass outputPath or inline=true, not both");
            }

            return;
        }

        if (!hasPath)
        {
            throw new McpException("Pass outputPath, an absolute file path such as C:\\work\\page.md, or pass inline=true");
        }

        PageFiles.Check(outputPath, nameof(outputPath));
    }

    /// <summary>Checks the output options of a Markdown tool, whose image folder takes its name from the file.</summary>
    private static void CheckPageOutput(string outputPath, bool inline)
    {
        CheckOutput(outputPath, inline);
        if (!inline && Path.GetFileNameWithoutExtension(outputPath).Length == 0)
        {
            throw new McpException($"outputPath needs a name before the extension, such as page.md, not \"{Path.GetFileName(outputPath)}\"");
        }
    }

    /// <summary>The content, or the text of <paramref name="inputPath"/> when one is given.</summary>
    private static string Input(string content, string inputPath, string contentName)
    {
        if (string.IsNullOrWhiteSpace(inputPath))
        {
            return content;
        }

        if (!string.IsNullOrWhiteSpace(content))
        {
            throw new McpException($"Pass {contentName} or inputPath, not both");
        }

        PageFiles.Check(inputPath, nameof(inputPath));
        return PageFiles.Read(inputPath);
    }

    /// <summary>The folder relative image paths resolve against: the input file's, or null for inline content.</summary>
    private static string? ImageFolder(string inputPath) =>
        string.IsNullOrWhiteSpace(inputPath) ? null : Path.GetDirectoryName(Path.GetFullPath(inputPath));

    /// <param name="imageFolder">The folder relative image paths resolve against. Null for inline content.</param>
    private string CreatePageFromHtml(string sectionId, string title, string contentHtml, string? imageFolder, bool fromMarkdown = false)
    {
        var pageId = oneNote.CreateNewPage(sectionId);
        var images = (Embedded: 0, Linked: 0);
        try
        {
            var page = XElement.Parse(oneNote.GetPageContent(pageId));
            var titleText = page.Element(One + "Title")?.Descendants(One + "T").FirstOrDefault();
            titleText?.ReplaceNodes(new XCData(System.Net.WebUtility.HtmlEncode(title)));
            if (!string.IsNullOrWhiteSpace(contentHtml))
            {
                images = HtmlToOneNote.AddToPage(page, contentHtml, fromMarkdown, (src, maxBytes) => PageFiles.ReadImage(src, imageFolder, maxBytes));
            }

            oneNote.UpdatePageContent(page.ToString(SaveOptions.DisableFormatting));
        }
        catch
        {
            // Don't leave a blank "Untitled page" behind
            // Any cleanup error loses to the real one
            try { oneNote.DeleteHierarchy(pageId, permanently: true); } catch (Exception) { }
            throw;
        }

        // Only on success: a failed cleanup would sync the blank page
        oneNote.SyncHierarchy(sectionId);
        oneNote.SyncHierarchy(pageId);
        return ToJson(new { Status = "created", PageId = pageId, Title = title, Images = images.Embedded, LinkedImages = images.Linked });
    }

    /// <param name="scopeId">A notebook, section group, or section ID. Empty for all notebooks.</param>
    private string RunSearch(string query, string scopeId, int maxResults)
    {
        if (string.IsNullOrWhiteSpace(query))
        {
            throw new McpException("query is empty");
        }

        if (maxResults < 1)
        {
            throw new McpException("maxResults must be at least 1");
        }

        scopeId = scopeId.Trim();
        CheckScope(scopeId);
        var pages = TitleWords(query) is null ? null : AllPages(scopeId);
        var found = TextMatches(query, scopeId, canFail: pages is not null);
        var results = RankSearchResults(query, pages, found ?? []);

        // A section or group scope returns that node without its notebook
        if (results.Any(r => r.Notebook.Length == 0) && NotebookName(scopeId) is { } notebook)
        {
            results = [.. results.Select(r => r.Notebook.Length == 0 ? r with { Notebook = notebook } : r)];
        }

        return ToJson(new
        {
            Query = query, TitleSearch = pages is not null, TextSearch = found is not null, Total = results.Count, Results = results.Take(maxResults),
        });
    }

    /// <summary>Windows Search's matches. Null when it fails and <paramref name="canFail"/>, so title matches still come back.</summary>
    private IReadOnlyList<SearchResult>? TextMatches(string query, string scopeId, bool canFail)
    {
        try
        {
            return ParseSearchResults(oneNote.FindPages(query, scopeId));
        }
        catch (McpException) when (canFail)
        {
            return null;
        }
    }

    /// <summary>Every page in the scope, for title search. Null when OneNote can't list them.</summary>
    /// <remarks>
    /// - A notebook that isn't downloaded or is offline can fail the listing, but text search may still work.
    /// </remarks>
    private IReadOnlyList<SearchResult>? AllPages(string scopeId)
    {
        try
        {
            return ParseSearchResults(oneNote.GetHierarchy(scopeId, HierarchyScope.hsPages));
        }
        catch (McpException)
        {
            return null;
        }
    }

    /// <summary>Refuses a page ID or other ID that holds no pages, which would search nothing.</summary>
    /// <remarks>
    /// - An offline notebook can't answer, but its search may still work, so a failed check passes.
    /// </remarks>
    private void CheckScope(string scopeId)
    {
        if (scopeId.Length == 0)
        {
            return;
        }

        string xml;
        try
        {
            xml = oneNote.GetHierarchy(scopeId, HierarchyScope.hsSelf);
        }
        catch (McpException)
        {
            return;
        }

        if (XElement.Parse(xml).Name.LocalName is not ("Notebook" or "SectionGroup" or "Section"))
        {
            throw new McpException("scopeId must be a notebook, section group, or section");
        }
    }

    /// <summary>The notebook a section or section group sits in, or null when OneNote can't say.</summary>
    private string? NotebookName(string scopeId)
    {
        try
        {
            var notebook = XElement.Parse(oneNote.GetHierarchy("", HierarchyScope.hsSections)).Descendants()
                .FirstOrDefault(e => string.Equals((string?)e.Attribute("ID"), scopeId, StringComparison.OrdinalIgnoreCase) && e.Name != One + "Notebook")?
                .Ancestors(One + "Notebook").FirstOrDefault();
            return notebook is null ? null : DisplayName(notebook);
        }
        catch (McpException)
        {
            return null;
        }
    }

    private ImageContentBlock Image(string pageId, string callbackId, int maxSizeKb)
    {
        var (data, mime) = Images.FitToSize(oneNote.GetBinaryPageContent(pageId, callbackId), maxSizeKb);
        return ImageContentBlock.FromBytes(data, mime);
    }

    private static TextContentBlock Text(string text) => new() { Text = text };

    private static string ToJson(object value) => JsonSerializer.Serialize(value, Json);

    private static IEnumerable<SectionInfo> AllSections(IEnumerable<SectionInfo> sections, IEnumerable<SectionGroupInfo> groups) =>
        sections.Concat(groups.SelectMany(g => AllSections(g.Sections, g.SectionGroups)));

    private static IEnumerable<object> FlattenSections(IEnumerable<SectionInfo> sections, IEnumerable<SectionGroupInfo> groups, string? prefix) =>
        sections.Select(s => (object)new { s.Id, s.Name, Group = prefix, s.Path, PageCount = s.Pages.Count })
            .Concat(groups.SelectMany(g => FlattenSections(g.Sections, g.SectionGroups, prefix is null ? g.Name : $"{prefix}/{g.Name}")));

    private static object SectionTree(SectionInfo s) =>
        new { s.Id, s.Name, Pages = s.Pages.Select(p => new { p.Id, p.Name, p.Level }) };

    private static object GroupTree(SectionGroupInfo g) =>
        new { g.Id, g.Name, Sections = g.Sections.Select(SectionTree), SectionGroups = g.SectionGroups.Select(GroupTree) };
}
