using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using ModelContextProtocol;
using static OneNoteMcp.Hierarchy;

namespace OneNoteMcp;

/// <summary>
/// Writes and reads the file <c>onenote_edit_page</c> takes: the page as Markdown or HTML, with a marker before each outline.
/// </summary>
/// <remarks>
/// - The <c>onenote-edit</c> marker after the title holds the page ID, the format, and a hash of each outline and page-level image as read.
/// - Each outline's marker holds its ID and a hash of its text in the file, so an unchanged outline is left alone.
/// - Each outline is written on its own, so its text doesn't depend on the outlines around it.
/// </remarks>
internal static partial class PageEditFile
{
    /// <summary>Text under a marker in the file.</summary>
    /// <param name="Id">The outline's or image's ID. Null for new content.</param>
    /// <param name="Text">The hash of the text as written</param>
    /// <param name="Locked">Why the outline can't change, such as an image that couldn't be saved</param>
    public sealed record Region(string? Id, string? Text, string? Locked, string Body);

    /// <param name="Title">The title in the file. Null when it has none.</param>
    /// <param name="Objects">The hash of each outline and page-level image as read, by ID</param>
    public sealed record Parsed(string PageId, bool Html, string? Title, string TitleHash, IReadOnlyDictionary<string, string> Objects, IReadOnlyList<Region> Regions);

    /// <summary>The page as Markdown or HTML with its markers, and its images numbered across the page.</summary>
    /// <param name="imageMarkup">As for <see cref="PageMarkdown.Convert"/> and <see cref="PageHtml.Convert"/>, numbering images across the page</param>
    /// <param name="imageMissing">Whether an image, by callback ID, couldn't be saved. Its outline then can't change.</param>
    public static (string Content, IReadOnlyList<ImageRef> Images) Write(string xml, bool html, Func<ImageRef, string>? imageMarkup = null, Func<string, bool>? imageMissing = null)
    {
        var root = XElement.Parse(xml);
        var title = PageMarkdown.Parts(root).Title;
        var images = new List<ImageRef>();
        string Markup(ImageRef local)
        {
            var image = images.Find(i => i.CallbackId == local.CallbackId);
            if (image is null)
            {
                image = local with { Index = images.Count + 1 };
                images.Add(image);
            }

            return imageMarkup?.Invoke(image) ?? (html ? PageHtml.ImageTag(image, null) : $"[Image {image.Index}]");
        }

        var objects = Objects(root).ToList();
        // As PageHtml places them: only when several outlines have content
        var placed = html && root.Elements(One + "Outline").Count(o => PageHtml.HasContent(o, null)) > 1;
        var body = new StringBuilder();
        foreach (var e in objects)
        {
            var text = Normalize(Body(root, e, html, placed, Markup));
            var locked = Locked(e, imageMissing);
            var kind = e.Name == One + "Image" ? "image" : "outline";
            body.Append($"\n<!-- onenote-{kind} id=\"{e.Attribute("objectID")!.Value}\" text=\"{TextHash(text)}\"{(locked is null ? "" : $" locked=\"{locked}\"")} -->\n{text}\n");
        }

        var format = html ? "html" : "markdown";
        var marker = $"<!-- onenote-edit page=\"{(string?)root.Attribute("ID")}\" format=\"{format}\" title=\"{TitleHash(title, html)}\"\n"
            + string.Concat(objects.Select(e => $"{e.Attribute("objectID")!.Value} {ContentHash(e)}\n")) + "-->\n";
        var content = html
            ? $"<!DOCTYPE html>\n<html>\n<head>\n<meta charset=\"utf-8\">\n<title>{System.Net.WebUtility.HtmlEncode(title)}</title>\n</head>\n<body>\n{marker}{body}</body>\n</html>\n"
            : $"{PageMarkdown.TitleLine(title)}\n\n{marker}{body}";
        return (content, images);
    }

    /// <summary>The outlines and page-level images, with their IDs, in page order.</summary>
    public static IEnumerable<XElement> Objects(XElement page) =>
        page.Elements().Where(e => (e.Name == One + "Outline" || e.Name == One + "Image") && e.Attribute("objectID") is not null);

    /// <summary>One outline or image as Markdown or HTML, converted on a page of its own.</summary>
    /// <remarks>
    /// - The empty Title keeps the converters from dropping a first line that repeats the page name.
    /// - In HTML, a placed outline keeps its <c>div class="outline"</c>, so it reads back to the same place.
    /// </remarks>
    private static string Body(XElement root, XElement e, bool html, bool placed, Func<ImageRef, string> markup)
    {
        const string name = "onenote-edit-outline";
        var page = new XElement(root.Name, new XAttribute("name", name),
            root.Elements(One + "TagDef"), root.Elements(One + "QuickStyleDef"), new XElement(One + "Title"), new XElement(e)).ToString();
        if (!html)
        {
            var markdown = PageMarkdown.Convert(page, markup).Markdown;
            var titleLine = PageMarkdown.TitleLine(name);
            return markdown.StartsWith(titleLine, StringComparison.Ordinal) ? markdown[titleLine.Length..] : markdown;
        }

        var document = PageHtml.Convert(page, markup).Html;
        var start = document.IndexOf("<body>\n", StringComparison.Ordinal) + "<body>\n".Length;
        var text = document[start..document.LastIndexOf("</body>", StringComparison.Ordinal)].Trim('\n');
        return placed && PageHtml.PlaceStyle(e) is { } style ? $"<div class=\"outline\" style=\"{style}\">\n{text}\n</div>" : text;
    }

    /// <summary>Why an outline or image can't change, or null when it can.</summary>
    public static string? Locked(XElement e, Func<string, bool>? imageMissing = null) =>
        !PageAppends.Survives(e) ? "it holds ink, an attached file, audio, or video"
        : e.DescendantsAndSelf(One + "Image").Any(i => PageHtml.CallbackId(i) is { } id && imageMissing?.Invoke(id) == true) ? "an image on it couldn't be saved"
        : null;

    /// <summary>A short hash of the text.</summary>
    public static string Hash(string text) => Convert.ToHexStringLower(SHA256.HashData(Encoding.UTF8.GetBytes(text)))[..16];

    /// <summary>A hash of a region's text, ignoring spaces at line ends, which editors often strip.</summary>
    /// <remarks>
    /// - So a change to line-end spaces alone, such as a Markdown hard break, isn't applied.
    /// </remarks>
    public static string TextHash(string text) => Hash(string.Join('\n', text.Split('\n').Select(line => line.TrimEnd())));

    /// <summary>A hash of an outline's or image's content as OneNote holds it: not its place, size, selection, or times.</summary>
    /// <remarks>
    /// - Not an image's recognized text either, which OneNote can add after the save. The file shows saved images without it.
    /// - Not <c>lastModifiedTime</c>: OneNote moves it on an image's paragraph and outline soon after a page is created, with no content change.
    /// </remarks>
    public static string ContentHash(XElement e)
    {
        var copy = new XElement(e);
        copy.Elements().Where(c => c.Name == One + "Position" || c.Name == One + "Size").Remove();
        copy.Descendants(One + "OCRData").Remove();
        copy.DescendantsAndSelf().Attributes().Where(a => a.Name.LocalName is "selected" or "lastModifiedTime").Remove();
        return Hash(copy.ToString(SaveOptions.DisableFormatting));
    }

    /// <summary>A hash of the title as the file reads it back, so a title that's escaped in the file isn't seen as changed.</summary>
    public static string TitleHash(string title, bool html) =>
        Hash(ReadTitle(html ? $"<title>{System.Net.WebUtility.HtmlEncode(title)}</title>" : PageMarkdown.TitleLine(title), html) ?? "");

    private static string? ReadTitle(string head, bool html) => html ? HtmlToOneNote.Title(head) : MarkdownToOneNote.SplitTitle(head).Title;

    /// <summary>Line ends as <c>\n</c>, without blank lines or trailing spaces around the text.</summary>
    private static string Normalize(string text) => text.Replace("\r\n", "\n").Trim('\n').TrimEnd();

    /// <summary>Reads a file <see cref="Write"/> wrote, with the agent's changes.</summary>
    /// <remarks>
    /// - Refuses a file without the <c>onenote-edit</c> marker, or with a marker for an ID that wasn't listed or appears twice.
    /// </remarks>
    public static Parsed Parse(string text)
    {
        text = text.Replace("\r\n", "\n");
        var page = PageMarker().Match(text);
        if (!page.Success)
        {
            throw new McpException("The file has no onenote-edit marker. Save the page with onenote_get_page and edit=true, and keep the marker.");
        }

        var html = page.Groups["format"].Value == "html";
        var objects = new Dictionary<string, string>();
        foreach (var line in page.Groups["objects"].Value.Split('\n', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            var parts = line.Split(' ');
            objects[parts[0]] = parts.Length > 1 ? parts[1] : "";
        }

        var body = text[(page.Index + page.Length)..];
        if (html && body.LastIndexOf("</body>", StringComparison.OrdinalIgnoreCase) is var end and >= 0)
        {
            body = body[..end];
        }

        var regions = Regions(body);
        var ids = regions.Where(r => r.Id is not null).Select(r => r.Id!).ToList();
        if (ids.FirstOrDefault(id => !objects.ContainsKey(id)) is { } unknown)
        {
            throw new McpException($"The file has a marker for {unknown}, which wasn't on the page when it was saved");
        }

        if (ids.GroupBy(id => id).FirstOrDefault(g => g.Count() > 1) is { } repeated)
        {
            throw new McpException($"The file has more than one marker for {repeated.Key}");
        }

        return new Parsed(page.Groups["page"].Value, html, ReadTitle(text[..page.Index], html), page.Groups["title"].Value, objects, regions);
    }

    /// <summary>The text under each marker. Text before the first marker, or under one with no ID, is new content.</summary>
    private static List<Region> Regions(string body)
    {
        var markers = RegionMarker().Matches(body);
        var regions = new List<Region> { new(null, null, null, Normalize(markers.Count > 0 ? body[..markers[0].Index] : body)) };
        for (var i = 0; i < markers.Count; i++)
        {
            var m = markers[i];
            var start = m.Index + m.Length;
            var text = Normalize(body[start..(i + 1 < markers.Count ? markers[i + 1].Index : body.Length)]);
            var id = m.Groups["id"].Success && m.Groups["id"].Value.Length > 0 ? m.Groups["id"].Value : null;
            // Without the hash, an outline the agent didn't touch would read as changed
            if (id is not null && m.Groups["text"].Value.Length == 0)
            {
                throw new McpException($"The marker for {id} has no text hash. Save the page again and redo the edit, keeping every marker as saved.");
            }

            regions.Add(new Region(id, m.Groups["text"].Value, m.Groups["locked"].Success ? m.Groups["locked"].Value : null, text));
        }

        return regions;
    }

    [GeneratedRegex("""<!-- onenote-edit page="(?<page>[^"]*)" format="(?<format>[a-z]*)" title="(?<title>[0-9a-f]*)"\n(?<objects>[^>]*?)-->\n?""")]
    private static partial Regex PageMarker();

    [GeneratedRegex("""^[ \t]*<!-- onenote-(?<kind>outline|image)(?: id="(?<id>[^"]*)")?(?: text="(?<text>[0-9a-f]*)")?(?: locked="(?<locked>[^"]*)")? -->[ \t]*$""", RegexOptions.Multiline)]
    private static partial Regex RegionMarker();
}
