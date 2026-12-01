using System.Globalization;
using System.Net;
using System.Text;
using System.Xml.Linq;
using static OneNoteMcp.Hierarchy;

namespace OneNoteMcp;

/// <summary>
/// Converts OneNote page XML to an HTML document that keeps what Markdown can't: colors, highlights, fonts, alignment, spacing, indents, cell shading, and image sizes.
/// </summary>
/// <remarks>
/// - OneNote stores text as HTML, so inline formatting passes through as OneNote wrote it.
/// - Paragraph formatting comes from the OE: its style, alignment, and QuickStyleDef (headings, quote, code).
/// - onenote_create_page reads this HTML back, taking the title from <c>&lt;title&gt;</c>.
/// - A page with outlines side by side, such as margin notes beside the main text, writes each, and each image placed on the page, as a <c>div class="outline"</c> at its place.
/// - Ink isn't kept.
/// </remarks>
internal static class PageHtml
{
    /// <param name="imageHtml">The HTML for each image. Default: an <c>img</c> with its callback ID and no source.</param>
    public static (string Html, IReadOnlyList<ImageRef> Images) Convert(string xml, Func<ImageRef, string>? imageHtml = null)
    {
        var root = XElement.Parse(xml);
        var (title, styles) = PageMarkdown.Parts(root);
        var writer = new Writer(styles, imageHtml ?? (img => ImageTag(img, null)), PageTags.Definitions(root));
        // Outlines, then images outside them
        var elements = root.Descendants(One + "Outline").Concat(PageImages(root));
        var placed = KeepsPlaces(root);
        foreach (var e in placed ? elements : TopToBottom(elements))
        {
            Place(writer, e, placed, e.Name == One + "Image" ? () => writer.Image(e) : () =>
            {
                foreach (var children in e.Elements(One + "OEChildren"))
                {
                    writer.Blocks(children);
                }
            });
        }

        var html = $"""
            <!DOCTYPE html>
            <html>
            <head>
            <meta charset="utf-8">
            <title>{Encode(title)}</title>
            {PageStyleSheet.Build(root)}
            </head>
            <body>
            {writer}</body>
            </html>

            """;
        return (html.Replace("\r\n", "\n"), writer.Images);
    }

    /// <summary>Writes an outline or page-level image, in a <c>div class="outline"</c> at its place when <paramref name="placed"/>.</summary>
    /// <remarks>
    /// - Something with no place flows with the page, as it reads back into OneNote's default outline.
    /// </remarks>
    private static void Place(Writer writer, XElement element, bool placed, Action write)
    {
        var style = placed ? PlaceStyle(element) : null;
        if (style is not null)
        {
            writer.Raw($"<div class=\"outline\" style=\"{style}\">\n");
        }

        write();
        if (style is not null)
        {
            writer.Raw("</div>\n");
        }
    }

    /// <summary>An element's place on the page in points, its width, and its stacking order, as CSS. Null when OneNote gave no place.</summary>
    /// <remarks>
    /// - A width the user set is fixed: <c>width</c>.
    /// - Otherwise OneNote grows the outline to fit, up to the width it reports: <c>max-width</c>. Without it, the browser grows the outline to the window edge, over the outlines beside it.
    /// </remarks>
    internal static string? PlaceStyle(XElement element)
    {
        if (element.Element(One + "Position") is not { } position
            || ToDouble(position.Attribute("x")) is not { } x || ToDouble(position.Attribute("y")) is not { } y)
        {
            return null;
        }

        var width = element.Element(One + "Size") is { } size && ToDouble(size.Attribute("width")) is { } w
            ? $";{((string?)size.Attribute("isSetByUser") == "true" ? "width" : "max-width")}:{Points(w)}"
            : "";
        var z = int.TryParse((string?)position.Attribute("z"), out var index) ? $";z-index:{index}" : "";
        return $"position:absolute;left:{Points(x)};top:{Points(y)}{width}{z}";
    }

    /// <summary>Whether outlines with content, and page-level images, keep their places: unless they form one column, each below the last.</summary>
    /// <remarks>
    /// - A note beside its text, even one starting below short text, keeps its place.
    /// - Outlines in one column, often made by accident, flow top to bottom, and read back as one.
    /// - Several with one missing a place or size keep their places, as there's nothing to compare.
    /// </remarks>
    internal static bool KeepsPlaces(XElement root)
    {
        var boxes = root.Elements(One + "Outline").Where(HasContent).Concat(PageImages(root)).Select(Box).ToList();
        if (boxes.Count > 1 && boxes.Any(b => b is null))
        {
            return true;
        }

        for (var i = 0; i < boxes.Count; i++)
        {
            for (var j = i + 1; j < boxes.Count; j++)
            {
                var (a, b) = (boxes[i]!.Value, boxes[j]!.Value);
                var sameColumn = a.Left < b.Right && b.Left < a.Right;
                var sameRows = a.Top < b.Bottom && b.Top < a.Bottom;
                if (!sameColumn || sameRows)
                {
                    return true;
                }
            }
        }

        return false;
    }

    /// <summary>Images on the page outside any outline, with an ID to fetch them by.</summary>
    internal static IEnumerable<XElement> PageImages(XElement root) =>
        root.Descendants(One + "Image").Where(i => i.Ancestors(One + "Outline").FirstOrDefault() is null && CallbackId(i) is not null);

    /// <summary>Outlines and page-level images, top to bottom. Ones with no place come last, in page order.</summary>
    internal static IEnumerable<XElement> TopToBottom(IEnumerable<XElement> elements) =>
        elements.OrderBy(e => ToDouble(e.Element(One + "Position")?.Attribute("y")) ?? double.MaxValue);

    /// <summary>An element's edges on the page, or null when OneNote gave no place or size.</summary>
    private static (double Left, double Top, double Right, double Bottom)? Box(XElement element) =>
        element.Element(One + "Position") is { } p && element.Element(One + "Size") is { } s
        && ToDouble(p.Attribute("x")) is { } x && ToDouble(p.Attribute("y")) is { } y
        && ToDouble(s.Attribute("width")) is { } width && ToDouble(s.Attribute("height")) is { } height
            ? (x, y, x + width, y + height)
            : null;

    /// <summary>Whether an outline holds text, a tag, an image, a table, or a file. A click on the canvas can leave an empty one behind.</summary>
    internal static bool HasContent(XElement outline) =>
        outline.Descendants().Any(e => e.Name.LocalName is "Image" or "Table" or "InsertedFile" or "MediaFile" or "Tag")
        || outline.Descendants(One + "T").Any(t => !string.IsNullOrWhiteSpace(PageMarkdown.CleanText(t.Value)));

    /// <summary>The ID the image tools fetch an image by, or null when OneNote gave none.</summary>
    internal static string? CallbackId(XElement img) =>
        (string?)img.Element(One + "CallbackID")?.Attribute("callbackID") ?? (string?)img.Attribute("callbackID");

    // Rounded first, so a tiny negative value writes 0, not -0
    private static string Points(double value) =>
        $"{(Math.Round(value, 2, MidpointRounding.AwayFromZero) + 0.0).ToString("0.##", CultureInfo.InvariantCulture)}pt";

    private static double? ToDouble(XAttribute? a) =>
        double.TryParse((string?)a, NumberStyles.Float, CultureInfo.InvariantCulture, out var d) ? d : null;

    /// <summary>An <c>img</c> for a saved image, or with its callback ID when <paramref name="src"/> is null.</summary>
    /// <remarks>
    /// - The size is in points, as OneNote stores it, so the page reads back at the same size.
    /// </remarks>
    public static string ImageTag(ImageRef img, string? src)
    {
        var source = src is null ? $" data-callback-id=\"{Encode(img.CallbackId)}\"" : $" src=\"{Encode(src)}\"";
        var size = img is { Width: { } w, Height: { } h }
            ? $" style=\"width:{w.ToString("0.##", CultureInfo.InvariantCulture)}pt;height:{h.ToString("0.##", CultureInfo.InvariantCulture)}pt\""
            : "";
        return $"<img{source} alt=\"Image {img.Index}\"{size}>";
    }

    /// <summary>An <c>img</c> for an image saved as <c>image-N.extension</c> in <paramref name="folder"/>, or a link for a type browsers can't show.</summary>
    public static string ImageLink(ImageRef img, string folder, string extension)
    {
        var src = $"{Uri.EscapeDataString(folder)}/image-{img.Index}.{extension}";
        return extension == "bin" ? $"<a href=\"{Encode(src)}\">Image {img.Index}: unsupported type</a>" : ImageTag(img, src);
    }

    /// <summary>Text for an image that couldn't be saved, with the reason and the image's text.</summary>
    public static string ImageProblem(int index, string reason, string? text = null) =>
        Encode($"[Image {index}: {PageMarkdown.ProblemText(reason, text)}]");

    private static string Encode(string text) => WebUtility.HtmlEncode(text);

    /// <param name="tagDefinitions">The page's tags by index</param>
    private sealed class Writer(
        Dictionary<string, (string Name, bool Italic)> styles, Func<ImageRef, string> imageHtml, Dictionary<string, Tag> tagDefinitions)
    {
        /// <summary>The OE's tags as a checkbox or label, before its text.</summary>
        private string TagHtml(XElement oe) => PageTags.Html(PageTags.Of(oe, tagDefinitions));

        private readonly StringBuilder _html = new();

        public List<ImageRef> Images { get; } = [];

        /// <summary>Writes an OEChildren's OEs, grouping runs of list items, quotes, and code lines.</summary>
        public void Blocks(XElement oeChildren)
        {
            var oes = oeChildren.Elements(One + "OE").ToList();
            for (var i = 0; i < oes.Count;)
            {
                var kind = Kind(oes[i]);
                var end = i + 1;
                // A code line with content under it ends the code block, which then shows that content
                while (kind is not null && end < oes.Count && Kind(oes[end]) == kind && !(kind == "pre" && HasContent(oes[end - 1])))
                {
                    end++;
                }

                Group(kind, oes.GetRange(i, end - i));
                i = end;
            }
        }

        /// <summary>The element a run of OEs shares: <c>ul</c>, <c>ol</c>, <c>blockquote</c>, or <c>pre</c>. Null for a plain paragraph or heading.</summary>
        private string? Kind(XElement oe) =>
            oe.Element(One + "List") is { } list ? (list.Element(One + "Number") is null ? "ul" : "ol")
            : StyleName(oe) switch
            {
                "blockquote" => "blockquote",
                "code" => "pre",
                _ => null,
            };

        private static bool HasContent(XElement oe) =>
            oe.Elements().Any(c => c.Name.LocalName is "Image" or "Table" or "InsertedFile" or "OEChildren");

        private string StyleName(XElement oe) =>
            styles.TryGetValue((string?)oe.Attribute("quickStyleIndex") ?? "", out var s) ? s.Name : "";

        private void Group(string? kind, List<XElement> oes)
        {
            switch (kind)
            {
                case "ul" or "ol":
                    _html.Append(kind == "ol" && Start(oes[0]) is { } start and not 1 ? $"<ol start=\"{start}\">\n" : $"<{kind}>\n");
                    foreach (var oe in oes)
                    {
                        _html.Append($"<li{Style(oe)}>{TagHtml(oe)}{Text(oe)}");
                        Content(oe, indent: false);
                        _html.Append("</li>\n");
                    }

                    _html.Append($"</{kind}>\n");
                    break;
                case "blockquote":
                    _html.Append("<blockquote>\n");
                    oes.ForEach(Paragraph);
                    _html.Append("</blockquote>\n");
                    break;
                case "pre":
                    // A line that holds only an image, table, or file isn't a code line
                    var lines = oes.Where(oe => oe.Element(One + "T") is not null || !oe.Elements().Any(c => c.Name.LocalName is "Image" or "Table" or "InsertedFile"))
                        .Select(oe => Encode(PageMarkdown.CleanText(string.Concat(oe.Elements(One + "T").Select(t => t.Value)))))
                        .ToList();
                    if (lines.Count > 0)
                    {
                        // The parser drops the first newline after <pre>, so this one keeps a leading blank line
                        // Space before the first line, and after the last
                        var spacing = Spacing(oes[0], bottom: false).Concat(Spacing(oes[^1], top: false));
                        _html.Append($"<pre{StyleAttribute(spacing)}>\n{string.Join("\n", lines)}</pre>\n");
                    }

                    Content(oes[^1], indent: true);
                    break;
                default:
                    oes.ForEach(Paragraph);
                    break;
            }
        }

        private static int? Start(XElement oe) =>
            (string?)oe.Element(One + "List")?.Element(One + "Number")?.Attribute("text") is { } text
            && int.TryParse(new string([.. text.TakeWhile(char.IsDigit)]), out var n) ? n : null;

        /// <summary>A paragraph or heading, then its image, table, or file, then its indented children.</summary>
        private void Paragraph(XElement oe)
        {
            if (oe.Element(One + "T") is not null)
            {
                var tag = StyleName(oe) is { Length: 2 } name && name[0] == 'h' && char.IsDigit(name[1]) ? name : "p";
                // A browser shows an empty <p> with no height
                var text = Text(oe) is var t && tag == "p" && string.IsNullOrWhiteSpace(t) ? "<br>" : t;
                _html.Append($"<{tag}{Style(oe)}>{TagHtml(oe)}{text}</{tag}>\n");
            }

            Content(oe, indent: true);
        }

        private static string Text(XElement oe) => SafeHtml.Inline(string.Concat(oe.Elements(One + "T").Select(t => t.Value)));

        /// <summary>The OE's font, color, alignment, and spacing, as a <c>style</c> attribute.</summary>
        private static string Style(XElement oe)
        {
            var style = (string?)oe.Attribute("style");
            var declarations = new List<string>();
            if (Css.Paragraph(style) is { Length: > 0 } css)
            {
                declarations.Add(css);
            }

            // OneNote often copies the alignment into the style
            var alignment = (Css.Value(style, "text-align") ?? (string?)oe.Attribute("alignment"))?.ToLowerInvariant();
            if (alignment is "center" or "right")
            {
                declarations.Add($"text-align:{alignment}");
            }

            declarations.AddRange(Spacing(oe));
            return StyleAttribute(declarations);
        }

        /// <summary>The OE's spacing, as <c>margin-top</c> and <c>margin-bottom</c> in points.</summary>
        /// <param name="top">Write <c>margin-top</c></param>
        /// <param name="bottom">Write <c>margin-bottom</c></param>
        private static IEnumerable<string> Spacing(XElement? oe, bool top = true, bool bottom = true)
        {
            foreach (var (attribute, property, wanted) in new[] { ("spaceBefore", "margin-top", top), ("spaceAfter", "margin-bottom", bottom) })
            {
                if (wanted && ToDouble(oe?.Attribute(attribute)) is double points and > 0)
                {
                    yield return $"{property}:{Points(points)}";
                }
            }
        }

        private static string StyleAttribute(IEnumerable<string> declarations) =>
            declarations.ToList() is { Count: > 0 } list ? $" style=\"{Encode(string.Join(";", list))}\"" : "";

        /// <param name="indent">Wrap child OEs in an indent, as OneNote shows them. List items nest them instead.</param>
        /// <remarks>
        /// - An image or table that is a paragraph's only content takes the paragraph's spacing. A list item's <c>li</c> already has it.
        /// </remarks>
        private void Content(XElement oe, bool indent)
        {
            var owner = indent && oe.Element(One + "T") is null ? oe : null;
            foreach (var child in oe.Elements())
            {
                switch (child.Name.LocalName)
                {
                    case "Image":
                        Image(child, owner);
                        break;
                    case "Table":
                        Table(child, owner);
                        break;
                    case "InsertedFile":
                        _html.Append($"<p>[Attached: {Encode((string?)child.Attribute("preferredName") ?? "file")}]</p>\n");
                        break;
                    case "OEChildren" when indent:
                        _html.Append("<div class=\"indent\" style=\"margin-left:24pt\">\n");
                        Blocks(child);
                        _html.Append("</div>\n");
                        break;
                    case "OEChildren":
                        Blocks(child);
                        break;
                }
            }
        }

        /// <param name="owner">The OE whose spacing the image takes, or null</param>
        public void Image(XElement img, XElement? owner = null)
        {
            var id = CallbackId(img);
            if (id is null)
            {
                return;
            }

            // An image shown again reuses its number
            var reference = Images.FirstOrDefault(i => i.CallbackId == id);
            if (reference is null)
            {
                var size = img.Element(One + "Size");
                reference = new ImageRef(id, Images.Count + 1, ToDouble(size?.Attribute("width")), ToDouble(size?.Attribute("height")), PageMarkdown.ImageText(img));
                Images.Add(reference);
            }

            _html.Append($"<p{StyleAttribute(Spacing(owner))}>{imageHtml(reference)}</p>\n");
        }

        /// <remarks>
        /// - The header row is <c>th</c> only when OneNote marks it as one.
        /// - Cell shading becomes the cell's background color.
        /// </remarks>
        /// <param name="owner">The OE whose spacing the table takes, or null</param>
        private void Table(XElement table, XElement? owner)
        {
            var header = (string?)table.Attribute("hasHeaderRow") == "true";
            _html.Append($"<table{StyleAttribute(Spacing(owner))}>\n");
            foreach (var (row, r) in table.Elements(One + "Row").Select((row, r) => (row, r)))
            {
                _html.Append("<tr>");
                foreach (var cell in row.Elements(One + "Cell"))
                {
                    var tag = header && r == 0 ? "th" : "td";
                    var shading = (string?)cell.Attribute("shadingColor") is { } color && Css.IsHexColor(color) ?$" style=\"background-color:{Encode(color)}\"" : "";
                    _html.Append($"<{tag}{shading}>\n");
                    foreach (var children in cell.Elements(One + "OEChildren"))
                    {
                        Blocks(children);
                    }

                    _html.Append($"</{tag}>");
                }

                _html.Append("</tr>\n");
            }

            _html.Append("</table>\n");
        }

        /// <summary>Writes markup as is, such as an outline's <c>div</c>.</summary>
        public void Raw(string html) => _html.Append(html);

        public override string ToString() => _html.ToString();
    }
}
