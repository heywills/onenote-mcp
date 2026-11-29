using System.Globalization;
using System.Xml.Linq;
using static OneNoteMcp.Hierarchy;

namespace OneNoteMcp;

/// <summary>
/// Builds the update XML that adds content to the bottom of a page.
/// </summary>
/// <remarks>
/// - The content joins the end of the bottom outline: the one that reaches furthest down, when nothing else on the page reaches lower.
/// - OneNote replaces an outline's paragraphs with the ones sent, so joining re-sends the whole outline as read. That's safe only for content seen to survive it, so anything else gets a new outline below instead.
/// - Placed outlines in the content, such as margin notes, flatten into it: their places come from another page.
/// </remarks>
internal static class PageAppends
{
    /// <summary>Outline content that survives a re-send, checked live: text, lists, tags, tables, and images with their OCR text.</summary>
    private static readonly HashSet<string> Resendable =
    [
        "Position", "Size", "Meta", "Indents", "Indent", "OEChildren", "OE", "T", "List", "Bullet", "Number", "Tag",
        "Table", "Columns", "Column", "Row", "Cell", "Image", "CallbackID", "OCRData", "OCRText", "OCRToken",
    ];

    /// <summary>Space between the bottom of the page's content and a new outline, in points</summary>
    private const double Gap = 20;

    /// <summary>A new outline's left edge, in points, when the page has no outline to line up with</summary>
    private const double DefaultX = 36;

    /// <summary>The update XML, and where the content went.</summary>
    /// <param name="Joined">True when the content joined the bottom outline, false for a new outline</param>
    public sealed record Append(XElement Update, bool Joined, int Embedded, int Linked);

    /// <summary>
    /// Adds <paramref name="html"/> to the bottom of <paramref name="page"/>, as read with its IDs.
    /// </summary>
    /// <param name="join">Try to join the bottom outline. False to always add a new outline.</param>
    /// <param name="loadImage">As for <see cref="HtmlToOneNote.AddToPage"/></param>
    public static Append Build(XElement page, string html, bool join, bool fromMarkdown = false, Func<string, long, byte[]?>? loadImage = null)
    {
        var work = new XElement(page);
        var placed = work.Elements().Where(e => e.Element(One + "Position") is not null).ToList();
        var outlines = work.Elements(One + "Outline").ToList();
        var (embedded, linked) = HtmlToOneNote.AddToPage(work, html, fromMarkdown, loadImage, keepPlaces: false);
        var added = work.Elements(One + "Outline").Except(outlines).SingleOrDefault()
            ?? throw new ModelContextProtocol.McpException("No content to append");

        var lowest = outlines.Select(Bottom).DefaultIfEmpty().Max();
        var bottom = outlines.LastOrDefault(o => Bottom(o) == lowest);
        var joined = join && bottom is not null && placed.All(e => Bottom(e) <= lowest) && CanJoin(bottom);
        if (joined)
        {
            bottom!.Element(One + "OEChildren")!.Add(added.Element(One + "OEChildren")!.Elements());
            // Re-sent as read, it would move the selection
            bottom.DescendantsAndSelf().Attributes("selected").Remove();
        }
        else if (placed.Count > 0)
        {
            PlaceBelow(added, placed, bottom);
        }

        var update = new XElement(One + "Page", page.Attribute("ID"),
            work.Elements(One + "TagDef"), work.Elements(One + "QuickStyleDef"),
            joined ? bottom : added);
        return new Append(update, joined, embedded, linked);
    }

    /// <summary>Whether everything in <paramref name="outline"/> survives a re-send.</summary>
    public static bool CanJoin(XElement outline) =>
        outline.Element(One + "OEChildren") is not null && Survives(outline);

    /// <summary>Whether everything in <paramref name="element"/> survives being sent again: no ink, attached files, audio, or video.</summary>
    public static bool Survives(XElement element) => element.Descendants().All(e => Resendable.Contains(e.Name.LocalName));

    /// <summary>Puts a new <paramref name="outline"/> under everything placed on <paramref name="page"/>. Leaves it to OneNote when nothing is placed.</summary>
    public static void PlaceAtBottom(XElement outline, XElement page)
    {
        var placed = page.Elements().Where(e => e.Element(One + "Position") is not null).ToList();
        if (placed.Count > 0)
        {
            var outlines = page.Elements(One + "Outline").ToList();
            var lowest = outlines.Select(Bottom).DefaultIfEmpty().Max();
            PlaceBelow(outline, placed, outlines.LastOrDefault(o => Bottom(o) == lowest));
        }
    }

    /// <summary>Puts <paramref name="outline"/> under everything <paramref name="placed"/>, lined up with <paramref name="bottom"/>, and on top.</summary>
    private static void PlaceBelow(XElement outline, List<XElement> placed, XElement? bottom)
    {
        var x = bottom?.Element(One + "Position") is { } position ? Number(position, "x") : DefaultX;
        var y = placed.Max(Bottom) + Gap;
        var z = placed.Max(e => Number(e.Element(One + "Position"), "z")) + 1;
        outline.AddFirst(new XElement(One + "Position", new XAttribute("x", Format(x)), new XAttribute("y", Format(y)), new XAttribute("z", (int)z)));
    }

    /// <summary>How far down the element reaches: its top plus its height, in points.</summary>
    private static double Bottom(XElement e) => Number(e.Element(One + "Position"), "y") + Number(e.Element(One + "Size"), "height");

    private static double Number(XElement? e, string name) =>
        double.TryParse((string?)e?.Attribute(name), NumberStyles.Float, CultureInfo.InvariantCulture, out var n) && double.IsFinite(n) ? n : 0;

    private static string Format(double n) => n.ToString("0.##", CultureInfo.InvariantCulture);
}
