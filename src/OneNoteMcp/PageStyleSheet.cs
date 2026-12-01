using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using static OneNoteMcp.Hierarchy;

namespace OneNoteMcp;

/// <summary>
/// A <c>style</c> element that makes a browser lay out a page as OneNote does: the page's QuickStyleDefs, OneNote's spacing, and stand-ins for missing fonts.
/// </summary>
/// <remarks>
/// - Browser defaults make text larger and add space between paragraphs, so a placed outline grows taller than in OneNote and covers the one below.
/// - Spacing a paragraph sets is inline, so it overrides the zero margins here.
/// - The HTML import drops <c>style</c> elements.
/// - Font names and colors outside a safe set are dropped, since nothing encodes CSS inside <c>style</c>.
/// </remarks>
internal static partial class PageStyleSheet
{
    /// <summary>The element each QuickStyleDef name styles</summary>
    private static readonly Dictionary<string, string> Selectors = new()
    {
        ["p"] = "body", ["h1"] = "h1", ["h2"] = "h2", ["h3"] = "h3", ["h4"] = "h4", ["h5"] = "h5", ["h6"] = "h6",
        ["code"] = "pre", ["blockquote"] = "blockquote",
    };

    /// <summary>
    /// - Each indent level is 24pt, as in OneNote. A list's bullet hangs in its indent.
    /// - Long words, code lines, and URLs wrap inside the outline, not over the one beside it.
    /// - Cell text starts at the top, as in OneNote.
    /// </summary>
    private const string Fixed = """
        p,h1,h2,h3,h4,h5,h6,ul,ol,pre,table{margin-top:0;margin-bottom:0}
        blockquote{margin:0}
        ul,ol{padding-left:24pt}
        div.indent>ul,div.indent>ol{padding-left:0}
        body{overflow-wrap:break-word}
        pre{white-space:pre-wrap}
        td,th{vertical-align:top}
        """;

    public static string Build(XElement root)
    {
        // First, so a QuickStyleDef's own spacing wins
        var css = new StringBuilder("<style>\n").Append(FontFallbacks.Css()).Append(Fixed.Replace("\r\n", "\n")).Append('\n');
        // The first def wins when a name repeats
        var defs = root.Elements(One + "QuickStyleDef")
            .Where(d => Selectors.ContainsKey((string?)d.Attribute("name") ?? ""))
            .GroupBy(d => (string)d.Attribute("name")!)
            .ToDictionary(g => g.Key, g => g.First());
        if (!defs.ContainsKey("p"))
        {
            css.Append("body{font-family:sans-serif;font-size:11pt}\n");
        }

        foreach (var (name, def) in defs)
        {
            css.Append($"{Selectors[name]}{{{Font(name, def)}}}\n");
            if (Spacing(def) is { Length: > 0 } spacing)
            {
                // The body's font, but each paragraph's and list item's spacing
                css.Append($"{(name == "p" ? "p,li" : Selectors[name])}{{{spacing}}}\n");
            }
        }

        return css.Append("</style>").ToString();
    }

    private static string Font(string name, XElement def)
    {
        var declarations = new List<string>();
        // Without a font, the body takes a generic one, and the rest keep the body's
        if ((string?)def.Attribute("font") is { } font && FontName().IsMatch(font))
        {
            declarations.Add($"font-family:{FontFallbacks.Stack(font, name == "code" ? "monospace" : "sans-serif")}");
        }
        else if (name == "p")
        {
            declarations.Add("font-family:sans-serif");
        }
        if (Number(def.Attribute("fontSize")) is { } size and > 0)
        {
            declarations.Add($"font-size:{Points(size)}");
        }

        if ((string?)def.Attribute("fontColor") is { } color && Css.IsHexColor(color))
        {
            declarations.Add($"color:{color}");
        }

        // Headings are bold in a browser, but not always in OneNote
        var bold = (string?)def.Attribute("bold") == "true";
        if (bold || name[0] == 'h')
        {
            declarations.Add($"font-weight:{(bold ? "bold" : "normal")}");
        }

        if ((string?)def.Attribute("italic") == "true")
        {
            declarations.Add("font-style:italic");
        }

        return string.Join(";", declarations);
    }

    private static string Spacing(XElement def)
    {
        var declarations = new List<string>();
        if (Number(def.Attribute("spaceBefore")) is { } before and > 0)
        {
            declarations.Add($"margin-top:{Points(before)}");
        }

        if (Number(def.Attribute("spaceAfter")) is { } after and > 0)
        {
            declarations.Add($"margin-bottom:{Points(after)}");
        }

        return string.Join(";", declarations);
    }

    private static double? Number(XAttribute? a) =>
        double.TryParse((string?)a, NumberStyles.Float, CultureInfo.InvariantCulture, out var d) && double.IsFinite(d) ? d : null;

    private static string Points(double value) => $"{Math.Round(value, 2).ToString("0.##", CultureInfo.InvariantCulture)}pt";

    [GeneratedRegex(@"^[\p{L}\p{N} \-]+$")]
    private static partial Regex FontName();
}
