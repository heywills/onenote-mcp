using System.Globalization;
using System.Text;

namespace OneNoteMcp;

/// <summary>
/// Stand-ins for fonts OneNote uses but a browser may not have: a common font scaled to the missing font's width and line height, so text wraps as in OneNote.
/// </summary>
/// <remarks>
/// - Browsers can't use Aptos: Office downloads it for its own apps only, and no public font service has it.
/// - Calibri, Segoe UI, and Lucida Console come with Windows, but not with macOS or Linux.
/// - Measured in Chrome against the real fonts, over a long page of text. Italics match their upright widths closely enough.
/// - Lucida Console has no bold, so a browser makes one, 3% wider than Courier New Bold.
/// </remarks>
internal static class FontFallbacks
{
    /// <param name="Font">The font OneNote names</param>
    /// <param name="Source">The font the stand-in scales</param>
    /// <param name="Ascent">The font's ascent, as a fraction of its size. OneNote's line height is ascent plus descent.</param>
    /// <param name="Descent">The font's descent, as a fraction of its size</param>
    /// <param name="Width">How much wider the source's text is, regular</param>
    /// <param name="BoldWidth">How much wider the source's text is, bold</param>
    /// <param name="Generic">The generic family, last in the stack</param>
    /// <param name="Before">A font to try before the stand-in, such as a metric-compatible copy</param>
    private sealed record Fallback(string Font, string Source, double Ascent, double Descent, double Width, double BoldWidth, string Generic = "sans-serif", string? Before = null);

    private static readonly Fallback[] Fallbacks =
    [
        new("Aptos", "Arial", 0.9390, 0.2817, 1.043, 1.064),
        new("Calibri", "Arial", 0.9521, 0.2686, 1.099, 1.155, Before: "Carlito"),
        new("Segoe UI", "Arial", 1.0791, 0.2510, 1.010, 1.017),
        new("Lucida Console", "Courier New", 0.7891, 0.2109, 0.996, 0.969, "monospace"),
    ];

    /// <summary>Local names of each source's faces: regular, italic, bold, bold italic. Windows names, then macOS's.</summary>
    private static readonly Dictionary<string, string[][]> Faces = new()
    {
        ["Arial"] =
        [
            ["Arial", "ArialMT"], ["Arial Italic", "Arial-ItalicMT"],
            ["Arial Bold", "Arial-BoldMT"], ["Arial Bold Italic", "Arial-BoldItalicMT"],
        ],
        ["Courier New"] =
        [
            ["Courier New", "CourierNewPSMT"], ["Courier New Italic", "CourierNewPS-ItalicMT"],
            ["Courier New Bold", "CourierNewPS-BoldMT"], ["Courier New Bold Italic", "CourierNewPS-BoldItalicMT"],
        ],
    };

    /// <summary>The font stack for <paramref name="font"/>, with its stand-in when it has one.</summary>
    public static string Stack(string font, string generic) =>
        Fallbacks.FirstOrDefault(f => f.Font.Equals(font, StringComparison.OrdinalIgnoreCase)) is { } f
            ? $"\"{font}\",{(f.Before is null ? "" : $"\"{f.Before}\",")}\"{f.Font} Fallback\",{f.Generic}"
            : $"\"{font}\",{generic}";

    // After the tables it reads, which initialize first
    private static readonly string CssText = BuildCss();

    /// <summary>
    /// - The <c>@font-face</c> rules for every stand-in.
    /// - A rule that gives text set to one of these fonts alone its stack, without changing the inline style the import reads.
    /// </summary>
    public static string Css() => CssText;

    private static string BuildCss()
    {
        var css = new StringBuilder();
        foreach (var f in Fallbacks)
        {
            var faces = Faces[f.Source];
            for (var i = 0; i < 4; i++)
            {
                var bold = i >= 2;
                var width = bold ? f.BoldWidth : f.Width;
                var src = string.Join(",", faces[i].Select(name => $"local(\"{name}\")"));
                css.Append($"@font-face{{font-family:\"{f.Font} Fallback\";font-weight:{(bold ? 700 : 400)};{(i % 2 == 1 ? "font-style:italic;" : "")}src:{src};")
                    .Append($"size-adjust:{Percent(1 / width)};ascent-override:{Percent(f.Ascent * width)};descent-override:{Percent(f.Descent * width)};line-gap-override:0%}}\n");
            }

            var n = f.Font;
            css.Append($"[style*=\"font-family:{n};\" i],[style$=\"font-family:{n}\" i],[style*=\"font-family:'{n}'\" i],[style*='font-family:\"{n}\"' i]")
                .Append($"{{font-family:{Stack(n, f.Generic)}!important}}\n");
        }

        return css.ToString();
    }

    private static string Percent(double fraction) => $"{(fraction * 100).ToString("0.##", CultureInfo.InvariantCulture)}%";
}
