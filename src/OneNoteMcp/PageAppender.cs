using System.Xml.Linq;
using Microsoft.Office.Interop.OneNote;
using ModelContextProtocol;
using static OneNoteMcp.Hierarchy;

namespace OneNoteMcp;

/// <summary>The result of <see cref="PageAppender.Append"/>.</summary>
/// <param name="Placed">Where the content went: the end of the bottom outline, or a new outline below it</param>
public sealed record PageAppend(string Status, string PageId, string Title, string Placed, int Images, int LinkedImages);

/// <summary>
/// Adds content to the bottom of a page, keeping its ID and everything already on it.
/// </summary>
/// <remarks>
/// - Falls back to a new outline when OneNote refuses the joined outline. A refused update changes nothing.
/// </remarks>
public sealed class PageAppender(IOneNoteClient oneNote)
{
    /// <param name="loadImage">As for <see cref="HtmlToOneNote.AddToPage"/></param>
    public PageAppend Append(string pageId, string html, bool fromMarkdown, Func<string, long, byte[]?>? loadImage)
    {
        var self = XElement.Parse(oneNote.GetHierarchy(pageId, HierarchyScope.hsSelf));
        if (self.Name != One + "Page")
        {
            throw new McpException($"Not a page: {self.Name.LocalName}");
        }

        // OneNote's own error for this is "The page is read-only"
        if ((bool?)self.Attribute("isInRecycleBin") == true)
        {
            throw new McpException("The page is in Deleted Pages. Restore it in OneNote first.");
        }

        var page = XElement.Parse(oneNote.GetPageContent(pageId));
        var append = PageAppends.Build(page, html, join: true, fromMarkdown, loadImage);
        if (append.Joined && !TryUpdate(append.Update))
        {
            append = PageAppends.Build(page, html, join: false, fromMarkdown, loadImage);
        }

        if (!append.Joined)
        {
            oneNote.UpdatePageContent(append.Update.ToString(SaveOptions.DisableFormatting));
        }

        return new PageAppend("appended", pageId, (string?)self.Attribute("name") ?? "",
            append.Joined ? "end of the bottom outline" : "new outline at the bottom", append.Embedded, append.Linked);
    }

    private bool TryUpdate(XElement update)
    {
        try
        {
            oneNote.UpdatePageContent(update.ToString(SaveOptions.DisableFormatting));
            return true;
        }
        catch (McpException)
        {
            return false;
        }
    }
}
