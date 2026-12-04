using System.Globalization;
using System.Xml.Linq;
using Microsoft.Office.Interop.OneNote;
using ModelContextProtocol;
using static OneNoteMcp.Hierarchy;

namespace OneNoteMcp;

/// <summary>The result of <see cref="PageAppender.Append"/>.</summary>
/// <param name="Placed">Where the content went: the end of the bottom outline, or a new outline below it</param>
internal sealed record PageAppend(string Status, string PageId, string Title, string Placed, int Images, int LinkedImages);

/// <summary>
/// Adds content to the bottom of a page, keeping its ID and what's already on it.
/// </summary>
/// <remarks>
/// - Joining re-sends the bottom outline, so it passes the page's last-modified time: OneNote refuses it if the page changed since the read.
/// - When OneNote refuses the joined outline, which changes nothing, the content goes in a new outline.
/// </remarks>
internal sealed class PageAppender(IOneNoteClient oneNote)
{
    /// <summary>OneNote's codes for an update it refused: malformed or invalid XML, a missing page or object, an image it couldn't insert, a read-only section or page, or a page changed since the read.</summary>
    private static readonly HashSet<uint> Refusals = [0x80042000, 0x80042001, 0x80042005, 0x80042007, 0x8004200B, 0x8004200C, 0x8004200E, 0x80042010, 0x80042014];

    /// <summary>The refusals a new outline can get past: invalid XML, a missing object, or a page changed since the read. Read-only and missing pages would refuse it too.</summary>
    private static readonly HashSet<uint> JoinRefusals = [0x80042000, 0x80042001, 0x8004200E, 0x80042010, 0x80042014];

    /// <param name="loadImage">As for <see cref="HtmlToOneNote.AddToPage"/></param>
    public PageAppend Append(string pageId, string html, bool fromMarkdown, Func<string, long, byte[]?>? loadImage)
    {
        try
        {
            return AppendOnce(pageId, html, fromMarkdown, loadImage);
        }
        finally
        {
            oneNote.SyncHierarchy(pageId);
        }
    }

    private PageAppend AppendOnce(string pageId, string html, bool fromMarkdown, Func<string, long, byte[]?>? loadImage)
    {
        // Refuses a non-page or a page in Deleted Pages
        ReadPage(oneNote, pageId);
        var page = XElement.Parse(oneNote.GetPageContent(pageId));
        var lastModified = LastModified(page);
        // Without the time, a re-sent outline could overwrite an edit made since the read
        var append = PageAppends.Build(page, html, join: lastModified != default, fromMarkdown, loadImage);
        if (append.Joined && !TryJoin(append.Update, lastModified))
        {
            // The page may have changed, so place the new outline by what's there now
            append = PageAppends.Build(XElement.Parse(oneNote.GetPageContent(pageId)), html, join: false, fromMarkdown, loadImage);
        }

        if (!append.Joined)
        {
            oneNote.UpdatePageContent(append.Update.ToString(SaveOptions.DisableFormatting));
        }

        return new PageAppend("appended", pageId, PageMarkdown.Parts(page).Title,
            append.Joined ? "end of the bottom outline" : "new outline at the bottom", append.Embedded, append.Linked);
    }

    /// <summary>Whether OneNote refused an update, which then changed nothing.</summary>
    public static bool IsRefusal(McpException e) => e.InnerException is { } inner && Refusals.Contains((uint)inner.HResult);

    /// <summary>The page's hierarchy entry. Refuses a non-page, or a page in Deleted Pages.</summary>
    public static XElement ReadPage(IOneNoteClient oneNote, string pageId)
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

        return self;
    }

    /// <summary>Sends the joined outline. False when OneNote refused it.</summary>
    private bool TryJoin(XElement update, DateTime lastModified)
    {
        try
        {
            oneNote.UpdatePageContent(update.ToString(SaveOptions.DisableFormatting), lastModified);
            return true;
        }
        // Other errors, such as a dropped connection, may come after OneNote applied it
        catch (McpException e) when (e.InnerException is { } inner && JoinRefusals.Contains((uint)inner.HResult))
        {
            return false;
        }
    }

    /// <summary>The page's <c>lastModifiedTime</c> in UTC, or default when it has none.</summary>
    public static DateTime LastModified(XElement page) =>
        DateTime.TryParse((string?)page.Attribute("lastModifiedTime"), CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out var time)
            ? time : default;
}
