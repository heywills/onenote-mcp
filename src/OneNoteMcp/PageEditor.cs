using System.Text.RegularExpressions;
using System.Xml.Linq;
using ModelContextProtocol;
using static OneNoteMcp.Hierarchy;

namespace OneNoteMcp;

/// <summary>The result of <see cref="PageEditor.Edit"/>.</summary>
/// <param name="Deleted">Each deleted outline or image, by its first line of text</param>
internal sealed record PageEdit(string Status, string PageId, string Title, bool TitleChanged, int Changed, int Added, IReadOnlyList<string> Deleted, int Unchanged, int Images, int LinkedImages);

/// <summary>
/// Applies the changes in a file <see cref="PageEditFile"/> wrote to its page, keeping the page's ID.
/// </summary>
/// <remarks>
/// - Only changed outlines are sent. OneNote replaces an outline's paragraphs with the ones sent, by its ID, and keeps its place.
/// - Before any change, every outline to change or delete must hash as it did when saved. The page's last-modified time can't catch API edits.
/// - The update goes first, so a refused update changes nothing. Deletes follow.
/// - A page's time can move with no content change, such as during a new page's first sync. So a stale-time refusal gets one retry, after the hashes check again.
/// </remarks>
internal sealed partial class PageEditor(IOneNoteClient oneNote)
{
    private const uint StaleTime = 0x80042010;

    /// <param name="loadImage">As for <see cref="HtmlToOneNote.AddToPage"/></param>
    public PageEdit Edit(string pageId, string text, Func<string, long, byte[]?>? loadImage)
    {
        try
        {
            return EditOnce(pageId, text, loadImage, lastTry: false) ?? EditOnce(pageId, text, loadImage, lastTry: true)!;
        }
        finally
        {
            // Once at the end: a sync between the update and the deletes could make the deletes stale. Also after a partial edit.
            oneNote.SyncHierarchy(pageId);
        }
    }

    /// <returns>Null when the update was refused for a stale time and <paramref name="lastTry"/> is false: nothing changed, so try again</returns>
    private PageEdit? EditOnce(string pageId, string text, Func<string, long, byte[]?>? loadImage, bool lastTry)
    {
        var file = PageEditFile.Parse(text);
        if (file.PageId != pageId)
        {
            throw new McpException($"The file is for page {file.PageId}, not {pageId}");
        }

        // Refuses a non-page or a page in Deleted Pages
        PageAppender.ReadPage(oneNote, pageId);
        var page = XElement.Parse(oneNote.GetPageContent(pageId));
        var current = PageEditFile.Objects(page).ToDictionary(e => (string)e.Attribute("objectID")!);
        var kept = file.Regions.Where(r => r.Id is not null).ToDictionary(r => r.Id!);
        // A lost marker more likely means a rewritten file than a delete
        if (file.Objects.Keys.FirstOrDefault(id => !kept.ContainsKey(id)) is { } lost)
        {
            throw new McpException($"The file has no marker for {(current.TryGetValue(lost, out var e) ? Name(e) : lost)}. Keep every marker: to delete an outline, remove its text and keep its marker.");
        }

        var changes = kept.Values.Where(r => r.Body.Length > 0 && PageEditFile.TextHash(r.Body) != r.Text).ToList();
        // By what's on the page, not the marker's kind
        if (changes.FirstOrDefault(r => current.TryGetValue(r.Id!, out var e) && e.Name == One + "Image") is { } image)
        {
            throw new McpException($"Can't change {Name(current[image.Id!])}: it sits on the page outside any outline. Leave its text as saved, or remove its text to delete the image.");
        }

        bool ImageMissing(string callbackId)
        {
            try
            {
                oneNote.GetBinaryPageContent(pageId, callbackId);
                return false;
            }
            catch (McpException)
            {
                return true;
            }
        }

        changes.ForEach(r => Check(r.Id!, file, current, r.Locked, ImageMissing, mustExist: true));
        // An outline saved with no text, such as ink or a stray empty outline, stays.
        // A delete is on purpose, so an image that can't be read now doesn't block it.
        var emptied = kept.Values.Where(r => r.Body.Length == 0 && r.Text != PageEditFile.TextHash("")).ToList();
        var deletes = emptied.Select(r => r.Id!).Where(id => Check(id, file, current, null, null, mustExist: false)).ToList();
        var title = NewTitle(file, page);

        var work = new XElement(page);
        var images = (Embedded: 0, Linked: 0);
        var outlines = changes.Select(r => Rebuild(work, r, file.Html, loadImage, current[r.Id!], ref images)).ToList();
        var added = Add(work, page, file, loadImage, ref images);
        var deleted = Apply(pageId, page, work, title, outlines, added, deletes.ToDictionary(id => id, id => Name(current[id])), file, lastTry);
        return deleted is null ? null : new PageEdit("edited", pageId, file.Title is not null && title is not null ? file.Title : PageMarkdown.Parts(page).Title, title is not null,
            outlines.Count, added, deleted, kept.Count - changes.Count - emptied.Count, images.Embedded, images.Linked);
    }

    /// <summary>Sends the update, guarded by the page's last-modified time, then the deletes.</summary>
    /// <param name="deletes">The outlines and images to delete, with their names</param>
    /// <param name="lastTry">Let a stale-time refusal of the update through, instead of returning null</param>
    /// <returns>The names of what it deleted, or null when the update was refused for a stale time</returns>
    /// <remarks>
    /// - The deletes reuse the read's time: API edits, such as the update, don't move it.
    /// - A stale-time refusal of a delete gets one retry: every delete still to do hashes again against a new read, which gives the new time.
    /// - A failed delete leaves the update in place, so the error says what was done.
    /// </remarks>
    private List<string>? Apply(string pageId, XElement page, XElement work, XElement? title, List<XElement> outlines, int added, Dictionary<string, string> deletes,
        PageEditFile.Parsed file, bool lastTry)
    {
        var lastModified = PageAppender.LastModified(page);
        if (title is not null || outlines.Count > 0 || added > 0)
        {
            var update = new XElement(One + "Page", page.Attribute("ID"),
                work.Elements(One + "TagDef"), work.Elements(One + "QuickStyleDef"), title, outlines, work.Elements(One + "Outline").Where(o => o.Attribute("objectID") is null));
            try
            {
                oneNote.UpdatePageContent(update.ToString(SaveOptions.DisableFormatting), lastModified);
            }
            catch (McpException e) when (!lastTry && IsStale(e))
            {
                return null;
            }
            // Other errors, such as a dropped connection, may come after OneNote applied it
            catch (McpException e) when (!PageAppender.IsRefusal(e))
            {
                throw new McpException($"The edit may have been applied, and nothing was deleted: {e.Message} Save the page again to check before another edit.", e);
            }
        }

        var deleted = new List<string>();
        var pending = deletes.ToList();
        HashSet<string>? gone = null;
        for (var i = 0; i < pending.Count; i++)
        {
            var (id, name) = pending[i];
            try
            {
                if (gone?.Contains(id) == true)
                {
                    continue; // deleted in OneNote since the save: not this edit's doing
                }

                try
                {
                    oneNote.DeletePageContent(pageId, id, lastModified);
                }
                catch (McpException e) when (gone is null && IsStale(e))
                {
                    (lastModified, gone) = Recheck(pageId, file, pending.Skip(i).Select(p => p.Key));
                    if (gone.Contains(id))
                    {
                        continue;
                    }

                    oneNote.DeletePageContent(pageId, id, lastModified);
                }
            }
            catch (McpException e)
            {
                var done = $"changed {outlines.Count}, added {added}, renamed {(title is null ? "no" : "yes")}, deleted {(deleted.Count == 0 ? "none" : string.Join("; ", deleted))}";
                throw new McpException($"Part of the edit was applied ({done}). Didn't delete {name} or anything after it: {e.Message} Save the page again before another edit.", e);
            }

            deleted.Add(name);
        }

        return deleted;
    }

    /// <summary>Reads the page again and checks that every delete still to do hashes as saved. Refuses one that changed.</summary>
    /// <returns>The page's new time, and the objects already gone</returns>
    private (DateTime Time, HashSet<string> Gone) Recheck(string pageId, PageEditFile.Parsed file, IEnumerable<string> ids)
    {
        var page = XElement.Parse(oneNote.GetPageContent(pageId));
        var current = PageEditFile.Objects(page).ToDictionary(o => (string)o.Attribute("objectID")!);
        return (PageAppender.LastModified(page), [.. ids.Where(id => !Check(id, file, current, null, null, mustExist: false))]);
    }

    private static bool IsStale(McpException e) => e.InnerException is { } inner && (uint)inner.HResult == StaleTime;

    /// <summary>Refuses to change or delete an outline that changed in OneNote since the save, or that can't change.</summary>
    /// <param name="locked">Why the file says it can't change</param>
    /// <param name="imageMissing">Whether OneNote can't return an image now. The file's word alone isn't trusted. Null to skip.</param>
    /// <returns>False when an outline to delete is already gone</returns>
    private static bool Check(string id, PageEditFile.Parsed file, Dictionary<string, XElement> current, string? locked, Func<string, bool>? imageMissing, bool mustExist)
    {
        if (!current.TryGetValue(id, out var e))
        {
            return mustExist ? throw new McpException("An outline you changed was deleted in OneNote since the file was saved. Save the page again and redo the edit.") : false;
        }

        if (PageEditFile.ContentHash(e) != file.Objects[id])
        {
            throw new McpException($"Can't change or delete {Name(e)}: it changed in OneNote since the file was saved. Save the page again and redo the edit.");
        }

        return (locked ?? PageEditFile.Locked(e, imageMissing)) is { } reason ? throw new McpException($"Can't change or delete {Name(e)}: {reason}.") : true;
    }

    /// <summary>The page's Title with the file's title, or null when it didn't change.</summary>
    private static XElement? NewTitle(PageEditFile.Parsed file, XElement page)
    {
        if (file.Title is null || PageEditFile.Hash(file.Title) == file.TitleHash)
        {
            return null;
        }

        if (PageEditFile.TitleHash(PageMarkdown.Parts(page).Title, file.Html) != file.TitleHash)
        {
            throw new McpException("The title changed in OneNote since the file was saved. Save the page again and redo the edit.");
        }

        var oe = page.Element(One + "Title")?.Element(One + "OE") is { } titleOe && titleOe.Attribute("objectID") is not null
            ? new XElement(titleOe)
            : throw new McpException("The page has no title line to rename. Change its first line instead.");
        oe.Elements(One + "T").Remove();
        oe.DescendantsAndSelf().Attributes("selected").Remove();
        oe.AddFirst(new XElement(One + "T", new XCData(System.Net.WebUtility.HtmlEncode(file.Title))));
        return new XElement(One + "Title", page.Element(One + "Title")!.Attributes(), oe);
    }

    /// <summary>The outline built from a region's text, with the ID of the one it replaces.</summary>
    private static XElement Rebuild(XElement work, PageEditFile.Region region, bool html, Func<string, long, byte[]?>? loadImage, XElement old, ref (int Embedded, int Linked) images)
    {
        var lost = $"Can't change {Name(old)}: an image on it couldn't be saved or can't be added again, so it would be lost. Leave the outline as saved.";
        // The text the save writes for an image it couldn't save or show, whatever the marker says
        var hasImages = old.Descendants(One + "Image").Any();
        if (hasImages && ImageProblem().IsMatch(region.Body))
        {
            throw new McpException(lost);
        }

        // Each saved image must load again, even one moved here from another outline.
        // One that doesn't, such as one put in a link or a type OneNote can't take, would be lost.
        var content = html ? region.Body : MarkdownToOneNote.ToHtml(region.Body);
        var saved = new AngleSharp.Html.Parser.HtmlParser().ParseDocument($"<body>{content}</body>").QuerySelectorAll("img")
            .Count(img => SavedImage().IsMatch(img.GetAttribute("src") ?? ""));
        var loaded = 0;
        byte[]? Load(string src, long maxBytes)
        {
            var data = loadImage?.Invoke(src, maxBytes);
            loaded += data is not null && SavedImage().IsMatch(src) && Images.ForOneNote(data) is not null ? 1 : 0;
            return data;
        }

        var made = Build(work, content, !html, html, Load, ref images);
        if (made.Count != 1)
        {
            throw new McpException(made.Count == 0
                ? $"The new text for {Name(old)} has nothing OneNote can show. To delete the outline, remove its text."
                : $"The new text for {Name(old)} makes {made.Count} outlines. Put each placed div under a marker of its own.");
        }

        if (loaded < saved)
        {
            throw new McpException(lost);
        }

        made[0].SetAttributeValue("objectID", region.Id);
        // Without them, OneNote keeps the outline where it is now, even if the user moved it since the save
        made[0].Elements().Where(e => e.Name == One + "Position" || e.Name == One + "Size").Remove();
        return made[0];
    }

    /// <summary>Adds the file's new content as outlines at the bottom of the page.</summary>
    /// <returns>How many outlines it added</returns>
    private static int Add(XElement work, XElement page, PageEditFile.Parsed file, Func<string, long, byte[]?>? loadImage, ref (int Embedded, int Linked) images)
    {
        var text = string.Join("\n\n", file.Regions.Where(r => r.Id is null && r.Body.Length > 0).Select(r => r.Body));
        if (text.Length == 0)
        {
            return 0;
        }

        var made = Build(work, file.Html ? text : MarkdownToOneNote.ToHtml(text), !file.Html, file.Html, loadImage, ref images);
        made.Where(o => o.Element(One + "Position") is null).ToList().ForEach(o => PageAppends.PlaceAtBottom(o, page));
        return made.Count;
    }

    /// <summary>Adds the outlines <paramref name="html"/> makes to <paramref name="work"/>, with the styles they need.</summary>
    /// <param name="keepPlaces">As for <see cref="HtmlToOneNote.AddToPage"/>: true for an HTML file</param>
    private static List<XElement> Build(XElement work, string html, bool fromMarkdown, bool keepPlaces, Func<string, long, byte[]?>? loadImage, ref (int Embedded, int Linked) images)
    {
        var before = work.Elements(One + "Outline").ToList();
        var (embedded, linked) = HtmlToOneNote.AddToPage(work, html, fromMarkdown, loadImage, keepPlaces);
        images = (images.Embedded + embedded, images.Linked + linked);
        return [.. work.Elements(One + "Outline").Except(before)];
    }

    /// <summary>An outline or image by its first line of text, for errors.</summary>
    private static string Name(XElement? e) =>
        e?.Name == One + "Image" ? "an image"
        : e?.Descendants(One + "T").Select(t => PageMarkdown.CleanText(t.Value).Trim()).FirstOrDefault(t => t.Length > 0) is { } line
            ? $"the outline starting \"{(line.Length > 60 ? $"{line[..60]}…" : line)}\""
            : "an outline with no text";

    /// <summary>The path of an image <see cref="PageEditFile"/> saved, such as <c>page_images/image-2.png</c>.</summary>
    [GeneratedRegex(@"_images/image-\d+\.\w+$")]
    private static partial Regex SavedImage();

    /// <summary>
    /// The text the save writes for an image it couldn't save, such as <c>[Image 2: OneNote hasn't downloaded…]</c>, anywhere but a link's text,
    /// or couldn't show: <c>[Image 2: unsupported type](…)</c> or <c>&gt;Image 2: unsupported type&lt;/a&gt;</c>.
    /// </summary>
    [GeneratedRegex(@"\[Image \d+: (?:[^\]\n\\]|\\.)*\](?!\()|\[Image \d+: unsupported type\]\(|>Image \d+: unsupported type</a>")]
    private static partial Regex ImageProblem();
}
