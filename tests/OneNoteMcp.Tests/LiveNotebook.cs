using System.Globalization;
using System.Xml.Linq;
using Microsoft.Office.Interop.OneNote;

namespace OneNoteMcp.Tests;

/// <summary>
/// The live tests' notebook and its two sections, in the folder that <c>ONENOTE_LIVE_FOLDER</c> names.
/// </summary>
/// <remarks>
/// - OneNote opens the notebook and sections, or creates them on the first run
/// - Runs reuse the sections: one created and deleted in the same run comes back when OneDrive syncs
/// - Deletes pages more than an hour old, left by a run that didn't finish
/// </remarks>
public sealed class LiveNotebook
{
    public const string FolderVariable = "ONENOTE_LIVE_FOLDER";

    public const string NotebookName = "onenote-mcp live tests";

    public LiveNotebook()
    {
        if (!LiveFactAttribute.Enabled)
        {
            return;
        }

        var folder = Environment.GetEnvironmentVariable(FolderVariable)!.TrimEnd('/', '\\');
        if (!folder.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
        {
            throw new InvalidOperationException($"Set {FolderVariable} to a OneDrive or SharePoint folder URL, not \"{folder}\": the link tests need web links");
        }

        // OneNoteClient has no OpenHierarchy
        var app = new Application2Class();
        app.OpenHierarchy($"{folder}/{NotebookName}", "", out var notebookId, CreateFileType.cftNotebook);
        app.OpenHierarchy("Live tests.one", notebookId, out var sectionId, CreateFileType.cftSection);
        app.OpenHierarchy("Live move target.one", notebookId, out var otherSectionId, CreateFileType.cftSection);
        (NotebookId, SectionId, OtherSectionId) = (notebookId, sectionId, otherSectionId);
        var client = new OneNoteClient();
        DeleteLeftovers(client, sectionId);
        DeleteLeftovers(client, otherSectionId);
    }

    public string NotebookId { get; } = "";

    public string SectionId { get; } = "";

    public string OtherSectionId { get; } = "";

    /// <summary>Pages created more than an hour ago, so a run in progress keeps its own.</summary>
    private static void DeleteLeftovers(OneNoteClient client, string sectionId)
    {
        var xml = client.GetHierarchy(sectionId, HierarchyScope.hsPages);
        var cutoff = DateTime.UtcNow.AddHours(-1);
        var leftovers = XElement.Parse(xml).Elements(Hierarchy.One + "Page")
            .Where(p => DateTime.TryParse((string?)p.Attribute("dateTime"), CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal, out var created) && created < cutoff);
        foreach (var page in leftovers)
        {
            // One page that won't delete, such as one still syncing, mustn't fail every test
            try { client.DeleteHierarchy((string)page.Attribute("ID")!, permanently: true); } catch (ModelContextProtocol.McpException) { }
        }
    }
}
