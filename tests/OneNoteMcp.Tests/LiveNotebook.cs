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
/// - Deletes Recycle Bin sections last changed more than an hour ago, left by the section tests
/// - Holds the tests' one <see cref="OneNoteClient"/>, released after the run so OneNote can exit
/// </remarks>
public sealed class LiveNotebook : IDisposable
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

        var client = Client;
        var notebookId = client.OpenHierarchy($"{folder}/{NotebookName}", "", CreateFileType.cftNotebook);
        var sectionId = client.OpenHierarchy("Live tests.one", notebookId, CreateFileType.cftSection);
        var otherSectionId = client.OpenHierarchy("Live move target.one", notebookId, CreateFileType.cftSection);
        (NotebookId, SectionId, OtherSectionId) = (notebookId, sectionId, otherSectionId);
        DeleteLeftovers(client, sectionId);
        DeleteLeftovers(client, otherSectionId);
        DeleteBinnedSections(client, notebookId);
    }

    public string NotebookId { get; } = "";

    public string SectionId { get; } = "";

    public string OtherSectionId { get; } = "";

    internal OneNoteClient Client { get; } = new();

    public void Dispose() => Client.Dispose();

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

    /// <summary>Recycle Bin sections last changed more than an hour ago, so a run in progress keeps its own. Deleting one there deletes it for good.</summary>
    private static void DeleteBinnedSections(OneNoteClient client, string notebookId)
    {
        var cutoff = DateTime.UtcNow.AddHours(-1);
        var binned = XElement.Parse(client.GetHierarchy(notebookId, HierarchyScope.hsSections)).Descendants(Hierarchy.One + "Section")
            .Where(s => (string?)s.Attribute("isInRecycleBin") == "true" && (string?)s.Attribute("isDeletedPages") != "true")
            .Where(s => DateTime.TryParse((string?)s.Attribute("lastModifiedTime"), CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal, out var modified) && modified < cutoff);
        foreach (var section in binned)
        {
            try { client.DeleteHierarchy((string)section.Attribute("ID")!); } catch (ModelContextProtocol.McpException) { }
        }
    }
}
