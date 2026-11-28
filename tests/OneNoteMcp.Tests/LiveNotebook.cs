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

        var app = new Application2Class();
        var folder = Environment.GetEnvironmentVariable(FolderVariable)!.TrimEnd('/', '\\');
        app.OpenHierarchy($"{folder}/{NotebookName}", "", out var notebookId, CreateFileType.cftNotebook);
        app.OpenHierarchy("Live tests.one", notebookId, out var sectionId, CreateFileType.cftSection);
        app.OpenHierarchy("Live move target.one", notebookId, out var otherSectionId, CreateFileType.cftSection);
        (NotebookId, SectionId, OtherSectionId) = (notebookId, sectionId, otherSectionId);
        DeleteLeftovers(app, sectionId);
        DeleteLeftovers(app, otherSectionId);
    }

    public string NotebookId { get; } = "";

    public string SectionId { get; } = "";

    public string OtherSectionId { get; } = "";

    /// <summary>Pages created more than an hour ago, so a run in progress keeps its own.</summary>
    private static void DeleteLeftovers(Application2Class app, string sectionId)
    {
        app.GetHierarchy(sectionId, HierarchyScope.hsPages, out var xml);
        var cutoff = DateTime.UtcNow.AddHours(-1);
        var leftovers = XElement.Parse(xml).Elements(Hierarchy.One + "Page")
            .Where(p => DateTime.Parse((string)p.Attribute("dateTime")!, CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal) < cutoff);
        foreach (var page in leftovers)
        {
            app.DeleteHierarchy((string)page.Attribute("ID")!, DateTime.MinValue, true);
        }
    }
}
