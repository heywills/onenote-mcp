using Microsoft.Office.Interop.OneNote;
using ModelContextProtocol;

namespace OneNoteMcp.Tests;

/// <summary>
/// Stands in for OneNote. Each call runs a handler a test sets.
/// </summary>
/// <remarks>
/// - Reads and <c>CreateNewPage</c> fail the test until set, with an error the tools never swallow, so a forgotten handler can't pass as a OneNote failure.
/// - Updates and deletes succeed by default, and are recorded.
/// - To simulate a OneNote failure, a handler throws <see cref="McpException"/>.
/// </remarks>
internal sealed class FakeOneNote : IOneNoteClient
{
    public const string Ns = "http://schemas.microsoft.com/office/onenote/2013/onenote";

    public Func<string, HierarchyScope, string> Hierarchy { get; set; } = (_, _) => throw NotSet("GetHierarchy");

    public Func<string, string> PageContent { get; set; } = _ => throw NotSet("GetPageContent");

    public Func<string, string, byte[]> Image { get; set; } = (_, _) => throw NotSet("GetBinaryPageContent");

    public Func<string, string, string> Find { get; set; } = (_, _) => throw NotSet("FindPages");

    public Func<string, string> Hyperlink { get; set; } = _ => throw NotSet("GetHyperlink");

    public Func<string, string> NewPage { get; set; } = _ => throw NotSet("CreateNewPage");

    public Action<string> Update { get; set; } = _ => { };

    public Action<string, bool> Delete { get; set; } = (_, _) => { };

    /// <summary>Every UpdatePageContent call's XML, in order, including calls that <see cref="Update"/> fails</summary>
    public List<string> Updated { get; } = [];

    /// <summary>Every UpdatePageContent call's expected last-modified time, matching <see cref="Updated"/></summary>
    public List<DateTime> UpdateTimes { get; } = [];

    public Action<string> HierarchyUpdate { get; set; } = _ => { };

    /// <summary>Every UpdateHierarchy call's XML, in order</summary>
    public List<string> HierarchyUpdates { get; } = [];

    /// <summary>Every DeleteHierarchy call, in order</summary>
    public List<(string Id, bool Permanently)> Deleted { get; } = [];

    /// <summary>Every SyncHierarchy call's ID, in order</summary>
    public List<string> Synced { get; } = [];

    /// <summary>The SyncHierarchy calls that may start OneNote, in order</summary>
    public List<string> SyncedWithConnect { get; } = [];

    public bool SyncHierarchy(string objectId, bool connect = false)
    {
        Synced.Add(objectId);
        if (connect)
        {
            SyncedWithConnect.Add(objectId);
        }

        return true;
    }

    public string GetHierarchy(string startNodeId, HierarchyScope scope) => Hierarchy(startNodeId, scope);

    public string GetPageContent(string pageId) => PageContent(pageId);

    public byte[] GetBinaryPageContent(string pageId, string callbackId) => Image(pageId, callbackId);

    public string FindPages(string query, string startNodeId = "") => Find(query, startNodeId);

    public string GetHyperlink(string objectId) => Hyperlink(objectId);

    public Func<string, string> WebHyperlink { get; set; } = _ => throw NotSet("GetWebHyperlink");

    public string GetWebHyperlink(string objectId) => WebHyperlink(objectId);

    /// <summary>For tests that read a page but don't check its links.</summary>
    public void NoLinks() => (Hyperlink, WebHyperlink) = (_ => "", _ => "");

    public string CreateNewPage(string sectionId) => NewPage(sectionId);

    public void UpdatePageContent(string xml, DateTime expectedLastModified = default)
    {
        Updated.Add(xml);
        UpdateTimes.Add(expectedLastModified);
        Update(xml);
    }

    /// <summary>Every DeletePageContent call's object ID, in order</summary>
    public List<string> DeletedContent { get; } = [];

    public Action<string> ContentDelete { get; set; } = _ => { };

    public void DeletePageContent(string pageId, string objectId, DateTime expectedLastModified = default)
    {
        DeletedContent.Add(objectId);
        ContentDelete(objectId);
    }

    public void UpdateHierarchy(string xml)
    {
        HierarchyUpdates.Add(xml);
        HierarchyUpdate(xml);
    }

    public Func<string, string, CreateFileType, string> Open { get; set; } = (_, _, _) => throw NotSet("OpenHierarchy");

    /// <summary>Every OpenHierarchy call, in order</summary>
    public List<(string Path, string ParentId, CreateFileType Type)> Opened { get; } = [];

    public string OpenHierarchy(string path, string parentId, CreateFileType type)
    {
        Opened.Add((path, parentId, type));
        return Open(path, parentId, type);
    }

    /// <summary>Every CloseNotebook call, in order</summary>
    public List<string> Closed { get; } = [];

    public Action<string> Close { get; set; } = _ => { };

    public void CloseNotebook(string notebookId)
    {
        Closed.Add(notebookId);
        Close(notebookId);
    }

    public void DeleteHierarchy(string objectId, bool permanently = false)
    {
        Deleted.Add((objectId, permanently));
        Delete(objectId, permanently);
    }

    /// <summary>A page with a title and these OEs.</summary>
    public static string Page(string oes = "") => $"""
        <one:Page xmlns:one="{Ns}" ID="page" name="P">
          <one:Title><one:OE><one:T><![CDATA[P]]></one:T></one:OE></one:Title>
          <one:Outline><one:OEChildren>{oes}</one:OEChildren></one:Outline>
        </one:Page>
        """;

    private static InvalidOperationException NotSet(string call) => new($"{call} isn't set in this test");
}
