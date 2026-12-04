using Microsoft.Office.Interop.OneNote;

namespace OneNoteMcp;

/// <summary>
/// The OneNote calls the tools make, so tests can stand in for OneNote.
/// </summary>
/// <remarks>
/// - OneNote failures are <see cref="ModelContextProtocol.McpException"/>.
/// - Never syncs on its own: callers sync a page before returning it, and what they changed at the end.
/// </remarks>
internal interface IOneNoteClient
{
    /// <summary>Starts a sync of a page, section, section group, or notebook, and returns before it ends. False when OneNote refused or it was skipped: never throws.</summary>
    /// <param name="connect">Start OneNote if there's no connection. Off: skip, as after a write that failed because OneNote closed.</param>
    bool SyncHierarchy(string objectId, bool connect = false);

    /// <summary>Hierarchy XML from <paramref name="startNodeId"/> down to <paramref name="scope"/>. Empty for all notebooks.</summary>
    string GetHierarchy(string startNodeId, HierarchyScope scope);

    /// <summary>A page's XML.</summary>
    string GetPageContent(string pageId);

    /// <summary>An image's bytes. Throws when OneNote returns no data or unreadable data.</summary>
    byte[] GetBinaryPageContent(string pageId, string callbackId);

    /// <summary>Windows Search's matching pages, as hierarchy XML.</summary>
    string FindPages(string query, string startNodeId = "");

    /// <summary>The <c>onenote:</c> link to a page, section, or notebook.</summary>
    string GetHyperlink(string objectId);

    /// <summary>The <c>https:</c> link to a page, section, or notebook, which opens in OneNote for the web.</summary>
    string GetWebHyperlink(string objectId);

    /// <summary>A new blank page with a title. Returns its ID.</summary>
    string CreateNewPage(string sectionId);

    /// <summary>Replaces a page's content with this page XML.</summary>
    /// <param name="expectedLastModified">The page's <c>lastModifiedTime</c> when read. OneNote refuses the update if the page changed since. Default: no check.</param>
    void UpdatePageContent(string xml, DateTime expectedLastModified = default);

    /// <summary>Removes an outline or other object from a page.</summary>
    /// <param name="expectedLastModified">As for <see cref="UpdatePageContent"/></param>
    void DeletePageContent(string pageId, string objectId, DateTime expectedLastModified = default);

    /// <summary>Applies hierarchy XML, such as a section's page list with pages added or reordered. A page added from another section moves.</summary>
    void UpdateHierarchy(string xml);

    /// <summary>Opens the notebook, section, or section group at <paramref name="path"/>, or creates it. Returns its ID.</summary>
    /// <param name="path">A notebook folder path or URL, a section file name such as <c>Notes.one</c>, or a section group folder name</param>
    /// <param name="parentId">Empty for a notebook</param>
    string OpenHierarchy(string path, string parentId, CreateFileType type);

    /// <summary>Removes a notebook from OneNote's list. Its files stay. Fails rather than lose changes that haven't synced.</summary>
    void CloseNotebook(string notebookId);

    /// <summary>Deletes a page, section, or notebook.</summary>
    /// <param name="permanently">Skip the notebook's recycle bin</param>
    void DeleteHierarchy(string objectId, bool permanently = false);
}
