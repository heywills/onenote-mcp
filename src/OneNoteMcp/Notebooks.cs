using System.Xml.Linq;
using Microsoft.Office.Interop.OneNote;
using ModelContextProtocol;
using static OneNoteMcp.Hierarchy;

namespace OneNoteMcp;

/// <summary>A notebook created, opened, or closed.</summary>
/// <param name="Status">created, opened, already open, or created or opened</param>
public sealed record NotebookResult(string Id, string Name, string Path, string Status);

/// <summary>
/// Creates or opens notebooks, and closes them.
/// </summary>
/// <remarks>
/// - <c>OpenHierarchy</c> opens the notebook at a path, or makes any folder a notebook, so a local folder with other files is refused.
/// - For a web URL, OneNote doesn't say whether the notebook existed. An opened one lists its sections only after it syncs.
/// - A local path under OneDrive is refused: OneDrive's file sync and OneNote's own sync conflict.
/// - Closing leaves the files. COM can't delete a notebook. A reopened notebook gets a new ID.
/// </remarks>
public sealed class Notebooks(IOneNoteClient oneNote)
{
    private const string NotebookFileExtension = ".onetoc2";

    private static readonly string[] OneDriveVariables = ["OneDrive", "OneDriveCommercial", "OneDriveConsumer"];

    public NotebookResult Open(string path)
    {
        path = CheckPath(path);
        var status = IsWebUrl(path) ? "created or opened" : LocalStatus(path);
        var open = XElement.Parse(oneNote.GetHierarchy("", HierarchyScope.hsNotebooks)).Elements(One + "Notebook").Select(nb => Attr(nb, "ID")).ToHashSet();
        var id = oneNote.OpenHierarchy(path, "", CreateFileType.cftNotebook);
        if (open.Contains(id))
        {
            status = "already open";
        }

        var notebook = XElement.Parse(oneNote.GetHierarchy(id, HierarchyScope.hsSelf));
        return new NotebookResult(id, Attr(notebook, "name"), Attr(notebook, "path"), status);
    }

    public NotebookResult Close(string id)
    {
        var notebook = XElement.Parse(oneNote.GetHierarchy(id, HierarchyScope.hsSelf));
        if (notebook.Name != One + "Notebook")
        {
            throw new McpException($"Not a notebook: {notebook.Name.LocalName}");
        }

        oneNote.CloseNotebook(id);
        return new NotebookResult(id, Attr(notebook, "name"), Attr(notebook, "path"), "closed");
    }

    private static string CheckPath(string path)
    {
        path = (path ?? "").Trim();
        if (path.Length == 0)
        {
            throw new McpException("path is empty");
        }

        if (!IsWebUrl(path) && !System.IO.Path.IsPathFullyQualified(path))
        {
            throw new McpException("path must be an https:// OneDrive or SharePoint URL, or an absolute local folder path");
        }

        var trimmed = path.TrimEnd('/', '\\');
        if (trimmed.EndsWith(':') || System.IO.Path.GetPathRoot(trimmed) == trimmed)
        {
            throw new McpException("path needs the notebook's folder name at the end");
        }

        return trimmed;
    }

    private static bool IsWebUrl(string path) =>
        Uri.TryCreate(path, UriKind.Absolute, out var uri) && uri.Scheme == Uri.UriSchemeHttps;

    /// <summary>created or opened, for a local folder.</summary>
    private static string LocalStatus(string path)
    {
        if (UnderOneDrive(path) is { } root)
        {
            throw new McpException($"path is in OneDrive's synced folder ({root}). Pass the folder's OneDrive web URL instead, so OneNote syncs the notebook itself.");
        }

        if (File.Exists(path))
        {
            throw new McpException("path is a file. Pass a folder for the notebook.");
        }

        if (!Directory.Exists(path) || !Directory.EnumerateFileSystemEntries(path).Any())
        {
            return "created";
        }

        return Directory.EnumerateFiles(path, "*" + NotebookFileExtension).Any()
            ? "opened"
            : throw new McpException($"The folder has files but no notebook ({NotebookFileExtension} file). Pass a new or empty folder.");
    }

    private static string? UnderOneDrive(string path)
    {
        var full = System.IO.Path.GetFullPath(path) + "\\";
        return OneDriveVariables
            .Select(Environment.GetEnvironmentVariable)
            .Where(root => !string.IsNullOrWhiteSpace(root))
            .FirstOrDefault(root => full.StartsWith(root!.TrimEnd('\\') + "\\", StringComparison.OrdinalIgnoreCase));
    }
}
