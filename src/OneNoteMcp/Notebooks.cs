using System.Text.RegularExpressions;
using System.Xml.Linq;
using Microsoft.Office.Interop.OneNote;
using ModelContextProtocol;
using static OneNoteMcp.Hierarchy;

namespace OneNoteMcp;

/// <summary>A notebook created, opened, or closed.</summary>
/// <param name="Status">created, opened, already open, or created or opened</param>
/// <param name="Name">The name OneNote shows</param>
internal sealed record NotebookResult(string Id, string Name, string FolderName, string Path, string Status);

/// <summary>
/// Creates or opens notebooks, and closes them.
/// </summary>
/// <remarks>
/// - <c>OpenHierarchy</c> opens the notebook at a path, or makes any folder a notebook, so a local folder with other files is refused.
/// - For a web URL, OneNote doesn't say whether the notebook existed. An opened one lists its sections only after it syncs.
/// - A local path in a OneDrive or synced SharePoint folder is refused: OneDrive's file sync and OneNote's own sync conflict.
/// - A local notebook's folder stays empty until it has a section, so one reopened before then reads as created.
/// - Closing leaves the files. COM can't delete a notebook. A reopened notebook gets a new ID.
/// </remarks>
internal sealed partial class Notebooks(IOneNoteClient oneNote)
{
    private const string NotebookFileExtension = ".onetoc2";

    private static readonly char[] BadNameChars = [.. System.IO.Path.GetInvalidFileNameChars().Where(c => c != '\\')];

    public NotebookResult Open(string path)
    {
        (path, var web) = CheckPath(path);
        var status = web ? "created or opened" : LocalStatus(path);
        var open = XElement.Parse(oneNote.GetHierarchy("", HierarchyScope.hsNotebooks)).Elements(One + "Notebook").Select(nb => Attr(nb, "ID")).ToList();
        var id = oneNote.OpenHierarchy(path, "", CreateFileType.cftNotebook);
        if (open.Any(o => PageMoves.SameId(o, id)))
        {
            status = "already open";
        }

        var notebook = XElement.Parse(oneNote.GetHierarchy(id, HierarchyScope.hsSelf));
        // A notebook OneNote just opened syncs in full anyway
        if (status != "already open")
        {
            oneNote.SyncHierarchy(id);
        }

        return new NotebookResult(id, DisplayName(notebook), Attr(notebook, "name"), Attr(notebook, "path"), status);
    }

    public NotebookResult Close(string id)
    {
        var notebook = XElement.Parse(oneNote.GetHierarchy(id, HierarchyScope.hsSelf));
        if (notebook.Name != One + "Notebook")
        {
            throw new McpException($"Not a notebook: {notebook.Name.LocalName}");
        }

        oneNote.CloseNotebook(id);
        return new NotebookResult(id, DisplayName(notebook), Attr(notebook, "name"), Attr(notebook, "path"), "closed");
    }

    /// <returns>The checked path, and whether it's a web URL</returns>
    private static (string Path, bool Web) CheckPath(string path)
    {
        path = (path ?? "").Trim();
        if (path.Length == 0)
        {
            throw new McpException("path is empty");
        }

        return Uri.TryCreate(path, UriKind.Absolute, out var uri) && uri.Scheme == Uri.UriSchemeHttps ? (CheckUrl(uri, path), true) : (CheckLocalPath(path), false);
    }

    /// <summary>The folder URL without a trailing slash.</summary>
    private static string CheckUrl(Uri uri, string path)
    {
        if (uri.Query.Length > 0 || uri.Fragment.Length > 0)
        {
            throw new McpException("path must be the notebook's folder URL, without a query string such as ?web=1");
        }

        // Share links look like /:f:/g/personal/me/EaBcD123
        if (uri.AbsolutePath.Contains("/_layouts/", StringComparison.OrdinalIgnoreCase) || ShareLink().IsMatch(uri.AbsolutePath))
        {
            throw new McpException("path is a page, file, or share link. Pass the notebook's folder URL.");
        }

        // A list page such as /Forms/AllItems.aspx, or a notebook or section file
        if (uri.AbsolutePath.Contains("/Forms/", StringComparison.OrdinalIgnoreCase) || FileUrl().IsMatch(uri.AbsolutePath))
        {
            throw new McpException("path is a page or file URL. Pass the notebook's folder URL.");
        }

        return uri.AbsolutePath.Trim('/').Length == 0 ? throw NoFolderName() : path.TrimEnd('/');
    }

    /// <summary>The full path without a trailing slash.</summary>
    private static string CheckLocalPath(string path)
    {
        if (!System.IO.Path.IsPathFullyQualified(path))
        {
            throw new McpException("path must be an https:// OneDrive or SharePoint URL, or an absolute local folder path");
        }

        string full;
        try
        {
            full = System.IO.Path.TrimEndingDirectorySeparator(System.IO.Path.GetFullPath(path));
        }
        catch (Exception e) when (e is ArgumentException or NotSupportedException)
        {
            throw new McpException($"path isn't a valid path: {e.Message}", e);
        }

        // NUL and other device names become \\.\ paths once resolved
        if (PageFiles.IsDevicePath(path) || PageFiles.IsDevicePath(full))
        {
            throw new McpException($"path must be a folder path, not a device path: \"{path}\"");
        }

        var root = System.IO.Path.GetPathRoot(full)!;
        if (full.Length <= root.Length)
        {
            throw NoFolderName();
        }

        return full[root.Length..].IndexOfAny(BadNameChars) >= 0 ? throw new McpException($"path has a character a folder name can't hold: \"{path}\"") : full;
    }

    [GeneratedRegex("^/:[a-z]:/", RegexOptions.IgnoreCase)]
    private static partial Regex ShareLink();

    [GeneratedRegex(@"\.(aspx|one|onetoc2)/?$", RegexOptions.IgnoreCase)]
    private static partial Regex FileUrl();

    /// <summary>Names the web URL to pass instead: for a team site, Site Assets first, where OneNote keeps its notebooks.</summary>
    private static string SyncedMessage(SyncedPath synced, string name)
    {
        var message = $"path is in a folder OneDrive syncs ({synced.Root}). Pass a web URL instead, so OneNote syncs the notebook itself";
        if (synced.SiteUrl is not null)
        {
            message += $". Team sites keep notebooks in Site Assets: {synced.SiteUrl}/SiteAssets/{OneDriveFolders.EscapeSegment(name)}";
            return synced.Url is null ? message + "." : $"{message}. Or this folder's URL: {synced.Url}.";
        }

        return synced.Url is null ? message + "." : $"{message}: {synced.Url}.";
    }

    private static McpException NoFolderName() => new("path needs the notebook's folder name at the end");

    /// <summary>created or opened, for a local folder.</summary>
    private static string LocalStatus(string path)
    {
        try
        {
            if (OneDriveFolders.Containing(path) is { } synced)
            {
                throw new McpException(SyncedMessage(synced, System.IO.Path.GetFileName(path)));
            }

            if (File.Exists(path))
            {
                throw new McpException("path is a file. Pass a folder for the notebook.");
            }

            // Skips system files, such as Explorer's desktop.ini, but not hidden ones, such as .git
            if (!Directory.Exists(path) || !Directory.EnumerateFileSystemEntries(path, "*", new EnumerationOptions { AttributesToSkip = FileAttributes.System }).Any())
            {
                return "created";
            }

            return Directory.EnumerateFiles(path, "*" + NotebookFileExtension).Any()
                ? "opened"
                : throw new McpException($"The folder has files but no notebook ({NotebookFileExtension} file). Pass a new or empty folder.");
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException or ArgumentException or NotSupportedException)
        {
            throw new McpException($"Can't read \"{path}\": {e.Message}", e);
        }
    }
}
