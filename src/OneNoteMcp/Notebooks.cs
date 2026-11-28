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
/// - A local path under OneDrive, even through a short name or link, is refused: OneDrive's file sync and OneNote's own sync conflict.
/// - A local notebook's folder stays empty until it has a section, so one reopened before then reads as created.
/// - Closing leaves the files. COM can't delete a notebook. A reopened notebook gets a new ID.
/// </remarks>
public sealed class Notebooks(IOneNoteClient oneNote)
{
    private const string NotebookFileExtension = ".onetoc2";

    private static readonly string[] OneDriveVariables = ["OneDrive", "OneDriveCommercial", "OneDriveConsumer"];

    private static readonly char[] BadNameChars = [.. System.IO.Path.GetInvalidFileNameChars().Where(c => c != '\\')];

    public NotebookResult Open(string path)
    {
        path = CheckPath(path);
        var status = IsWebUrl(path) ? "created or opened" : LocalStatus(path);
        var open = XElement.Parse(oneNote.GetHierarchy("", HierarchyScope.hsNotebooks)).Elements(One + "Notebook").Select(nb => Attr(nb, "ID")).ToList();
        var id = oneNote.OpenHierarchy(path, "", CreateFileType.cftNotebook);
        if (open.Any(o => PageMoves.SameId(o, id)))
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

        return Uri.TryCreate(path, UriKind.Absolute, out var uri) && uri.Scheme == Uri.UriSchemeHttps ? CheckUrl(uri, path) : CheckLocalPath(path);
    }

    /// <summary>The folder URL without a trailing slash.</summary>
    private static string CheckUrl(Uri uri, string path)
    {
        if (uri.Query.Length > 0 || uri.Fragment.Length > 0)
        {
            throw new McpException("path must be the notebook's folder URL, without a query string such as ?web=1");
        }

        if (uri.AbsolutePath.Contains("/_layouts/", StringComparison.OrdinalIgnoreCase))
        {
            throw new McpException("path is a page or file link. Pass the notebook's folder URL.");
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

        // Also keeps wildcards out of RealPath's folder lookups
        return full[root.Length..].IndexOfAny(BadNameChars) >= 0 ? throw new McpException($"path has a character a folder name can't hold: \"{path}\"") : full;
    }

    private static McpException NoFolderName() => new("path needs the notebook's folder name at the end");

    private static bool IsWebUrl(string path) => path.StartsWith("https://", StringComparison.OrdinalIgnoreCase);

    /// <summary>created or opened, for a local folder.</summary>
    private static string LocalStatus(string path)
    {
        try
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
        catch (Exception e) when (e is IOException or UnauthorizedAccessException or ArgumentException or NotSupportedException)
        {
            throw new McpException($"Can't read \"{path}\": {e.Message}", e);
        }
    }

    private static string? UnderOneDrive(string path)
    {
        var real = RealPath(path) + "\\";
        return OneDriveVariables
            .Select(Environment.GetEnvironmentVariable)
            .Where(root => !string.IsNullOrWhiteSpace(root))
            .FirstOrDefault(root => real.StartsWith(RealPath(System.IO.Path.TrimEndingDirectorySeparator(root!)) + "\\", StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>The path with 8.3 short names expanded and links followed, as far as its folders exist.</summary>
    private static string RealPath(string full)
    {
        var current = System.IO.Path.GetPathRoot(full)!;
        foreach (var part in full[current.Length..].Split('\\', StringSplitOptions.RemoveEmptyEntries))
        {
            var match = Directory.Exists(current) ? new DirectoryInfo(current).EnumerateDirectories(part).FirstOrDefault() : null;
            current = match is null ? System.IO.Path.Combine(current, part)
                : match.LinkTarget is null ? match.FullName
                : match.ResolveLinkTarget(returnFinalTarget: true)?.FullName ?? match.FullName;
        }

        return current;
    }
}
