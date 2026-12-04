using System.Xml.Linq;
using Microsoft.Office.Interop.OneNote;
using ModelContextProtocol;
using static OneNoteMcp.Hierarchy;

namespace OneNoteMcp;

/// <summary>A created section or section group, with the name OneNote gave it.</summary>
internal sealed record CreatedNode(string Id, string Name);

/// <summary>A section or section group moved to the Recycle Bin.</summary>
/// <param name="Sections">The sections moved: 1 for a section, all of a group's, nested ones too</param>
internal sealed record DeletedNode(string Name, int Sections);

/// <summary>
/// Creates sections and section groups, and moves them to the Recycle Bin.
/// </summary>
/// <remarks>
/// - <c>OpenHierarchy</c> opens a section or group that already has the name, ignoring case, so creating refuses existing names.
/// - A slash or backslash in a name makes nested groups.
/// - Deleting a group moves its sections, nested ones too, into the Recycle Bin one by one, without the group. OneNote renames them on a clash.
/// - OneNote deletes the Recycle Bin itself when asked, with everything in it.
/// </remarks>
internal sealed class Sections(IOneNoteClient oneNote)
{
    private static readonly char[] BadNameChars = ['\\', '/', ':', '*', '?', '"', '<', '>', '|', '#'];

    private const string RecycleBinFolder = "OneNote_RecycleBin";

    /// <param name="group">Create a section group, not a section</param>
    public CreatedNode Create(string parentId, string name, bool group)
    {
        name = CheckName(name);
        var parent = XElement.Parse(oneNote.GetHierarchy(parentId, HierarchyScope.hsSections));
        CheckParent(parent);

        // OneNote keeps its Recycle Bin in a folder by this name
        if (group && string.Equals(name, RecycleBinFolder, StringComparison.OrdinalIgnoreCase))
        {
            throw new McpException($"\"{RecycleBinFolder}\" is the Recycle Bin's folder name");
        }

        var kind = group ? "SectionGroup" : "Section";
        if (parent.Elements(One + kind).FirstOrDefault(e => HasName(e, name)) is { } existing)
        {
            throw new McpException($"{Label(group)} \"{Attr(existing, "name")}\" already exists there: {Attr(existing, "ID")}");
        }

        var id = group
            ? oneNote.OpenHierarchy(name, parentId, CreateFileType.cftFolder)
            : oneNote.OpenHierarchy($"{name}.one", parentId, CreateFileType.cftSection);

        // A name the check missed, such as one only its file has, opens the existing one
        if (parent.Descendants().FirstOrDefault(e => PageMoves.SameId(Attr(e, "ID"), id)) is { } opened)
        {
            throw new McpException($"{Label(opened.Name == One + "SectionGroup")} \"{Attr(opened, "name")}\" already exists there: {id}");
        }

        try
        {
            return new CreatedNode(id, Attr(XElement.Parse(oneNote.GetHierarchy(id, HierarchyScope.hsSelf)), "name"));
        }
        finally
        {
            // After the read, and also when it fails: the section exists
            oneNote.SyncHierarchy(parentId);
        }
    }

    /// <param name="group">Delete a section group, not a section</param>
    public DeletedNode Delete(string id, bool group)
    {
        var node = XElement.Parse(oneNote.GetHierarchy(id, HierarchyScope.hsSections));
        var kind = group ? "SectionGroup" : "Section";
        if (node.Name != One + kind)
        {
            throw new McpException($"Not a {Label(group).ToLowerInvariant()}: {node.Name.LocalName}");
        }

        CheckNotRecycleBin(node, group);
        var sections = group ? node.Descendants(One + "Section").Count() : 1;
        oneNote.DeleteHierarchy(id);
        return new DeletedNode(Attr(node, "name"), sections);
    }

    private static string CheckName(string name)
    {
        name = (name ?? "").Trim();
        if (name.Length == 0)
        {
            throw new McpException("name is empty");
        }

        if (name.IndexOfAny(BadNameChars) >= 0 || name.Any(char.IsControl))
        {
            throw new McpException($"name can't contain {string.Join(" ", BadNameChars)} or control characters");
        }

        // Windows drops a trailing period from file names
        return name.EndsWith('.') ? throw new McpException("name can't end with a period") : name;
    }

    private static void CheckParent(XElement parent)
    {
        if (parent.Name != One + "Notebook" && parent.Name != One + "SectionGroup")
        {
            throw new McpException($"parentId must be a notebook or section group, not a {parent.Name.LocalName}");
        }

        if (IsTrue(parent, "isRecycleBin"))
        {
            throw new McpException("Can't create in the Recycle Bin");
        }
    }

    private static void CheckNotRecycleBin(XElement node, bool group)
    {
        if (IsTrue(node, "isRecycleBin"))
        {
            throw new McpException("Can't delete the Recycle Bin");
        }

        if (IsTrue(node, "isDeletedPages"))
        {
            throw new McpException("Can't delete Deleted Pages");
        }

        if (IsTrue(node, "isInRecycleBin"))
        {
            throw new McpException($"The {Label(group).ToLowerInvariant()} is already in the Recycle Bin");
        }
    }

    /// <summary>Whether the section or group has this name, or a file or folder by this name, ignoring case.</summary>
    private static bool HasName(XElement e, string name)
    {
        var path = Attr(e, "path").TrimEnd('/', '\\');
        var file = path[(path.LastIndexOfAny(['/', '\\']) + 1)..];
        if (e.Name == One + "Section" && file.EndsWith(".one", StringComparison.OrdinalIgnoreCase))
        {
            file = file[..^4];
        }

        return string.Equals(Attr(e, "name"), name, StringComparison.OrdinalIgnoreCase)
            || string.Equals(file, name, StringComparison.OrdinalIgnoreCase);
    }

    private static string Label(bool group) => group ? "Section group" : "Section";
}
