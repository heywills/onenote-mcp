using Microsoft.Win32;

namespace OneNoteMcp;

/// <summary>A path in a folder OneDrive syncs.</summary>
/// <param name="Root">The synced folder</param>
/// <param name="Url">The path's web URL, when OneDrive's sync engine lists the folder</param>
/// <param name="SiteUrl">The SharePoint team site's URL, for a team site library</param>
internal sealed record SyncedPath(string Root, string? Url, string? SiteUrl);

/// <summary>
/// Finds the OneDrive folder a local path syncs through, if any.
/// </summary>
/// <remarks>
/// - Each account's own folder and its synced SharePoint libraries are in <c>HKCU\Software\Microsoft\OneDrive\Accounts\*</c>. The environment variables name only the main account's folder.
/// - <c>HKCU\Software\SyncEngines\Providers\OneDrive\*</c> also has each folder's web URL and site.
/// - Compares real paths, so a short name or a junction into OneDrive doesn't get past. A <c>subst</c> drive or a <c>\\localhost\c$</c> path does.
/// </remarks>
internal static class OneDriveFolders
{
    private const string AccountsKey = @"Software\Microsoft\OneDrive\Accounts";

    private const string SyncEngineKey = @"Software\SyncEngines\Providers\OneDrive";

    private static readonly string[] Variables = ["OneDrive", "OneDriveCommercial", "OneDriveConsumer"];

    /// <summary>The synced folder <paramref name="path"/> is in, or null.</summary>
    /// <remarks>
    /// - The deepest folder wins: a team library added as a shortcut sits inside the account's own folder.
    /// </remarks>
    public static SyncedPath? Containing(string path)
    {
        var real = RealPath(path);
        var match = Roots()
            .Select(r => (r.Root, r.Url, r.SiteUrl, Prefix: RealRoot(r.Root) is { } realRoot ? (realRoot.EndsWith('\\') ? realRoot : realRoot + "\\") : null))
            .Where(r => r.Prefix is not null && (real + "\\").StartsWith(r.Prefix, StringComparison.OrdinalIgnoreCase))
            .OrderByDescending(r => r.Prefix!.Length)
            .FirstOrDefault();
        if (match.Prefix is null)
        {
            return null;
        }

        var relative = real.Length > match.Prefix.Length ? string.Join('/', real[match.Prefix.Length..].Split('\\').Select(EscapeSegment)) : "";
        return new SyncedPath(match.Root, match.Url is null ? null : match.Url.TrimEnd('/') + "/" + relative, match.SiteUrl);
    }

    /// <summary>Escapes what would end or change a URL path, and leaves spaces as OneDrive stores them.</summary>
    private static string EscapeSegment(string segment) =>
        segment.Replace("%", "%25").Replace("#", "%23").Replace("?", "%3F");

    /// <summary>The root's real path, or null when it can't be read, such as a stale entry for a removed drive.</summary>
    private static string? RealRoot(string root)
    {
        try
        {
            return RealPath(root);
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException or ArgumentException or NotSupportedException)
        {
            return null;
        }
    }

    /// <summary>Every synced folder, those with URLs first.</summary>
    private static IEnumerable<(string Root, string? Url, string? SiteUrl)> Roots() =>
        SyncEngineRoots()
            .Concat(Variables.Select(Environment.GetEnvironmentVariable).Concat(AccountRoots()).Select(root => (Root: root, Url: (string?)null, SiteUrl: (string?)null)))
            .Where(r => !string.IsNullOrWhiteSpace(r.Root) && Path.IsPathFullyQualified(r.Root))
            .DistinctBy(r => r.Root, StringComparer.OrdinalIgnoreCase)!;

    private static List<(string? Root, string? Url, string? SiteUrl)> SyncEngineRoots()
    {
        using var providers = Registry.CurrentUser.OpenSubKey(SyncEngineKey);
        var roots = new List<(string?, string?, string?)>();
        foreach (var name in providers?.GetSubKeyNames() ?? [])
        {
            using var folder = providers!.OpenSubKey(name);
            var siteUrl = folder?.GetValue("LibraryType") as string == "teamsite" ? (folder.GetValue("WebUrl") as string)?.TrimEnd('/') : null;
            roots.Add((folder?.GetValue("MountPoint") as string, folder?.GetValue("UrlNamespace") as string, siteUrl));
        }

        return roots;
    }

    private static List<string?> AccountRoots()
    {
        using var accounts = Registry.CurrentUser.OpenSubKey(AccountsKey);
        var roots = new List<string?>();
        foreach (var name in accounts?.GetSubKeyNames() ?? [])
        {
            using var account = accounts!.OpenSubKey(name);
            roots.Add(account?.GetValue("UserFolder") as string);
            using var mounts = account?.OpenSubKey("ScopeIdToMountPointPathCache");
            roots.AddRange((mounts?.GetValueNames() ?? []).Select(value => mounts!.GetValue(value) as string));
        }

        return roots;
    }

    /// <summary>The full path with short names expanded and links followed.</summary>
    private static string RealPath(string path)
    {
        // GetFullPath expands short names
        var full = Path.GetFullPath(path);
        var current = Path.GetPathRoot(full)!;
        foreach (var part in full[current.Length..].Split('\\', StringSplitOptions.RemoveEmptyEntries))
        {
            var folder = new DirectoryInfo(Path.Combine(current, part));
            current = folder.LinkTarget is null ? folder.FullName : folder.ResolveLinkTarget(returnFinalTarget: true)?.FullName ?? folder.FullName;
        }

        return Path.TrimEndingDirectorySeparator(current);
    }
}
