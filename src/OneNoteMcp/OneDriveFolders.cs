using Microsoft.Win32;

namespace OneNoteMcp;

/// <summary>
/// Finds the OneDrive folder a local path syncs through, if any.
/// </summary>
/// <remarks>
/// - Each account's own folder and its synced SharePoint libraries are in <c>HKCU\Software\Microsoft\OneDrive\Accounts\*</c>. The environment variables name only the main account's folder.
/// - Compares real paths, so a short name or a junction into OneDrive doesn't get past. A <c>subst</c> drive or a <c>\\localhost\c$</c> path does.
/// </remarks>
public static class OneDriveFolders
{
    private const string AccountsKey = @"Software\Microsoft\OneDrive\Accounts";

    private static readonly string[] Variables = ["OneDrive", "OneDriveCommercial", "OneDriveConsumer"];

    /// <summary>The synced folder <paramref name="path"/> is in, or null.</summary>
    public static string? Containing(string path)
    {
        var real = RealPath(path) + "\\";
        return Roots().FirstOrDefault(root => RealRoot(root) is { } realRoot
            && real.StartsWith(realRoot.EndsWith('\\') ? realRoot : realRoot + "\\", StringComparison.OrdinalIgnoreCase));
    }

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

    private static IEnumerable<string> Roots() =>
        Variables.Select(Environment.GetEnvironmentVariable).Concat(RegistryRoots())
            .Where(root => !string.IsNullOrWhiteSpace(root) && Path.IsPathFullyQualified(root))
            .Distinct(StringComparer.OrdinalIgnoreCase)!;

    private static List<string?> RegistryRoots()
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
