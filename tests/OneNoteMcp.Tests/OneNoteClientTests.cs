namespace OneNoteMcp.Tests;

/// <summary>
/// <see cref="OneNoteClient"/> calls that don't reach OneNote.
/// </summary>
public sealed class OneNoteClientTests
{
    [Fact]
    public void SkipsASyncWithNoConnection()
    {
        using var client = new OneNoteClient();

        Assert.False(client.SyncHierarchy("{S}{1}{B0}"));
    }

    [Fact]
    public void SkipsASyncAfterShutdown()
    {
        var client = new OneNoteClient();
        client.Dispose();

        Assert.False(client.SyncHierarchy("{S}{1}{B0}", connect: true));
    }
}
