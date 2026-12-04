using System.Runtime.InteropServices;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Logging.Abstractions;
using Microsoft.Office.Interop.OneNote;
using ModelContextProtocol;

namespace OneNoteMcp;

/// <summary>
/// Calls the OneNote desktop app through COM.
/// </summary>
/// <remarks>
/// - Uses <c>Application2Class</c> from Office's interop assembly. Late binding fails in 64-bit .NET because OneNote registers its type library for 32-bit only.
/// - Calls are serialized: OneNote handles one COM call at a time.
/// - COM errors become <see cref="McpException"/> with the OneNote error name, so tools report the real cause.
/// - Releases OneNote after <see cref="IdleRelease"/> without calls, and on dispose.
///   - A held reference keeps OneNote running after its window closes. Opening OneNote then fails: "OneNote is cleaning up from the last time it was open".
///   - Waits for an idle period, so a run of calls starts a closed OneNote once.
/// </remarks>
internal sealed class OneNoteClient : IOneNoteClient, IDisposable
{
    /// <summary>How long a connection stays unused before release. A OneNote that COM started exits then.</summary>
    internal static readonly TimeSpan IdleRelease = TimeSpan.FromSeconds(60);

    private readonly Lock _lock = new();
    private readonly Timer _releaseTimer;
    private readonly ILogger _logger;
    private Application2Class? _app;
    private long _lastCall;
    private bool _disposed;

    public OneNoteClient(ILogger<OneNoteClient>? logger = null)
    {
        _logger = logger ?? NullLogger<OneNoteClient>.Instance;
        _releaseTimer = new Timer(_ => ReleaseIfIdle());
    }

    /// <inheritdoc/>
    public string GetHierarchy(string startNodeId, HierarchyScope scope) =>
        Call(app => { app.GetHierarchy(startNodeId, scope, out string xml, XMLSchema.xs2013); return xml; });

    /// <inheritdoc/>
    /// <remarks>
    /// - OneNote syncs on its own schedule: a OneNote that COM started missed a web edit for more than 96 s, and had it 5 s after this call.
    /// </remarks>
    public bool SyncHierarchy(string objectId, bool connect = false)
    {
        if (string.IsNullOrEmpty(objectId))
        {
            return false;
        }

        try
        {
            return Call(app => { app.SyncHierarchy(objectId); return true; }, connect);
        }
        // Any exception: callers sync in finally blocks, where a throw would hide the real error
        catch (Exception e)
        {
            // The message only: a failed sync before a read repeats with each read
            _logger.LogWarning("Couldn't sync {ObjectId}: {Error}", objectId, e.Message);
            return false;
        }
    }

    /// <inheritdoc/>
    public string GetPageContent(string pageId) =>
        Call(app => { app.GetPageContent(pageId, out string xml, PageInfo.piBasic, XMLSchema.xs2013); return xml; });

    /// <inheritdoc/>
    public byte[] GetBinaryPageContent(string pageId, string callbackId)
    {
        var base64 = Call(app => { app.GetBinaryPageContent(pageId, callbackId, out string b64); return b64; });
        byte[] data;
        try
        {
            data = Convert.FromBase64String(base64);
        }
        catch (Exception e) when (e is FormatException or ArgumentNullException)
        {
            throw new McpException("OneNote returned unreadable image data", e);
        }

        // An image that hasn't synced can come back empty
        return data.Length > 0 ? data : throw new McpException("OneNote returned no image data. It may not be downloaded yet.");
    }

    /// <inheritdoc/>
    public string FindPages(string query, string startNodeId = "") =>
        Call(app => { app.FindPages(startNodeId, query, out string xml, false, false, XMLSchema.xs2013); return xml; });

    /// <inheritdoc/>
    public string GetHyperlink(string objectId) =>
        Call(app => { app.GetHyperlinkToObject(objectId, "", out string link); return link; });

    /// <inheritdoc/>
    public string GetWebHyperlink(string objectId) =>
        Call(app => { app.GetWebHyperlinkToObject(objectId, "", out string link); return link; });

    /// <inheritdoc/>
    public string CreateNewPage(string sectionId) =>
        Call(app => { app.CreateNewPage(sectionId, out string pageId, NewPageStyle.npsBlankPageWithTitle); return pageId; });

    /// <inheritdoc/>
    public void UpdatePageContent(string xml, DateTime expectedLastModified = default) =>
        Call(app => { app.UpdatePageContent(xml, expectedLastModified, XMLSchema.xs2013, false); return 0; });

    /// <inheritdoc/>
    public void DeletePageContent(string pageId, string objectId, DateTime expectedLastModified = default) =>
        Call(app => { app.DeletePageContent(pageId, objectId, expectedLastModified, false); return 0; });

    /// <inheritdoc/>
    public void UpdateHierarchy(string xml) =>
        Call(app => { app.UpdateHierarchy(xml, XMLSchema.xs2013); return 0; });

    /// <inheritdoc/>
    public string OpenHierarchy(string path, string parentId, CreateFileType type) =>
        Call(app => { app.OpenHierarchy(path, parentId, out string id, type); return id; });

    /// <inheritdoc/>
    public void CloseNotebook(string notebookId) =>
        Call(app => { app.CloseNotebook(notebookId, false); return 0; });

    /// <inheritdoc/>
    public void DeleteHierarchy(string objectId, bool permanently = false) =>
        Call(app => { app.DeleteHierarchy(objectId, DateTime.MinValue, permanently); return 0; });

    /// <param name="connect">Off: return the default when there's no connection, without starting OneNote</param>
    private T Call<T>(Func<Application2Class, T> call, bool connect = true)
    {
        lock (_lock)
        {
            // Shutdown can come while a tool still runs: don't connect again
            if (_disposed)
            {
                throw new McpException("The OneNote server is shutting down");
            }

            if (_app is null && !connect)
            {
                return default!;
            }

            try
            {
                if (_app is null)
                {
                    _app = new Application2Class();
                    _logger.LogInformation("Connected to OneNote");
                }

                return call(_app);
            }
            catch (COMException e)
            {
                // RPC errors mean OneNote closed or restarted: reconnect on the next call.
                if ((uint)e.HResult is 0x800706BA or 0x800706BE or 0x80010108)
                {
                    Release($"after RPC error 0x{e.HResult:X8}");
                }

                throw new McpException(OneNoteErrors.Describe(e.HResult), e);
            }
            finally
            {
                _lastCall = Environment.TickCount64;
                _releaseTimer.Change(IdleRelease, Timeout.InfiniteTimeSpan);
            }
        }
    }

    /// <inheritdoc/>
    public void Dispose()
    {
        lock (_lock)
        {
            _disposed = true;
            _releaseTimer.Dispose();
            Release("on shutdown");
        }
    }

    private void ReleaseIfIdle()
    {
        lock (_lock)
        {
            if (_disposed)
            {
                return;
            }

            // A call can end between the timer firing and this lock
            var idle = TimeSpan.FromMilliseconds(Environment.TickCount64 - _lastCall);
            if (idle < IdleRelease)
            {
                _releaseTimer.Change(IdleRelease - idle, Timeout.InfiniteTimeSpan);
                return;
            }

            Release("after idle");
        }
    }

    /// <summary>Lets OneNote exit: one that COM started exits right away. Call inside the lock.</summary>
    /// <remarks>
    /// - Catches the exceptions <see cref="Marshal.FinalReleaseComObject"/> documents: one on the timer's thread would end the server.
    /// </remarks>
    private void Release(string reason)
    {
        if (_app is null)
        {
            return;
        }

        var app = _app;
        _app = null;
        try
        {
            Marshal.FinalReleaseComObject(app);
            _logger.LogInformation("Released OneNote {Reason}", reason);
        }
        catch (Exception e) when (e is COMException or InvalidComObjectException or ArgumentException)
        {
            _logger.LogWarning(e, "Couldn't release OneNote {Reason}", reason);
        }
    }
}
