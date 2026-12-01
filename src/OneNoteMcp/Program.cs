using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using OneNoteMcp;

var builder = Host.CreateApplicationBuilder(args);

// stdout carries the MCP protocol, so logs go to stderr.
builder.Logging.AddConsole(o => o.LogToStandardErrorThreshold = LogLevel.Trace);

builder.Services
    .AddSingleton<IOneNoteClient, OneNoteClient>()
    .AddMcpServer(o => o.ServerInstructions =
        "Access OneNote desktop notebooks through COM. Read, search, create, edit, append to, move, and delete pages, create and delete sections and section groups, and see embedded images. onenote_get_page, onenote_get_page_by_link, and onenote_get_page_raw save to a file you name unless you pass inline=true, which is for short pages: results over 10,000 characters fail. onenote_create_page and onenote_append_to_page read the body from inputPath, an absolute file path, or inline. Pass format=markdown or format=html, unless the path ends in .md, .html, or .htm. onenote_edit_page applies changes to a file onenote_get_page saved with edit=true.")
    .WithStdioServerTransport()
    .WithToolsFromAssembly();

await builder.Build().RunAsync();
