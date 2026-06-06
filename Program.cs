using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using ModelContextProtocol.Server;
using Microsoft.PowerPlatform.Dataverse.Client;
using D365DevMcp;

var builder = Host.CreateApplicationBuilder(args);

// stdio transport speaks JSON-RPC over stdout, so all logs must go to stderr.
builder.Logging.AddConsole(consoleLogOptions =>
{
    consoleLogOptions.LogToStandardErrorThreshold = LogLevel.Trace;
});

// One connected Dataverse client for the process, created lazily on first tool call.
builder.Services.AddSingleton<ServiceClient>(_ => DataverseConnection.Create());

builder.Services
    .AddMcpServer()
    .WithStdioServerTransport()
    .WithToolsFromAssembly();

await builder.Build().RunAsync();
