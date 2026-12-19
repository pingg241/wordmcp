using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using WordMcp;

var builder = Host.CreateApplicationBuilder(args);

// stdout 专用于 MCP 协议消息，日志一律写到 stderr
builder.Logging.ClearProviders();
builder.Logging.AddConsole(options => options.LogToStandardErrorThreshold = LogLevel.Trace);

builder.Services.AddSingleton<WordSession>();
builder.Services
    .AddMcpServer(options =>
    {
        options.ServerInfo = new() { Name = "wordmcp", Version = "0.1.0" };
        options.ServerInstructions = Instructions.Text;
    })
    .WithStdioServerTransport()
    .WithToolsFromAssembly()
    .WithRequestFilters(filters => filters.AddCallToolFilter(ArgumentCheck.Filter));

await builder.Build().RunAsync();
