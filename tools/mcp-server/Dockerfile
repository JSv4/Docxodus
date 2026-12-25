# The MCP server as a container, for MCP directories that build a server before listing it and
# for clients without the .NET 10 SDK. Build it from the repository root:
#
#   docker build -f tools/mcp-server/Dockerfile -t docxodus-mcp .
#   docker run -i --rm --user "$(id -u):$(id -g)" -v "$PWD:/documents" docxodus-mcp
#
# The server speaks MCP over stdin/stdout, so `-i` is required. It can only open documents
# under /documents.
FROM mcr.microsoft.com/dotnet/sdk:10.0 AS build
WORKDIR /src
COPY global.json Directory.Build.props Directory.Build.targets rules.ruleset stylecop.json ./
COPY Docxodus/ Docxodus/
COPY tools/mcp-server/ tools/mcp-server/
RUN dotnet publish tools/mcp-server/mcpserver.csproj -c Release -o /app \
    --use-current-runtime --self-contained false -p:PublishReadyToRun=false

FROM mcr.microsoft.com/dotnet/runtime:10.0
COPY --from=build /app /app
ENV DOCXODUS_STORAGE_ROOT=/documents
WORKDIR /documents
ENTRYPOINT ["dotnet", "/app/docxodus-mcp.dll"]
