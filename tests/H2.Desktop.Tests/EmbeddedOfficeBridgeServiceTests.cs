using H2.AppServices;
using H2.Desktop.Services;
using System.Net.WebSockets;
using System.Text;
using System.Text.Json;
using Xunit;

namespace H2.Desktop.Tests;

public sealed class EmbeddedOfficeBridgeServiceTests
{
    [Fact]
    public async Task Start_ServesSpreadsheetAndWordManifest()
    {
        using var bridge = new EmbeddedOfficeBridgeService(new TraceAppLogger());
        bridge.Start();

        using var client = new HttpClient();
        string spreadsheetHtml = await client.GetStringAsync(bridge.SpreadsheetUri);
        string spreadsheetScript = await client.GetStringAsync(new Uri(bridge.SpreadsheetUri!, "h2-spreadsheet.js"));
        string wordScript = await client.GetStringAsync(new Uri(bridge.WordTaskPaneUri!, "taskpane.js"));
        string manifest = await client.GetStringAsync(new Uri(bridge.BaseUri!, "manifest.xml"));

        Assert.Contains("luckysheet", spreadsheetHtml, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("sheetBar", spreadsheetHtml, StringComparison.Ordinal);
        Assert.Contains("showsheetbar: true", spreadsheetScript, StringComparison.Ordinal);
        Assert.Contains("sheetActivate", spreadsheetScript, StringComparison.Ordinal);
        Assert.Contains("cell.f", spreadsheetScript, StringComparison.Ordinal);
        Assert.Contains("h2SaveWorkbook", spreadsheetScript, StringComparison.Ordinal);
        Assert.Contains("h2SaveState", spreadsheetScript, StringComparison.Ordinal);
        Assert.DoesNotContain("queueAutoSave", spreadsheetScript, StringComparison.Ordinal);
        Assert.DoesNotContain("addEventListener(\"blur\"", spreadsheetScript, StringComparison.Ordinal);
        Assert.Contains("applyFieldColor", wordScript, StringComparison.Ordinal);
        Assert.Contains("migrateLegacyFields", wordScript, StringComparison.Ordinal);
        Assert.Contains("toggleFieldCodes", wordScript, StringComparison.Ordinal);
        Assert.Contains("getMergeFields", wordScript, StringComparison.Ordinal);
        Assert.Contains("updateMergeField", wordScript, StringComparison.Ordinal);
        Assert.Contains("getSelectedMergeField", wordScript, StringComparison.Ordinal);
        Assert.Contains("getSections", wordScript, StringComparison.Ordinal);
        Assert.Contains("navigateSection", wordScript, StringComparison.Ordinal);
        Assert.Contains("navigateMergeField", wordScript, StringComparison.Ordinal);
        Assert.Contains("normalizeFieldFormat", wordScript, StringComparison.Ordinal);
        Assert.Contains("normalizeWordText", wordScript, StringComparison.Ordinal);
        Assert.Contains("normalizeSpreadsheetText", spreadsheetScript, StringComparison.Ordinal);
        Assert.Contains("#.###VN", wordScript, StringComparison.Ordinal);
        Assert.Contains("#.###EN", wordScript, StringComparison.Ordinal);
        Assert.Contains("selection.load(\"isEmpty\")", wordScript, StringComparison.Ordinal);
        Assert.Contains("cell.tb", spreadsheetScript, StringComparison.Ordinal);
        Assert.Contains("buildRowLengths", spreadsheetScript, StringComparison.Ordinal);
        Assert.Contains("setRowHeight", spreadsheetScript, StringComparison.Ordinal);
        Assert.Contains("h2SuspendView", spreadsheetScript, StringComparison.Ordinal);
        Assert.Contains("h2ResumeView", spreadsheetScript, StringComparison.Ordinal);
        Assert.Contains("cellFormats", spreadsheetScript, StringComparison.Ordinal);
        Assert.Contains("columnWidths", spreadsheetScript, StringComparison.Ordinal);
        Assert.Contains("rowHeights", spreadsheetScript, StringComparison.Ordinal);
        Assert.Contains("H2 Word Bridge", manifest, StringComparison.Ordinal);
        Assert.Contains(bridge.WordTaskPaneUri!.AbsoluteUri, manifest, StringComparison.Ordinal);
    }

    [Fact]
    public async Task SendWordCommandForResultAsync_RoundTripsWordBridgeResult()
    {
        using var bridge = new EmbeddedOfficeBridgeService(new TraceAppLogger());
        bridge.Start();

        using var socket = new ClientWebSocket();
        Uri webSocketUri = new($"ws://{bridge.BaseUri!.Authority}/wordbridge");
        await socket.ConnectAsync(webSocketUri, CancellationToken.None);
        await WaitForWordClientAsync(bridge);

        Task<BridgeWordCommandResult> commandTask = bridge.SendWordCommandForResultAsync(new BridgeWordCommand(
            "updateMergeFields",
            FieldValues: new Dictionary<string, IReadOnlyList<string>>
            {
                ["TenDuAn"] = ["H2"]
            }));

        string commandMessage = await ReceiveTextAsync(socket);
        using JsonDocument commandDocument = JsonDocument.Parse(commandMessage);
        string commandId = commandDocument.RootElement.GetProperty("commandId").GetString()
                           ?? throw new InvalidOperationException("Command id is missing.");

        string response = JsonSerializer.Serialize(new
        {
            type = "commandResult",
            commandId,
            totalFields = 1,
            updatedFields = 1,
            results = new[]
            {
                new
                {
                    name = "TenDuAn",
                    updated = true,
                    newValue = "H2",
                    error = (string?)null,
                    index = 3,
                    format = "Upper",
                    location = "body",
                    selected = true,
                    rawCode = " MERGEFIELD TenDuAn ",
                    resultText = "H2"
                }
            },
            message = "ok",
            sections = new[]
            {
                new { index = 0, name = "Section 1" },
                new { index = 1, name = "Section 2" }
            }
        });
        await socket.SendAsync(
            new ArraySegment<byte>(Encoding.UTF8.GetBytes(response)),
            WebSocketMessageType.Text,
            true,
            CancellationToken.None);

        BridgeWordCommandResult result = await commandTask;

        Assert.Equal(1, result.TotalFields);
        Assert.Equal(1, result.UpdatedFields);
        Assert.Equal("TenDuAn", result.Results[0].Name);
        Assert.Equal(3, result.Results[0].Index);
        Assert.Equal("Upper", result.Results[0].Format);
        Assert.True(result.Results[0].Selected);
        Assert.Equal("Section 2", result.Sections![1].Name);
    }

    private static async Task WaitForWordClientAsync(EmbeddedOfficeBridgeService bridge)
    {
        for (int i = 0; i < 20; i++)
        {
            if (bridge.ConnectedWordClients > 0)
                return;

            await Task.Delay(50);
        }

        throw new TimeoutException("Word bridge client did not connect.");
    }

    private static async Task<string> ReceiveTextAsync(ClientWebSocket socket)
    {
        byte[] buffer = new byte[4096];
        using var stream = new MemoryStream();
        WebSocketReceiveResult result;
        do
        {
            result = await socket.ReceiveAsync(new ArraySegment<byte>(buffer), CancellationToken.None);
            if (result.MessageType == WebSocketMessageType.Close)
                throw new IOException("Socket closed.");

            stream.Write(buffer, 0, result.Count);
        }
        while (!result.EndOfMessage);

        return Encoding.UTF8.GetString(stream.ToArray());
    }
}
