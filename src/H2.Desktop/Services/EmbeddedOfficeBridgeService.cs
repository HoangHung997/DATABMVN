using System;
using System.Collections.Generic;
using System.Collections.Concurrent;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Net.WebSockets;
using System.Reflection;
using System.Security;
using System.Text;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using Avalonia.Threading;
using H2.AppServices;

namespace H2.Desktop.Services;

public sealed class EmbeddedOfficeBridgeService : IOfficeBridgeService
{
    private static readonly JsonSerializerOptions JsonOptions = new(JsonSerializerDefaults.Web);
    private static readonly TimeSpan WordCommandTimeout = TimeSpan.FromSeconds(90);
    private readonly Assembly _assetAssembly;
    private readonly IAppLogger _logger;
    private readonly ConcurrentDictionary<Guid, WebSocket> _wordClients = new();
    private readonly ConcurrentDictionary<string, TaskCompletionSource<BridgeWordCommandResult>> _pendingWordCommands =
        new(StringComparer.OrdinalIgnoreCase);
    private readonly object _stateLock = new();

    private HttpListener? _listener;
    private CancellationTokenSource? _cancellation;
    private Task? _listenerTask;
    private BridgeWorkbookSnapshot? _workbook;
    private BridgeAppContext _context = new(null, null, null, null);
    private string _statusDescription = "Bridge stopped.";

    public EmbeddedOfficeBridgeService(IAppLogger logger)
        : this(logger, typeof(EmbeddedOfficeBridgeService).Assembly)
    {
    }

    public EmbeddedOfficeBridgeService(IAppLogger logger, Assembly assetAssembly)
    {
        _logger = logger;
        _assetAssembly = assetAssembly;
    }

    public string Name => "Embedded Office.js Bridge";

    public bool IsRunning => _listener?.IsListening == true;

    public Uri? BaseUri { get; private set; }

    public Uri? SpreadsheetUri => BaseUri == null ? null : new Uri(BaseUri, "spreadsheet/index.html");

    public Uri? WordTaskPaneUri => BaseUri == null ? null : new Uri(BaseUri, "word/taskpane.html");

    public int ConnectedWordClients => _wordClients.Count;

    public string StatusDescription => _statusDescription;

    public event EventHandler<BridgeWorkbookSaveRequestedEventArgs>? WorkbookSaveRequested;

    public void Start()
    {
        if (IsRunning)
            return;

        int port = FindAvailablePort();
        BaseUri = new Uri($"http://127.0.0.1:{port}/");

        _listener = new HttpListener();
        _listener.Prefixes.Add(BaseUri.AbsoluteUri);
        _listener.Start();

        _cancellation = new CancellationTokenSource();
        _listenerTask = Task.Run(() => ListenAsync(_cancellation.Token));

        string manifestPath = InstallAddInManifest();
        _statusDescription = $"Bridge running at {BaseUri}. Word add-in manifest: {manifestPath}";
    }

    public void PublishWorkbook(BridgeWorkbookSnapshot workbook)
    {
        lock (_stateLock)
            _workbook = workbook;
    }

    public void PublishContext(BridgeAppContext context)
    {
        lock (_stateLock)
            _context = context;
    }

    public void OpenWordDocument(string path)
    {
        if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
            return;

        try
        {
            if (OperatingSystem.IsMacOS())
            {
                var startInfo = new ProcessStartInfo("open")
                {
                    UseShellExecute = false
                };
                startInfo.ArgumentList.Add("-a");
                startInfo.ArgumentList.Add("Microsoft Word");
                startInfo.ArgumentList.Add(path);
                Process.Start(startInfo);
                return;
            }

            Process.Start(new ProcessStartInfo(path)
            {
                UseShellExecute = true
            });
        }
        catch (Exception ex)
        {
            _logger.Warning($"Could not open Word document '{path}': {ex.Message}");
        }
    }

    public async Task SendWordCommandAsync(BridgeWordCommand command, CancellationToken cancellationToken = default)
    {
        if (_wordClients.IsEmpty && RequiresConnectedWord(command))
            throw new InvalidOperationException("Open Word, choose Home > Add-ins > H2 Word Bridge, then try again.");

        await BroadcastWordCommandAsync(command, null, cancellationToken);
    }

    public async Task<BridgeWordCommandResult> SendWordCommandForResultAsync(
        BridgeWordCommand command,
        CancellationToken cancellationToken = default)
    {
        if (_wordClients.IsEmpty && RequiresConnectedWord(command))
            throw new InvalidOperationException("Open Word, choose Home > Add-ins > H2 Word Bridge, then try again.");

        string commandId = Guid.NewGuid().ToString("N");
        var completion = new TaskCompletionSource<BridgeWordCommandResult>(
            TaskCreationOptions.RunContinuationsAsynchronously);
        if (!_pendingWordCommands.TryAdd(commandId, completion))
            throw new InvalidOperationException("Could not register Word bridge command.");

        try
        {
            await BroadcastWordCommandAsync(command, commandId, cancellationToken);
            return await completion.Task.WaitAsync(WordCommandTimeout, cancellationToken);
        }
        catch (TimeoutException ex)
        {
            throw new TimeoutException("Word add-in did not respond to the H2 update command.", ex);
        }
        finally
        {
            _pendingWordCommands.TryRemove(commandId, out _);
        }
    }

    private async Task BroadcastWordCommandAsync(
        BridgeWordCommand command,
        string? commandId,
        CancellationToken cancellationToken)
    {
        byte[] payload = JsonSerializer.SerializeToUtf8Bytes(new
        {
            source = "H2.Desktop",
            commandId,
            command
        }, JsonOptions);

        foreach ((Guid id, WebSocket socket) in _wordClients.ToArray())
        {
            if (socket.State != WebSocketState.Open)
            {
                RemoveClient(id, socket);
                continue;
            }

            try
            {
                await socket.SendAsync(payload, WebSocketMessageType.Text, true, cancellationToken);
            }
            catch (Exception ex)
            {
                _logger.Warning($"Could not send Word bridge command: {ex.Message}");
                RemoveClient(id, socket);
            }
        }
    }

    public void Dispose()
    {
        try
        {
            _cancellation?.Cancel();
            _listener?.Stop();
            _listener?.Close();
        }
        catch
        {
        }

        foreach ((Guid id, WebSocket socket) in _wordClients.ToArray())
            RemoveClient(id, socket);

        _cancellation?.Dispose();
    }

    private async Task ListenAsync(CancellationToken cancellationToken)
    {
        while (!cancellationToken.IsCancellationRequested && _listener?.IsListening == true)
        {
            try
            {
                HttpListenerContext context = await _listener.GetContextAsync().WaitAsync(cancellationToken);
                _ = Task.Run(() => HandleContextAsync(context, cancellationToken), CancellationToken.None);
            }
            catch (OperationCanceledException)
            {
                break;
            }
            catch (ObjectDisposedException)
            {
                break;
            }
            catch (HttpListenerException)
            {
                break;
            }
            catch (Exception ex)
            {
                _logger.Error("Office bridge listener failed.", ex);
            }
        }
    }

    private async Task HandleContextAsync(HttpListenerContext context, CancellationToken cancellationToken)
    {
        try
        {
            context.Response.Headers["Cache-Control"] = "no-store";
            string path = Uri.UnescapeDataString(context.Request.Url?.AbsolutePath.TrimStart('/') ?? string.Empty);

            if (context.Request.IsWebSocketRequest && path.Equals("wordbridge", StringComparison.OrdinalIgnoreCase))
            {
                await HandleWordWebSocketAsync(context, cancellationToken);
                return;
            }

            if (string.IsNullOrWhiteSpace(path))
            {
                context.Response.Redirect("/spreadsheet/index.html");
                context.Response.Close();
                return;
            }

            if (path.Equals("api/workbook", StringComparison.OrdinalIgnoreCase) &&
                context.Request.HttpMethod.Equals("GET", StringComparison.OrdinalIgnoreCase))
            {
                await WriteJsonAsync(context.Response, GetWorkbookSnapshot(), cancellationToken);
                return;
            }

            if (path.Equals("api/context", StringComparison.OrdinalIgnoreCase) &&
                context.Request.HttpMethod.Equals("GET", StringComparison.OrdinalIgnoreCase))
            {
                await WriteJsonAsync(context.Response, new
                {
                    context = GetContextSnapshot(),
                    bridge = new
                    {
                        isRunning = IsRunning,
                        baseUri = BaseUri?.AbsoluteUri,
                        spreadsheetUri = SpreadsheetUri?.AbsoluteUri,
                        wordTaskPaneUri = WordTaskPaneUri?.AbsoluteUri,
                        connectedWordClients = ConnectedWordClients,
                        statusDescription = StatusDescription
                    }
                }, cancellationToken);
                return;
            }

            if (path.Equals("api/workbook/save", StringComparison.OrdinalIgnoreCase) &&
                context.Request.HttpMethod.Equals("POST", StringComparison.OrdinalIgnoreCase))
            {
                await HandleWorkbookSaveAsync(context, cancellationToken);
                return;
            }

            if (path.Equals("api/open-word", StringComparison.OrdinalIgnoreCase) &&
                context.Request.HttpMethod.Equals("POST", StringComparison.OrdinalIgnoreCase))
            {
                string? wordPath = GetContextSnapshot().WordPath;
                if (!string.IsNullOrWhiteSpace(wordPath))
                    OpenWordDocument(wordPath);

                await WriteJsonAsync(context.Response, new { ok = true }, cancellationToken);
                return;
            }

            if (path.Equals("manifest.xml", StringComparison.OrdinalIgnoreCase))
            {
                await WriteTextAsync(context.Response, BuildManifestXml(), "application/xml; charset=utf-8", cancellationToken);
                return;
            }

            await ServeStaticResourceAsync(context.Response, path, cancellationToken);
        }
        catch (Exception ex)
        {
            _logger.Error("Office bridge request failed.", ex);
            await WriteErrorAsync(context.Response, ex, cancellationToken);
        }
    }

    private async Task HandleWorkbookSaveAsync(HttpListenerContext context, CancellationToken cancellationToken)
    {
        using var reader = new StreamReader(context.Request.InputStream, context.Request.ContentEncoding ?? Encoding.UTF8);
        string body = await reader.ReadToEndAsync(cancellationToken);
        BridgeWorkbookSnapshot? workbook = JsonSerializer.Deserialize<BridgeWorkbookSnapshot>(body, JsonOptions);
        if (workbook == null)
            throw new InvalidDataException("Workbook payload is invalid.");

        PublishWorkbook(workbook);
        await RaiseWorkbookSaveRequestedAsync(workbook);
        await WriteJsonAsync(context.Response, new { ok = true }, cancellationToken);
    }

    private async Task HandleWordWebSocketAsync(HttpListenerContext context, CancellationToken cancellationToken)
    {
        HttpListenerWebSocketContext webSocketContext = await context.AcceptWebSocketAsync(null);
        Guid id = Guid.NewGuid();
        WebSocket socket = webSocketContext.WebSocket;
        _wordClients[id] = socket;

        try
        {
            byte[] buffer = new byte[4096];
            while (!cancellationToken.IsCancellationRequested && socket.State == WebSocketState.Open)
            {
                using var message = new MemoryStream();
                WebSocketReceiveResult result;
                do
                {
                    result = await socket.ReceiveAsync(buffer, cancellationToken);
                    if (result.MessageType == WebSocketMessageType.Close)
                        break;

                    if (result.MessageType == WebSocketMessageType.Text && result.Count > 0)
                        message.Write(buffer, 0, result.Count);
                }
                while (!result.EndOfMessage);

                if (result.MessageType == WebSocketMessageType.Close)
                    break;

                if (message.Length > 0)
                    ProcessWordBridgeMessage(Encoding.UTF8.GetString(message.ToArray()));
            }
        }
        catch (OperationCanceledException)
        {
        }
        catch (Exception ex)
        {
            _logger.Warning($"Word bridge socket closed: {ex.Message}");
        }
        finally
        {
            RemoveClient(id, socket);
        }
    }

    private void ProcessWordBridgeMessage(string message)
    {
        try
        {
            WordBridgeCommandResultEnvelope? envelope =
                JsonSerializer.Deserialize<WordBridgeCommandResultEnvelope>(message, JsonOptions);
            if (envelope == null ||
                !string.Equals(envelope.Type, "commandResult", StringComparison.OrdinalIgnoreCase) ||
                string.IsNullOrWhiteSpace(envelope.CommandId))
            {
                return;
            }

            var result = new BridgeWordCommandResult(
                envelope.TotalFields,
                envelope.UpdatedFields,
                envelope.Results ?? [],
                envelope.Message,
                envelope.Sections);

            if (_pendingWordCommands.TryRemove(envelope.CommandId, out TaskCompletionSource<BridgeWordCommandResult>? completion))
                completion.TrySetResult(result);
        }
        catch (Exception ex)
        {
            _logger.Warning($"Could not read Word bridge message: {ex.Message}");
        }
    }

    private async Task RaiseWorkbookSaveRequestedAsync(BridgeWorkbookSnapshot workbook)
    {
        void Raise() => WorkbookSaveRequested?.Invoke(this, new BridgeWorkbookSaveRequestedEventArgs(workbook));

        if (Dispatcher.UIThread.CheckAccess())
            Raise();
        else
            await Dispatcher.UIThread.InvokeAsync(Raise);
    }

    private BridgeWorkbookSnapshot GetWorkbookSnapshot()
    {
        lock (_stateLock)
        {
            return _workbook ?? new BridgeWorkbookSnapshot(
                string.Empty,
                "Sheet1",
                ["Field", "Value"],
                []);
        }
    }

    private BridgeAppContext GetContextSnapshot()
    {
        lock (_stateLock)
            return _context;
    }

    private async Task ServeStaticResourceAsync(HttpListenerResponse response, string path, CancellationToken cancellationToken)
    {
        string resourcePath = "MacBridgeAssets/" + path.Replace('\\', '/');
        await using Stream? stream =
            _assetAssembly.GetManifestResourceStream(resourcePath) ??
            _assetAssembly.GetManifestResourceStream(resourcePath.Replace('/', '\\'));
        if (stream == null)
        {
            response.StatusCode = (int)HttpStatusCode.NotFound;
            await WriteTextAsync(response, $"Not found: {path}", "text/plain; charset=utf-8", cancellationToken);
            return;
        }

        response.ContentType = ContentTypeForPath(path);
        response.ContentLength64 = stream.Length;
        await stream.CopyToAsync(response.OutputStream, cancellationToken);
        response.Close();
    }

    private static async Task WriteJsonAsync(HttpListenerResponse response, object value, CancellationToken cancellationToken)
    {
        byte[] payload = JsonSerializer.SerializeToUtf8Bytes(value, JsonOptions);
        response.ContentType = "application/json; charset=utf-8";
        response.ContentLength64 = payload.Length;
        await response.OutputStream.WriteAsync(payload, cancellationToken);
        response.Close();
    }

    private static async Task WriteTextAsync(HttpListenerResponse response, string value, string contentType, CancellationToken cancellationToken)
    {
        byte[] payload = Encoding.UTF8.GetBytes(value);
        response.ContentType = contentType;
        response.ContentLength64 = payload.Length;
        await response.OutputStream.WriteAsync(payload, cancellationToken);
        response.Close();
    }

    private static async Task WriteErrorAsync(HttpListenerResponse response, Exception exception, CancellationToken cancellationToken)
    {
        if (!response.OutputStream.CanWrite)
            return;

        response.StatusCode = (int)HttpStatusCode.InternalServerError;
        await WriteTextAsync(response, exception.Message, "text/plain; charset=utf-8", cancellationToken);
    }

    private void RemoveClient(Guid id, WebSocket socket)
    {
        _wordClients.TryRemove(id, out _);
        try
        {
            socket.Dispose();
        }
        catch
        {
        }

        if (_wordClients.IsEmpty)
            FailPendingWordCommands(new IOException("Word bridge disconnected before the command finished."));
    }

    private void FailPendingWordCommands(Exception exception)
    {
        foreach ((string commandId, TaskCompletionSource<BridgeWordCommandResult> completion) in _pendingWordCommands.ToArray())
        {
            if (_pendingWordCommands.TryRemove(commandId, out _))
                completion.TrySetException(exception);
        }
    }

    private static bool RequiresConnectedWord(BridgeWordCommand command)
        => command.Type.Equals("insertMergeField", StringComparison.OrdinalIgnoreCase) ||
           command.Type.Equals("updateMergeFields", StringComparison.OrdinalIgnoreCase) ||
           command.Type.Equals("applyFieldColor", StringComparison.OrdinalIgnoreCase) ||
           command.Type.Equals("migrateLegacyFields", StringComparison.OrdinalIgnoreCase) ||
           command.Type.Equals("toggleFieldCodes", StringComparison.OrdinalIgnoreCase) ||
           command.Type.Equals("getMergeFields", StringComparison.OrdinalIgnoreCase) ||
           command.Type.Equals("updateMergeField", StringComparison.OrdinalIgnoreCase) ||
           command.Type.Equals("getSelectedMergeField", StringComparison.OrdinalIgnoreCase) ||
           command.Type.Equals("getSections", StringComparison.OrdinalIgnoreCase) ||
           command.Type.Equals("navigateSection", StringComparison.OrdinalIgnoreCase) ||
           command.Type.Equals("navigateMergeField", StringComparison.OrdinalIgnoreCase);

    private string InstallAddInManifest()
    {
        string manifest = BuildManifestXml();
        string appDataPath = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
            "H2",
            "OfficeAddin",
            "H2WordBridge.xml");
        Directory.CreateDirectory(Path.GetDirectoryName(appDataPath)!);
        File.WriteAllText(appDataPath, manifest, Encoding.UTF8);

        if (!OperatingSystem.IsMacOS())
            return appDataPath;

        try
        {
            string home = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
            string wefFolder = Path.Combine(home, "Library", "Containers", "com.microsoft.Word", "Data", "Documents", "wef");
            Directory.CreateDirectory(wefFolder);
            string wefPath = Path.Combine(wefFolder, "H2WordBridge.xml");
            File.WriteAllText(wefPath, manifest, Encoding.UTF8);
            return wefPath;
        }
        catch (Exception ex)
        {
            _logger.Warning($"Could not install Word add-in manifest into WEF folder: {ex.Message}");
            return appDataPath;
        }
    }

    private string BuildManifestXml()
    {
        string baseUrl = (BaseUri ?? new Uri("http://127.0.0.1:19191/")).AbsoluteUri.TrimEnd('/');
        string taskPaneUrl = $"{baseUrl}/word/taskpane.html";
        string iconUrl = $"{baseUrl}/word/icon.ico";

        return $$"""
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1"
           xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
           xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0"
           xmlns:ov="http://schemas.microsoft.com/office/taskpaneappversionoverrides"
           xsi:type="TaskPaneApp">
  <Id>38f55127-73b5-4ff7-90fe-073375cd66d2</Id>
  <Version>2.0.0.0</Version>
  <ProviderName>H2</ProviderName>
  <DefaultLocale>vi-VN</DefaultLocale>
  <DisplayName DefaultValue="H2 Word Bridge"/>
  <Description DefaultValue="Bridge between H2 Ver2 and Microsoft Word."/>
  <IconUrl DefaultValue="{{SecurityElement.Escape(iconUrl)}}"/>
  <HighResolutionIconUrl DefaultValue="{{SecurityElement.Escape(iconUrl)}}"/>
  <SupportUrl DefaultValue="{{SecurityElement.Escape(taskPaneUrl)}}"/>
  <AppDomains>
    <AppDomain>{{SecurityElement.Escape(baseUrl)}}</AppDomain>
  </AppDomains>
  <Hosts>
    <Host Name="Document"/>
  </Hosts>
  <Requirements>
    <Sets DefaultMinVersion="1.1">
      <Set Name="WordApi" MinVersion="1.1"/>
    </Sets>
  </Requirements>
  <DefaultSettings>
    <SourceLocation DefaultValue="{{SecurityElement.Escape(taskPaneUrl)}}"/>
  </DefaultSettings>
  <Permissions>ReadWriteDocument</Permissions>
  <VersionOverrides xmlns="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="VersionOverridesV1_0">
    <Hosts>
      <Host xsi:type="Document">
        <DesktopFormFactor>
          <GetStarted>
            <Title resid="GetStarted.Title"/>
            <Description resid="GetStarted.Description"/>
            <LearnMoreUrl resid="GetStarted.Url"/>
          </GetStarted>
          <ExtensionPoint xsi:type="PrimaryCommandSurface">
            <OfficeTab id="TabHome">
              <Group id="H2.Group">
                <Label resid="H2.Group.Label"/>
                <Icon>
                  <bt:Image size="16" resid="H2.Icon.16"/>
                  <bt:Image size="32" resid="H2.Icon.32"/>
                  <bt:Image size="80" resid="H2.Icon.80"/>
                </Icon>
                <Control xsi:type="Button" id="H2.OpenPane">
                  <Label resid="H2.OpenPane.Label"/>
                  <Supertip>
                    <Title resid="H2.OpenPane.Label"/>
                    <Description resid="H2.OpenPane.Tooltip"/>
                  </Supertip>
                  <Icon>
                    <bt:Image size="16" resid="H2.Icon.16"/>
                    <bt:Image size="32" resid="H2.Icon.32"/>
                    <bt:Image size="80" resid="H2.Icon.80"/>
                  </Icon>
                  <Action xsi:type="ShowTaskpane">
                    <TaskpaneId>H2.WordBridge</TaskpaneId>
                    <SourceLocation resid="H2.Taskpane.Url"/>
                  </Action>
                </Control>
              </Group>
            </OfficeTab>
          </ExtensionPoint>
        </DesktopFormFactor>
      </Host>
    </Hosts>
    <Resources>
      <bt:Images>
        <bt:Image id="H2.Icon.16" DefaultValue="{{SecurityElement.Escape(iconUrl)}}"/>
        <bt:Image id="H2.Icon.32" DefaultValue="{{SecurityElement.Escape(iconUrl)}}"/>
        <bt:Image id="H2.Icon.80" DefaultValue="{{SecurityElement.Escape(iconUrl)}}"/>
      </bt:Images>
      <bt:Urls>
        <bt:Url id="H2.Taskpane.Url" DefaultValue="{{SecurityElement.Escape(taskPaneUrl)}}"/>
        <bt:Url id="GetStarted.Url" DefaultValue="{{SecurityElement.Escape(taskPaneUrl)}}"/>
      </bt:Urls>
      <bt:ShortStrings>
        <bt:String id="H2.Group.Label" DefaultValue="H2"/>
        <bt:String id="H2.OpenPane.Label" DefaultValue="H2 Bridge"/>
        <bt:String id="GetStarted.Title" DefaultValue="H2 Word Bridge"/>
      </bt:ShortStrings>
      <bt:LongStrings>
        <bt:String id="H2.OpenPane.Tooltip" DefaultValue="Connect Word to H2 Ver2."/>
        <bt:String id="GetStarted.Description" DefaultValue="Open the H2 task pane to receive merge fields from H2 Ver2."/>
      </bt:LongStrings>
    </Resources>
  </VersionOverrides>
</OfficeApp>
""";
    }

    private static int FindAvailablePort()
    {
        var listener = new TcpListener(IPAddress.Loopback, 0);
        listener.Start();
        try
        {
            return ((IPEndPoint)listener.LocalEndpoint).Port;
        }
        finally
        {
            listener.Stop();
        }
    }

    private static string ContentTypeForPath(string path)
    {
        string extension = Path.GetExtension(path).ToLowerInvariant();
        return extension switch
        {
            ".html" => "text/html; charset=utf-8",
            ".js" => "application/javascript; charset=utf-8",
            ".mjs" => "application/javascript; charset=utf-8",
            ".css" => "text/css; charset=utf-8",
            ".json" => "application/json; charset=utf-8",
            ".png" => "image/png",
            ".gif" => "image/gif",
            ".jpg" or ".jpeg" => "image/jpeg",
            ".svg" => "image/svg+xml",
            ".ico" => "image/x-icon",
            ".ttf" => "font/ttf",
            ".otf" => "font/otf",
            ".woff" => "font/woff",
            ".woff2" => "font/woff2",
            ".eot" => "application/vnd.ms-fontobject",
            _ => "application/octet-stream"
        };
    }

    private sealed record WordBridgeCommandResultEnvelope(
        string? Type,
        string? CommandId,
        int TotalFields,
        int UpdatedFields,
        IReadOnlyList<BridgeWordFieldResult>? Results,
        string? Message,
        IReadOnlyList<BridgeWordSectionResult>? Sections);
}
