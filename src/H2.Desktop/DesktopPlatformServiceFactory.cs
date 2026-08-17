using System;
using H2.AppServices;
using H2.Desktop.Services;
using H2.WindowsServices;

namespace H2.Desktop;

public static class DesktopPlatformServiceFactory
{
    public static PlatformServiceSet Create()
    {
        PlatformServiceSet defaults = PlatformServiceFactory.CreateDefault();
        IOfficeBridgeService? bridge = TryStartBridge(defaults.Logger);

        if (!OperatingSystem.IsWindows())
        {
            return defaults with
            {
                WordIntegration = bridge == null
                    ? defaults.WordIntegration
                    : new OfficeJsWordBridgeIntegration(new OfflineWordIntegration(), bridge),
                OfficeBridge = bridge
            };
        }

        return defaults with
        {
            WordIntegration = new CompositeWordFieldIntegration(
                new OfflineWordIntegration(),
                new WindowsWordComIntegration(defaults.Logger)),
            OfficeBridge = bridge
        };
    }

    private static IOfficeBridgeService? TryStartBridge(IAppLogger logger)
    {
        try
        {
            var bridge = new EmbeddedOfficeBridgeService(logger);
            bridge.Start();
            return bridge;
        }
        catch (Exception ex)
        {
            logger.Warning($"Could not start Office bridge: {ex.Message}");
            return null;
        }
    }
}
