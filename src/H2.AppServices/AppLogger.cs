using System.Diagnostics;

namespace H2.AppServices;

public interface IAppLogger
{
    void Info(string message);

    void Warning(string message, Exception? exception = null);

    void Error(string message, Exception? exception = null);
}

public sealed class TraceAppLogger : IAppLogger
{
    public void Info(string message)
        => Trace.TraceInformation(message);

    public void Warning(string message, Exception? exception = null)
        => Trace.TraceWarning(Format(message, exception));

    public void Error(string message, Exception? exception = null)
        => Trace.TraceError(Format(message, exception));

    private static string Format(string message, Exception? exception)
        => exception == null ? message : $"{message} {exception.GetType().Name}: {exception.Message}";
}

public sealed class NullAppLogger : IAppLogger
{
    public static NullAppLogger Instance { get; } = new();

    private NullAppLogger()
    {
    }

    public void Info(string message)
    {
    }

    public void Warning(string message, Exception? exception = null)
    {
    }

    public void Error(string message, Exception? exception = null)
    {
    }
}

