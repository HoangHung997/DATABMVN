using System;
using System.Collections.Concurrent;
using System.Threading;
using System.Threading.Tasks;

namespace H2.Desktop.Services;

internal sealed class LibreOfficeKitNativeThread : IDisposable
{
    private readonly BlockingCollection<Action> _work = new();
    private readonly Thread _thread;
    private readonly ManualResetEventSlim _started = new(false);
    private int _threadId;
    private bool _disposed;

    public LibreOfficeKitNativeThread()
    {
        _thread = new Thread(Run)
        {
            IsBackground = true,
            Name = "H2 LibreOfficeKit native executor"
        };
        _thread.Start();
        _started.Wait();
    }

    public bool IsCurrentThread => Environment.CurrentManagedThreadId == _threadId;

    public T Invoke<T>(Func<T> action)
    {
        ObjectDisposedException.ThrowIf(_disposed, this);
        if (IsCurrentThread)
            return action();

        var completion = new TaskCompletionSource<T>(TaskCreationOptions.RunContinuationsAsynchronously);
        _work.Add(() =>
        {
            try
            {
                completion.TrySetResult(action());
            }
            catch (Exception exception)
            {
                completion.TrySetException(exception);
            }
        });
        return completion.Task.GetAwaiter().GetResult();
    }

    public Task InvokeAsync(Action action, CancellationToken cancellationToken)
    {
        ObjectDisposedException.ThrowIf(_disposed, this);
        if (IsCurrentThread)
        {
            cancellationToken.ThrowIfCancellationRequested();
            action();
            return Task.CompletedTask;
        }

        var completion = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        _work.Add(() =>
        {
            if (cancellationToken.IsCancellationRequested)
            {
                completion.TrySetCanceled(cancellationToken);
                return;
            }

            try
            {
                action();
                completion.TrySetResult();
            }
            catch (Exception exception)
            {
                completion.TrySetException(exception);
            }
        }, cancellationToken);
        return completion.Task;
    }

    public void Dispose()
    {
        if (_disposed)
            return;

        _disposed = true;
        _work.CompleteAdding();
        if (!IsCurrentThread)
            _thread.Join(TimeSpan.FromSeconds(10));
        _work.Dispose();
        _started.Dispose();
    }

    private void Run()
    {
        _threadId = Environment.CurrentManagedThreadId;
        _started.Set();
        foreach (Action action in _work.GetConsumingEnumerable())
            action();
    }
}
