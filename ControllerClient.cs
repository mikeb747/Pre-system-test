namespace inViaSystemTest;

internal sealed class ControllerClient : IAsyncDisposable
{
    private readonly SemaphoreSlim _exchangeLock = new(1, 1);
    private readonly bool _simulation;
    private FtdiD2xx.FtdiSession? _session;
    private byte _simulatedRelayBits;

    public ControllerClient(bool simulation) => _simulation = simulation;

    public bool IsSimulation => _simulation;
    public bool IsConnected => _simulation || _session is not null;

    public async Task ConnectAsync(CancellationToken cancellationToken = default)
    {
        if (_simulation || _session is not null)
            return;

        _session = await Task.Run(() =>
        {
            cancellationToken.ThrowIfCancellationRequested();
            var devices = FtdiD2xx.GetDevices();
            var failures = new List<string>();
            foreach (var description in new[] { "SEMSCA", "MSC20" })
            {
                try
                {
                    return FtdiD2xx.OpenByDescription(description);
                }
                catch (Exception exception) when (exception is IOException or DllNotFoundException or EntryPointNotFoundException)
                {
                    failures.Add($"{description}: {exception.Message}");
                }
            }

            var present = devices.Count == 0
                ? "No FTDI devices were listed."
                : "Detected: " + string.Join(", ", devices.Select(device => device.Description.Trim()));
            throw new IOException($"No supported USB controller was detected. {present} {string.Join(" | ", failures)}");
        }, cancellationToken).ConfigureAwait(false);
    }

    public async Task<byte[]> ExchangeAsync(byte address, byte command, byte data1, byte data2,
        CancellationToken cancellationToken = default)
    {
        await _exchangeLock.WaitAsync(cancellationToken).ConfigureAwait(false);
        try
        {
            if (_simulation)
                return Simulate(address, command, data1, data2);

            var session = _session ?? throw new InvalidOperationException("The FTDI controller is not connected.");
            return await Task.Run(() => session.Exchange(address, command, data1, data2), cancellationToken)
                .ConfigureAwait(false);
        }
        finally
        {
            _exchangeLock.Release();
        }
    }

    private byte[] Simulate(byte address, byte command, byte data1, byte data2)
    {
        var response = new byte[8];
        response[2] = address;
        response[3] = command;
        if (command == 137)
        {
            response[4] = 5;
            response[5] = 1;
        }
        else if (command == 128)
        {
            response[4] = address == 6 && data2 == 1 ? (byte)221 : (byte)0;
            response[5] = address == 6 ? (byte)3 : (byte)27;
        }
        else if (command == 130 && address == 6)
        {
            _simulatedRelayBits = data1 == 170 && data2 == 170 ? (byte)15 : (byte)0;
        }
        else if (command == 132 && address == 6)
        {
            response[4] = _simulatedRelayBits;
        }
        else if (command == 140 && address == 7)
        {
            response[4] = 18;
            response[5] = 4;
        }

        return response;
    }

    public async ValueTask DisposeAsync()
    {
        await _exchangeLock.WaitAsync().ConfigureAwait(false);
        var session = _session;
        _session = null;
        try
        {
            if (session is not null)
                await Task.Run(session.Dispose).ConfigureAwait(false);
        }
        finally
        {
            _exchangeLock.Release();
            _exchangeLock.Dispose();
        }
    }
}
