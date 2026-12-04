using System.IO.Ports;

namespace inViaSystemTest;

internal sealed class SerialPoduleClient
{
    private readonly int _portNumber;
    private readonly int _baudRate;

    public SerialPoduleClient(int portNumber, int baudRate)
    {
        _portNumber = portNumber;
        _baudRate = baudRate;
    }

    public Task<byte[]> ReadPoduleVersionAsync(CancellationToken cancellationToken = default) =>
        Task.Run(() => ReadPoduleVersion(cancellationToken), cancellationToken);

    private byte[] ReadPoduleVersion(CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (_portNumber < 1)
            throw new InvalidOperationException("The serial port number must be greater than zero.");
        if (_baudRate < 1)
            throw new InvalidOperationException("The serial baud rate must be greater than zero.");

        using var port = new SerialPort($"COM{_portNumber}", _baudRate, Parity.None, 8, StopBits.One)
        {
            RtsEnable = true,
            ReadTimeout = 200,
            WriteTimeout = 200
        };
        port.Open();
        if (port.BytesToRead > 0)
            _ = port.ReadExisting();

        var request = new byte[] { 35, 140, 24, 0, (byte)(35 + 140 + 24) };
        port.Write(request, 0, request.Length);

        var response = new byte[5];
        var received = 0;
        var deadline = Environment.TickCount64 + 200;
        while (received < response.Length && Environment.TickCount64 < deadline)
        {
            cancellationToken.ThrowIfCancellationRequested();
            try
            {
                received += port.Read(response, received, response.Length - received);
            }
            catch (TimeoutException)
            {
                break;
            }
        }

        if (received != response.Length)
            throw new TimeoutException($"Timed out waiting for the five-byte serial response ({received} bytes received).");
        return response;
    }
}
