using System.Runtime.InteropServices;
using System.Text;

namespace inViaSystemTest;

internal static class FtdiD2xx
{
    private const string LibraryName = "ftd2xx.dll";

    [DllImport(LibraryName, EntryPoint = "FT_Open", CallingConvention = CallingConvention.StdCall)]
    private static extern uint FT_Open(uint deviceNumber, out IntPtr handle);

    [DllImport(LibraryName, EntryPoint = "FT_OpenEx", CallingConvention = CallingConvention.StdCall, CharSet = CharSet.Ansi)]
    private static extern uint FT_OpenEx(string argument, uint flags, out IntPtr handle);

    [DllImport(LibraryName, EntryPoint = "FT_Close", CallingConvention = CallingConvention.StdCall)]
    private static extern uint FT_Close(IntPtr handle);

    [DllImport(LibraryName, EntryPoint = "FT_Read", CallingConvention = CallingConvention.StdCall)]
    private static extern uint FT_Read(IntPtr handle, [Out] byte[] buffer, uint bufferSize, out uint bytesReturned);

    [DllImport(LibraryName, EntryPoint = "FT_Write", CallingConvention = CallingConvention.StdCall)]
    private static extern uint FT_Write(IntPtr handle, byte[] buffer, uint bufferSize, out uint bytesWritten);

    [DllImport(LibraryName, EntryPoint = "FT_ResetDevice", CallingConvention = CallingConvention.StdCall)]
    private static extern uint FT_ResetDevice(IntPtr handle);

    [DllImport(LibraryName, EntryPoint = "FT_SetTimeouts", CallingConvention = CallingConvention.StdCall)]
    private static extern uint FT_SetTimeouts(IntPtr handle, uint readTimeout, uint writeTimeout);

    [DllImport(LibraryName, EntryPoint = "FT_GetStatus", CallingConvention = CallingConvention.StdCall)]
    private static extern uint FT_GetStatus(IntPtr handle, out uint receiveBytes, out uint transmitBytes, out uint events);

    [DllImport(LibraryName, EntryPoint = "FT_SetLatencyTimer", CallingConvention = CallingConvention.StdCall)]
    private static extern uint FT_SetLatencyTimer(IntPtr handle, byte latency);

    [DllImport(LibraryName, EntryPoint = "FT_GetLatencyTimer", CallingConvention = CallingConvention.StdCall)]
    private static extern uint FT_GetLatencyTimer(IntPtr handle, out byte latency);

    [DllImport(LibraryName, EntryPoint = "FT_CreateDeviceInfoList", CallingConvention = CallingConvention.StdCall)]
    private static extern uint FT_CreateDeviceInfoList(out uint deviceCount);

    [DllImport(LibraryName, EntryPoint = "FT_GetDeviceInfoDetail", CallingConvention = CallingConvention.StdCall, CharSet = CharSet.Ansi)]
    private static extern uint FT_GetDeviceInfoDetail(uint index, out uint flags, out uint deviceType, out uint id,
        out uint locationId, StringBuilder serialNumber, StringBuilder description, out IntPtr handle);

    private const uint FtOk = 0;
    private const uint OpenFlagBySerialNumber = 1;
    private const uint OpenFlagByDescription = 2;
    private const uint OpenFlagByLocation = 4;

    public static FtdiSession OpenByDescription(string description)
    {
        var status = FT_OpenEx(description, OpenFlagByDescription, out var handle);
        Check(status, $"FT_OpenEx({description})");
        try
        {
            Initialize(handle);
            return new FtdiSession(handle);
        }
        catch
        {
            _ = FT_Close(handle);
            throw;
        }
    }

    public static FtdiSession OpenBySerialNumber(string serialNumber)
    {
        var status = FT_OpenEx(serialNumber, OpenFlagBySerialNumber, out var handle);
        Check(status, "FT_OpenEx(serial number)");
        try
        {
            Initialize(handle);
            return new FtdiSession(handle);
        }
        catch
        {
            _ = FT_Close(handle);
            throw;
        }
    }

    public static FtdiSession OpenByIndex(uint deviceNumber)
    {
        var status = FT_Open(deviceNumber, out var handle);
        Check(status, "FT_Open");
        try
        {
            Initialize(handle);
            return new FtdiSession(handle);
        }
        catch
        {
            _ = FT_Close(handle);
            throw;
        }
    }

    public static IReadOnlyList<(string SerialNumber, string Description, uint Flags)> GetDevices()
    {
        Check(FT_CreateDeviceInfoList(out var count), "FT_CreateDeviceInfoList");
        var devices = new List<(string, string, uint)>((int)count);
        for (uint index = 0; index < count; index++)
        {
            var serial = new StringBuilder(16);
            var description = new StringBuilder(64);
            Check(FT_GetDeviceInfoDetail(index, out var flags, out _, out _, out _, serial, description, out _),
                $"FT_GetDeviceInfoDetail({index})");
            devices.Add((serial.ToString().TrimEnd('\0'), description.ToString().TrimEnd('\0'), flags));
        }

        return devices;
    }

    private static void Initialize(IntPtr handle)
    {
        Check(FT_SetTimeouts(handle, 500, 500), "FT_SetTimeouts");
        Check(FT_SetLatencyTimer(handle, 2), "FT_SetLatencyTimer");
        Check(FT_GetLatencyTimer(handle, out _), "FT_GetLatencyTimer");
    }

    private static void Check(uint status, string operation)
    {
        if (status != FtOk)
            throw new IOException($"{operation} failed with FT_STATUS {status}.");
    }

    internal sealed class FtdiSession : IDisposable
    {
        private IntPtr _handle;

        internal FtdiSession(IntPtr handle) => _handle = handle;

        public byte[] Exchange(byte address, byte command, byte data1, byte data2)
        {
            if (_handle == IntPtr.Zero)
                throw new ObjectDisposedException(nameof(FtdiSession));

            DrainReceiveBuffer();
            var checksum = unchecked((byte)(address + command + data1 + data2));
            var request = new byte[] { 0, 0, address, command, data1, data2, checksum, 0 };
            Check(FT_Write(_handle, request, (uint)request.Length, out var written), "FT_Write");
            if (written != request.Length)
                throw new IOException($"FT_Write sent {written} of {request.Length} bytes.");

            // An unanswered address is normal during a scan; the legacy fixed-width buffer stayed space-filled.
            var response = Enumerable.Repeat((byte)' ', 8).ToArray();
            Check(FT_Read(_handle, response, (uint)response.Length, out _), "FT_Read");
            return response;
        }

        private void DrainReceiveBuffer()
        {
            Check(FT_GetStatus(_handle, out var receiveBytes, out _, out _), "FT_GetStatus");
            while (receiveBytes > 0)
            {
                var discard = new byte[Math.Min(receiveBytes, 256)];
                Check(FT_Read(_handle, discard, (uint)discard.Length, out var read), "FT_Read (clear stale data)");
                if (read == 0)
                    break;
                receiveBytes = read >= receiveBytes ? 0 : receiveBytes - read;
            }
        }

        public void Dispose()
        {
            var handle = _handle;
            _handle = IntPtr.Zero;
            if (handle != IntPtr.Zero)
                Check(FT_Close(handle), "FT_Close");
        }
    }
}
