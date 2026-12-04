namespace inViaSystemTest;

internal sealed class DeviceAddress
{
    public required int Address { get; init; }
    public required string Description { get; init; }
    public required string TestName { get; init; }
    public required string Reference { get; init; }
    public required string LowerLimit { get; init; }
    public required string UpperLimit { get; init; }
    public required string EndPosition { get; init; }
    public required string Switch1 { get; init; }
    public required string Switch2 { get; init; }
    public required string ExpectedFirmware { get; init; }
    public string Firmware { get; set; } = "";
    public TestStatus Status { get; set; } = TestStatus.Untested;
}

internal enum TestStatus
{
    Untested,
    Absent,
    Failed,
    Passed
}
