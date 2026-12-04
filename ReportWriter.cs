using System.Text;

namespace inViaSystemTest;

internal sealed class ReportWriter
{
    private string? _reportPath;
    private string? _reportDirectory;
    private string? _basePath;

    public string? ReportDirectory => _reportDirectory;
    public string? ReportPath => _reportPath;
    public bool IsOpen => _reportPath is not null;

    public void Begin(string workingDirectory, string serialNumber, string operatorName, string softwareVersion)
    {
        var dataDirectory = Path.Combine(workingDirectory, "TestData");
        _reportDirectory = Path.Combine(dataDirectory, serialNumber);
        Directory.CreateDirectory(_reportDirectory);

        var baseName = $"inViaSystemTest {serialNumber}";
        var candidate = Path.Combine(_reportDirectory, baseName + ".htm");
        var suffix = 1;
        while (File.Exists(candidate))
            candidate = Path.Combine(_reportDirectory, $"{baseName}_{suffix++}.htm");

        _basePath = Path.ChangeExtension(candidate, null);
        _reportPath = candidate;
        var html = new StringBuilder();
        html.AppendLine("<html><head><TITLE>inVia electromechanical system test report</TITLE></head><body>");
        html.AppendLine("<H1>inVia electromechanical system test report</H1>");
        html.AppendLine($"<H2>inVia serial number: {Escape(serialNumber)}</H2>");
        html.AppendLine("<P><a href=\"#SUMMARY\">Test summary</a>");
        html.AppendLine("<HR SIZE=4 WIDTH=\"100%\">");
        html.AppendLine($"<P><b>{Escape(candidate)}</b><br>");
        html.AppendLine($"<b>Test software version:</b> {Escape(softwareVersion)}<br>");
        html.AppendLine($"<b>Operator:</b> {Escape(operatorName)}<br>");
        html.AppendLine($"<b>Date:</b> {DateTime.Now.ToShortDateString()}<br>");
        html.AppendLine($"<b>Time:</b> {DateTime.Now.ToLongTimeString()}</P>");
        File.WriteAllText(candidate, html.ToString(), Encoding.UTF8);
    }

    public void Append(string html)
    {
        if (_reportPath is null)
            return;
        File.AppendAllText(_reportPath, html + Environment.NewLine, Encoding.UTF8);
    }

    public void Finish(IReadOnlyCollection<DeviceAddress> devices, string notes, bool aborted)
    {
        if (_reportPath is null || _basePath is null)
            return;

        var passed = devices.Any(device => device.Status == TestStatus.Passed) &&
                     devices.All(device => device.Status is not TestStatus.Failed);
        var result = aborted ? "aborted" : passed ? "passed" : "failed";
        Append("<HR SIZE=4 WIDTH=\"100%\">");
        Append("<H2><a name=\"SUMMARY\">Test summary</a></H2>");
        Append(aborted ? "<P><B>Test aborted</B></P>" :
            $"<P><B>Test Completed: Test {result}</B></P>");
        Append("<TABLE BORDER = 1><TH>Address</TH><TH>Stage</TH><TH>Test result</TH></TR>");
        foreach (var device in devices)
        {
            var status = device.Status switch
            {
                TestStatus.Failed => "<font color=#FF0000>Failed</font>",
                TestStatus.Passed => "<font color=#008000>Passed</font>",
                TestStatus.Absent => "Absent",
                _ => "<font color=#FF0000>Untested</font>"
            };
            Append($"<TR><TD>{device.Address}</TD><TD>{Escape(device.Description)}</TD><TD>{status}</TD></TR>");
        }

        Append("</TABLE>");
        Append("<HR SIZE=4 WIDTH=\"100%\">");
        Append("<H2>NOTES</H2>");
        Append($"<PRE>{Escape(notes)}</PRE>");
        Append("<HR SIZE=4 WIDTH=\"100%\"></html>");
        Append("<P><B>Signed by operator ........................................</B></P>");

        var finalPath = _basePath + "-" + result + ".htm";
        var index = 1;
        while (File.Exists(finalPath))
            finalPath = $"{_basePath}-{result}_{index++}.htm";
        File.Move(_reportPath, finalPath);
        _reportPath = finalPath;
    }

    public void CopyTo(string destinationDirectory, string notes)
    {
        if (_reportPath is null || _reportDirectory is null)
            throw new InvalidOperationException("There is no completed report to copy.");
        if (!File.Exists(_reportPath))
            throw new FileNotFoundException("The completed test report could not be found.", _reportPath);

        UpdateNotes(notes);
        Directory.CreateDirectory(destinationDirectory);
        var targetDirectory = Path.Combine(destinationDirectory, Path.GetFileName(_reportDirectory));
        Directory.CreateDirectory(targetDirectory);
        foreach (var sourceFile in Directory.EnumerateFiles(_reportDirectory))
            File.Copy(sourceFile, Path.Combine(targetDirectory, Path.GetFileName(sourceFile)), overwrite: true);
    }

    private void UpdateNotes(string notes)
    {
        var path = _reportPath ?? throw new InvalidOperationException("There is no completed report to update.");
        var content = File.ReadAllText(path, Encoding.UTF8);
        const string start = "<H2>NOTES</H2>";
        var notesStart = content.IndexOf(start, StringComparison.OrdinalIgnoreCase);
        var openTag = notesStart < 0 ? -1 : content.IndexOf("<PRE>", notesStart, StringComparison.OrdinalIgnoreCase);
        var closeTag = openTag < 0 ? -1 : content.IndexOf("</PRE>", openTag + 5, StringComparison.OrdinalIgnoreCase);
        if (notesStart < 0 || openTag < 0 || closeTag < 0)
            throw new InvalidDataException("The report's NOTES section is missing or incomplete.");

        content = content[..(openTag + 5)] + Escape(notes) + content[closeTag..];
        File.WriteAllText(path, content, Encoding.UTF8);
    }

    private static string Escape(string value) =>
        value.Replace("&", "&amp;", StringComparison.Ordinal)
            .Replace("<", "&lt;", StringComparison.Ordinal)
            .Replace(">", "&gt;", StringComparison.Ordinal);
}
