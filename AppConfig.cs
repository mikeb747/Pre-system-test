using System.Globalization;

namespace inViaSystemTest;

internal sealed class AppConfig
{
    private readonly string _filePath;
    private readonly List<string> _lines;
    private readonly Dictionary<(string Section, string Key), string> _values = new();

    private AppConfig(string filePath, List<string> lines)
    {
        _filePath = filePath;
        _lines = lines;
        Parse();
    }

    public bool Simulation => Read("options", "simulation", "0") == "1";
    public bool SkipShutter => Read("options", "skipshutter", "0") == "1";
    public ThemeStyle Style => ParseStyle(Read("options", "style", "0"));
    public int AddressSpan
    {
        get
        {
            var value = ParseInt(Read("address span", "addspan", "127"), 127, "address span.Addspan");
            if (value is < 0 or > 255)
                throw new InvalidDataException("config.ini address span.Addspan must be between 0 and 255.");
            return value;
        }
    }

    public int SerialPortNumber => ParseInt(Read("options", "port", "1"), 1, "options.port");
    public int SerialBaud => ParseInt(Read("options", "baud", "115200"), 115200, "options.baud");
    public string LastOperator => Read("operator", "last", "");
    public string ReportPath => Unquote(Read("server", "reportpath", ""));

    public static AppConfig Load(string workingDirectory)
    {
        var path = Path.Combine(workingDirectory, "config.ini");
        var lines = File.Exists(path) ? File.ReadAllLines(path).ToList() : new List<string>();
        return new AppConfig(path, lines);
    }

    public string GetAddressFile(string workingDirectory)
    {
        var configured = Unquote(Read("options", "addressfile", ""));
        if (!string.IsNullOrWhiteSpace(configured))
        {
            var configuredPath = Path.GetFullPath(Path.Combine(workingDirectory, configured));
            if (File.Exists(configuredPath))
                return configuredPath;

            throw new FileNotFoundException($"Configured address list was not found: {configuredPath}");
        }

        var addresses = Path.Combine(workingDirectory, "Addresses.csv");
        var ra802 = Path.Combine(workingDirectory, "RA802Addresses.csv");
        if (File.Exists(addresses))
            return addresses;
        if (File.Exists(ra802))
            return ra802;

        throw new FileNotFoundException("Neither Addresses.csv nor RA802Addresses.csv exists in the application folder.");
    }

    public void SaveLastOperator(string operatorName) => Write("Operator", "Last", operatorName);

    public void SaveStyle(ThemeStyle style)
    {
        var value = style switch
        {
            ThemeStyle.Current => "0",
            ThemeStyle.MaterialYou => "1",
            ThemeStyle.Google2026Gradient => "3",
            _ => throw new ArgumentOutOfRangeException(nameof(style), style, "Unsupported theme style.")
        };
        Write("options", "style", value);
    }

    public static string ReadLastOperator(string workingDirectory)
    {
        var path = Path.Combine(workingDirectory, "operator.csv");
        if (!File.Exists(path))
            return "";

        return File.ReadLines(path).Select(line => line.Trim())
            .FirstOrDefault(line => line.Length > 0) ?? "";
    }

    private void Parse()
    {
        var section = "";
        foreach (var rawLine in _lines)
        {
            var line = rawLine.Trim();
            if (line.Length == 0 || line.StartsWith(';') || line.StartsWith('#'))
                continue;
            if (line.StartsWith('[') && line.EndsWith(']'))
            {
                section = line[1..^1].Trim();
                continue;
            }

            var separator = line.IndexOf('=');
            if (separator <= 0)
                continue;

            _values[(section.ToLowerInvariant(), line[..separator].Trim().ToLowerInvariant())] =
                line[(separator + 1)..].Trim();
        }
    }

    private string Read(string section, string key, string defaultValue) =>
        _values.TryGetValue((section.ToLowerInvariant(), key.ToLowerInvariant()), out var value) ? value : defaultValue;

    private static ThemeStyle ParseStyle(string value)
    {
        if (!int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var style))
            throw new InvalidDataException("config.ini [options] style must be 0, 1, or 3.");

        return style switch
        {
            0 => ThemeStyle.Current,
            1 => ThemeStyle.MaterialYou,
            3 => ThemeStyle.Google2026Gradient,
            _ => throw new InvalidDataException("config.ini [options] style must be 0, 1, or 3.")
        };
    }

    private void Write(string section, string key, string value)
    {
        var sectionIndex = _lines.FindIndex(line =>
            line.Trim().Equals($"[{section}]", StringComparison.OrdinalIgnoreCase));
        if (sectionIndex < 0)
        {
            if (_lines.Count > 0 && _lines[^1].Length > 0)
                _lines.Add("");
            _lines.Add($"[{section}]");
            _lines.Add($"{key}={value}");
        }
        else
        {
            var sectionEnd = _lines.FindIndex(sectionIndex + 1, line =>
                line.TrimStart().StartsWith('[') && line.TrimEnd().EndsWith(']'));
            if (sectionEnd < 0)
                sectionEnd = _lines.Count;

            var keyIndex = -1;
            for (var index = sectionIndex + 1; index < sectionEnd; index++)
            {
                var separator = _lines[index].IndexOf('=');
                if (separator > 0 && _lines[index][..separator].Trim().Equals(key, StringComparison.OrdinalIgnoreCase))
                {
                    keyIndex = index;
                    break;
                }
            }

            if (keyIndex >= 0)
                _lines[keyIndex] = $"{key}={value}";
            else
                _lines.Insert(sectionEnd, $"{key}={value}");
        }

        File.WriteAllLines(_filePath, _lines);
        _values[(section.ToLowerInvariant(), key.ToLowerInvariant())] = value;
    }

    private static int ParseInt(string value, int fallback, string setting)
    {
        if (string.IsNullOrWhiteSpace(value))
            return fallback;
        if (int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var parsed))
            return parsed;
        throw new InvalidDataException($"config.ini setting {setting} must be an integer.");
    }

    private static string Unquote(string value)
    {
        var trimmed = value.Trim();
        return trimmed.Length >= 2 && trimmed[0] == '"' && trimmed[^1] == '"'
            ? trimmed[1..^1]
            : trimmed;
    }
}
