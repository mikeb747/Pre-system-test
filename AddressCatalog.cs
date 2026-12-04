using System.Globalization;
using System.Text;

namespace inViaSystemTest;

internal static class AddressCatalog
{
    public static IReadOnlyList<DeviceAddress> Load(string path)
    {
        var lines = File.ReadAllLines(path);
        if (lines.Length < 2)
            throw new InvalidDataException("The address CSV is empty or has no device rows.");

        var devices = new List<DeviceAddress>();
        for (var lineNumber = 1; lineNumber < lines.Length; lineNumber++)
        {
            if (string.IsNullOrWhiteSpace(lines[lineNumber]))
                continue;

            var fields = ParseCsvLine(lines[lineNumber]);
            if (fields.Count < 10)
                throw new InvalidDataException($"Address CSV line {lineNumber + 1} has {fields.Count} columns; expected 10.");
            if (!int.TryParse(fields[0], NumberStyles.Integer, CultureInfo.InvariantCulture, out var address) ||
                address is < 0 or > 255)
                throw new InvalidDataException($"Address CSV line {lineNumber + 1} has an invalid 8-bit address.");

            devices.Add(new DeviceAddress
            {
                Address = address,
                Description = fields[1],
                TestName = fields[2].Trim().ToLowerInvariant(),
                Reference = fields[3].Trim().ToLowerInvariant(),
                LowerLimit = fields[4].Trim(),
                UpperLimit = fields[5].Trim(),
                EndPosition = fields[6].Trim(),
                Switch1 = fields[7].Trim().ToLowerInvariant(),
                Switch2 = fields[8].Trim().ToLowerInvariant(),
                ExpectedFirmware = fields[9].Trim()
            });
        }

        return devices;
    }

    private static List<string> ParseCsvLine(string line)
    {
        var fields = new List<string>();
        var value = new StringBuilder();
        var quoted = false;
        for (var index = 0; index < line.Length; index++)
        {
            var character = line[index];
            if (character == '"')
            {
                if (quoted && index + 1 < line.Length && line[index + 1] == '"')
                {
                    value.Append('"');
                    index++;
                }
                else
                {
                    quoted = !quoted;
                }
            }
            else if (character == ',' && !quoted)
            {
                fields.Add(value.ToString().Trim());
                value.Clear();
            }
            else
            {
                value.Append(character);
            }
        }

        if (quoted)
            throw new InvalidDataException("An address CSV row contains an unclosed quoted field.");
        fields.Add(value.ToString().Trim());
        return fields;
    }
}
