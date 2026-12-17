#nullable enable
using System;
using System.Collections.Generic;
using Electre_Customize_DotNet.Objects;

namespace Electre_Customize_DotNet.Helpers.Megger;

internal static class MeggerReportWriter
{
    // Sheet 6 links to the High files already written alongside Sheet 5.
    private static List<string>? _highFiles;

    public static void Reset() => _highFiles = null;

    public static List<string> WriteCombinedSheets(
        string folder, List<ElectreObject> filteredData, IReadOnlyList<string> lowLines,
        IReadOnlyList<(string ConnectorName, string PinNumber)> libraryPins,
        Action<long, int> onCompleted)
    {
        var rows = new List<MeggerRow>(filteredData.Count);
        foreach (var item in filteredData)
            rows.Add(new MeggerRow(item.ConnectorName, item.PinNumber, item.WireNumber, item.SubNet));

        var pins = MeggerHighPairs.PreparePins(rows, lowLines, libraryPins);
        using var combined = new MeggerFileWriter(folder, "Megger_");
        using var high = new MeggerFileWriter(folder, "HighMegger_");

        combined.WriteLowLines(lowLines);
        MeggerHighPairs.WritePairs(pins, combined, high);

        _highFiles = high.Paths;
        onCompleted(combined.TotalLines, combined.Paths.Count);
        return combined.Paths;
    }

    public static List<string> WriteTypeSheets(string meggerType, string folder, IReadOnlyList<string> lowLines)
    {
        if (meggerType == "High" && _highFiles != null)
            return _highFiles;

        // With no drawing rows Sheet 5 returns early. Keep the header-only High file.
        using var writer = new MeggerFileWriter(folder, meggerType + "Megger_");
        if (meggerType != "High")
            writer.WriteLowLines(lowLines);
        return writer.Paths;
    }
}
