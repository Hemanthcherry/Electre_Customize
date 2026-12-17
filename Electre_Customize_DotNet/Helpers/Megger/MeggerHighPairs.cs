using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace Electre_Customize_DotNet.Helpers.Megger;

internal sealed class MeggerConnectorPin
{
    public string Connector { get; }
    public string Pin { get; }
    public byte[] FromBytes { get; }
    public byte[] ToBytes { get; }
    public int WireSubnetId { get; }
    public bool HasMultipleWireSubnets { get; set; }
    public bool IsLibraryOnly => WireSubnetId == -1;
    public List<int> LowDestinations { get; } = new();

    public MeggerConnectorPin(string connector, string pin, int wireSubnetId)
    {
        Connector = connector;
        Pin = pin;
        WireSubnetId = wireSubnetId;

        // Encode each half once. Every pair uses the same separator and ending.
        string endpoint = connector + ";" + pin;
        FromBytes = Encoding.UTF8.GetBytes(endpoint + ";");
        ToBytes = Encoding.UTF8.GetBytes(endpoint + ";High Megger" + System.Environment.NewLine);
    }
}

internal static class MeggerHighPairs
{
    public static List<MeggerConnectorPin> PreparePins(IReadOnlyList<MeggerRow> rows,
        IReadOnlyList<string> lowLines, IReadOnlyList<(string ConnectorName, string PinNumber)> library)
    {
        var pins = new Dictionary<(string, string), MeggerConnectorPin>();
        var wireIds = new Dictionary<(string, string), int>();

        foreach (var row in rows)
        {
            var wire = (row.Wire, row.SubNet);
            if (!wireIds.TryGetValue(wire, out int wireId))
            {
                wireId = wireIds.Count;
                wireIds.Add(wire, wireId);
            }

            var key = (row.Connector ?? "", row.Pin ?? "");
            if (!pins.TryGetValue(key, out var pin))
            {
                pins.Add(key, new MeggerConnectorPin(key.Item1, key.Item2, wireId));
            }
            else if (pin.WireSubnetId != wireId)
            {
                pin.HasMultipleWireSubnets = true;
            }
        }

        foreach (var entry in library)
        {
            var key = (entry.ConnectorName ?? "", entry.PinNumber ?? "");
            if (!pins.ContainsKey(key))
                pins.Add(key, new MeggerConnectorPin(key.Item1, key.Item2, -1));
        }

        var sorted = pins.Values.OrderBy(p => p.Connector).ThenBy(p => p.Pin).ToList();
        var indexes = new Dictionary<(string, string), int>();
        for (int i = 0; i < sorted.Count; i++)
            indexes.Add((sorted[i].Connector, sorted[i].Pin), i);

        // We only visit pairs in sorted order, even when Low lists B before A.
        foreach (string line in lowLines)
        {
            string[] fields = line.Split(';');
            if (fields.Length < 5) continue;
            if (!indexes.TryGetValue((fields[0], fields[1]), out int a)) continue;
            if (!indexes.TryGetValue((fields[2], fields[3]), out int b)) continue;
            if (sorted[a].IsLibraryOnly || sorted[b].IsLibraryOnly) continue;
            sorted[System.Math.Min(a, b)].LowDestinations.Add(System.Math.Max(a, b));
        }
        return sorted;
    }

    public static void WritePairs(List<MeggerConnectorPin> pins, MeggerFileWriter combined, MeggerFileWriter high)
    {
        byte[] buffer = new byte[4 * 1024 * 1024];
        int bytes = 0;
        int lines = 0;

        // Both reports get exactly the same High lines. Stop at either file boundary.
        void FlushBlock()
        {
            if (lines == 0) return;
            combined.WriteBlock(buffer, bytes, lines);
            high.WriteBlock(buffer, bytes, lines);
            bytes = 0;
            lines = 0;
        }

        var isLow = new bool[pins.Count];
        for (int i = 0; i < pins.Count; i++)
        {
            var source = pins[i];
            foreach (int index in source.LowDestinations) isLow[index] = true;

            // Conflicting drawing rows can generate a self-pair before the later pins.
            int first = i + 1;
            if (source.HasMultipleWireSubnets) first = i;

            for (int j = first; j < pins.Count; j++)
            {
                var destination = pins[j];
                if (isLow[j]) continue;
                if (SameSingleWire(source, destination)) continue;

                int length = source.FromBytes.Length + destination.ToBytes.Length;
                if (length > buffer.Length - bytes || lines == combined.LinesLeft || lines == high.LinesLeft)
                    FlushBlock();

                if (length > buffer.Length) buffer = new byte[length];
                source.FromBytes.AsSpan().CopyTo(buffer.AsSpan(bytes));
                bytes += source.FromBytes.Length;
                destination.ToBytes.AsSpan().CopyTo(buffer.AsSpan(bytes));
                bytes += destination.ToBytes.Length;
                lines++;
            }

            foreach (int index in source.LowDestinations) isLow[index] = false;
        }
        FlushBlock();
    }

    private static bool SameSingleWire(MeggerConnectorPin source, MeggerConnectorPin destination)
    {
        if (source.IsLibraryOnly || destination.IsLibraryOnly) return false;
        if (source.HasMultipleWireSubnets || destination.HasMultipleWireSubnets) return false;
        return source.WireSubnetId == destination.WireSubnetId;
    }
}
