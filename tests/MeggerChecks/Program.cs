using Electre_Customize_DotNet.Helpers.Megger;
using Electre_Customize_DotNet.Objects;
using System.Security.Cryptography;
using System.Globalization;
using System.Text;

CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;
var folder = Directory.CreateTempSubdirectory("MeggerChecks-");
try
{
    var rows = new MeggerRow[] {
        new("A","1","W100","S1"), new("B","1","W100","S1"),
        new("C","1","W200","S2"), new("D","1","W300","S3"),
        new("A","1","W100","S1") };
    var low = new[] {"A;1;C;1;Low Megger"};
    var pins = MeggerHighPairs.PreparePins(rows, low, [("E","1")]);
    using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
    string[] Generate(List<MeggerConnectorPin> input, string[] lines, int limit, string include)
    {
        using var combined = new MeggerFileWriter(folder.FullName,"Combined",limit);
        using var high = new MeggerFileWriter(folder.FullName,"High",limit);
        combined.WriteLowLines(lines);
        MeggerHighPairs.WritePairs(input, combined, high);
        combined.Dispose();
        high.Dispose();
        var selected = include == "High" ? high : combined;
        var result = new List<string>();
        foreach (var path in selected.Paths)
        {
            if (include != "") hash.AppendData(File.ReadAllBytes(path));
            var data = File.ReadLines(path).Skip(2).ToArray();
            if (data.Length > limit || (path != selected.Paths.Last() && data.Length != limit))
                throw new Exception("Incorrect file size");
            result.AddRange(data);
        }
        return result.ToArray();
    }
    var expected = Generate(pins,low,3,"Combined");
    if (expected.Length != 9) throw new Exception("KT example");
    Generate(pins,low,4,"High");
    Generate([],low,3,"Low");
    Generate([],[],5,"Empty");
    var mixed = MeggerHighPairs.PreparePins([..rows,new("B","1","W100","S2"),
        new("F","02","W200","S1"),new("Ä","1","W100","S1")],
        ["C;1;A;1;Low Megger","invalid"], [("A","1"),("E","1"),("E","1")]);
    Generate(mixed,[],2,"High");
    Generate(MeggerHighPairs.PreparePins([new("X","1","W","1"),new("X","1","W","2")],
        ["X;1;X;1;Low Megger"],[]),[],2,"High");
    // Captured from the original Windows implementation in the same fixture order.
    const string baseline = "E971A220303F35688989D11003C990739C6518AD398A886C333ADC8B05D58C57";
    string actual = Convert.ToHexString(hash.GetHashAndReset());
    if (OperatingSystem.IsWindows() && actual != baseline) throw new Exception("Output changed: " + actual);
    Console.WriteLine(actual);


    foreach (var current in new[] { pins, mixed })
    {
        var full = Generate(current,low,100,"");
        for (int limit = 1; limit <= full.Length; limit++)
            if (!full.SequenceEqual(Generate(current,low,limit,""))) throw new Exception("File boundary");
    }

    var objects = rows.Select(r => new ElectreObject {ConnectorName=r.Connector, PinNumber=r.Pin,
        WireNumber=r.Wire, SubNet=r.SubNet}).ToList();
    MeggerReportWriter.Reset();
    var files = MeggerReportWriter.WriteCombinedSheets(folder.FullName, objects, low, [("E","1")],
        (count, sheets) => { if (count != 9 || sheets != 1) throw new Exception("Totals"); });
    var highFiles = MeggerReportWriter.WriteTypeSheets("High",folder.FullName,low);
    var lowFiles = MeggerReportWriter.WriteTypeSheets("Low",folder.FullName,low);
    if (!expected.SequenceEqual(File.ReadLines(files.Single()).Skip(2)) ||
        !expected.Skip(1).SequenceEqual(File.ReadLines(highFiles.Single()).Skip(2)) ||
        !low.SequenceEqual(File.ReadLines(lowFiles.Single()).Skip(2))) throw new Exception("Sheets 5-7");
    MeggerReportWriter.Reset();
    var empty = MeggerReportWriter.WriteTypeSheets("High",folder.FullName,low);
    if (File.ReadLines(empty.Single()).Count() != 2) throw new Exception("Reset");
    Console.WriteLine("Output, file boundaries, Sheets 5-7 and reset passed.");
}
finally
{
    folder.Delete(true);
}
