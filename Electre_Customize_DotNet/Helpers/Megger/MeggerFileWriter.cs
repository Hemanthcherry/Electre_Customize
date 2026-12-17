using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace Electre_Customize_DotNet.Helpers.Megger;

// One instance per report. Combined and High may reach the file limit at different times.
internal sealed class MeggerFileWriter : IDisposable
{
    private readonly string _folder;
    private readonly string _prefix;
    private readonly int _limit;
    private FileStream _file = null!;
    private int _lines;
    public List<string> Paths { get; } = new();
    public long TotalLines { get; private set; }

    public MeggerFileWriter(string folder, string prefix, int limit = 5_000_000)
    {
        _folder = folder;
        _prefix = prefix;
        _limit = limit;
        OpenNextFile();
    }

    private void OpenNextFile()
    {
        _file?.Dispose();
        string path = Path.Combine(_folder, _prefix + (Paths.Count + 1) + ".txt");
        _file = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.Read, 65536);
        try
        {
            _file.Write(Encoding.UTF8.GetPreamble());
            WriteText("From;TO");
            WriteText("FromConnector;FromPin;ToConnector;ToPin;Megger");
            Paths.Add(path);
            _lines = 0;
        }
        catch
        {
            _file.Dispose();
            throw;
        }
    }

    private void WriteText(string text)
    {
        _file.Write(Encoding.UTF8.GetBytes(text + Environment.NewLine));
    }

    public void WriteLowLines(IReadOnlyList<string> lines)
    {
        foreach (string line in lines)
        {
            if (_lines == _limit) OpenNextFile();
            WriteText(line);
            _lines++;
            TotalLines++;
        }
    }

    public int LinesLeft => _lines == _limit ? _limit : _limit - _lines;

    public void WriteBlock(byte[] buffer, int bytes, int lines)
    {
        if (_lines == _limit) OpenNextFile();
        _file.Write(buffer, 0, bytes);
        _lines += lines;
        TotalLines += lines;
    }

    public void Dispose()
    {
        _file.Dispose();
    }
}
