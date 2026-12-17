using System;
using System.IO;
using System.Text;

namespace Electre_Customize_DotNet.Helpers.Megger
{
    /// <summary>Collect UTF-8 bytes in memory and write them to the file in large blocks.</summary>
    internal sealed class MeggerByteSink_copy : IDisposable
    {
        private static readonly byte[] HighEnding = Encoding.UTF8.GetBytes(";High Megger" + Environment.NewLine);
        private readonly Stream _file;
        private readonly byte[] _buffer;
        private int _usedBytes;

        /// <summary>The caller opens and closes the file. Each writer has its own buffer.</summary>
        public MeggerByteSink_copy(Stream stream, int bufferSize)
        {
            _file = stream;
            _buffer = new byte[bufferSize];
        }

        /// <summary>Write the UTF-8 marker and two headers before counting any data lines.</summary>
        public void WriteHeader()
        {
            WriteBytes(Encoding.UTF8.GetPreamble());
            WriteTextLine("From;TO");
            WriteTextLine("FromConnector;FromPin;ToConnector;ToPin;Megger");
        }

        /// <summary>Low lines are already formatted. Encode straight into the available space.</summary>
        public void WriteTextLine(string line)
        {
            int requiredBytes = Encoding.UTF8.GetMaxByteCount(line.Length + Environment.NewLine.Length);
            if (requiredBytes > _buffer.Length - _usedBytes) Flush();

            if (requiredBytes > _buffer.Length)
            {
                WriteBytes(Encoding.UTF8.GetBytes(line + Environment.NewLine));
                return;
            }

            _usedBytes += Encoding.UTF8.GetBytes(line, _buffer.AsSpan(_usedBytes));
            _usedBytes += Encoding.UTF8.GetBytes(Environment.NewLine, _buffer.AsSpan(_usedBytes));
        }

        /// <summary>Each endpoint already contains connector and pin. Reuse its bytes for every pair.</summary>
        public void WriteHighMeggerLine(byte[] source, byte[] destination)
        {
            WriteBytes(source);
            WriteBytes(Separator);
            WriteBytes(destination);
            WriteBytes(HighEnding);
        }

        private static readonly byte[] Separator = Encoding.UTF8.GetBytes(";");

        /// <summary>Append at the first unused position. Large values can go directly to the file.</summary>
        private void WriteBytes(byte[] data)
        {
            if (data.Length > _buffer.Length - _usedBytes)
            {
                Flush();
                if (data.Length > _buffer.Length)
                {
                    _file.Write(data, 0, data.Length);
                    return;
                }
            }

            data.AsSpan().CopyTo(_buffer.AsSpan(_usedBytes));
            _usedBytes += data.Length;
        }

        /// <summary>Only the occupied part of the buffer belongs in the report.</summary>
        public void Flush()
        {
            if (_usedBytes == 0) return;

            _file.Write(_buffer, 0, _usedBytes);
            _usedBytes = 0;
        }

        public void Dispose()
        {
            Flush();
        }
    }
}
