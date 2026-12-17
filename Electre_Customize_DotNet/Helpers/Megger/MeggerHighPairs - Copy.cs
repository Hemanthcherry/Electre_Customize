#nullable disable
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;

namespace Electre_Customize_DotNet.Helpers.Megger
{
    /// <summary>One unique connector and pin. Inspect this object to see why a pair qualifies.</summary>
    internal sealed class MeggerConnectorPinCopy
    {
        public string ConnectorName { get; }
        public string PinNumber { get; }
        public byte[] ReportBytes { get; }
        public int FirstWireSubnetId { get; }
        public int OccurrenceCount { get; private set; }
        public bool HasMultipleWireSubnets { get; private set; }
        public bool IsFromFilteredData => OccurrenceCount > 0;

        // The original report includes a self-pair for conflicting rows unless Low excludes it.
        public bool AllowSelfPair => HasMultipleWireSubnets && !ExcludedPinIndexes.Contains(SortedIndex);
        public int SortedIndex { get; set; }
        public List<int> ExcludedPinIndexes { get; } = new List<int>();
        public long HighMeggerPairCount { get; set; }
        public long StartingLineNumber { get; set; }

        public MeggerConnectorPin(string connectorName, string pinNumber, int firstWireSubnetId)
        {
            ConnectorName = connectorName;
            PinNumber = pinNumber;
            ReportBytes = System.Text.Encoding.UTF8.GetBytes(connectorName + ";" + pinNumber);
            FirstWireSubnetId = firstWireSubnetId;
        }

        /// <summary>Count every drawing occurrence, including identical duplicates.</summary>
        public void RecordDrawingRow(int wireSubnetId)
        {
            OccurrenceCount++;
            if (wireSubnetId != FirstWireSubnetId)
            {
                HasMultipleWireSubnets = true;
            }
        }
    }

    /// <summary>Stores one entry per pin. High Megger lines are generated only when requested.</summary>
    internal sealed class MeggerHighPairs
    {
        private readonly List<MeggerConnectorPin> _connectorPins;
        public int NodeCount => _connectorPins.Count;
        public long TotalLines { get; private set; }

        private MeggerHighPairs(List<MeggerConnectorPin> connectorPins)
        {
            _connectorPins = connectorPins;
        }

        /// <summary>Prepare the ordered pins and line counts shared by the combined and High reports.</summary>
        public static MeggerHighPairs Build(
            IReadOnlyList<MeggerRow> filtered,
            IReadOnlyList<string> lowLines,
            IReadOnlyList<(string ConnectorName, string PinNumber)> library)
        {
            var pinLookup = PrepareUniqueConnectorPins(filtered);
            AddMissingLibraryPins(pinLookup, library);
            var sortedPins = SortConnectorPins(pinLookup.Values);
            PrepareLowMeggerExclusions(pinLookup, lowLines);

            var plan = new MeggerHighPairs(sortedPins);
            plan.CalculateHighMeggerPairCounts();
            plan.CalculateCumulativeLineCounts();
            return plan;
        }

        /// <summary>Assign a shared integer ID to each distinct wire and subnet combination.</summary>
        private static Dictionary<(string, string), MeggerConnectorPin> PrepareUniqueConnectorPins(
            IReadOnlyList<MeggerRow> rows)
        {
            var pinLookup = new Dictionary<(string, string), MeggerConnectorPin>();
            var wireSubnetIds = new Dictionary<(string, string), int>();

            foreach (var row in rows)
            {
                var wireSubnet = (row.Wire, row.SubNet);
                if (!wireSubnetIds.TryGetValue(wireSubnet, out int wireSubnetId))
                {
                    wireSubnetId = wireSubnetIds.Count;
                    wireSubnetIds.Add(wireSubnet, wireSubnetId);
                }

                string connector = row.Connector ?? string.Empty;
                string pin = row.Pin ?? string.Empty;
                if (!pinLookup.TryGetValue((connector, pin), out var connectorPin))
                {
                    connectorPin = new MeggerConnectorPin(connector, pin, wireSubnetId);
                    pinLookup.Add((connector, pin), connectorPin);
                }
                connectorPin.RecordDrawingRow(wireSubnetId);
            }
            return pinLookup;
        }

        /// <summary>Keep drawing information when the library also lists the same pin.</summary>
        private static void AddMissingLibraryPins(
            Dictionary<(string, string), MeggerConnectorPin> pinLookup,
            IReadOnlyList<(string ConnectorName, string PinNumber)> library)
        {
            if (library == null) return;

            foreach (var entry in library)
            {
                string connector = entry.ConnectorName ?? string.Empty;
                string pin = entry.PinNumber ?? string.Empty;
                if (!pinLookup.ContainsKey((connector, pin)))
                {
                    // A library-only pin has no drawing rows and no wire-subnet ID.
                    pinLookup.Add((connector, pin), new MeggerConnectorPin(connector, pin, -1));
                }
            }
        }

        /// <summary>Sort the pins once, before generating pairs. Pin numbers sort as text.</summary>
        private static List<MeggerConnectorPin> SortConnectorPins(IEnumerable<MeggerConnectorPin> pins)
        {
            // Stable ordering keeps first-seen order for equal sort keys.
            var sortedPins = pins.OrderBy(pin => pin.ConnectorName)
                                 .ThenBy(pin => pin.PinNumber)
                                 .ToList();

            for (int index = 0; index < sortedPins.Count; index++)
            {
                sortedPins[index].SortedIndex = index;
            }
            return sortedPins;
        }

        /// <summary>Record both directions of each Low connection between drawing pins.</summary>
        private static void PrepareLowMeggerExclusions(
            Dictionary<(string, string), MeggerConnectorPin> pinLookup,
            IReadOnlyList<string> lowLines)
        {
            if (lowLines == null) return;

            foreach (string line in lowLines)
            {
                string[] fields = line.Split(';');
                if (fields.Length < 5) continue;
                if (!pinLookup.TryGetValue((fields[0], fields[1]), out var source)) continue;
                if (!pinLookup.TryGetValue((fields[2], fields[3]), out var destination)) continue;
                if (!source.IsFromFilteredData || !destination.IsFromFilteredData) continue;

                source.ExcludedPinIndexes.Add(destination.SortedIndex);
                if (source != destination)
                {
                    destination.ExcludedPinIndexes.Add(source.SortedIndex);
                }
            }
        }

        /// <summary>Shared rule for two different pins. Self-pairs are checked separately.</summary>
        private static bool IsHighMeggerConnection(
            MeggerConnectorPin source, MeggerConnectorPin destination, bool isLowMeggerConnection)
        {
            if (!source.IsFromFilteredData || !destination.IsFromFilteredData)
            {
                return true;
            }
            if (isLowMeggerConnection)
            {
                return false;
            }
            if (source.HasMultipleWireSubnets || destination.HasMultipleWireSubnets)
            {
                return true;
            }
            return source.FirstWireSubnetId != destination.FirstWireSubnetId;
        }

        /// <summary>Each worker counts a separate group of sources using its own exclusion flags.</summary>
        private void CalculateHighMeggerPairCounts()
        {
            // Step through one source at a time when debugging in Visual Studio.
            if (System.Diagnostics.Debugger.IsAttached)
            {
                CountSourceGroup(0, 1);
                return;
            }

            int workerCount = Math.Min(Environment.ProcessorCount, NodeCount);
            Parallel.For(0, workerCount, workerIndex => CountSourceGroup(workerIndex, workerCount));
        }

        /// <summary>With two workers, one counts sources 0,2,4... and the other 1,3,5...</summary>
        private void CountSourceGroup(int firstIndex, int step)
        {
            var excluded = new bool[NodeCount];
            for (int index = firstIndex; index < NodeCount; index += step)
            {
                var source = _connectorPins[index];
                source.HighMeggerPairCount = CountHighMeggerPairsForSource(source, excluded);
            }
        }

        /// <summary>Count eligible later destinations without building any report strings.</summary>
        private long CountHighMeggerPairsForSource(MeggerConnectorPin source, bool[] excluded)
        {
            int firstDestination = source.SortedIndex + 1;
            if (!source.IsFromFilteredData)
            {
                return NodeCount - firstDestination;
            }

            SetExclusions(source, excluded, true);
            long count = 0;
            if (source.AllowSelfPair) count++;

            // A-B is visited once. Starting after A prevents a second visit as B-A.
            for (int index = firstDestination; index < NodeCount; index++)
            {
                if (IsHighMeggerConnection(source, _connectorPins[index], excluded[index]))
                {
                    count++;
                }
            }
            SetExclusions(source, excluded, false);
            return count;
        }

        /// <summary>Set or clear only this source's Low destinations so the flags can be reused.</summary>
        private static void SetExclusions(MeggerConnectorPin source, bool[] excluded, bool value)
        {
            foreach (int index in source.ExcludedPinIndexes)
            {
                excluded[index] = value;
            }
        }

        /// <summary>Each start is the number of High lines before this source, excluding headers.</summary>
        private void CalculateCumulativeLineCounts()
        {
            long nextLine = 0;
            foreach (var source in _connectorPins)
            {
                source.StartingLineNumber = nextLine;
                nextLine += source.HighMeggerPairCount;
            }
            TotalLines = nextLine;
        }

        /// <summary>Binary search for the first source whose end is beyond the requested line.</summary>
        private int FindStartingConnectorIndex(long firstLine)
        {
            int lowerIndex = 0;
            int upperIndex = NodeCount - 1;
            while (lowerIndex < upperIndex)
            {
                int middleIndex = lowerIndex + (upperIndex - lowerIndex) / 2;
                var source = _connectorPins[middleIndex];
                long endExclusive = source.StartingLineNumber + source.HighMeggerPairCount;
                if (endExclusive <= firstLine)
                {
                    lowerIndex = middleIndex + 1;
                }
                else
                {
                    upperIndex = middleIndex;
                }
            }
            return lowerIndex;
        }

        /// <summary>Write High lines from the zero-based start up to, excluding, the end.</summary>
        public void WriteRange(long from, long to, MeggerByteSink sink)
        {
            long endExclusive = Math.Min(to, TotalLines);
            if (endExclusive <= from) return;

            int firstIndex = FindStartingConnectorIndex(from);
            var excluded = new bool[NodeCount];
            for (int index = firstIndex; index < NodeCount; index++)
            {
                var source = _connectorPins[index];
                if (source.StartingLineNumber >= endExclusive) break;
                if (source.HighMeggerPairCount == 0) continue;

                SetExclusions(source, excluded, true);
                WriteSourceLines(source, excluded, from, endExclusive, sink);
                SetExclusions(source, excluded, false);
            }
        }

        /// <summary>A file can start or finish halfway through the pairs of a single source.</summary>
        private void WriteSourceLines(MeggerConnectorPin source, bool[] excluded,
            long firstLine, long endExclusive, MeggerByteSink sink)
        {
            long lineNumber = source.StartingLineNumber;
            if (source.AllowSelfPair)
            {
                if (lineNumber >= firstLine)
                {
                    sink.WriteHighMeggerLine(source.ReportBytes, source.ReportBytes);
                }
                lineNumber++;
            }

            for (int index = source.SortedIndex + 1; index < NodeCount; index++)
            {
                if (lineNumber >= endExclusive) break;

                var destination = _connectorPins[index];
                if (!IsHighMeggerConnection(source, destination, excluded[index])) continue;

                // Count eligible lines before this file's start, but leave them in the previous file.
                if (lineNumber >= firstLine)
                {
                    sink.WriteHighMeggerLine(source.ReportBytes, destination.ReportBytes);
                }
                lineNumber++;
            }
        }
    }
}
