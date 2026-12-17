# Megger Sheets 5–7 | Walkthrough

## Explain it in one minute

We sort unique connector-pins once. For each source we look only at later destinations, so A–B cannot appear again as B–A. We skip Low connections and pins on the same single wire and subnet. A mixed pin has a special self-pair rule. We generate each eligible High line once and write the same bytes to both the combined and High reports. The combined report starts with Low lines. Sheet 7 writes the original Low list in order.

## Debug without Excel

Open tests/MeggerChecks/MeggerChecks.csproj in Visual Studio. In its Program.cs stop at PreparePins and press F11 to enter. F10 steps over a statement. To follow the application calls, stop at WriteCombinedSheets towards the end of the test. The loops run sequentially in both Debug and Release.

The example contains A–1 and B–1 on W100/S1, C–1 on W200/S2 and D–1 on W300/S3. A–1 occurs twice with identical data. E–1 exists only in the library. A–C is Low.

| Source | Why some destinations are skipped | High destinations |
|---|---|---|
| A | B shares the same wire and subnet. C is Low. | D, E |
| B | A was already checked. | C, D, E |
| C | A and B were already checked. | D, E |
| D | Only E remains. | E |
| E | Last pin | None |

Expect eight High lines and one Low line. With a three-line file limit, combined file 1 contains Low A–C then High A–D and A–E. High file 1 contains A–D, A–E and B–C. Each file begins with the same two headers.

## Follow the statements

### MeggerReportWriter.WriteCombinedSheets

1. MeggerSheet5 resets the cached High paths before checking for empty drawing data.
2. Each MeggerRow copies connector, pin, wire and subnet. PreparePins returns the sorted unique objects.
3. Open two writers. Each starts file 1 immediately, even if no data follows.
4. WriteLowLines sends the original Low text to the combined report only.
5. WritePairs fills both reports in the same pass. Cache only the High filenames. The callback reports actual totals after generation.
6. The using declarations close the files as the method returns. Sheet 6 retrieves the High paths for logging and hyperlinks. If Sheet 5 skipped empty input, Sheet 6 creates a header-only file. Sheet 7 writes Low lines separately. Keep this call order and run one batch at a time.

### MeggerHighPairs.PreparePins

1. wireIds assigns an integer to each distinct (Wire, SubNet). Changing either field gives a different ID.
2. pins uses (Connector, Pin) as the key. The first occurrence creates a pin. A later different wire ID sets HasMultipleWireSubnets. Identical duplicates do nothing.
3. Library entries missing from the drawing get ID -1. Existing drawing pins retain their data.
4. OrderBy and ThenBy sort connector and pin as text. indexes maps each endpoint to its position in the sorted list.
5. Split each Low line and look up the first four fields. Incomplete lines, unknown pins and library-only pairs do not create exclusions. The Low output itself is unchanged.
6. Store the larger index in the smaller index's LowDestinations list. Even if Low says C–A, the loop will check A–C.

### MeggerHighPairs.WritePairs

1. buffer holds up to 4 MiB of ordinary High lines. bytes is the next free position. lines counts complete lines currently waiting.
2. The outer loop selects source i. Mark its Low destinations in isLow. For A, watch isLow[2] become true.
3. Normally first is i + 1. A mixed pin starts at i so it can emit one self-pair unless Low blocks it.
4. The inner loop selects destination j. Continue skips a Low pair. SameSingleWire returns false for library-only or mixed pins. Otherwise matching wire IDs exclude the pair.
5. FromBytes already contains the source and separator. ToBytes contains the destination, High label and newline. For A–D, watch System.Text.Encoding.UTF8.GetString(source.FromBytes) and System.Text.Encoding.UTF8.GetString(destination.ToBytes).
6. FlushBlock runs before a line would overflow the buffer or either file. It writes the occupied bytes to both files and resets bytes and lines. An exceptionally long line can enlarge the buffer.
7. AsSpan(bytes) selects the unused part. CopyTo appends the source, then the destination. Advance bytes by each part's size and lines by one.
8. Clear this source's Low flags before the next source. The final FlushBlock writes any remainder.

### MeggerFileWriter

OpenNextFile closes the previous stream, numbers the next path, writes the UTF-8 BOM and headers, and resets the file counter. LinesLeft reports a fresh limit when the current file is full. WriteBlock opens the next file only when more data actually arrives. This avoids a trailing empty file at exact multiples of 5,000,000. TotalLines spans all files. Dispose closes the last stream.

## Verification

Run `dotnet run --project tests/MeggerChecks -c Release` from the solution root. The Windows SHA-256 check covers the previous optimized fixtures. Additional checks exercise different split limits, the three writer calls and reset. Excel hyperlinks and production datasets require separate validation.

The pair loop still has up to N × (N − 1) / 2 distinct candidates. Storage depends on pins, Low exclusions and the buffer. No list of High strings, pre-count, binary search or parallel writer setting is needed.
