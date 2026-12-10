using System.Globalization;
using System.Text;
using CsvHelper;
using CsvHelper.Configuration;
using DocMaster.Common;
using DocMaster.Excel;

namespace DocMaster.Csv;

/// <summary>
/// Handler for CSV and TSV files
/// </summary>
public class CsvHandler : IDocumentHandler, IDocumentCreator
{
    /// <inheritdoc />
    public IReadOnlyList<DocumentType> SupportedTypes =>
        new[] { DocumentType.Csv, DocumentType.Tsv }.ToList().AsReadOnly();

    /// <inheritdoc />
    public bool CanHandle(string filePath)
    {
        var ext = Path.GetExtension(filePath).ToLowerInvariant();
        return ext == ".csv" || ext == ".tsv";
    }

    /// <summary>
    /// Get metadata from a CSV file
    /// </summary>
    public DocumentMetadata GetMetadata(string filePath)
    {
        var metadata = new DocumentMetadata
        {
            FileName = Path.GetFileName(filePath),
            DocumentType = DocumentTypeHelper.FromExtension(filePath),
            FileSizeBytes = new FileInfo(filePath).Length,
            IsPasswordProtected = false
        };

        try
        {
            var rowCount = GetRowCount(filePath);
            var headers = GetHeaders(filePath);
            metadata.CustomProperties["RowCount"] = rowCount.ToString();
            metadata.CustomProperties["ColumnCount"] = headers.Count.ToString();
            metadata.CustomProperties["Delimiter"] = DetectDelimiter(filePath);
        }
        catch
        {
            // Minimal metadata if parsing fails
        }

        return metadata;
    }

    /// <summary>
    /// Extract all text from the CSV
    /// </summary>
    public string ExtractText(string filePath)
    {
        return File.ReadAllText(filePath);
    }

    /// <summary>
    /// Read CSV as a list of dictionaries (column name -> value)
    /// </summary>
    public List<Dictionary<string, string>> ReadAsRecords(string filePath, string? delimiter = null)
    {
        delimiter ??= DetectDelimiter(filePath);
        var config = new CsvConfiguration(CultureInfo.InvariantCulture)
        {
            Delimiter = delimiter,
            HasHeaderRecord = true,
            MissingFieldFound = null
        };

        using var reader = new StreamReader(filePath);
        using var csv = new CsvReader(reader, config);

        var records = new List<Dictionary<string, string>>();
        csv.Read();
        csv.ReadHeader();

        while (csv.Read())
        {
            var record = new Dictionary<string, string>();
            foreach (var header in csv.HeaderRecord ?? Array.Empty<string>())
            {
                record[header] = csv.GetField(header) ?? "";
            }
            records.Add(record);
        }

        return records;
    }

    /// <summary>
    /// Read CSV as a 2D grid (including header row)
    /// </summary>
    public List<List<string>> ReadAsGrid(string filePath, string? delimiter = null)
    {
        delimiter ??= DetectDelimiter(filePath);
        var config = new CsvConfiguration(CultureInfo.InvariantCulture)
        {
            Delimiter = delimiter,
            HasHeaderRecord = false
        };

        var result = new List<List<string>>();
        using var reader = new StreamReader(filePath);
        using var csv = new CsvReader(reader, config);

        while (csv.Read())
        {
            var row = new List<string>();
            for (int i = 0; csv.TryGetField<string>(i, out var field); i++)
            {
                row.Add(field ?? "");
            }
            result.Add(row);
        }

        return result;
    }

    /// <summary>
    /// Get column headers
    /// </summary>
    public List<string> GetHeaders(string filePath, string? delimiter = null)
    {
        delimiter ??= DetectDelimiter(filePath);
        var config = new CsvConfiguration(CultureInfo.InvariantCulture)
        {
            Delimiter = delimiter,
            HasHeaderRecord = true
        };

        using var reader = new StreamReader(filePath);
        using var csv = new CsvReader(reader, config);
        csv.Read();
        csv.ReadHeader();
        return csv.HeaderRecord?.ToList() ?? new List<string>();
    }

    /// <summary>
    /// Get the number of data rows (excluding header)
    /// </summary>
    public int GetRowCount(string filePath)
    {
        var lines = File.ReadAllLines(filePath);
        return Math.Max(0, lines.Length - 1);
    }

    /// <summary>
    /// Create an empty CSV file with just a header row
    /// </summary>
    public DocumentResult CreateEmpty(string outputPath)
    {
        try
        {
            File.WriteAllText(outputPath, "");
            return DocumentResult.Ok("Empty CSV file created.", outputPath);
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Failed to create CSV: {ex.Message}");
        }
    }

    /// <summary>
    /// Create a CSV from a list of records (dictionaries)
    /// </summary>
    public DocumentResult CreateFromRecords(string outputPath, List<Dictionary<string, string>> records, string delimiter = ",")
    {
        try
        {
            if (records.Count == 0)
            {
                File.WriteAllText(outputPath, "");
                return DocumentResult.Ok("Empty CSV created (no records).", outputPath);
            }

            var headers = records[0].Keys.ToList();
            var sb = new StringBuilder();
            sb.AppendLine(string.Join(delimiter, headers.Select(h => EscapeField(h, delimiter))));

            foreach (var record in records)
            {
                var values = headers.Select(h => EscapeField(record.GetValueOrDefault(h, ""), delimiter));
                sb.AppendLine(string.Join(delimiter, values));
            }

            File.WriteAllText(outputPath, sb.ToString());
            return DocumentResult.Ok($"CSV created with {records.Count} records.", outputPath);
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Failed to create CSV: {ex.Message}");
        }
    }

    /// <summary>
    /// Create a CSV from a 2D grid
    /// </summary>
    public DocumentResult CreateFromGrid(string outputPath, List<List<string>> grid, string delimiter = ",")
    {
        try
        {
            var sb = new StringBuilder();
            foreach (var row in grid)
            {
                sb.AppendLine(string.Join(delimiter, row.Select(f => EscapeField(f, delimiter))));
            }
            File.WriteAllText(outputPath, sb.ToString());
            return DocumentResult.Ok($"CSV created with {grid.Count} rows.", outputPath);
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Failed: {ex.Message}");
        }
    }

    /// <summary>
    /// Convert CSV to Excel format
    /// </summary>
    public DocumentResult ConvertToExcel(string csvPath, string xlsxPath, string? delimiter = null)
    {
        try
        {
            var grid = ReadAsGrid(csvPath, delimiter);
            var excelHandler = new ExcelHandler();
            return excelHandler.CreateFromData(xlsxPath, grid);
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Conversion failed: {ex.Message}");
        }
    }

    /// <summary>
    /// Convert between delimiters (e.g., CSV to TSV)
    /// </summary>
    public DocumentResult ConvertDelimiter(string inputPath, string outputPath, string fromDelimiter, string toDelimiter)
    {
        try
        {
            var grid = ReadAsGrid(inputPath, fromDelimiter);
            return CreateFromGrid(outputPath, grid, toDelimiter);
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Conversion failed: {ex.Message}");
        }
    }

    /// <summary>
    /// Replace text in every field, keeping the delimiter and text encoding
    /// </summary>
    public DocumentResult FindAndReplace(string inputPath, string outputPath, string find, string replace)
    {
        var invalid = TextReplacer.Validate(inputPath, outputPath, find);
        if (invalid != null) return invalid;

        try
        {
            var delimiter = DelimiterFor(inputPath);
            var encoding = ReadEncoding(inputPath);

            var count = 0;
            var output = new StringBuilder();
            foreach (var row in ReadRowsStrict(inputPath, delimiter))
            {
                var fields = row.Select(field =>
                {
                    count += (field.Length - field.Replace(find, string.Empty).Length) / find.Length;
                    return EscapeField(field.Replace(find, replace), delimiter);
                }).ToList();
                output.AppendLine(string.Join(delimiter, fields));
            }

            File.WriteAllText(outputPath, output.ToString(), encoding);
            return TextReplacer.Success(count, find, outputPath);
        }
        catch (DecoderFallbackException)
        {
            return DocumentResult.Fail("The file is not UTF-8 or UTF-16 text. Save it as UTF-8 and try again.");
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Find and replace failed: {ex.Message}");
        }
    }

    /// <summary>
    /// Copy a range of data rows (1-based, not counting the header) into a new file
    /// </summary>
    public DocumentResult ExtractRows(string inputPath, string outputPath, int startRow, int endRow,
        bool keepHeader = true)
    {
        var invalid = PathGuard.Check(inputPath, outputPath);
        if (invalid != null) return invalid;

        try
        {
            var delimiter = DelimiterFor(inputPath);
            var encoding = ReadEncoding(inputPath);
            var grid = ReadRowsStrict(inputPath, delimiter);
            var dataRows = Math.Max(0, grid.Count - 1);
            if (startRow < 1 || endRow < startRow || endRow > dataRows)
                return DocumentResult.Fail(
                    $"Invalid row range {startRow}-{endRow}. File has {dataRows} data rows.");

            // grid[0] is the header, so data row n is grid[n]
            var rows = grid.Skip(startRow).Take(endRow - startRow + 1);
            if (keepHeader) rows = rows.Prepend(grid[0]);

            var output = new StringBuilder();
            foreach (var row in rows)
                output.AppendLine(string.Join(delimiter, row.Select(f => EscapeField(f, delimiter))));

            File.WriteAllText(outputPath, output.ToString(), encoding);
            return DocumentResult.Ok($"Extracted rows {startRow}-{endRow}.", outputPath);
        }
        catch (DecoderFallbackException)
        {
            return DocumentResult.Fail("The file is not UTF-8 or UTF-16 text. Save it as UTF-8 and try again.");
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Failed to extract rows: {ex.Message}");
        }
    }

    /// <summary>
    /// Append the data rows of every file under the header of the first. All files must have the same header.
    /// </summary>
    public DocumentResult MergeDocuments(IEnumerable<string> inputPaths, string outputPath)
    {
        var paths = inputPaths?.ToList() ?? new List<string>();
        if (paths.Count == 0) return DocumentResult.Fail("No input files provided.");

        foreach (var path in paths)
        {
            var invalid = PathGuard.Check(path, outputPath);
            if (invalid != null) return invalid;
            if (!File.Exists(path)) return DocumentResult.Fail($"File not found: {path}");
        }

        try
        {
            var delimiter = DelimiterFor(paths[0]);
            var encoding = ReadEncoding(paths[0]);

            List<string>? header = null;
            var merged = new List<List<string>>();
            foreach (var path in paths)
            {
                ReadEncoding(path); // fails on text that is not UTF-8 or UTF-16
                var rows = ReadRowsStrict(path, DelimiterFor(path));
                if (rows.Count == 0)
                    return DocumentResult.Fail($"{Path.GetFileName(path)} has no rows.");

                if (header == null)
                {
                    header = rows[0];
                    merged.Add(header);
                }
                else if (!rows[0].SequenceEqual(header))
                {
                    return DocumentResult.Fail(
                        $"{Path.GetFileName(path)} has a different header row than {Path.GetFileName(paths[0])}.");
                }

                merged.AddRange(rows.Skip(1));
            }

            var output = new StringBuilder();
            foreach (var row in merged)
                output.AppendLine(string.Join(delimiter, row.Select(f => EscapeField(f, delimiter))));

            File.WriteAllText(outputPath, output.ToString(), encoding);
            return DocumentResult.Ok($"Merged {paths.Count} files into {merged.Count - 1} data rows.", outputPath);
        }
        catch (DecoderFallbackException)
        {
            return DocumentResult.Fail("A file is not UTF-8 or UTF-16 text. Save it as UTF-8 and try again.");
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Failed to merge files: {ex.Message}");
        }
    }

    private static string DelimiterFor(string path)
    {
        if (Path.GetExtension(path).Equals(".tsv", StringComparison.OrdinalIgnoreCase)) return "\t";

        // Delimiters inside a quoted field are text, so leave quoted parts out of the count
        var firstLine = File.ReadLines(path).FirstOrDefault() ?? "";
        var unquoted = string.Concat(firstLine.Split('"').Where((_, i) => i % 2 == 0));
        return new[] { ",", "\t", ";", "|" }.OrderByDescending(d => unquoted.Split(d).Length).First();
    }

    // For operations that write a new file: malformed data must fail, not be silently dropped
    private static List<List<string>> ReadRowsStrict(string path, string delimiter)
    {
        var config = new CsvConfiguration(CultureInfo.InvariantCulture)
        {
            Delimiter = delimiter,
            HasHeaderRecord = false,
            BadDataFound = args => throw new InvalidDataException(
                $"Malformed quoting on line {args.Context.Parser?.RawRow}.")
        };

        var rows = new List<List<string>>();
        using var reader = new StreamReader(path);
        using var parser = new CsvParser(reader, config);
        while (parser.Read())
            rows.Add(parser.Record!.ToList());
        return rows;
    }

    private static Encoding ReadEncoding(string path)
    {
        // Decode strictly: other encodings would silently turn accented characters into U+FFFD
        var strictUtf8 = new UTF8Encoding(false, throwOnInvalidBytes: true);
        using var reader = new StreamReader(path, strictUtf8, true);
        reader.ReadToEnd();
        return reader.CurrentEncoding;
    }

    /// <summary>
    /// Filter records based on a column value predicate
    /// </summary>
    public List<Dictionary<string, string>> FilterRecords(string filePath, string column, Func<string, bool> predicate)
    {
        var records = ReadAsRecords(filePath);
        return records.Where(r => r.ContainsKey(column) && predicate(r[column])).ToList();
    }

    /// <summary>
    /// Sort records by a column
    /// </summary>
    public List<Dictionary<string, string>> SortRecords(string filePath, string column, bool ascending = true)
    {
        var records = ReadAsRecords(filePath);
        return ascending
            ? records.OrderBy(r => r.GetValueOrDefault(column, "")).ToList()
            : records.OrderByDescending(r => r.GetValueOrDefault(column, "")).ToList();
    }

    /// <summary>
    /// Auto-detect the delimiter used in a CSV file
    /// </summary>
    public string DetectDelimiter(string filePath)
    {
        var firstLine = File.ReadLines(filePath).FirstOrDefault() ?? "";
        var delimiters = new[] { ",", "\t", ";", "|" };
        var counts = delimiters.Select(d => (Delimiter: d, Count: firstLine.Split(d).Length - 1));
        return counts.OrderByDescending(c => c.Count).First().Delimiter;
    }

    /// <summary>
    /// Escape a field value for CSV output
    /// </summary>
    public static string EscapeField(string field, string delimiter)
    {
        if (field.Contains(delimiter) || field.Contains('"') || field.Contains('\n') || field.Contains('\r'))
        {
            return $"\"{field.Replace("\"", "\"\"")}\"";
        }
        return field;
    }
}
