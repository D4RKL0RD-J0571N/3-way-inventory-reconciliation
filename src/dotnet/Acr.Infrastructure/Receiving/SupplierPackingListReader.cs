using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Diagnostics;
using ExcelDataReader;
using UglyToad.PdfPig;
using UglyToad.PdfPig.DocumentLayoutAnalysis.TextExtractor;

namespace Acr.Infrastructure.Receiving;

/// <summary>A normalized merchandise row extracted from a supplier packing list.</summary>
public sealed record SupplierPackingListRow(
    string MaterialCode,
    string Description,
    int? Units,
    int? Cartons,
    string SourceLocation,
    string RawText,
    double Confidence = 1.0,
    string Color = "");

/// <summary>Field-specific declared values explicitly accepted from the supplier document.</summary>
public sealed record SupplierPackingListOverride(
    int? Units,
    int? Cartons,
    string? SourceFilePath = null,
    string? UnitsSourceLocation = null,
    string? CartonsSourceLocation = null);

/// <summary>Reads tabular supplier packing lists from Excel and text-based PDFs.</summary>
public static class SupplierPackingListReader
{
    private static readonly string[] MaterialHeaders = ["MATERIAL", "MATERIAL CODE", "SKU", "ITEM", "ITEM NO", "STYLE", "STYLE NO", "ARTICULO", "ARTICULO NO", "CODIGO", "REF"];
    private static readonly string[] DescriptionHeaders = ["DESCRIPTION", "DESCRIPTION OF GOODS", "PRODUCT DESCRIPTION", "DESCRIPCION", "PRODUCT", "PRODUCT NAME"];
    private static readonly string[] ColorHeaders = ["COLOR", "COLOUR", "TONO", "SHADE"];
    private static readonly string[] UnitHeaders = ["TOTAL QTY", "TOTAL UNITS", "TOTAL PCS", "CANTIDAD UNIDADES", "CANTIDAD TOTAL", "UNIDADES TOTALES", "QUANTITY", "QTY", "UNITS", "PCS", "PIECES", "CANTIDAD", "UNIDADES"];
    private static readonly string[] CartonHeaders = ["TOTAL CTNS", "TOTAL CARTONS", "TOTAL BULTOS", "NO OF CARTONS", "CARTONS", "CTNS", "CARTON", "CARTON NOS", "CTN NOS", "PACKAGES", "CASES", "BULTOS", "CAJAS"];

    private static readonly string[] UnitExcludeTokens = ["QTY CTN", "QTY PER CTN", "PCS CTN", "UNITS CTN", "PER CTN", "PER CARTON", "POR BULTO", "X BULTO", "DOZ", "DOCENA", "SIZE RATIO", "RATIO", "NET WT", "GROSS WT", "WEIGHT", "PESO", "CBM", "DIMENSION"];
    private static readonly string[] CartonExcludeExact = ["CTN NO", "CARTON NO", "CARTON NUM", "CARTON NUMBER", "CTN NUMBER", "NO DE BULTO", "NRO BULTO"];
    private static readonly string[] CartonExcludeTokens = ["QTY CTN", "PCS CTN", "UNITS CTN", "PER CTN", "PER CARTON", "POR BULTO", "X BULTO", "NET WT", "GROSS WT", "WEIGHT", "PESO", "CBM", "DIMENSION"];
    private static readonly string[] MaterialExcludeTokens = ["COLOR", "COLOUR", "DESCRIPTION", "DESCRIPCION", "RATIO", "CTN", "CARTON", "QTY", "UNIT", "WT", "WEIGHT", "DIMENSION"];
    private static readonly Regex CartonRangeRegex = new(@"^\s*\d+\s*(?:[-~–]|TO)\s*\d+\s*$", RegexOptions.IgnoreCase | RegexOptions.Compiled);

    /// <summary>Parses a semicolon/newline-delimited list of packing list file paths.</summary>
    public static IReadOnlyList<string> ParseFilePaths(string? rawPaths)
    {
        if (string.IsNullOrWhiteSpace(rawPaths))
            return Array.Empty<string>();

        var paths = new List<string>();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (string part in rawPaths.Split([';', '\r', '\n'], StringSplitOptions.RemoveEmptyEntries))
        {
            string cleaned = part.Trim().Trim('"').Trim();
            if (cleaned.Length > 0 && seen.Add(cleaned))
                paths.Add(cleaned);
        }
        return paths;
    }

    /// <summary>Reads one or more supplier packing list files and combines their rows in file order.</summary>
    public static IReadOnlyList<SupplierPackingListRow> ReadMany(IReadOnlyList<string> filePaths)
    {
        ArgumentNullException.ThrowIfNull(filePaths);
        if (filePaths.Count == 0)
            return Array.Empty<SupplierPackingListRow>();
        if (filePaths.Count == 1)
            return Read(filePaths[0]);

        var combined = new List<SupplierPackingListRow>();
        foreach (string path in filePaths)
        {
            string fileName = Path.GetFileName(path);
            foreach (SupplierPackingListRow row in Read(path))
            {
                combined.Add(row with { SourceLocation = $"{fileName} | {row.SourceLocation}" });
            }
        }
        return combined;
    }

    /// <summary>Reads supported supplier document formats and returns normalized rows.</summary>
    public static IReadOnlyList<SupplierPackingListRow> Read(string filePath)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
        if (!File.Exists(filePath)) throw new FileNotFoundException("No se encontró la lista de empaque.", filePath);
        try
        {
            return Path.GetExtension(filePath).ToLowerInvariant() switch
            {
                ".xlsx" or ".xlsm" or ".xls" => ReadExcel(filePath),
                ".csv" => ReadCsv(filePath),
                ".pdf" => ReadPdf(filePath),
                ".png" or ".jpg" or ".jpeg" or ".tif" or ".tiff" => ReadImage(filePath),
                _ => throw new NotSupportedException("Formato no compatible. Use Excel (.xls, .xlsx, .xlsm), CSV, PDF, PNG, JPG o TIFF.")
            };
        }
        catch (Exception ex) when (IsProtectedDocumentError(ex))
        {
            throw new InvalidDataException("El archivo está cifrado o protegido con contraseña. Proporcione una copia sin protección para importar el Packing List.", ex);
        }
    }

    private sealed record HeaderColumns(int Row, int Material, int Description, int Color, int Units, int Cartons, int HeaderScore);

    private static IReadOnlyList<SupplierPackingListRow> ReadExcel(string path)
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        using var stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using IExcelDataReader reader = ExcelReaderFactory.CreateReader(stream);
        var sheetCandidates = new List<(int Score, IReadOnlyList<SupplierPackingListRow> Rows)>();
        do
        {
            var sheetRows = new List<(int Number, string[] Values)>();
            int rowNumber = 0;
            while (reader.Read())
            {
                rowNumber++;
                var values = new string[reader.FieldCount];
                for (int c = 0; c < reader.FieldCount; c++) values[c] = ToText(reader.GetValue(c));
                sheetRows.Add((rowNumber, values));
            }

            string sheetName = reader.Name ?? "";
            IReadOnlyList<SupplierPackingListRow> parsedSheetRows = ExtractTabularRows(sheetRows, sheetName, out HeaderColumns? header);
            if (header is null || parsedSheetRows.Count == 0) continue;

            int score = (sheetName.Contains("PACKING", StringComparison.OrdinalIgnoreCase) ? 10 : 0)
                        + (header.Cartons >= 0 ? 10 : 0)
                        + (header.Units >= 0 ? 3 : 0)
                        + header.HeaderScore;
            sheetCandidates.Add((score, parsedSheetRows));
        } while (reader.NextResult());

        if (sheetCandidates.Count == 0) throw new InvalidDataException("No se encontró una tabla de packing list. Revise los encabezados de material, unidades y bultos.");
        var ordered = sheetCandidates.OrderByDescending(x => x.Score).ToList();
        IReadOnlyList<SupplierPackingListRow> winningRows = ordered[0].Rows;
        if (ordered.Count > 1 && winningRows.Any(r => string.IsNullOrWhiteSpace(r.MaterialCode)))
        {
            List<SupplierPackingListRow> siblingRows = ordered.Skip(1).SelectMany(x => x.Rows).ToList();
            return EnrichMissingCodesFromSiblingSheets(winningRows, siblingRows);
        }
        return winningRows;
    }

    private static IReadOnlyList<SupplierPackingListRow> EnrichMissingCodesFromSiblingSheets(
        IReadOnlyList<SupplierPackingListRow> primaryRows,
        IReadOnlyList<SupplierPackingListRow> siblingRows)
    {
        var enriched = new List<SupplierPackingListRow>(primaryRows.Count);
        foreach (SupplierPackingListRow row in primaryRows)
        {
            if (!string.IsNullOrWhiteSpace(row.MaterialCode) || !row.Units.HasValue)
            {
                enriched.Add(row);
                continue;
            }

            string descNorm = NormalizeHeader(row.Description);
            List<string> matchedCodes = siblingRows
                .Where(s => !string.IsNullOrWhiteSpace(s.MaterialCode) &&
                            s.Units == row.Units &&
                            NormalizeHeader(s.Description) == descNorm)
                .Select(s => s.MaterialCode.Trim())
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();

            enriched.Add(matchedCodes.Count == 1
                ? row with { MaterialCode = matchedCodes[0] }
                : row);
        }
        return enriched;
    }

    private static IReadOnlyList<SupplierPackingListRow> ReadCsv(string path)
    {
        var sheetRows = new List<(int Number, string[] Values)>();
        int rowNumber = 0;
        using var reader = new StreamReader(path, Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
        foreach (string[] values in ParseCsvLines(reader))
        {
            rowNumber++;
            sheetRows.Add((rowNumber, values));
        }

        string fileName = Path.GetFileName(path);
        IReadOnlyList<SupplierPackingListRow> parsed = ExtractTabularRows(sheetRows, fileName, out _);
        if (parsed.Count == 0)
            throw new InvalidDataException("No se encontró una tabla de packing list en el CSV. Revise los encabezados de material, unidades y bultos.");
        return parsed;
    }

    private static IReadOnlyList<SupplierPackingListRow> ExtractTabularRows(
        IReadOnlyList<(int Number, string[] Values)> sheetRows,
        string sourceLabel,
        out HeaderColumns? header)
    {
        HeaderColumns? foundHeader = FindHeader(sheetRows);
        header = foundHeader;
        if (foundHeader is null)
            return Array.Empty<SupplierPackingListRow>();

        var parsedSheetRows = new List<SupplierPackingListRow>();
        foreach ((int number, string[] values) in sheetRows.Where(x => x.Number > foundHeader.Row))
        {
            if (IsSummaryOrFooterRow(values, foundHeader)) continue;
            string material = At(values, foundHeader.Material).Trim();
            string description = At(values, foundHeader.Description).Trim();
            int? units = ParseQuantity(At(values, foundHeader.Units));
            int? cartons = ParseQuantity(At(values, foundHeader.Cartons));
            bool hasBlankCodeItem = material.Length == 0 && description.Length >= 4 && (units is > 0 || cartons is > 0);
            if (!LooksLikeMaterial(material) && !hasBlankCodeItem) continue;
            string color = At(values, foundHeader.Color).Trim();
            if (units is null && cartons is null) continue;
            parsedSheetRows.Add(new SupplierPackingListRow(
                material,
                description,
                units,
                cartons,
                $"{sourceLabel}!fila {number}",
                string.Join(" | ", values.Where(v => v.Length > 0)),
                1.0,
                color));
        }
        return parsedSheetRows;
    }

    private static bool IsSummaryOrFooterRow(string[] values, HeaderColumns header)
    {
        int maxCol = Math.Min(values.Length - 1, Math.Max(header.Material, Math.Max(header.Description, header.Units)));
        for (int c = 0; c <= maxCol; c++)
        {
            if (c == header.Cartons) continue;
            string norm = NormalizeHeader(values[c]);
            if (norm.Length == 0) continue;
            if (norm == "SUB" ||
                norm.StartsWith("TOTAL", StringComparison.Ordinal) ||
                norm.StartsWith("SUBTOTAL", StringComparison.Ordinal) ||
                norm.StartsWith("GRAN TOTAL", StringComparison.Ordinal) ||
                norm.StartsWith("REMARKS", StringComparison.Ordinal) ||
                norm.StartsWith("SALES CONF", StringComparison.Ordinal) ||
                norm.StartsWith("PAGE", StringComparison.Ordinal) ||
                norm.StartsWith("THE CONTAINER", StringComparison.Ordinal))
                return true;
        }
        return false;
    }

    private static HeaderColumns? FindHeader(IReadOnlyList<(int Number, string[] Values)> rows)
    {
        HeaderColumns? best = null;
        foreach (var row in rows.Take(60))
        {
            int material = PickBestColumn(row.Values, MaterialHeaders, MaterialExcludeTokens, exactBonus: 40);
            int description = PickBestColumn(row.Values, DescriptionHeaders, [], exactBonus: 30);
            int color = PickBestColumn(row.Values, ColorHeaders, [], exactBonus: 30);
            int units = PickBestColumn(row.Values, UnitHeaders, UnitExcludeTokens, exactBonus: 40, preferTotalPrefix: true);
            int cartons = PickBestColumn(
                row.Values,
                CartonHeaders,
                CartonExcludeTokens,
                exactBonus: 40,
                preferTotalPrefix: true,
                excludeExact: CartonExcludeExact,
                columnReject: col => LooksLikeCartonRangeColumn(rows, row.Number, col));

            if (material < 0 || (units < 0 && cartons < 0))
                continue;

            int score = (units >= 0 ? 10 : 0) + (cartons >= 0 ? 10 : 0) + (description >= 0 ? 4 : 0) + (color >= 0 ? 4 : 0);
            if (best is null || score > best.HeaderScore)
                best = new HeaderColumns(row.Number, material, description, color, units, cartons, score);
        }
        return best;
    }

    private static bool LooksLikeCartonRangeColumn(IReadOnlyList<(int Number, string[] Values)> rows, int headerRow, int colIdx)
    {
        int checkedCells = 0;
        foreach ((int number, string[] values) in rows)
        {
            if (number <= headerRow) continue;
            string raw = At(values, colIdx).Trim();
            if (raw.Length == 0) continue;
            if (CartonRangeRegex.IsMatch(raw))
                return true;
            if (++checkedCells >= 25)
                break;
        }
        return false;
    }

    private static int PickBestColumn(
        string[] rowValues,
        string[] headers,
        string[] excludeTokens,
        int exactBonus,
        bool preferTotalPrefix = false,
        string[]? excludeExact = null,
        Func<int, bool>? columnReject = null)
    {
        int bestCol = -1;
        int bestScore = 0;
        for (int c = 0; c < rowValues.Length; c++)
        {
            string value = NormalizeHeader(rowValues[c]);
            if (value.Length == 0) continue;
            if (excludeTokens.Any(tok => value.Contains(tok, StringComparison.Ordinal))) continue;
            if (excludeExact is not null && excludeExact.Any(tok => value == tok)) continue;
            if (columnReject is not null && columnReject(c)) continue;

            int score = ScoreHeaderMatch(value, headers, exactBonus, preferTotalPrefix);
            if (score > bestScore)
            {
                bestScore = score;
                bestCol = c;
            }
        }
        return bestCol;
    }

    private static int ScoreHeaderMatch(string normalizedValue, string[] headers, int exactBonus, bool preferTotalPrefix)
    {
        int best = 0;
        for (int i = 0; i < headers.Length; i++)
        {
            string h = NormalizeHeader(headers[i]);
            if (normalizedValue == h)
            {
                int score = 100 + exactBonus - i;
                if (score > best) best = score;
            }
            else if (normalizedValue.Contains(h, StringComparison.Ordinal))
            {
                int score = 50 + (preferTotalPrefix && h.StartsWith("TOTAL", StringComparison.Ordinal) ? 40 : 0) - i;
                if (score > best) best = score;
            }
        }
        return best;
    }

    private static IEnumerable<string[]> ParseCsvLines(StreamReader reader)
    {
        var fields = new List<string>();
        var current = new StringBuilder();
        bool inQuotes = false;
        while (reader.Peek() >= 0)
        {
            char ch = (char)reader.Read();
            if (inQuotes)
            {
                if (ch == '"' && reader.Peek() == '"')
                {
                    reader.Read();
                    current.Append('"');
                }
                else if (ch == '"')
                {
                    inQuotes = false;
                }
                else
                {
                    current.Append(ch);
                }
            }
            else if (ch == '"')
            {
                inQuotes = true;
            }
            else if (ch == ',')
            {
                fields.Add(current.ToString());
                current.Clear();
            }
            else if (ch == '\r' || ch == '\n')
            {
                if (ch == '\r' && reader.Peek() == '\n') reader.Read();
                fields.Add(current.ToString());
                yield return fields.ToArray();
                fields.Clear();
                current.Clear();
            }
            else
            {
                current.Append(ch);
            }
        }

        if (current.Length > 0 || fields.Count > 0)
        {
            fields.Add(current.ToString());
            yield return fields.ToArray();
        }
    }

    private static IReadOnlyList<SupplierPackingListRow> ReadPdf(string path)
    {
        using PdfDocument document = PdfDocument.Open(path);
        var rows = new List<SupplierPackingListRow>();
        Regex itemPattern = GetPdfItemPattern();

        foreach (var page in document.GetPages())
        {
            string text = ContentOrderTextExtractor.GetText(page);
            foreach (Match match in itemPattern.Matches(text))
            {
                string normalized = Regex.Replace(match.Value, @"\s+", " ").Trim();
                int? units = ParseQuantity(match.Groups["units"].Value);
                int? cartons = ParseQuantity(match.Groups["cartons"].Value);
                if (units is null && cartons is null) continue;
                int lineNumber = text.Take(match.Index).Count(c => c == '\n') + 1;
                rows.Add(new SupplierPackingListRow(match.Groups["code"].Value,
                    match.Groups["description"].Value.Trim(), units, cartons,
                    $"página {page.Number}, línea {lineNumber}", normalized));
            }
        }

        if (rows.Count == 0)
        {
            string? rasterizer = FindExecutable("pdftoppm");
            if (rasterizer is null)
                throw new InvalidDataException("El PDF no contiene texto seleccionable. Para leerlo como escaneo instale pdftoppm y Tesseract OCR, o use una versión digital del packing list.");
            string tempDir = Path.Combine(Path.GetTempPath(), $"acr-pl-{Guid.NewGuid():N}");
            Directory.CreateDirectory(tempDir);
            try
            {
                string prefix = Path.Combine(tempDir, "page");
                RunProcess(rasterizer, ["-png", "-r", "300", path, prefix]);
                foreach (string image in Directory.EnumerateFiles(tempDir, "page-*.png").OrderBy(x => x, StringComparer.OrdinalIgnoreCase))
                    rows.AddRange(ReadOcrImage(image, Path.GetFileName(path)));
            }
            finally
            {
                try { Directory.Delete(tempDir, recursive: true); } catch { }
            }
        }
        if (rows.Count == 0)
            throw new InvalidDataException("No se detectaron filas de artículos en el PDF. Revise la calidad del documento o use una versión con texto seleccionable.");
        return rows;
    }

    private static IReadOnlyList<SupplierPackingListRow> ReadImage(string path) => ReadOcrImage(path, Path.GetFileName(path));

    private static IReadOnlyList<SupplierPackingListRow> ReadOcrImage(string imagePath, string sourceName)
    {
        string? tesseract = FindExecutable("tesseract");
        if (tesseract is null)
            throw new NotSupportedException("No se encontró Tesseract OCR. Instale Tesseract localmente para leer imágenes o escaneos, o use Excel / un PDF con texto seleccionable.");

        string tsv;
        try { tsv = RunProcess(tesseract, [imagePath, "stdout", "-l", "eng+spa", "tsv"]); }
        catch (InvalidDataException) { tsv = RunProcess(tesseract, [imagePath, "stdout", "-l", "eng", "tsv"]); }
        var lines = new List<(int Page, int Block, int Paragraph, int Line, double Confidence, string Text)>();
        foreach (string row in tsv.Split('\n', StringSplitOptions.RemoveEmptyEntries).Skip(1))
        {
            string[] fields = row.Split('\t');
            if (fields.Length < 12 || !int.TryParse(fields[0], out int level) || level != 5) continue;
            if (!int.TryParse(fields[1], out int page) || !int.TryParse(fields[2], out int block) ||
                !int.TryParse(fields[3], out int paragraph) || !int.TryParse(fields[4], out int line)) continue;
            double.TryParse(fields[10], NumberStyles.Float, CultureInfo.InvariantCulture, out double confidence);
            string text = fields[11].Trim();
            if (text.Length > 0) lines.Add((page, block, paragraph, line, Math.Max(0, confidence) / 100d, text));
        }

        var parsed = new List<SupplierPackingListRow>();
        var pattern = GetPdfItemPattern();
        foreach (var group in lines.GroupBy(x => (x.Page, x.Block, x.Paragraph, x.Line)))
        {
            string text = string.Join(" ", group.Select(x => x.Text));
            Match match = pattern.Match(text);
            if (!match.Success) continue;
            double confidence = group.Average(x => x.Confidence);
            parsed.Add(new SupplierPackingListRow(
                match.Groups["code"].Value,
                match.Groups["description"].Value.Trim(),
                ParseQuantity(match.Groups["units"].Value),
                ParseQuantity(match.Groups["cartons"].Value),
                $"{sourceName}, OCR línea {group.Key.Line}",
                text,
                confidence));
        }
        return parsed;
    }

    private static Regex GetPdfItemPattern() => new(
        @"^\s*(?<code>[A-Z0-9][A-Z0-9._/-]{4,})\s+(?<description>.+?)\s+(?<units>[\d,]+)\s*(?<uom>SET|PCS?|UN|PAIRS?)\s+(?<cartons>[\d,]+)\s+(?<gross>[\d,.]+)\s+(?<net>[\d,.]+)\s+(?<cbm>[\d,.]+)(?=\s|$)",
        RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.Singleline | RegexOptions.Multiline);

    private static string? FindExecutable(string name)
    {
        string? path = Environment.GetEnvironmentVariable("PATH");
        if (string.IsNullOrWhiteSpace(path)) return null;
        foreach (string folder in path.Split(Path.PathSeparator, StringSplitOptions.RemoveEmptyEntries))
        {
            string candidate = Path.Combine(folder.Trim('"'), name + ".exe");
            if (File.Exists(candidate)) return candidate;
            candidate = Path.Combine(folder.Trim('"'), name);
            if (File.Exists(candidate)) return candidate;
        }
        return null;
    }

    private static bool IsProtectedDocumentError(Exception error)
    {
        for (Exception? current = error; current is not null; current = current.InnerException)
        {
            string message = current.Message;
            if (message.Contains("password", StringComparison.OrdinalIgnoreCase) ||
                message.Contains("encrypted", StringComparison.OrdinalIgnoreCase) ||
                message.Contains("decrypt", StringComparison.OrdinalIgnoreCase) ||
                message.Contains("protected", StringComparison.OrdinalIgnoreCase))
                return true;
            if (current.GetType().Name.Contains("Encrypted", StringComparison.OrdinalIgnoreCase) ||
                current.GetType().Name.Contains("Password", StringComparison.OrdinalIgnoreCase))
                return true;
        }
        return false;
    }

    private static string RunProcess(string executable, IReadOnlyList<string> arguments)
    {
        var start = new ProcessStartInfo(executable)
        {
            UseShellExecute = false,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            CreateNoWindow = true
        };
        foreach (string argument in arguments) start.ArgumentList.Add(argument);
        using Process process = Process.Start(start) ?? throw new InvalidOperationException($"No se pudo iniciar {Path.GetFileName(executable)}.");
        string output = process.StandardOutput.ReadToEnd();
        string error = process.StandardError.ReadToEnd();
        process.WaitForExit();
        if (process.ExitCode != 0) throw new InvalidDataException($"Falló la lectura OCR: {error.Trim()}");
        return output;
    }

    private static string ToText(object? value) => value switch
    {
        null => "",
        DateTime date => date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
        double number => number.ToString("0.########", CultureInfo.InvariantCulture),
        _ => Convert.ToString(value, CultureInfo.InvariantCulture) ?? ""
    };

    private static string At(string[] row, int column) => column >= 0 && column < row.Length ? row[column] : "";

    private static int? ParseQuantity(string value)
    {
        string cleaned = value.Trim().Replace(",", "").Replace(" ", "");
        if (cleaned.Length == 0) return null;
        return decimal.TryParse(cleaned, NumberStyles.Number, CultureInfo.InvariantCulture, out decimal parsed)
            ? (int)Math.Round(parsed, MidpointRounding.AwayFromZero)
            : null;
    }

    private static bool LooksLikeMaterial(string value)
    {
        if (value.Length < 4 || !value.Any(char.IsLetterOrDigit) || !value.Any(char.IsDigit))
            return false;

        string upper = value.Trim().ToUpperInvariant();
        return !upper.StartsWith("TOTAL", StringComparison.Ordinal) &&
               !upper.StartsWith("SUBTOTAL", StringComparison.Ordinal) &&
               !upper.StartsWith("SALES CONF", StringComparison.Ordinal) &&
               !upper.StartsWith("PAGE", StringComparison.Ordinal);
    }

    private static string NormalizeHeader(string value)
    {
        string decomposed = value.Normalize(NormalizationForm.FormD);
        var output = new StringBuilder(decomposed.Length);
        foreach (char c in decomposed)
            if (CharUnicodeInfo.GetUnicodeCategory(c) != UnicodeCategory.NonSpacingMark)
                output.Append(char.IsLetterOrDigit(c) ? char.ToUpperInvariant(c) : ' ');
        return Regex.Replace(output.ToString(), @"\s+", " ").Trim();
    }
}
