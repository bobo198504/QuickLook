// Copyright © 2017-2026 QL-Win Contributors
//
// This file is part of QuickLook program.
//
// This program is free software: you can redistribute it and/or modify
// it under the terms of the GNU General Public License as published by
// the Free Software Foundation, either version 3 of the License, or
// (at your option) any later version.
//
// This program is distributed in the hope that it will be useful,
// but WITHOUT ANY WARRANTY; without even the implied warranty of
// MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
// GNU General Public License for more details.
//
// You should have received a copy of the GNU General Public License
// along with this program.  If not, see <http://www.gnu.org/licenses/>.

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using System.Xml.Linq;

namespace QuickLook.Plugin.OfficeViewer;

internal static partial class OfficePreviewReader
{
    private static readonly XNamespace S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    private static readonly uint[] IndexedColors =
    [
        0xFF000000, 0xFFFFFFFF, 0xFFFF0000, 0xFF00FF00, 0xFF0000FF, 0xFFFFFF00, 0xFFFF00FF, 0xFF00FFFF,
        0xFF000000, 0xFFFFFFFF, 0xFFFF0000, 0xFF00FF00, 0xFF0000FF, 0xFFFFFF00, 0xFFFF00FF, 0xFF00FFFF,
        0xFF800000, 0xFF008000, 0xFF000080, 0xFF808000, 0xFF800080, 0xFF008080, 0xFFC0C0C0, 0xFF808080,
        0xFF9999FF, 0xFF993366, 0xFFFFFFCC, 0xFFCCFFFF, 0xFF660066, 0xFFFF8080, 0xFF0066CC, 0xFFCCCCFF,
        0xFF000080, 0xFFFF00FF, 0xFFFFFF00, 0xFF00FFFF, 0xFF800080, 0xFF800000, 0xFF008080, 0xFF0000FF,
        0xFF00CCFF, 0xFFCCFFFF, 0xFFCCFFCC, 0xFFFFFF99, 0xFF99CCFF, 0xFFFF99CC, 0xFFCC99FF, 0xFFFFCC99,
        0xFF3366FF, 0xFF33CCCC, 0xFF99CC00, 0xFFFFCC00, 0xFFFF9900, 0xFFFF6600, 0xFF666699, 0xFF969696,
        0xFF003366, 0xFF339966, 0xFF003300, 0xFF333300, 0xFF993300, 0xFF993366, 0xFF333399, 0xFF333333
    ];

    private static readonly Dictionary<int, string> BuiltInNumberFormats = new()
    {
        [0] = "General",
        [1] = "0",
        [2] = "0.00",
        [3] = "#,##0",
        [4] = "#,##0.00",
        [9] = "0%",
        [10] = "0.00%",
        [11] = "0.00E+00",
        [14] = "yyyy-MM-dd",
        [15] = "dd-MMM-yy",
        [16] = "dd-MMM",
        [17] = "MMM-yy",
        [18] = "h:mm AM/PM",
        [19] = "h:mm:ss AM/PM",
        [20] = "H:mm",
        [21] = "H:mm:ss",
        [22] = "yyyy-MM-dd H:mm",
        [37] = "#,##0;(#,##0)",
        [38] = "#,##0;(#,##0)",
        [39] = "#,##0.00;(#,##0.00)",
        [40] = "#,##0.00;(#,##0.00)",
        [45] = "mm:ss",
        [46] = "[h]:mm:ss",
        [47] = "mm:ss.0",
        [49] = "@"
    };

    private static void ReadSpreadsheet(
        PreviewPackage package,
        OfficePreviewContent result,
        CancellationToken token)
    {
        var rootRelationships = ReadRelationships(package, "_rels/.rels", token);
        var workbookPart = FindRelationshipTarget(rootRelationships, "/officeDocument") ?? "xl/workbook.xml";
        var workbookRelationships = ReadRelationships(package, GetRelationshipsPart(workbookPart), token);
        var workbookBytes = package.ReadBytes(workbookPart, MaxMetaPartBytes, token, out _)
                            ?? throw new InvalidDataException("The workbook part is missing.");
        var workbook = LoadXml(workbookBytes);

        var sheets = new List<SpreadsheetSheetInfo>();
        foreach (var sheet in workbook.Descendants(S + "sheet"))
        {
            var id = GetRelationshipId(sheet);
            if (string.IsNullOrEmpty(id))
                continue;
            sheets.Add(new SpreadsheetSheetInfo
            {
                Id = id,
                Name = NormalizeWhitespace((string)sheet.Attribute("name")) is { Length: > 0 } name
                    ? name
                    : $"Sheet {sheets.Count + 1}"
            });
        }
        if (sheets.Count == 0)
            throw new InvalidDataException("The workbook contains no sheets.");

        var activeTab = Math.Max(0, ReadInt(
            (string)workbook.Descendants(S + "workbookView").FirstOrDefault()?.Attribute("activeTab"), 0));
        activeTab = Math.Min(activeTab, sheets.Count - 1);
        var selectedSheet = sheets[activeTab];
        var relationship = workbookRelationships.FirstOrDefault(r => r.Id == selectedSheet.Id)
                           ?? throw new InvalidDataException("The worksheet relationship is missing.");

        var theme = ReadSpreadsheetTheme(package, workbookRelationships, token);
        var styles = ReadSpreadsheetStyles(package, workbookRelationships, theme, token);
        var sharedStringsPart = FindRelationshipTarget(workbookRelationships, "/sharedStrings")
                                ?? "xl/sharedStrings.xml";
        var sharedStrings = ReadSharedStrings(package, sharedStringsPart, token);
        var date1904 = ReadBooleanProperty(
            workbook.Descendants(S + "workbookPr").FirstOrDefault(),
            "date1904") == true;

        var worksheetBytes = package.ReadBytes(relationship.Target, MaxXmlPartBytes, token, out var truncated)
                             ?? throw new InvalidDataException("The worksheet is missing.");
        var worksheet = LoadXml(worksheetBytes);
        var preview = BuildWorksheetPreview(
            worksheet, styles, sharedStrings, date1904, token, truncated);
        preview.SheetName = selectedSheet.Name;
        preview.SheetCount = sheets.Count;
        result.Spreadsheet = preview;

        var size = $"{preview.RowCount} × {preview.ColumnCount}";
        result.Summary = sheets.Count == 1
            ? $"{selectedSheet.Name} · {size} · visual snapshot"
            : $"{selectedSheet.Name} · {size} · sheet {activeTab + 1} of {sheets.Count} · visual snapshot";
        if (preview.Truncated)
            result.Summary += " · truncated";
    }

    private static SpreadsheetTheme ReadSpreadsheetTheme(
        PreviewPackage package,
        List<OfficeRelationship> relationships,
        CancellationToken token)
    {
        var theme = new SpreadsheetTheme();
        var part = relationships.FirstOrDefault(r =>
            r.Type.EndsWith("/theme", StringComparison.OrdinalIgnoreCase))?.Target;
        if (string.IsNullOrEmpty(part))
            return theme;
        var bytes = package.ReadBytes(part, MaxMetaPartBytes, token, out _);
        if (bytes == null)
            return theme;

        var document = LoadXml(bytes);
        var scheme = document.Descendants(A + "clrScheme").FirstOrDefault();
        if (scheme == null)
            return theme;
        foreach (var slot in scheme.Elements())
        {
            var colorElement = slot.Elements().FirstOrDefault();
            var value = (string)colorElement?.Attribute("val")
                        ?? (string)colorElement?.Attribute("lastClr");
            var color = ParseHexColor(value);
            if (color.HasValue)
                theme.Scheme[slot.Name.LocalName] = color.Value;
        }
        return theme;
    }

    private static SpreadsheetStyleSheet ReadSpreadsheetStyles(
        PreviewPackage package,
        List<OfficeRelationship> relationships,
        SpreadsheetTheme theme,
        CancellationToken token)
    {
        var sheet = new SpreadsheetStyleSheet();
        var part = relationships.FirstOrDefault(r =>
            r.Type.EndsWith("/styles", StringComparison.OrdinalIgnoreCase))?.Target
                   ?? "xl/styles.xml";
        var bytes = package.ReadBytes(part, MaxMetaPartBytes, token, out _);
        if (bytes == null)
            return sheet;

        var document = LoadXml(bytes);
        var root = document.Root;
        if (root == null)
            return sheet;

        foreach (var format in root.Element(S + "numFmts")?.Elements(S + "numFmt")
                              ?? Enumerable.Empty<XElement>())
        {
            var id = ReadInt((string)format.Attribute("numFmtId"), -1);
            var code = (string)format.Attribute("formatCode");
            if (id >= 0 && !string.IsNullOrEmpty(code))
                sheet.NumberFormats[id] = code;
        }

        foreach (var fontElement in root.Element(S + "fonts")?.Elements(S + "font")
                                   ?? Enumerable.Empty<XElement>())
        {
            var font = new SpreadsheetFont
            {
                Bold = fontElement.Element(S + "b") != null && IsTrue(fontElement.Element(S + "b")),
                Italic = fontElement.Element(S + "i") != null && IsTrue(fontElement.Element(S + "i")),
                Name = (string)fontElement.Element(S + "name")?.Attribute("val") ?? "Calibri",
                Size = ReadDouble((string)fontElement.Element(S + "sz")?.Attribute("val"), 11.0) * 96.0 / 72.0,
                Color = ReadSpreadsheetColor(fontElement.Element(S + "color"), theme)
            };
            sheet.Fonts.Add(font);
        }

        foreach (var fillElement in root.Element(S + "fills")?.Elements(S + "fill")
                                   ?? Enumerable.Empty<XElement>())
        {
            var pattern = fillElement.Descendants(S + "patternFill").FirstOrDefault();
            uint? fill = null;
            if (pattern != null
                && string.Equals((string)pattern.Attribute("patternType"), "solid", StringComparison.OrdinalIgnoreCase))
            {
                fill = ReadSpreadsheetColor(pattern.Element(S + "fgColor"), theme);
            }
            sheet.Fills.Add(fill);
        }

        foreach (var xfElement in root.Element(S + "cellXfs")?.Elements(S + "xf")
                                 ?? Enumerable.Empty<XElement>())
        {
            var alignment = xfElement.Element(S + "alignment");
            var horizontal = (string)alignment?.Attribute("horizontal");
            sheet.CellFormats.Add(new SpreadsheetCellFormat
            {
                FontId = ReadInt((string)xfElement.Attribute("fontId"), 0),
                FillId = ReadInt((string)xfElement.Attribute("fillId"), 0),
                NumberFormatId = ReadInt((string)xfElement.Attribute("numFmtId"), 0),
                Alignment = horizontal switch
                {
                    "center" or "centerContinuous" or "distributed" => OfficeTextAlignment.Center,
                    "right" => OfficeTextAlignment.Right,
                    "justify" => OfficeTextAlignment.Justify,
                    _ => (OfficeTextAlignment?)null
                },
                WrapText = string.Equals((string)alignment?.Attribute("wrapText"), "1",
                    StringComparison.OrdinalIgnoreCase)
            });
        }

        return sheet;
    }

    private static uint? ReadSpreadsheetColor(XElement color, SpreadsheetTheme theme)
    {
        if (color == null)
            return null;
        var rgb = ParseHexColor((string)color.Attribute("rgb"));
        if (rgb.HasValue)
            return rgb;

        var indexed = (string)color.Attribute("indexed");
        if (int.TryParse(indexed, NumberStyles.Integer, Invariant, out var index)
            && index >= 0 && index < IndexedColors.Length)
        {
            return IndexedColors[index];
        }

        var themeIndex = (string)color.Attribute("theme");
        if (int.TryParse(themeIndex, NumberStyles.Integer, Invariant, out var t)
            && theme.TryGet(t, out var themeColor))
        {
            var tint = ReadDouble((string)color.Attribute("tint"));
            return ApplyTint(themeColor, tint);
        }

        return null;
    }

    private static uint ApplyTint(uint color, double tint)
    {
        if (Math.Abs(tint) < 0.0001)
            return color;
        tint = Math.Max(-1, Math.Min(1, tint));
        var target = tint < 0 ? 0.0 : 255.0;
        var factor = Math.Abs(tint);
        byte Adjust(byte channel) =>
            (byte)Math.Round(channel + (target - channel) * factor);

        return 0xFF000000u
               | (uint)Adjust((byte)(color >> 16)) << 16
               | (uint)Adjust((byte)(color >> 8)) << 8
               | Adjust((byte)color);
    }

    private static List<string> ReadSharedStrings(
        PreviewPackage package,
        string part,
        CancellationToken token)
    {
        var values = new List<string>();
        var bytes = package.ReadBytes(part, MaxXmlPartBytes, token, out _);
        if (bytes == null)
            return values;
        var document = LoadXml(bytes);
        foreach (var item in document.Descendants(S + "si").Take(MaxCells * 2))
        {
            token.ThrowIfCancellationRequested();
            var builder = new System.Text.StringBuilder();
            foreach (var text in item.Descendants(S + "t"))
            {
                if (text.Ancestors(S + "rPh").Any())
                    continue;
                builder.Append(text.Value);
                if (builder.Length >= 4_000)
                    break;
            }
            values.Add(builder.ToString());
        }
        return values;
    }

    private static SpreadsheetPreviewDocument BuildWorksheetPreview(
        XDocument worksheet,
        SpreadsheetStyleSheet styles,
        List<string> sharedStrings,
        bool date1904,
        CancellationToken token,
        bool sourceTruncated)
    {
        var preview = new SpreadsheetPreviewDocument { Truncated = sourceTruncated };
        var widths = Enumerable.Repeat(64.0, MaxSheetColumns).ToArray();
        foreach (var column in worksheet.Descendants(S + "cols").Elements(S + "col"))
        {
            var min = Math.Max(0, ReadInt((string)column.Attribute("min"), 1) - 1);
            var max = Math.Min(MaxSheetColumns - 1, ReadInt((string)column.Attribute("max"), min + 1) - 1);
            var excelWidth = ReadDouble((string)column.Attribute("width"), 8.43);
            var pixels = Math.Max(28.0, Math.Min(320.0, excelWidth * 7.0 + 5.0));
            for (var i = min; i <= max; i++)
                widths[i] = pixels;
        }

        var heights = Enumerable.Repeat(22.0, MaxSheetRows).ToArray();
        var cells = new List<SpreadsheetCell>();
        var maxRow = -1;
        var maxColumn = -1;
        var fallbackRow = 0;
        var fallbackColumn = 0;
        var sheetData = worksheet.Descendants(S + "sheetData").FirstOrDefault();
        if (sheetData != null)
        {
            foreach (var rowElement in sheetData.Elements(S + "row"))
            {
                token.ThrowIfCancellationRequested();
                var rowIndex = ReadInt((string)rowElement.Attribute("r"), fallbackRow + 1) - 1;
                fallbackRow = rowIndex;
                if (rowIndex < 0 || rowIndex >= MaxSheetRows)
                {
                    preview.Truncated = true;
                    continue;
                }
                var height = (string)rowElement.Attribute("ht");
                if (!string.IsNullOrEmpty(height))
                    heights[rowIndex] = Math.Max(18.0, Math.Min(160.0, ReadDouble(height) * 96.0 / 72.0));

                fallbackColumn = 0;
                foreach (var cellElement in rowElement.Elements(S + "c"))
                {
                    if (cells.Count >= MaxCells)
                    {
                        preview.Truncated = true;
                        break;
                    }

                    ParseCellReference((string)cellElement.Attribute("r"),
                        out var parsedRow, out var parsedColumn);
                    var row = parsedRow >= 0 ? parsedRow : rowIndex;
                    var column = parsedColumn >= 0 ? parsedColumn : fallbackColumn;
                    fallbackColumn = column + 1;
                    if (row < 0 || row >= MaxSheetRows || column < 0 || column >= MaxSheetColumns)
                    {
                        preview.Truncated = true;
                        continue;
                    }

                    var styleIndex = ReadInt((string)cellElement.Attribute("s"), 0);
                    var cellFormat = styles.GetFormat(styleIndex);
                    var cell = new SpreadsheetCell
                    {
                        Row = row,
                        Column = column
                    };
                    styles.ApplyFormat(cell, cellFormat);
                    var type = (string)cellElement.Attribute("t");
                    string text;
                    if (type == "inlineStr")
                    {
                        var inline = cellElement.Element(S + "is");
                        text = inline == null
                            ? string.Empty
                            : string.Concat(inline.Descendants(S + "t")
                                .Where(t => !t.Ancestors(S + "rPh").Any()).Select(t => t.Value));
                    }
                    else
                    {
                        var value = cellElement.Element(S + "v")?.Value;
                        text = FormatCellValue(value, type, cellFormat, styles, sharedStrings, date1904);
                        if (cellFormat.Alignment == null
                            && type is not ("s" or "inlineStr" or "str" or "b" or "e")
                            && double.TryParse(value, NumberStyles.Float, Invariant, out _))
                        {
                            cell.Alignment = OfficeTextAlignment.Right;
                        }
                    }

                    if (string.IsNullOrEmpty(text)
                        && !cell.Background.HasValue
                        && !cell.Bold
                        && !cell.Italic)
                    {
                        continue;
                    }

                    cell.Text = text;
                    cells.Add(cell);
                    maxRow = Math.Max(maxRow, row);
                    maxColumn = Math.Max(maxColumn, column);
                }

                if (maxRow >= MaxSheetRows - 1 || cells.Count >= MaxCells)
                {
                    preview.Truncated = true;
                    break;
                }
            }
        }

        foreach (var mergeElement in worksheet.Descendants(S + "mergeCell"))
        {
            var reference = (string)mergeElement.Attribute("ref");
            if (string.IsNullOrEmpty(reference))
                continue;
            var parts = reference.Split(':');
            ParseCellReference(parts[0], out var row1, out var column1);
            ParseCellReference(parts.Length > 1 ? parts[1] : parts[0], out var row2, out var column2);
            if (row1 < 0 || column1 < 0 || row2 < row1 || column2 < column1)
                continue;
            if (row1 >= MaxSheetRows || column1 >= MaxSheetColumns)
            {
                preview.Truncated = true;
                continue;
            }
            preview.Merges.Add(new SpreadsheetMergedRange
            {
                Row = row1,
                Column = column1,
                RowSpan = Math.Min(MaxSheetRows - row1, row2 - row1 + 1),
                ColumnSpan = Math.Min(MaxSheetColumns - column1, column2 - column1 + 1)
            });
            maxRow = Math.Max(maxRow, Math.Min(MaxSheetRows - 1, row2));
            maxColumn = Math.Max(maxColumn, Math.Min(MaxSheetColumns - 1, column2));
        }

        preview.RowCount = Math.Max(1, maxRow + 1);
        preview.ColumnCount = Math.Max(1, maxColumn + 1);
        preview.ColumnWidths = widths.Take(preview.ColumnCount).ToArray();
        preview.RowHeights = heights.Take(preview.RowCount).ToArray();
        preview.Cells.AddRange(cells);
        return preview;
    }

    private static void ParseCellReference(string reference, out int row, out int column)
    {
        row = -1;
        column = -1;
        if (string.IsNullOrEmpty(reference))
            return;

        var split = 0;
        while (split < reference.Length && char.IsLetter(reference[split]))
            split++;
        if (split == 0 || split >= reference.Length
                       || !int.TryParse(reference.Substring(split), NumberStyles.Integer,
                           Invariant, out var parsedRow))
        {
            return;
        }

        column = 0;
        for (var i = 0; i < split; i++)
            column = column * 26 + char.ToUpperInvariant(reference[i]) - 'A' + 1;
        column--;
        row = parsedRow - 1;
    }

    private static string FormatCellValue(
        string value,
        string type,
        SpreadsheetCellFormat format,
        SpreadsheetStyleSheet styles,
        List<string> sharedStrings,
        bool date1904)
    {
        if (type == "s")
        {
            return int.TryParse(value, NumberStyles.Integer, Invariant, out var index)
                   && index >= 0 && index < sharedStrings.Count
                ? NormalizeWhitespace(sharedStrings[index])
                : string.Empty;
        }
        if (type == "b")
            return value == "1" ? "TRUE" : "FALSE";
        if (type is "str" or "e")
            return NormalizeWhitespace(value);
        if (string.IsNullOrEmpty(value))
            return string.Empty;
        if (!double.TryParse(value, NumberStyles.Float, Invariant, out var number))
            return NormalizeWhitespace(value);

        var numberFormat = styles.GetNumberFormat(format.NumberFormatId);
        return FormatSpreadsheetNumber(number, numberFormat, date1904);
    }

    private static string FormatSpreadsheetNumber(double number, string format, bool date1904)
    {
        if (string.IsNullOrEmpty(format) || format == "General" || format == "@")
            return number.ToString("G15", Invariant);

        var firstSection = format.Split(';')[0];
        var clean = RemoveQuotedAndBracketText(firstSection);
        if (IsDateFormat(clean))
        {
            try
            {
                var date = DateTime.FromOADate(number + (date1904 ? 1462 : 0));
                var lower = clean.ToLowerInvariant();
                if (lower.Contains('y') && (lower.Contains('h') || lower.Contains('s')))
                    return date.ToString("yyyy-MM-dd HH:mm", CultureInfo.CurrentCulture);
                if (lower.Contains('y'))
                    return date.ToString("yyyy-MM-dd", CultureInfo.CurrentCulture);
                if (lower.Contains('h'))
                    return date.ToString(lower.Contains('s') ? "HH:mm:ss" : "HH:mm", CultureInfo.CurrentCulture);
                if (lower.Contains('m') && lower.Contains('s'))
                    return date.ToString("mm:ss", CultureInfo.CurrentCulture);
                return date.ToString("yyyy-MM-dd", CultureInfo.CurrentCulture);
            }
            catch (ArgumentException)
            {
                return number.ToString("G15", Invariant);
            }
        }

        if (clean.Contains('%'))
            number *= 100;
        var exponent = clean.IndexOf("E+", StringComparison.OrdinalIgnoreCase) >= 0
                       || clean.IndexOf("E-", StringComparison.OrdinalIgnoreCase) >= 0;
        if (exponent)
            return number.ToString("0.00E+00", Invariant);

        var dot = clean.IndexOf('.');
        var decimals = 0;
        if (dot >= 0)
        {
            for (var i = dot + 1; i < clean.Length && clean[i] is '0' or '#'; i++)
                decimals++;
        }
        var grouped = clean.Contains(',');
        var text = grouped
            ? number.ToString("N" + decimals, CultureInfo.CurrentCulture)
            : number.ToString("F" + decimals, CultureInfo.CurrentCulture);
        return clean.Contains('%') ? text + "%" : text;
    }

    private static string RemoveQuotedAndBracketText(string format)
    {
        var builder = new System.Text.StringBuilder(format.Length);
        var quoted = false;
        var bracketed = 0;
        var escaped = false;
        foreach (var ch in format)
        {
            if (escaped)
            {
                escaped = false;
                continue;
            }
            if (ch == '\\' && !quoted)
            {
                escaped = true;
                continue;
            }
            if (ch == '"' && bracketed == 0)
            {
                quoted = !quoted;
                continue;
            }
            if (quoted)
                continue;
            if (ch == '[')
            {
                bracketed++;
                continue;
            }
            if (ch == ']' && bracketed > 0)
            {
                bracketed--;
                continue;
            }
            if (bracketed == 0)
                builder.Append(ch);
        }
        return builder.ToString();
    }

    private static bool IsDateFormat(string format)
    {
        var lower = format.ToLowerInvariant();
        return lower.Contains('y')
               || lower.Contains('d')
               || lower.Contains('h')
               || (lower.Contains('m') && (lower.Contains(':') || lower.Contains('/')))
               || lower.Contains("am/pm");
    }

    private static string GetRelationshipId(XElement element)
    {
        foreach (var attribute in element.Attributes())
        {
            if (attribute.Name.LocalName == "id"
                && (attribute.Name.Namespace == R
                    || attribute.Name.NamespaceName.Contains("relationships")))
            {
                return attribute.Value;
            }
        }
        return null;
    }

    private sealed class SpreadsheetTheme
    {
        public Dictionary<string, uint> Scheme { get; } = new(StringComparer.OrdinalIgnoreCase);

        public bool TryGet(int index, out uint color)
        {
            var key = index switch
            {
                0 => "lt1",
                1 => "dk1",
                2 => "lt2",
                3 => "dk2",
                4 => "accent1",
                5 => "accent2",
                6 => "accent3",
                7 => "accent4",
                8 => "accent5",
                9 => "accent6",
                10 => "hlink",
                11 => "folHlink",
                _ => null
            };
            if (key != null && Scheme.TryGetValue(key, out color))
                return true;
            color = default;
            return false;
        }
    }

    private sealed class SpreadsheetStyleSheet
    {
        public List<SpreadsheetFont> Fonts { get; } = [];

        public List<uint?> Fills { get; } = [];

        public List<SpreadsheetCellFormat> CellFormats { get; } = [];

        public Dictionary<int, string> NumberFormats { get; } = new();

        public SpreadsheetCellFormat GetFormat(int index)
        {
            return index >= 0 && index < CellFormats.Count
                ? CellFormats[index]
                : new SpreadsheetCellFormat();
        }

        public string GetNumberFormat(int id)
        {
            return NumberFormats.TryGetValue(id, out var format)
                ? format
                : BuiltInNumberFormats.TryGetValue(id, out var builtIn) ? builtIn : "General";
        }

        public void ApplyFormat(SpreadsheetCell cell, SpreadsheetCellFormat format)
        {
            if (format.FontId >= 0 && format.FontId < Fonts.Count)
            {
                var font = Fonts[format.FontId];
                cell.Bold = font.Bold;
                cell.Italic = font.Italic;
                cell.FontSize = font.Size;
                cell.FontFamily = font.Name;
                cell.Foreground = font.Color;
            }
            if (format.FillId >= 0 && format.FillId < Fills.Count)
                cell.Background = Fills[format.FillId];
            cell.Alignment = format.Alignment ?? OfficeTextAlignment.Left;
            cell.WrapText = format.WrapText;
        }
    }

    private sealed class SpreadsheetFont
    {
        public bool Bold { get; set; }
        public bool Italic { get; set; }
        public double Size { get; set; }
        public string Name { get; set; }
        public uint? Color { get; set; }
    }

    private sealed class SpreadsheetCellFormat
    {
        public int FontId { get; set; }
        public int FillId { get; set; }
        public int NumberFormatId { get; set; }
        public OfficeTextAlignment? Alignment { get; set; }
        public bool WrapText { get; set; }
    }

    private sealed class SpreadsheetSheetInfo
    {
        public string Id { get; set; }
        public string Name { get; set; }
    }
}
