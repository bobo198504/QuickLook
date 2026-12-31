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

using ExcelDataReader;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;

namespace QuickLook.Plugin.OfficeViewer;

internal static partial class OfficePreviewReader
{
    private static void ReadLegacySpreadsheet(
        string path,
        OfficePreviewContent result,
        CancellationToken token)
    {
        using var stream = new FileStream(
            path,
            FileMode.Open,
            FileAccess.Read,
            FileShare.ReadWrite | FileShare.Delete);
        using var reader = ExcelReaderFactory.CreateReader(stream, new ExcelReaderConfiguration
        {
            FallbackEncoding = System.Text.Encoding.GetEncoding(1252),
            LeaveOpen = false
        });

        var rows = new List<string[]>();
        var sheetName = string.Empty;
        var columnCount = 0;
        var truncated = false;

        do
        {
            token.ThrowIfCancellationRequested();
            var candidate = new List<string[]>();
            var candidateColumns = Math.Min(reader.FieldCount, MaxSheetColumns);
            while (reader.Read())
            {
                token.ThrowIfCancellationRequested();
                if (candidate.Count >= MaxSheetRows)
                {
                    truncated = true;
                    break;
                }

                var columns = Math.Min(reader.FieldCount, MaxSheetColumns);
                candidateColumns = Math.Max(candidateColumns, columns);
                if (reader.FieldCount > MaxSheetColumns)
                    truncated = true;

                var cells = new string[columns];
                for (var column = 0; column < columns; column++)
                {
                    cells[column] = FormatLegacyCellValue(reader.GetValue(column));
                    if (cells[column].Length > 0)
                    {
                        candidateColumns = Math.Max(candidateColumns, column + 1);
                        columnCount = Math.Max(columnCount, column + 1);
                    }
                    if (rows.Count + candidate.Count >= MaxCells)
                    {
                        truncated = true;
                        break;
                    }
                }
                candidate.Add(cells);
                if (truncated && candidate.Count >= MaxSheetRows)
                    break;
            }

            if (candidate.Exists(row => Array.Exists(row, cell => cell.Length > 0)))
            {
                rows = candidate;
                sheetName = reader.Name;
                columnCount = Math.Max(1, columnCount);
                break;
            }
        } while (reader.NextResult());

        if (rows.Count == 0)
        {
            result.Error = "The legacy spreadsheet contains no readable cells.";
            return;
        }

        var sourceRows = Math.Min(rows.Count, MaxSheetRows);
        while (sourceRows > 1 && Array.TrueForAll(rows[sourceRows - 1], cell => cell.Length == 0))
            sourceRows--;
        columnCount = Math.Max(1, Math.Min(columnCount, MaxSheetColumns));

        var widths = new double[columnCount];
        for (var column = 0; column < columnCount; column++)
        {
            var maxUnits = 4.0;
            for (var row = 0; row < sourceRows; row++)
            {
                var text = column < rows[row].Length ? rows[row][column] : string.Empty;
                var units = 0.0;
                foreach (var ch in text)
                    units += ch > 0x2E7F ? 2.0 : 1.0;
                maxUnits = Math.Max(maxUnits, Math.Min(44, units));
            }
            widths[column] = Math.Max(58, Math.Min(360, maxUnits * 7.2 + 14));
        }

        var preview = new SpreadsheetPreviewDocument
        {
            SheetName = string.IsNullOrWhiteSpace(sheetName) ? "Sheet1" : NormalizeWhitespace(sheetName),
            SheetCount = 1,
            RowCount = sourceRows,
            ColumnCount = columnCount,
            ColumnWidths = widths,
            RowHeights = Enumerable.Repeat(22.0, sourceRows).ToArray(),
            Truncated = truncated || rows.Count > sourceRows
        };

        for (var row = 0; row < sourceRows; row++)
        {
            var values = rows[row];
            for (var column = 0; column < Math.Min(columnCount, values.Length); column++)
            {
                var text = values[column];
                if (string.IsNullOrEmpty(text))
                    continue;
                preview.Cells.Add(new SpreadsheetCell
                {
                    Row = row,
                    Column = column,
                    Text = text,
                    Alignment = double.TryParse(text, NumberStyles.Float, Invariant, out _)
                        ? OfficeTextAlignment.Right
                        : OfficeTextAlignment.Left
                });
            }
        }

        result.Spreadsheet = preview;
        result.Summary =
            $"{preview.SheetName} · {preview.RowCount} × {preview.ColumnCount} · legacy .xls snapshot";
        if (preview.Truncated)
            result.Summary += " · truncated";
    }

    private static string FormatLegacyCellValue(object value)
    {
        return value switch
        {
            null => string.Empty,
            string text => NormalizeWhitespace(text),
            DateTime date => date.TimeOfDay == TimeSpan.Zero
                ? date.ToString("yyyy-MM-dd", CultureInfo.CurrentCulture)
                : date.ToString("yyyy-MM-dd HH:mm", CultureInfo.CurrentCulture),
            TimeSpan time => time.ToString(),
            bool boolean => boolean ? "TRUE" : "FALSE",
            double number => number.ToString("G15", Invariant),
            float number => number.ToString("G15", Invariant),
            IFormattable formattable => formattable.ToString(null, CultureInfo.CurrentCulture),
            _ => NormalizeWhitespace(value.ToString())
        };
    }
}
