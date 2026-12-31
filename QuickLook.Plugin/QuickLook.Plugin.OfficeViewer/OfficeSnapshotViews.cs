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
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace QuickLook.Plugin.OfficeViewer;

internal static class OfficeSnapshotBrushes
{
    public static readonly SolidColorBrush DocumentText = Create(0xFF202124);
    public static readonly SolidColorBrush DocumentSubtle = Create(0xFF5F6368);
    public static readonly SolidColorBrush GridLine = Create(0xFFDADDE1);
    public static readonly SolidColorBrush HeaderBackground = Create(0xFFF1F3F4);
    public static readonly SolidColorBrush PageBackground = Create(0xFFFFFFFF);
    public static readonly SolidColorBrush PresentationBackdrop = Create(0xFFE8EAED);

    public static SolidColorBrush Create(uint argb)
    {
        var brush = new SolidColorBrush(Color.FromArgb(
            (byte)(argb >> 24),
            (byte)(argb >> 16),
            (byte)(argb >> 8),
            (byte)argb));
        brush.Freeze();
        return brush;
    }

    public static BitmapSource Decode(byte[] data, int decodePixelWidth = 0)
    {
        if (data == null || data.Length == 0)
            return null;
        using var stream = new MemoryStream(data, writable: false);
        var bitmap = new BitmapImage();
        bitmap.BeginInit();
        bitmap.CacheOption = BitmapCacheOption.OnLoad;
        if (decodePixelWidth > 0)
            bitmap.DecodePixelWidth = decodePixelWidth;
        bitmap.StreamSource = stream;
        bitmap.EndInit();
        bitmap.Freeze();
        return bitmap;
    }
}

internal static class WordSnapshotRenderer
{
    public static UIElement Create(WordPreviewDocument document)
    {
        var flow = new FlowDocument
        {
            PagePadding = new Thickness(52, 42, 52, 60),
            FontFamily = new FontFamily(document.DefaultFontFamily ?? "Calibri"),
            FontSize = Math.Max(12, document.DefaultFontSize),
            Foreground = OfficeSnapshotBrushes.DocumentText,
            Background = Brushes.Transparent,
            ColumnWidth = double.PositiveInfinity,
            TextAlignment = TextAlignment.Left
        };

        foreach (var block in document.Blocks)
        {
            if (block is WordParagraphBlock paragraph)
                flow.Blocks.Add(CreateParagraph(paragraph, document));
            else if (block is WordTableBlock table)
                flow.Blocks.Add(CreateTable(table, document));
        }

        if (flow.Blocks.Count == 0)
        {
            flow.Blocks.Add(new Paragraph(new Run("Visual document preview"))
            {
                Foreground = OfficeSnapshotBrushes.DocumentSubtle
            });
        }

        return new Border
        {
            Background = OfficeSnapshotBrushes.PageBackground,
            Child = new FlowDocumentScrollViewer
            {
                Document = flow,
                IsToolBarVisible = false,
                IsSelectionEnabled = false,
                VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
                HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled,
                Focusable = false,
                Padding = new Thickness(0)
            }
        };
    }

    private static Paragraph CreateParagraph(WordParagraphBlock block, WordPreviewDocument document)
    {
        var paragraph = new Paragraph
        {
            TextAlignment = block.Alignment switch
            {
                OfficeTextAlignment.Center => TextAlignment.Center,
                OfficeTextAlignment.Right => TextAlignment.Right,
                OfficeTextAlignment.Justify => TextAlignment.Justify,
                _ => TextAlignment.Left
            },
            Margin = new Thickness(block.MarginLeft, block.MarginTop, 0, Math.Max(5, block.MarginBottom)),
            LineHeight = double.NaN
        };

        if (!string.IsNullOrEmpty(block.Marker))
        {
            paragraph.Inlines.Add(new Run(block.Marker)
            {
                FontWeight = FontWeights.SemiBold,
                Foreground = OfficeSnapshotBrushes.DocumentSubtle
            });
        }

        foreach (var inline in block.Inlines)
        {
            if (inline is WordTextInline text)
                AddText(paragraph.Inlines, text, document);
            else if (inline is WordImageInline image)
                AddImage(paragraph.Inlines, image);
        }
        return paragraph;
    }

    private static void AddText(InlineCollection inlines, WordTextInline source, WordPreviewDocument document)
    {
        var parts = (source.Text ?? string.Empty).Split('\n');
        for (var i = 0; i < parts.Length; i++)
        {
            if (i > 0)
                inlines.Add(new LineBreak());
            if (parts[i].Length == 0)
                continue;

            var run = new Run(parts[i])
            {
                FontFamily = new FontFamily(string.IsNullOrWhiteSpace(source.FontFamily)
                    ? document.DefaultFontFamily ?? "Calibri"
                    : source.FontFamily),
                FontSize = Math.Max(8, source.FontSize ?? document.DefaultFontSize),
                FontWeight = source.Bold ? FontWeights.Bold : FontWeights.Normal,
                FontStyle = source.Italic ? FontStyles.Italic : FontStyles.Normal
            };
            if (source.Foreground.HasValue)
                run.Foreground = OfficeSnapshotBrushes.Create(source.Foreground.Value);
            if (source.Background.HasValue)
                run.Background = OfficeSnapshotBrushes.Create(source.Background.Value);
            if (source.Underline || source.Strike)
            {
                var decorations = new TextDecorationCollection();
                if (source.Underline)
                    foreach (var decoration in TextDecorations.Underline)
                        decorations.Add(decoration);
                if (source.Strike)
                    foreach (var decoration in TextDecorations.Strikethrough)
                        decorations.Add(decoration);
                run.TextDecorations = decorations;
            }
            inlines.Add(run);
        }
    }

    private static void AddImage(InlineCollection inlines, WordImageInline source)
    {
        try
        {
            var bitmap = OfficeSnapshotBrushes.Decode(source.Data, 1280);
            if (bitmap == null)
                return;
            var element = new Border
            {
                Margin = new Thickness(0, 5, 8, 5),
                Child = new Image
                {
                    Source = bitmap,
                    Width = source.Width > 0 ? source.Width : bitmap.Width,
                    Height = source.Height > 0 ? source.Height : bitmap.Height,
                    Stretch = Stretch.Fill
                }
            };
            inlines.Add(new InlineUIContainer(element) { BaselineAlignment = BaselineAlignment.Bottom });
        }
        catch
        {
            // Unsupported embedded image formats must not remove the rest of the document.
        }
    }

    private static Table CreateTable(WordTableBlock block, WordPreviewDocument document)
    {
        var table = new Table
        {
            CellSpacing = 0,
            Margin = new Thickness(0, 5, 0, 14),
            BorderBrush = OfficeSnapshotBrushes.GridLine,
            BorderThickness = new Thickness(0.8)
        };
        var columns = Math.Max(1, block.Rows
            .Select(row => row.Cells.Sum(cell => Math.Max(1, cell.ColumnSpan)))
            .DefaultIfEmpty(1)
            .Max());
        columns = Math.Min(columns, 12);
        for (var i = 0; i < columns; i++)
            table.Columns.Add(new TableColumn { Width = new GridLength(1, GridUnitType.Star) });

        var group = new TableRowGroup();
        table.RowGroups.Add(group);
        foreach (var sourceRow in block.Rows)
        {
            var row = new TableRow();
            foreach (var sourceCell in sourceRow.Cells)
            {
                var cell = new TableCell
                {
                    ColumnSpan = Math.Max(1, sourceCell.ColumnSpan),
                    BorderBrush = OfficeSnapshotBrushes.GridLine,
                    BorderThickness = new Thickness(0.5),
                    Padding = new Thickness(7, 4, 7, 4)
                };
                foreach (var paragraph in sourceCell.Paragraphs)
                    cell.Blocks.Add(CreateParagraph(paragraph, document));
                if (cell.Blocks.Count == 0)
                    cell.Blocks.Add(new Paragraph());
                row.Cells.Add(cell);
            }
            group.Rows.Add(row);
        }
        return table;
    }
}

internal sealed class SpreadsheetSurface : FrameworkElement
{
    private const double ColumnHeaderHeight = 27;
    private const double RowHeaderWidth = 48;
    private const double CellPadding = 5;

    private readonly SpreadsheetPreviewDocument _document;
    private readonly Dictionary<long, SpreadsheetCell> _cells = new();
    private readonly List<SpreadsheetCell>[] _cellsByRow;
    private readonly Dictionary<long, SpreadsheetMergedRange> _mergeStarts = new();
    private readonly HashSet<long> _covered = [];
    private readonly double[] _columnLefts;
    private readonly double[] _rowTops;
    private readonly double _width;
    private readonly double _height;
    private ScrollViewer _scrollViewer;
    private double _viewportTop;
    private double _viewportHeight;
    private double _viewportLeft;
    private double _viewportWidth;

    public SpreadsheetSurface(SpreadsheetPreviewDocument document)
    {
        _document = document;
        ClipToBounds = true;
        SnapsToDevicePixels = true;
        _cellsByRow = new List<SpreadsheetCell>[document.RowCount];
        for (var i = 0; i < _cellsByRow.Length; i++)
            _cellsByRow[i] = [];
        foreach (var cell in document.Cells)
        {
            _cells[Key(cell.Row, cell.Column)] = cell;
            if (cell.Row >= 0 && cell.Row < _cellsByRow.Length)
                _cellsByRow[cell.Row].Add(cell);
        }

        foreach (var merge in document.Merges)
        {
            _mergeStarts[Key(merge.Row, merge.Column)] = merge;
            for (var r = merge.Row; r < merge.Row + merge.RowSpan; r++)
            for (var c = merge.Column; c < merge.Column + merge.ColumnSpan; c++)
                if (r != merge.Row || c != merge.Column)
                    _covered.Add(Key(r, c));
        }

        _columnLefts = new double[document.ColumnCount + 1];
        _columnLefts[0] = RowHeaderWidth;
        for (var c = 0; c < document.ColumnCount; c++)
            _columnLefts[c + 1] = _columnLefts[c] + document.ColumnWidths[c];
        _rowTops = new double[document.RowCount + 1];
        _rowTops[0] = ColumnHeaderHeight;
        for (var r = 0; r < document.RowCount; r++)
            _rowTops[r + 1] = _rowTops[r] + document.RowHeights[r];
        _width = _columnLefts[document.ColumnCount];
        _height = _rowTops[document.RowCount];
        Loaded += OnLoaded;
        Unloaded += OnUnloaded;
    }

    private void OnLoaded(object sender, RoutedEventArgs e)
    {
        DependencyObject current = this;
        while (current != null && current is not ScrollViewer)
            current = VisualTreeHelper.GetParent(current);
        _scrollViewer = current as ScrollViewer;
        if (_scrollViewer == null)
            return;
        _scrollViewer.ScrollChanged += OnScrollChanged;
        UpdateViewport(
            _scrollViewer.HorizontalOffset,
            _scrollViewer.VerticalOffset,
            _scrollViewer.ViewportWidth,
            _scrollViewer.ViewportHeight);
    }

    private void OnUnloaded(object sender, RoutedEventArgs e)
    {
        if (_scrollViewer != null)
            _scrollViewer.ScrollChanged -= OnScrollChanged;
        _scrollViewer = null;
    }

    private void OnScrollChanged(object sender, ScrollChangedEventArgs e)
    {
        UpdateViewport(e.HorizontalOffset, e.VerticalOffset, e.ViewportWidth, e.ViewportHeight);
    }

    private void UpdateViewport(double left, double top, double width, double height)
    {
        if (Math.Abs(_viewportLeft - left) < 0.5
            && Math.Abs(_viewportTop - top) < 0.5
            && Math.Abs(_viewportWidth - width) < 0.5
            && Math.Abs(_viewportHeight - height) < 0.5)
        {
            return;
        }
        _viewportLeft = left;
        _viewportTop = top;
        _viewportWidth = width;
        _viewportHeight = height;
        InvalidateVisual();
    }

    protected override Size MeasureOverride(Size availableSize)
    {
        return new Size(Math.Max(1, _width), Math.Max(1, _height));
    }

    protected override void OnRender(DrawingContext drawingContext)
    {
        base.OnRender(drawingContext);
        drawingContext.DrawRectangle(OfficeSnapshotBrushes.PageBackground, null,
            new Rect(0, 0, _width, _height));

        var visibleLeft = Math.Max(0, _viewportLeft);
        var visibleTop = Math.Max(0, _viewportTop);
        var visibleRight = Math.Min(_width,
            _viewportWidth > 0 ? _viewportLeft + _viewportWidth : Math.Min(_width, 1000));
        var visibleBottom = Math.Min(_height,
            _viewportHeight > 0 ? _viewportTop + _viewportHeight : Math.Min(_height, 700));
        var firstRow = FirstVisibleRow(visibleTop);
        var lastRow = LastVisibleRow(visibleBottom, firstRow);
        var firstColumn = FirstVisibleColumn(visibleLeft);
        var lastColumn = LastVisibleColumn(visibleRight, firstColumn);

        var visibleRect = new Rect(visibleLeft, visibleTop,
            Math.Max(0, visibleRight - visibleLeft), Math.Max(0, visibleBottom - visibleTop));
        for (var row = firstRow; row <= lastRow; row++)
        {
            foreach (var cell in _cellsByRow[row])
            {
                if (_covered.Contains(Key(cell.Row, cell.Column))
                    || !cell.Background.HasValue
                    || cell.Column < firstColumn || cell.Column > lastColumn)
                {
                    continue;
                }
                drawingContext.DrawRectangle(
                    OfficeSnapshotBrushes.Create(cell.Background.Value),
                    null,
                    CellRect(cell.Row, cell.Column, 1, 1));
            }
        }
        foreach (var merge in _mergeStarts.Values)
        {
            var rect = CellRect(merge.Row, merge.Column, merge.RowSpan, merge.ColumnSpan);
            if (!rect.IntersectsWith(visibleRect))
                continue;
            var cell = _cells.TryGetValue(Key(merge.Row, merge.Column), out var found) ? found : null;
            drawingContext.DrawRectangle(
                cell?.Background is uint background
                    ? OfficeSnapshotBrushes.Create(background)
                    : OfficeSnapshotBrushes.PageBackground,
                null,
                rect);
        }

        var gridPen = new Pen(OfficeSnapshotBrushes.GridLine, 0.8);
        gridPen.Freeze();
        for (var r = firstRow; r <= Math.Min(_document.RowCount, lastRow + 1); r++)
            drawingContext.DrawLine(gridPen,
                new Point(visibleLeft, _rowTops[r]), new Point(visibleRight, _rowTops[r]));
        for (var c = firstColumn; c <= Math.Min(_document.ColumnCount, lastColumn + 1); c++)
            drawingContext.DrawLine(gridPen,
                new Point(_columnLefts[c], visibleTop), new Point(_columnLefts[c], visibleBottom));

        foreach (var merge in _mergeStarts.Values)
        {
            var rect = CellRect(merge.Row, merge.Column, merge.RowSpan, merge.ColumnSpan);
            if (!rect.IntersectsWith(visibleRect))
                continue;
            drawingContext.DrawRectangle(null, gridPen,
                rect);
        }

        DrawHeaders(drawingContext, firstRow, lastRow, firstColumn, lastColumn,
            visibleLeft, visibleTop, visibleRight, visibleBottom);
        for (var row = firstRow; row <= lastRow; row++)
        {
            foreach (var cell in _cellsByRow[row])
            {
                if (_covered.Contains(Key(cell.Row, cell.Column))
                    || cell.Column < firstColumn || cell.Column > lastColumn)
                {
                    continue;
                }
                var merge = _mergeStarts.TryGetValue(Key(cell.Row, cell.Column), out var found)
                    ? found
                    : null;
                DrawCell(drawingContext, cell,
                    CellRect(cell.Row, cell.Column,
                        merge?.RowSpan ?? 1, merge?.ColumnSpan ?? 1));
            }
        }
    }

    private void DrawHeaders(
        DrawingContext dc,
        int firstRow,
        int lastRow,
        int firstColumn,
        int lastColumn,
        double visibleLeft,
        double visibleTop,
        double visibleRight,
        double visibleBottom)
    {
        if (visibleTop < ColumnHeaderHeight)
            dc.DrawRectangle(OfficeSnapshotBrushes.HeaderBackground, null,
                new Rect(visibleLeft, 0, Math.Max(0, visibleRight - visibleLeft), ColumnHeaderHeight));
        if (visibleLeft < RowHeaderWidth)
            dc.DrawRectangle(OfficeSnapshotBrushes.HeaderBackground, null,
                new Rect(0, visibleTop, RowHeaderWidth, Math.Max(0, visibleBottom - visibleTop)));
        var dpi = VisualTreeHelper.GetDpi(this).PixelsPerDip;
        var typeface = new Typeface("Segoe UI");
        for (var c = firstColumn; c <= lastColumn; c++)
        {
            var text = ColumnName(c);
            var formatted = new FormattedText(
                text, CultureInfo.InvariantCulture, FlowDirection.LeftToRight,
                typeface, 11, OfficeSnapshotBrushes.DocumentSubtle, dpi)
            {
                TextAlignment = TextAlignment.Center
            };
            var rect = new Rect(_columnLefts[c], 0,
                _document.ColumnWidths[c], ColumnHeaderHeight);
            dc.PushClip(new RectangleGeometry(rect));
            dc.DrawText(formatted,
                new Point(rect.X + (rect.Width - formatted.Width) / 2, rect.Y + 5));
            dc.Pop();
        }
        for (var r = firstRow; r <= lastRow; r++)
        {
            var formatted = new FormattedText(
                (r + 1).ToString(CultureInfo.InvariantCulture),
                CultureInfo.InvariantCulture, FlowDirection.LeftToRight,
                typeface, 11, OfficeSnapshotBrushes.DocumentSubtle, dpi);
            var rect = new Rect(0, _rowTops[r], RowHeaderWidth, _document.RowHeights[r]);
            dc.PushClip(new RectangleGeometry(rect));
            dc.DrawText(formatted,
                new Point(rect.Right - formatted.Width - 8,
                    rect.Y + Math.Max(2, (rect.Height - formatted.Height) / 2)));
            dc.Pop();
        }
    }

    private int FirstVisibleRow(double top)
    {
        var row = 0;
        while (row < _document.RowCount - 1 && _rowTops[row + 1] <= top)
            row++;
        return row;
    }

    private int LastVisibleRow(double bottom, int first)
    {
        var row = first;
        while (row < _document.RowCount - 1 && _rowTops[row] < bottom)
            row++;
        return row;
    }

    private int FirstVisibleColumn(double left)
    {
        var column = 0;
        while (column < _document.ColumnCount - 1 && _columnLefts[column + 1] <= left)
            column++;
        return column;
    }

    private int LastVisibleColumn(double right, int first)
    {
        var column = first;
        while (column < _document.ColumnCount - 1 && _columnLefts[column] < right)
            column++;
        return column;
    }

    private void DrawCell(DrawingContext dc, SpreadsheetCell cell, Rect rect)
    {
        if (string.IsNullOrEmpty(cell.Text))
            return;
        var dpi = VisualTreeHelper.GetDpi(this).PixelsPerDip;
        var font = new FontFamily(string.IsNullOrWhiteSpace(cell.FontFamily) ? "Calibri" : cell.FontFamily);
        var typeface = new Typeface(
            font,
            cell.Italic ? FontStyles.Italic : FontStyles.Normal,
            cell.Bold ? FontWeights.Bold : FontWeights.Normal,
            FontStretches.Normal);
        var foreground = cell.Foreground.HasValue
            ? OfficeSnapshotBrushes.Create(cell.Foreground.Value)
            : OfficeSnapshotBrushes.DocumentText;
        var formatted = new FormattedText(
            cell.Text,
            CultureInfo.CurrentCulture,
            FlowDirection.LeftToRight,
            typeface,
            Math.Max(9, cell.FontSize),
            foreground,
            dpi)
        {
            MaxLineCount = cell.WrapText ? 6 : 1,
            Trimming = TextTrimming.CharacterEllipsis
        };

        var contentWidth = Math.Max(0, rect.Width - CellPadding * 2);
        if (cell.WrapText && contentWidth > 0)
        {
            formatted.MaxTextWidth = contentWidth;
            formatted.MaxTextHeight = Math.Max(1, rect.Height - 3);
        }

        var x = cell.Alignment switch
        {
            OfficeTextAlignment.Right => rect.Right - CellPadding - formatted.WidthIncludingTrailingWhitespace,
            OfficeTextAlignment.Center => rect.X + (rect.Width - formatted.WidthIncludingTrailingWhitespace) / 2,
            _ => rect.X + CellPadding
        };
        x = Math.Max(rect.X + 2, x);
        var y = rect.Y + Math.Max(1, (rect.Height - formatted.Height) / 2);
        dc.PushClip(new RectangleGeometry(rect));
        dc.DrawText(formatted, new Point(x, y));
        dc.Pop();
    }

    private Rect CellRect(int row, int column, int rowSpan, int columnSpan)
    {
        var lastRow = Math.Min(_document.RowCount, row + rowSpan);
        var lastColumn = Math.Min(_document.ColumnCount, column + columnSpan);
        return new Rect(
            _columnLefts[Math.Min(column, _document.ColumnCount)],
            _rowTops[Math.Min(row, _document.RowCount)],
            Math.Max(0, _columnLefts[lastColumn] - _columnLefts[Math.Min(column, _document.ColumnCount)]),
            Math.Max(0, _rowTops[lastRow] - _rowTops[Math.Min(row, _document.RowCount)]));
    }

    private static string ColumnName(int index)
    {
        var name = string.Empty;
        var value = index + 1;
        while (value > 0)
        {
            value--;
            name = (char)('A' + value % 26) + name;
            value /= 26;
        }
        return name;
    }

    private static long Key(int row, int column) => ((long)row << 32) | (uint)column;
}

internal sealed class PresentationSurface : FrameworkElement
{
    private const double SlideWidth = 900;
    private const double SlideGap = 20;

    private readonly PresentationPreviewDocument _document;
    private readonly double _slideHeight;
    private readonly Dictionary<SlideShape, BitmapSource> _images = [];
    private readonly HashSet<SlideShape> _unreadableImages = [];
    private ScrollViewer _scrollViewer;
    private double _viewportTop;
    private double _viewportHeight;

    public PresentationSurface(PresentationPreviewDocument document)
    {
        _document = document;
        ClipToBounds = true;
        SnapsToDevicePixels = true;
        _slideHeight = SlideWidth * document.Height / document.Width;
        Loaded += OnLoaded;
        Unloaded += OnUnloaded;
    }

    private void OnLoaded(object sender, RoutedEventArgs e)
    {
        DependencyObject current = this;
        while (current != null && current is not ScrollViewer)
            current = VisualTreeHelper.GetParent(current);
        _scrollViewer = current as ScrollViewer;
        if (_scrollViewer == null)
            return;
        _scrollViewer.ScrollChanged += OnScrollChanged;
        UpdateViewport(_scrollViewer.VerticalOffset, _scrollViewer.ViewportHeight);
    }

    private void OnUnloaded(object sender, RoutedEventArgs e)
    {
        if (_scrollViewer != null)
            _scrollViewer.ScrollChanged -= OnScrollChanged;
        _scrollViewer = null;
    }

    private void OnScrollChanged(object sender, ScrollChangedEventArgs e)
    {
        UpdateViewport(e.VerticalOffset, e.ViewportHeight);
    }

    private void UpdateViewport(double top, double height)
    {
        if (Math.Abs(_viewportTop - top) < 0.5
            && Math.Abs(_viewportHeight - height) < 0.5)
        {
            return;
        }
        _viewportTop = top;
        _viewportHeight = height;
        InvalidateVisual();
    }

    protected override Size MeasureOverride(Size availableSize)
    {
        return new Size(
            SlideWidth,
            Math.Max(1, _document.Slides.Count * (_slideHeight + SlideGap) + SlideGap));
    }

    protected override void OnRender(DrawingContext dc)
    {
        base.OnRender(dc);
        dc.DrawRectangle(OfficeSnapshotBrushes.PresentationBackdrop, null,
            new Rect(0, 0, ActualWidth, ActualHeight));
        var dpi = VisualTreeHelper.GetDpi(this).PixelsPerDip;
        var pixelsPerPoint = SlideWidth / (_document.Width / 914_400.0) / 72.0;
        var stride = _slideHeight + SlideGap;
        var first = _scrollViewer != null && _viewportHeight > 0
            ? Math.Max(0, (int)Math.Floor((_viewportTop - SlideGap) / stride))
            : 0;
        var last = _scrollViewer != null && _viewportHeight > 0
            ? Math.Min(_document.Slides.Count - 1,
                (int)Math.Ceiling((_viewportTop + _viewportHeight) / stride))
            : Math.Min(_document.Slides.Count - 1, 1);
        for (var i = first; i <= last; i++)
        {
            var top = SlideGap + i * (_slideHeight + SlideGap);
            var slideRect = new Rect(0, top, SlideWidth, _slideHeight);
            dc.DrawRectangle(new SolidColorBrush(Color.FromArgb(38, 0, 0, 0)), null,
                new Rect(3, top + 5, SlideWidth, _slideHeight));
            dc.DrawRectangle(OfficeSnapshotBrushes.PageBackground, null, slideRect);
            dc.PushClip(new RectangleGeometry(slideRect));
            DrawSlide(dc, _document.Slides[i], slideRect, dpi, pixelsPerPoint);
            dc.Pop();
        }
    }

    private void DrawSlide(
        DrawingContext dc,
        SlidePreview slide,
        Rect bounds,
        double pixelsPerDip,
        double pixelsPerPoint)
    {
        if (slide.Background.HasValue)
            dc.DrawRectangle(OfficeSnapshotBrushes.Create(slide.Background.Value), null, bounds);

        foreach (var shape in slide.Shapes)
        {
            var rect = new Rect(
                bounds.X + shape.X * bounds.Width,
                bounds.Y + shape.Y * bounds.Height,
                Math.Max(1, shape.Width * bounds.Width),
                Math.Max(1, shape.Height * bounds.Height));
            var fill = shape.Fill.HasValue
                ? OfficeSnapshotBrushes.Create(shape.Fill.Value)
                : shape.Image == null && shape.Paragraphs.Count == 0
                    ? OfficeSnapshotBrushes.Create(0xFFF8F9FA)
                    : null;
            var pen = shape.Stroke.HasValue
                ? new Pen(OfficeSnapshotBrushes.Create(shape.Stroke.Value), 1)
                : null;

            if (shape.Kind == SlideShapeKind.Ellipse)
                dc.DrawEllipse(fill, pen, new Point(rect.X + rect.Width / 2, rect.Y + rect.Height / 2),
                    rect.Width / 2, rect.Height / 2);
            else
                dc.DrawRoundedRectangle(fill, pen, rect,
                    shape.Kind == SlideShapeKind.RoundRectangle ? 10 : 0.01,
                    shape.Kind == SlideShapeKind.RoundRectangle ? 10 : 0.01);

            if (shape.Image != null && TryGetImage(shape, out var bitmap))
            {
                dc.PushClip(new RectangleGeometry(rect));
                dc.DrawImage(bitmap, rect);
                dc.Pop();
            }

            if (shape.Paragraphs.Count > 0)
                DrawText(dc, shape.Paragraphs, rect, pixelsPerDip, pixelsPerPoint);
        }
    }

    private bool TryGetImage(SlideShape shape, out BitmapSource bitmap)
    {
        if (_images.TryGetValue(shape, out bitmap))
            return true;
        if (_unreadableImages.Contains(shape))
        {
            bitmap = null;
            return false;
        }
        try
        {
            bitmap = OfficeSnapshotBrushes.Decode(shape.Image, 1100);
            if (bitmap != null)
            {
                _images[shape] = bitmap;
                return true;
            }
        }
        catch
        {
            // Unsupported pictures are left blank without hiding text and shapes.
        }
        _unreadableImages.Add(shape);
        bitmap = null;
        return false;
    }

    private static void DrawText(
        DrawingContext dc,
        List<SlideTextParagraph> paragraphs,
        Rect shapeRect,
        double pixelsPerDip,
        double pixelsPerPoint)
    {
        var padding = Math.Max(4, shapeRect.Width * 0.025);
        var contentRect = new Rect(
            shapeRect.X + padding,
            shapeRect.Y + padding,
            Math.Max(1, shapeRect.Width - padding * 2),
            Math.Max(1, shapeRect.Height - padding * 2));
        var y = contentRect.Y;
        dc.PushClip(new RectangleGeometry(shapeRect));
        foreach (var paragraph in paragraphs)
        {
            if (paragraph.Runs.Count == 0)
                continue;
            var text = string.Concat(paragraph.Runs.Select(r => r.Text));
            if (string.IsNullOrEmpty(text))
                continue;
            var primary = paragraph.Runs.OrderByDescending(r => r.Text.Length).First();
            var typeface = new Typeface(
                new FontFamily("Segoe UI"),
                primary.Italic ? FontStyles.Italic : FontStyles.Normal,
                primary.Bold ? FontWeights.Bold : FontWeights.Normal,
                FontStretches.Normal);
            var foreground = primary.Color.HasValue
                ? OfficeSnapshotBrushes.Create(primary.Color.Value)
                : OfficeSnapshotBrushes.DocumentText;
            var formatted = new FormattedText(
                text,
                CultureInfo.CurrentCulture,
                FlowDirection.LeftToRight,
                typeface,
                Math.Max(7, primary.FontSize * pixelsPerPoint),
                foreground,
                pixelsPerDip)
            {
                MaxTextWidth = contentRect.Width,
                TextAlignment = paragraph.Alignment switch
                {
                    OfficeTextAlignment.Center => TextAlignment.Center,
                    OfficeTextAlignment.Right => TextAlignment.Right,
                    _ => TextAlignment.Left
                }
            };
            if (y + formatted.Height > shapeRect.Bottom)
                break;
            dc.DrawText(formatted, new Point(contentRect.X, y));
            y += formatted.Height + Math.Max(2, formatted.Height * 0.12);
        }
        dc.Pop();
    }
}
