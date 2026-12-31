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

using System.Collections.Generic;

namespace QuickLook.Plugin.OfficeViewer;

internal enum FastOfficeKind
{
    None,
    Word,
    Excel,
    PowerPoint
}

internal enum OfficeTextAlignment
{
    Left,
    Center,
    Right,
    Justify
}

internal sealed class OfficePreviewContent
{
    public FastOfficeKind Kind { get; set; }

    public string Summary { get; set; } = string.Empty;

    public string Error { get; set; }

    public byte[] Thumbnail { get; set; }

    public WordPreviewDocument Word { get; set; }

    public SpreadsheetPreviewDocument Spreadsheet { get; set; }

    public PresentationPreviewDocument Presentation { get; set; }

    public bool HasVisual => Word != null || Spreadsheet != null || Presentation != null;
}

internal sealed class WordPreviewDocument
{
    public string DefaultFontFamily { get; set; } = "Calibri";

    public double DefaultFontSize { get; set; } = 11.0 * 96.0 / 72.0;

    public List<WordBlock> Blocks { get; } = [];
}

internal abstract class WordBlock;

internal sealed class WordParagraphBlock : WordBlock
{
    public List<WordInline> Inlines { get; } = [];

    public OfficeTextAlignment Alignment { get; set; }

    public double MarginLeft { get; set; }

    public double MarginTop { get; set; }

    public double MarginBottom { get; set; }

    public string Marker { get; set; }
}

internal abstract class WordInline;

internal sealed class WordTextInline : WordInline
{
    public string Text { get; set; }

    public bool Bold { get; set; }

    public bool Italic { get; set; }

    public bool Underline { get; set; }

    public bool Strike { get; set; }

    public string FontFamily { get; set; }

    public double? FontSize { get; set; }

    public uint? Foreground { get; set; }

    public uint? Background { get; set; }
}

internal sealed class WordImageInline : WordInline
{
    public byte[] Data { get; set; }

    public double Width { get; set; }

    public double Height { get; set; }
}

internal sealed class WordTableBlock : WordBlock
{
    public List<WordTableRow> Rows { get; } = [];
}

internal sealed class WordTableRow
{
    public List<WordTableCell> Cells { get; } = [];
}

internal sealed class WordTableCell
{
    public List<WordParagraphBlock> Paragraphs { get; } = [];

    public int ColumnSpan { get; set; } = 1;
}

internal sealed class SpreadsheetPreviewDocument
{
    public string SheetName { get; set; } = string.Empty;

    public int SheetCount { get; set; }

    public int RowCount { get; set; }

    public int ColumnCount { get; set; }

    public bool Truncated { get; set; }

    public double[] ColumnWidths { get; set; } = [];

    public double[] RowHeights { get; set; } = [];

    public List<SpreadsheetCell> Cells { get; } = [];

    public List<SpreadsheetMergedRange> Merges { get; } = [];
}

internal sealed class SpreadsheetCell
{
    public int Row { get; set; }

    public int Column { get; set; }

    public string Text { get; set; } = string.Empty;

    public bool Bold { get; set; }

    public bool Italic { get; set; }

    public double FontSize { get; set; } = 11.0 * 96.0 / 72.0;

    public string FontFamily { get; set; } = "Calibri";

    public uint? Foreground { get; set; }

    public uint? Background { get; set; }

    public OfficeTextAlignment Alignment { get; set; }

    public bool WrapText { get; set; }
}

internal sealed class SpreadsheetMergedRange
{
    public int Row { get; set; }

    public int Column { get; set; }

    public int RowSpan { get; set; } = 1;

    public int ColumnSpan { get; set; } = 1;
}

internal sealed class PresentationPreviewDocument
{
    public double Width { get; set; } = 12_192_000;

    public double Height { get; set; } = 6_858_000;

    public List<SlidePreview> Slides { get; } = [];
}

internal sealed class SlidePreview
{
    public uint? Background { get; set; }

    public List<SlideShape> Shapes { get; } = [];

    public string TextFallback { get; set; }
}

internal enum SlideShapeKind
{
    Rectangle,
    RoundRectangle,
    Ellipse
}

internal sealed class SlideShape
{
    public SlideShapeKind Kind { get; set; }

    public double X { get; set; }

    public double Y { get; set; }

    public double Width { get; set; }

    public double Height { get; set; }

    public uint? Fill { get; set; }

    public uint? Stroke { get; set; }

    public byte[] Image { get; set; }

    public List<SlideTextParagraph> Paragraphs { get; } = [];
}

internal sealed class SlideTextParagraph
{
    public List<SlideTextRun> Runs { get; } = [];

    public OfficeTextAlignment Alignment { get; set; }
}

internal sealed class SlideTextRun
{
    public string Text { get; set; }

    public bool Bold { get; set; }

    public bool Italic { get; set; }

    public double FontSize { get; set; } = 18.0;

    public uint? Color { get; set; }
}
