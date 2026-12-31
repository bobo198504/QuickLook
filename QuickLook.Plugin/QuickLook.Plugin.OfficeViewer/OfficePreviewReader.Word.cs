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
using System.Text;
using System.Threading;
using System.Xml.Linq;

namespace QuickLook.Plugin.OfficeViewer;

internal static partial class OfficePreviewReader
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    private static readonly XNamespace V = "urn:schemas-microsoft-com:vml";

    private static readonly Dictionary<string, uint> WordHighlightColors =
        new(StringComparer.OrdinalIgnoreCase)
        {
            ["yellow"] = 0xFFFFFF00,
            ["green"] = 0xFF00FF00,
            ["cyan"] = 0xFF00FFFF,
            ["magenta"] = 0xFFFF00FF,
            ["blue"] = 0xFF0000FF,
            ["red"] = 0xFFFF0000,
            ["darkBlue"] = 0xFF000080,
            ["darkCyan"] = 0xFF008080,
            ["darkGreen"] = 0xFF008000,
            ["darkMagenta"] = 0xFF800080,
            ["darkRed"] = 0xFF800000,
            ["darkYellow"] = 0xFF808000,
            ["darkGray"] = 0xFF808080,
            ["lightGray"] = 0xFFC0C0C0,
            ["black"] = 0xFF000000
        };

    private static void ReadWord(
        PreviewPackage package,
        OfficePreviewContent result,
        CancellationToken token)
    {
        var rootRelationships = ReadRelationships(package, "_rels/.rels", token);
        var mainPart = FindRelationshipTarget(rootRelationships, "/officeDocument") ?? "word/document.xml";
        var documentRelationships = ReadRelationships(
            package, GetRelationshipsPart(mainPart), token);
        var documentBytes = package.ReadBytes(mainPart, MaxXmlPartBytes, token, out var truncated)
                            ?? throw new InvalidDataException("The Word document part is missing.");

        var state = new WordReadState
        {
            Package = package,
            Result = result,
            Token = token,
            Relationships = documentRelationships,
            Styles = ReadWordStyles(package, documentRelationships, token),
            Theme = ReadWordTheme(package, documentRelationships, token)
        };

        var document = LoadXml(documentBytes);
        var body = document.Root?.Element(W + "body");
        if (body != null)
            state.ReadBlocks(body, state.Blocks);

        var word = new WordPreviewDocument
        {
            DefaultFontFamily = state.Styles.Default.FontFamily ?? state.Theme.MinorFont ?? "Calibri",
            DefaultFontSize = state.Styles.Default.FontSize ?? 11.0 * 96.0 / 72.0
        };
        word.Blocks.AddRange(state.Blocks);
        result.Word = word;

        var pieces = new List<string>();
        if (state.ParagraphCount > 0)
            pieces.Add(state.ParagraphCount == 1 ? "1 paragraph" : $"{state.ParagraphCount} paragraphs");
        if (state.TableCount > 0)
            pieces.Add(state.TableCount == 1 ? "1 table" : $"{state.TableCount} tables");
        pieces.Add("visual snapshot");
        if (truncated || state.Truncated)
            pieces.Add("truncated");
        result.Summary = string.Join(" · ", pieces);
    }

    private static WordTheme ReadWordTheme(
        PreviewPackage package,
        List<OfficeRelationship> relationships,
        CancellationToken token)
    {
        var themePart = relationships.FirstOrDefault(r =>
            r.Type.EndsWith("/theme", StringComparison.OrdinalIgnoreCase))?.Target;
        if (string.IsNullOrEmpty(themePart))
            return new WordTheme();

        var bytes = package.ReadBytes(themePart, MaxMetaPartBytes, token, out _);
        if (bytes == null)
            return new WordTheme();

        var document = LoadXml(bytes);
        var scheme = document.Descendants(A + "fontScheme").FirstOrDefault();
        return new WordTheme
        {
            MajorFont = (string)scheme?.Element(A + "majorFont")?.Element(A + "latin")?.Attribute("typeface"),
            MinorFont = (string)scheme?.Element(A + "minorFont")?.Element(A + "latin")?.Attribute("typeface")
        };
    }

    private static WordStyleSheet ReadWordStyles(
        PreviewPackage package,
        List<OfficeRelationship> relationships,
        CancellationToken token)
    {
        var sheet = new WordStyleSheet();
        var part = relationships.FirstOrDefault(r =>
            r.Type.EndsWith("/styles", StringComparison.OrdinalIgnoreCase))?.Target;
        if (string.IsNullOrEmpty(part))
        {
            sheet.Raw["Normal"] = new WordStyleDefinition();
            sheet.Resolve("Normal", null);
            return sheet;
        }

        var bytes = package.ReadBytes(part, MaxXmlPartBytes, token, out _);
        if (bytes == null)
        {
            sheet.Raw["Normal"] = new WordStyleDefinition();
            sheet.Resolve("Normal", null);
            return sheet;
        }

        var document = LoadXml(bytes);
        var defaults = document.Root?.Element(W + "docDefaults");
        var defaultRun = defaults?.Element(W + "rPrDefault")?.Element(W + "rPr");
        var defaultParagraph = defaults?.Element(W + "pPrDefault")?.Element(W + "pPr");
        sheet.Default.ApplyRun(defaultRun);
        sheet.Default.ApplyParagraph(defaultParagraph);

        foreach (var element in document.Root?.Elements(W + "style") ?? Enumerable.Empty<XElement>())
        {
            var id = (string)element.Attribute(W + "styleId");
            if (string.IsNullOrEmpty(id))
                continue;

            var definition = new WordStyleDefinition
            {
                BasedOn = (string)element.Element(W + "basedOn")?.Attribute(W + "val"),
                Type = (string)element.Attribute(W + "type")
            };
            definition.ApplyRun(element.Element(W + "rPr"));
            definition.ApplyParagraph(element.Element(W + "pPr"));
            sheet.Raw[id] = definition;
        }

        if (!sheet.Raw.ContainsKey("Normal"))
            sheet.Raw["Normal"] = new WordStyleDefinition();
        sheet.Resolve("Normal", null);
        return sheet;
    }

    private sealed class WordReadState
    {
        public PreviewPackage Package { get; set; }

        public OfficePreviewContent Result { get; set; }

        public CancellationToken Token { get; set; }

        public List<OfficeRelationship> Relationships { get; set; }

        public WordStyleSheet Styles { get; set; }

        public WordTheme Theme { get; set; }

        public List<WordBlock> Blocks { get; } = [];

        public int ParagraphCount { get; private set; }

        public int CharacterCount { get; private set; }

        public int TableCount { get; private set; }

        public int ImageCount { get; private set; }

        public long ImageBytesRead { get; private set; }

        public bool Truncated { get; private set; }

        public void ReadBlocks(XElement container, List<WordBlock> target)
        {
            foreach (var child in container.Elements())
            {
                Token.ThrowIfCancellationRequested();
                if (isFull())
                    return;

                switch (child.Name.LocalName)
                {
                    case "p":
                        var paragraph = ReadParagraph(child);
                        if (paragraph != null)
                            target?.Add(paragraph);
                        break;
                    case "tbl":
                        var table = ReadTable(child);
                        if (table != null)
                            target?.Add(table);
                        break;
                    case "sdt":
                        var content = child.Element(W + "sdtContent");
                        if (content != null)
                            ReadBlocks(content, target);
                        break;
                    case "customXml":
                    case "smartTag":
                        ReadBlocks(child, target);
                        break;
                }
            }
        }

        private bool isFull()
        {
            if (ParagraphCount < MaxWordParagraphs && CharacterCount < MaxWordCharacters)
                return false;
            Truncated = true;
            return true;
        }

        private WordBlock ReadContainerBlock(XElement element)
        {
            if (element.Name == W + "p")
                return ReadParagraph(element);
            if (element.Name == W + "tbl" && TableCount < 4)
                return ReadTable(element);
            return null;
        }

        private WordParagraphBlock ReadParagraph(XElement element)
        {
            Token.ThrowIfCancellationRequested();
            var pPr = element.Element(W + "pPr");
            var paragraphStyleId = (string)pPr?.Element(W + "pStyle")?.Attribute(W + "val") ?? "Normal";
            var style = Styles.Resolve(paragraphStyleId, Styles.Default);
            style = style.Clone();
            style.ApplyParagraph(pPr);

            var paragraph = new WordParagraphBlock
            {
                Alignment = style.Alignment ?? OfficeTextAlignment.Left,
                MarginLeft = Math.Max(0, style.MarginLeft ?? 0),
                MarginTop = Math.Max(0, style.MarginBefore ?? 0),
                MarginBottom = Math.Max(0, style.MarginAfter ?? 0),
                Marker = style.IsList == true ? "•  " : null
            };

            ReadParagraphInlines(element, style, paragraph.Inlines);
            if (paragraph.Inlines.Count == 0)
                return paragraph.Inlines.Any(i => i is WordImageInline) ? paragraph : null;
            if (ParagraphCount >= MaxWordParagraphs || CharacterCount >= MaxWordCharacters)
            {
                Truncated = true;
                return null;
            }

            ParagraphCount++;
            return paragraph;
        }

        private void ReadParagraphInlines(
            XElement container,
            WordStyleData paragraphStyle,
            List<WordInline> inlines)
        {
            foreach (var child in container.Elements())
            {
                Token.ThrowIfCancellationRequested();
                switch (child.Name.LocalName)
                {
                    case "r":
                        ReadRun(child, paragraphStyle, inlines);
                        break;
                    case "hyperlink":
                    case "smartTag":
                    case "ins":
                    case "fldSimple":
                    case "dir":
                    case "bdo":
                    case "sdtContent":
                        ReadParagraphInlines(child, paragraphStyle, inlines);
                        break;
                    case "sdt":
                        var content = child.Element(W + "sdtContent");
                        if (content != null)
                            ReadParagraphInlines(content, paragraphStyle, inlines);
                        break;
                }
            }
        }

        private void ReadRun(
            XElement run,
            WordStyleData paragraphStyle,
            List<WordInline> inlines)
        {
            var rPr = run.Element(W + "rPr");
            var runStyleId = (string)rPr?.Element(W + "rStyle")?.Attribute(W + "val");
            var style = Styles.Resolve(runStyleId, paragraphStyle).Clone();
            style.ApplyRun(rPr);
            style.RawParagraph = paragraphStyle;

            foreach (var child in run.Elements())
            {
                Token.ThrowIfCancellationRequested();
                switch (child.Name.LocalName)
                {
                    case "t":
                        AddText(inlines, child.Value, style);
                        break;
                    case "tab":
                        AddText(inlines, "\t", style);
                        break;
                    case "br":
                    case "cr":
                        AddText(inlines, "\n", style);
                        break;
                    case "noBreakHyphen":
                        AddText(inlines, "\u2011", style);
                        break;
                    case "softHyphen":
                        AddText(inlines, "\u00AD", style);
                        break;
                    case "sym":
                        var code = (string)child.Attribute(W + "char");
                        if (!string.IsNullOrEmpty(code)
                            && int.TryParse(code, NumberStyles.HexNumber, Invariant, out var character)
                            && character is >= 0 and <= 0xFFFF)
                        {
                            AddText(inlines, ((char)character).ToString(), style);
                        }
                        break;
                    case "drawing":
                    case "pict":
                        ReadDrawing(child, inlines);
                        break;
                }
            }
        }

        private void AddText(List<WordInline> inlines, string text, WordStyleData style)
        {
            if (string.IsNullOrEmpty(text))
                return;

            if (CharacterCount + text.Length > MaxWordCharacters)
            {
                var remaining = Math.Max(0, MaxWordCharacters - CharacterCount);
                if (remaining == 0)
                {
                    Truncated = true;
                    return;
                }
                text = text.Substring(0, remaining);
                Truncated = true;
            }
            CharacterCount += text.Length;

            if (inlines.LastOrDefault() is WordTextInline previous
                && SameRunStyle(previous, style))
            {
                previous.Text += text;
                return;
            }

            inlines.Add(new WordTextInline
            {
                Text = text,
                Bold = style.Bold ?? false,
                Italic = style.Italic ?? false,
                Underline = style.Underline ?? false,
                Strike = style.Strike ?? false,
                FontFamily = ResolveWordFont(style.FontFamily),
                FontSize = style.FontSize,
                Foreground = style.Foreground,
                Background = style.Background
            });
        }

        private bool SameRunStyle(WordTextInline run, WordStyleData style)
        {
            return run.Bold == (style.Bold ?? false)
                   && run.Italic == (style.Italic ?? false)
                   && run.Underline == (style.Underline ?? false)
                   && run.Strike == (style.Strike ?? false)
                   && run.FontFamily == ResolveWordFont(style.FontFamily)
                   && run.FontSize == style.FontSize
                   && run.Foreground == style.Foreground
                   && run.Background == style.Background;
        }

        private string ResolveWordFont(string font)
        {
            return font switch
            {
                "+mj-lt" or "+mj-hansi" => Theme.MajorFont ?? Theme.MinorFont ?? "Calibri",
                "+mn-lt" or "+mn-hansi" => Theme.MinorFont ?? "Calibri",
                _ => string.IsNullOrWhiteSpace(font) ? null : font
            };
        }

        private void ReadDrawing(XElement drawing, List<WordInline> inlines)
        {
            if (ImageCount >= MaxWordImages || ImageBytesRead >= MaxImagesTotalBytes)
            {
                Truncated = true;
                return;
            }

            string relationshipId;
            double width = 0;
            double height = 0;
            if (drawing.Name == A + "blip" || drawing.Name == WP + "inline" || drawing.Name == WP + "anchor")
            {
                relationshipId = null;
            }
            else
            {
                var blip = drawing.Descendants(A + "blip").FirstOrDefault();
                relationshipId = (string)blip?.Attribute(R + "embed")
                                 ?? (string)drawing.Descendants(V + "imagedata")
                                     .FirstOrDefault()?.Attribute(R + "id");

                var drawingExtent = drawing.Descendants(WP + "extent").FirstOrDefault()
                                    ?? drawing.Descendants(A + "xfrm")
                                        .FirstOrDefault()?.Element(A + "ext");
                if (drawingExtent != null)
                {
                    width = EmuToDip(ReadDouble((string)drawingExtent.Attribute("cx")));
                    height = EmuToDip(ReadDouble((string)drawingExtent.Attribute("cy")));
                }
            }

            if (string.IsNullOrEmpty(relationshipId))
                return;
            var relationship = Relationships.FirstOrDefault(r => r.Id == relationshipId);
            if (relationship == null)
                return;

            var remaining = MaxImagesTotalBytes - ImageBytesRead;
            var bytes = Package.ReadBytes(
                relationship.Target,
                Math.Min(MaxImageBytes, remaining),
                Token,
                out var truncated);
            if (bytes == null || bytes.Length == 0)
                return;
            if (truncated)
            {
                Truncated = true;
                return;
            }

            ImageBytesRead += bytes.Length;
            ImageCount++;
            if (width <= 0 || height <= 0)
            {
                width = 360;
                height = 240;
            }

            var factor = Math.Min(1.0, Math.Min(760.0 / width, 920.0 / height));
            inlines.Add(new WordImageInline
            {
                Data = bytes,
                Width = width * factor,
                Height = height * factor
            });
        }

        private WordTableBlock ReadTable(XElement table)
        {
            if (TableCount >= 4)
            {
                Truncated = true;
                return null;
            }

            var result = new WordTableBlock();
            foreach (var rowElement in table.Elements(W + "tr").Take(MaxWordTableRows))
            {
                Token.ThrowIfCancellationRequested();
                var row = new WordTableRow();
                foreach (var cellElement in rowElement.Elements(W + "tc").Take(MaxWordTableColumns))
                {
                    var cell = new WordTableCell
                    {
                        ColumnSpan = Math.Max(1, ReadInt(
                            (string)cellElement.Element(W + "tcPr")
                                ?.Element(W + "gridSpan")?.Attribute(W + "val"), 1))
                    };

                    foreach (var child in cellElement.Elements())
                    {
                        if (child.Name == W + "p")
                        {
                            var paragraph = ReadParagraph(child);
                            if (paragraph != null)
                                cell.Paragraphs.Add(paragraph);
                        }
                        else if (child.Name == W + "sdt")
                        {
                            foreach (var nested in child.Element(W + "sdtContent")?.Elements(W + "p")
                                         ?? Enumerable.Empty<XElement>())
                            {
                                var paragraph = ReadParagraph(nested);
                                if (paragraph != null)
                                    cell.Paragraphs.Add(paragraph);
                            }
                        }
                    }
                    row.Cells.Add(cell);
                }

                if (row.Cells.Count > 0)
                    result.Rows.Add(row);
            }

            if (rowElementCountExceeded(table))
                Truncated = true;
            if (result.Rows.Count == 0)
                return null;
            TableCount++;
            return result;
        }

        private static bool rowElementCountExceeded(XElement table)
        {
            return table.Elements(W + "tr").Skip(MaxWordTableRows).Any();
        }
    }

    private sealed class WordTheme
    {
        public string MajorFont { get; set; }

        public string MinorFont { get; set; }
    }

    private sealed class WordStyleSheet
    {
        public WordStyleData Default { get; } = new();

        public Dictionary<string, WordStyleDefinition> Raw { get; } =
            new(StringComparer.OrdinalIgnoreCase);

        private readonly Dictionary<string, WordStyleData> _resolved =
            new(StringComparer.OrdinalIgnoreCase);

        public WordStyleData Resolve(string id, WordStyleData baseStyle)
        {
            if (string.IsNullOrEmpty(id))
                return (baseStyle ?? Default).Clone();
            if (_resolved.TryGetValue(id, out var cached))
                return cached.Clone();

            var chain = new List<WordStyleDefinition>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var current = id;
            while (!string.IsNullOrEmpty(current)
                   && seen.Add(current)
                   && Raw.TryGetValue(current, out var definition))
            {
                chain.Add(definition);
                current = definition.BasedOn;
            }
            chain.Reverse();

            var resolved = baseStyle?.Clone() ?? Default.Clone();
            foreach (var definition in chain)
                resolved.MergeFrom(definition.Data);
            _resolved[id] = resolved;
            return resolved.Clone();
        }
    }

    private sealed class WordStyleDefinition
    {
        public string BasedOn { get; set; }

        public string Type { get; set; }

        public WordStyleData Data { get; } = new();

        public void ApplyRun(XElement element) => Data.ApplyRun(element);

        public void ApplyParagraph(XElement element) => Data.ApplyParagraph(element);

        public void Apply(WordStyleDefinition other) => Data.MergeFrom(other.Data);
    }

    private sealed class WordStyleData
    {
        public bool? Bold { get; set; }
        public bool? Italic { get; set; }
        public bool? Underline { get; set; }
        public bool? Strike { get; set; }
        public bool? IsList { get; set; }
        public string FontFamily { get; set; }
        public double? FontSize { get; set; }
        public uint? Foreground { get; set; }
        public uint? Background { get; set; }
        public OfficeTextAlignment? Alignment { get; set; }
        public double? MarginLeft { get; set; }
        public double? MarginBefore { get; set; }
        public double? MarginAfter { get; set; }
        public WordStyleData RawParagraph { get; set; }

        public WordStyleData Clone()
        {
            return new WordStyleData
            {
                Bold = Bold,
                Italic = Italic,
                Underline = Underline,
                Strike = Strike,
                IsList = IsList,
                FontFamily = FontFamily,
                FontSize = FontSize,
                Foreground = Foreground,
                Background = Background,
                Alignment = Alignment,
                MarginLeft = MarginLeft,
                MarginBefore = MarginBefore,
                MarginAfter = MarginAfter,
                RawParagraph = RawParagraph
            };
        }

        public void MergeFrom(WordStyleData other)
        {
            Bold = other.Bold ?? Bold;
            Italic = other.Italic ?? Italic;
            Underline = other.Underline ?? Underline;
            Strike = other.Strike ?? Strike;
            IsList = other.IsList ?? IsList;
            FontFamily = other.FontFamily ?? FontFamily;
            FontSize = other.FontSize ?? FontSize;
            Foreground = other.Foreground ?? Foreground;
            Background = other.Background ?? Background;
            Alignment = other.Alignment ?? Alignment;
            MarginLeft = other.MarginLeft ?? MarginLeft;
            MarginBefore = other.MarginBefore ?? MarginBefore;
            MarginAfter = other.MarginAfter ?? MarginAfter;
        }

        public void ApplyRun(XElement rPr)
        {
            if (rPr == null)
                return;

            foreach (var child in rPr.Elements())
            {
                switch (child.Name.LocalName)
                {
                    case "b":
                        Bold = ReadBooleanProperty(child) ?? Bold;
                        break;
                    case "i":
                        Italic = ReadBooleanProperty(child) ?? Italic;
                        break;
                    case "u":
                        Underline = ReadBooleanProperty(child) ?? Underline;
                        break;
                    case "strike":
                    case "dstrike":
                        Strike = ReadBooleanProperty(child) ?? Strike;
                        break;
                    case "color":
                        var color = (string)child.Attribute(W + "val");
                        if (!string.Equals(color, "auto", StringComparison.OrdinalIgnoreCase))
                            Foreground = ParseHexColor(color) ?? Foreground;
                        break;
                    case "sz":
                        var halfPoints = ReadDouble((string)child.Attribute(W + "val"));
                        if (halfPoints > 0)
                            FontSize = halfPoints / 2.0 * 96.0 / 72.0;
                        break;
                    case "rFonts":
                        FontFamily = (string)child.Attribute(W + "ascii")
                                     ?? (string)child.Attribute(W + "hAnsi")
                                     ?? (string)child.Attribute(W + "eastAsia")
                                     ?? FontFamily;
                        break;
                    case "highlight":
                        var highlight = (string)child.Attribute(W + "val");
                        if (highlight != null && WordHighlightColors.TryGetValue(highlight, out var highlightColor))
                            Background = highlightColor;
                        break;
                    case "shd":
                        var fill = (string)child.Attribute(W + "fill");
                        if (!string.IsNullOrEmpty(fill) && fill != "auto")
                            Background = ParseHexColor(fill) ?? Background;
                        break;
                }
            }
        }

        public void ApplyParagraph(XElement pPr)
        {
            if (pPr == null)
                return;

            foreach (var child in pPr.Elements())
            {
                switch (child.Name.LocalName)
                {
                    case "jc":
                        Alignment = (string)child.Attribute(W + "val") switch
                        {
                            "center" => OfficeTextAlignment.Center,
                            "right" or "end" => OfficeTextAlignment.Right,
                            "both" or "distribute" => OfficeTextAlignment.Justify,
                            _ => OfficeTextAlignment.Left
                        };
                        break;
                    case "ind":
                        var left = (string)child.Attribute(W + "left") ?? (string)child.Attribute(W + "start");
                        var hanging = (string)child.Attribute(W + "hanging");
                        var firstLine = (string)child.Attribute(W + "firstLine");
                        if (!string.IsNullOrEmpty(left))
                            MarginLeft = ReadDouble(left) / 15.0;
                        if (!string.IsNullOrEmpty(hanging))
                            MarginLeft = (MarginLeft ?? 0) - ReadDouble(hanging) / 15.0;
                        if (!string.IsNullOrEmpty(firstLine))
                            MarginLeft = (MarginLeft ?? 0) + ReadDouble(firstLine) / 15.0;
                        break;
                    case "spacing":
                        var before = (string)child.Attribute(W + "before");
                        var after = (string)child.Attribute(W + "after");
                        if (!string.IsNullOrEmpty(before))
                            MarginBefore = ReadDouble(before) / 15.0;
                        if (!string.IsNullOrEmpty(after))
                            MarginAfter = ReadDouble(after) / 15.0;
                        break;
                    case "numPr":
                        var numId = (string)child.Element(W + "numId")?.Attribute(W + "val");
                        IsList = !string.IsNullOrEmpty(numId) && numId != "0";
                        break;
                }
            }
        }
    }
}
