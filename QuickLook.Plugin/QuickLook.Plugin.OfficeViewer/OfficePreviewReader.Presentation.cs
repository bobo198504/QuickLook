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
    private static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";

    private static readonly Dictionary<string, uint> PresetColors =
        new(StringComparer.OrdinalIgnoreCase)
        {
            ["white"] = 0xFFFFFFFF,
            ["black"] = 0xFF000000,
            ["red"] = 0xFFFF0000,
            ["green"] = 0xFF008000,
            ["blue"] = 0xFF0000FF,
            ["yellow"] = 0xFFFFFF00,
            ["orange"] = 0xFFFFA500,
            ["purple"] = 0xFF800080,
            ["gray"] = 0xFF808080,
            ["grey"] = 0xFF808080,
            ["silver"] = 0xFFC0C0C0
        };

    private static void ReadPresentation(
        PreviewPackage package,
        OfficePreviewContent result,
        CancellationToken token)
    {
        var rootRelationships = ReadRelationships(package, "_rels/.rels", token);
        var presentationPart = FindRelationshipTarget(rootRelationships, "/officeDocument")
                               ?? "ppt/presentation.xml";
        var presentationRelationships = ReadRelationships(
            package, GetRelationshipsPart(presentationPart), token);
        var presentationBytes = package.ReadBytes(
            presentationPart, MaxMetaPartBytes, token, out _)
                                ?? throw new InvalidDataException("The presentation part is missing.");
        var presentation = LoadXml(presentationBytes);
        var theme = ReadPresentationTheme(package, presentationRelationships, token);
        var presentationDocument = new PresentationPreviewDocument();

        var slideSize = presentation.Descendants(P + "sldSz").FirstOrDefault();
        if (slideSize != null)
        {
            var width = ReadDouble((string)slideSize.Attribute("cx"), presentationDocument.Width);
            var height = ReadDouble((string)slideSize.Attribute("cy"), presentationDocument.Height);
            if (width is >= 3_000_000 and <= 60_000_000 && height is >= 3_000_000 and <= 60_000_000)
            {
                presentationDocument.Width = width;
                presentationDocument.Height = height;
            }
        }

        var slideIds = presentation.Descendants(P + "sldId")
            .Select(GetRelationshipId)
            .Where(id => !string.IsNullOrEmpty(id))
            .ToList();
        var readImages = 0L;
        foreach (var slideId in slideIds.Take(MaxSlides))
        {
            token.ThrowIfCancellationRequested();
            var relationship = presentationRelationships.FirstOrDefault(r => r.Id == slideId);
            if (relationship == null)
                continue;
            var slideBytes = package.ReadBytes(relationship.Target, MaxXmlPartBytes, token, out _);
            if (slideBytes == null)
                continue;

            var slideRelationships = ReadRelationships(
                package, GetRelationshipsPart(relationship.Target), token);
            var slide = LoadXml(slideBytes);
            presentationDocument.Slides.Add(ReadSlide(
                package, slide, slideRelationships, theme,
                presentationDocument.Width, presentationDocument.Height,
                token, ref readImages));
        }

        if (presentationDocument.Slides.Count == 0)
            throw new InvalidDataException("The presentation contains no readable slides.");
        result.Presentation = presentationDocument;
        result.Summary = slideIds.Count == 1
            ? "1 slide · visual snapshot"
            : $"{slideIds.Count} slides · {presentationDocument.Slides.Count} shown · visual snapshot";
        if (slideIds.Count > presentationDocument.Slides.Count)
            result.Summary += " · truncated";
    }

    private static PresentationTheme ReadPresentationTheme(
        PreviewPackage package,
        List<OfficeRelationship> relationships,
        CancellationToken token)
    {
        var theme = new PresentationTheme();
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
            var value = ReadDrawingColorElement(slot.Elements().FirstOrDefault(), theme);
            if (value.HasValue)
                theme.Colors[slot.Name.LocalName] = value.Value;
        }
        return theme;
    }

    private static SlidePreview ReadSlide(
        PreviewPackage package,
        XDocument slide,
        List<OfficeRelationship> relationships,
        PresentationTheme theme,
        double slideWidth,
        double slideHeight,
        CancellationToken token,
        ref long imageBytesRead)
    {
        var preview = new SlidePreview();
        var common = slide.Descendants(P + "cSld").FirstOrDefault();
        var background = common?.Element(P + "bg");
        if (background != null)
        {
            var solid = background.Descendants(A + "solidFill").FirstOrDefault();
            preview.Background = ReadDrawingColorElement(solid?.Elements().FirstOrDefault(), theme);
            if (!preview.Background.HasValue)
            {
                var reference = background.Descendants(P + "bgRef").FirstOrDefault();
                preview.Background = ReadDrawingColorElement(
                    reference?.Elements().FirstOrDefault(), theme);
            }
        }

        var shapeTree = common?.Element(P + "spTree");
        if (shapeTree == null)
            return preview;
        var fallbackParts = new List<string>();
        var titleSlide = shapeTree.Descendants(P + "ph").Any(ph =>
            (string)ph.Attribute("type") is "subTitle" or "ctrTitle");
        foreach (var element in shapeTree.Elements())
        {
            token.ThrowIfCancellationRequested();
            if (preview.Shapes.Count >= MaxSlideShapes)
                break;

            var local = element.Name.LocalName;
            if (local is "nvGrpSpPr" or "grpSpPr" or "extLst")
                continue;
            if (local == "grpSp")
            {
                foreach (var child in element.Elements())
                {
                    if (preview.Shapes.Count >= MaxSlideShapes)
                        break;
                    ReadSlideShape(package, child, relationships, theme,
                        slideWidth, slideHeight, titleSlide, preview,
                        fallbackParts, token, ref imageBytesRead);
                }
                continue;
            }
            ReadSlideShape(package, element, relationships, theme,
                slideWidth, slideHeight, titleSlide, preview,
                fallbackParts, token, ref imageBytesRead);
        }

        preview.TextFallback = string.Join(Environment.NewLine, fallbackParts);
        return preview;
    }

    private static void ReadSlideShape(
        PreviewPackage package,
        XElement element,
        List<OfficeRelationship> relationships,
        PresentationTheme theme,
        double slideWidth,
        double slideHeight,
        bool titleSlide,
        SlidePreview slide,
        List<string> fallbackParts,
        CancellationToken token,
        ref long imageBytesRead)
    {
        var local = element.Name.LocalName;
        if (local is not ("sp" or "pic" or "graphicFrame" or "cxnSp"))
            return;

        var shape = new SlideShape { Kind = SlideShapeKind.Rectangle };
        var properties = element.Element(P + "spPr");
        var transform = properties?.Element(A + "xfrm")
                        ?? element.Element(P + "xfrm")
                        ?? element.Element(P + "grpSpPr")?.Element(A + "xfrm");
        var offset = transform?.Element(A + "off");
        var extent = transform?.Element(A + "ext");
        var hasTransform = offset != null && extent != null;
        var placeholderType = (string)element.Descendants(P + "ph")
            .FirstOrDefault()?.Attribute("type");
        if (hasTransform)
        {
            shape.X = ReadDouble((string)offset.Attribute("x")) / slideWidth;
            shape.Y = ReadDouble((string)offset.Attribute("y")) / slideHeight;
            shape.Width = ReadDouble((string)extent.Attribute("cx")) / slideWidth;
            shape.Height = ReadDouble((string)extent.Attribute("cy")) / slideHeight;
        }
        else
        {
            if (titleSlide && placeholderType is ("title" or "ctrTitle"))
            {
                shape.X = 0.10;
                shape.Y = 0.34;
                shape.Width = 0.80;
                shape.Height = 0.16;
            }
            else if (titleSlide && placeholderType == "subTitle")
            {
                shape.X = 0.16;
                shape.Y = 0.50;
                shape.Width = 0.68;
                shape.Height = 0.12;
            }
            else if (placeholderType is "title" or "ctrTitle")
            {
                shape.X = 0.07;
                shape.Y = 0.05;
                shape.Width = 0.86;
                shape.Height = 0.15;
            }
            else if (placeholderType is "subTitle" or "body" or "obj")
            {
                shape.X = 0.10;
                shape.Y = placeholderType == "subTitle" ? 0.22 : 0.25;
                shape.Width = 0.80;
                shape.Height = placeholderType == "subTitle" ? 0.16 : 0.66;
            }
        }

        if (local == "sp")
        {
            var preset = (string)properties?.Element(A + "prstGeom")?.Attribute("prst");
            shape.Kind = preset switch
            {
                "ellipse" => SlideShapeKind.Ellipse,
                "roundRect" => SlideShapeKind.RoundRectangle,
                _ => SlideShapeKind.Rectangle
            };
            shape.Fill = ReadShapeFill(properties, theme);
            var line = properties?.Element(A + "ln");
            if (line?.Element(A + "noFill") == null)
                shape.Stroke = ReadDrawingColorElement(
                    line?.Element(A + "solidFill")?.Elements().FirstOrDefault(), theme);
            var defaultFontSize = placeholderType switch
            {
                "ctrTitle" => 32.0,
                "title" => titleSlide ? 32.0 : 28.0,
                "subTitle" => 20.0,
                _ => 18.0
            };
            ReadSlideText(element.Element(P + "txBody"), shape.Paragraphs, theme, defaultFontSize);
            if (titleSlide && placeholderType is ("title" or "ctrTitle" or "subTitle"))
            {
                foreach (var paragraph in shape.Paragraphs)
                    paragraph.Alignment = OfficeTextAlignment.Center;
            }
        }
        else if (local == "pic")
        {
            var blip = element.Descendants(A + "blip").FirstOrDefault();
            var id = (string)blip?.Attribute(R + "embed");
            var relationship = relationships.FirstOrDefault(r => r.Id == id);
            if (relationship != null && imageBytesRead < MaxImagesTotalBytes)
            {
                var bytes = package.ReadBytes(
                    relationship.Target,
                    Math.Min(MaxImageBytes, MaxImagesTotalBytes - imageBytesRead),
                    token,
                    out var truncated);
                if (bytes is { Length: > 0 } && !truncated)
                {
                    shape.Image = bytes;
                    imageBytesRead += bytes.Length;
                }
            }
        }
        else
        {
            ReadSlideText(element, shape.Paragraphs, theme, 14.0);
        }

        if (shape.Image != null || shape.Paragraphs.Count > 0 || shape.Fill.HasValue)
        {
            slide.Shapes.Add(shape);
            foreach (var paragraph in shape.Paragraphs)
            {
                var text = string.Concat(paragraph.Runs.Select(r => r.Text));
                if (!string.IsNullOrWhiteSpace(text))
                    fallbackParts.Add(NormalizeWhitespace(text));
            }
        }
    }

    private static uint? ReadShapeFill(XElement properties, PresentationTheme theme)
    {
        if (properties == null)
            return null;
        if (properties.Element(A + "noFill") != null)
            return null;
        var solid = properties.Element(A + "solidFill");
        if (solid != null)
            return ReadDrawingColorElement(solid.Elements().FirstOrDefault(), theme);
        var gradient = properties.Element(A + "gradFill");
        if (gradient != null)
        {
            return ReadDrawingColorElement(
                gradient.Descendants(A + "srgbClr").FirstOrDefault()
                ?? gradient.Descendants(A + "schemeClr").FirstOrDefault(), theme);
        }
        return null;
    }

    private static void ReadSlideText(
        XElement body,
        List<SlideTextParagraph> paragraphs,
        PresentationTheme theme,
        double defaultFontSize)
    {
        if (body == null)
            return;

        var characters = 0;
        var paragraphElements = body.Name == A + "txBody"
            ? body.Elements(A + "p")
            : body.Descendants(A + "p");
        foreach (var paragraphElement in paragraphElements)
        {
            var paragraph = new SlideTextParagraph
            {
                Alignment = (string)paragraphElement.Element(A + "pPr")?.Attribute("algn") switch
                {
                    "ctr" => OfficeTextAlignment.Center,
                    "r" => OfficeTextAlignment.Right,
                    "just" or "dist" => OfficeTextAlignment.Justify,
                    _ => OfficeTextAlignment.Left
                }
            };

            foreach (var child in paragraphElement.Elements())
            {
                if (child.Name == A + "br")
                {
                    paragraph.Runs.Add(new SlideTextRun { Text = "\n", FontSize = 16 });
                    continue;
                }
                if (child.Name != A + "r" && child.Name != A + "fld")
                    continue;
                var text = child.Element(A + "t")?.Value;
                if (string.IsNullOrEmpty(text))
                    continue;
                var properties = child.Element(A + "rPr");
                var fontSize = ReadDouble(
                    (string)properties?.Attribute("sz"), defaultFontSize * 100.0) / 100.0;
                var run = new SlideTextRun
                {
                    Text = text,
                    Bold = IsTrue(properties?.Element(A + "b")),
                    Italic = IsTrue(properties?.Element(A + "i")),
                    FontSize = Math.Max(8.0, Math.Min(72.0, fontSize)),
                    Color = ReadDrawingColorElement(
                        properties?.Element(A + "solidFill")?.Elements().FirstOrDefault(), theme)
                };
                paragraph.Runs.Add(run);
                characters += text.Length;
                if (characters >= MaxSlideTextCharacters)
                    break;
            }

            if (paragraph.Runs.Count > 0)
                paragraphs.Add(paragraph);
            if (characters >= MaxSlideTextCharacters)
                break;
        }
    }

    private static uint? ReadDrawingColorElement(XElement color, PresentationTheme theme)
    {
        if (color == null)
            return null;
        var rgb = ParseHexColor((string)color.Attribute("val"));
        if (color.Name.LocalName == "srgbClr" || rgb.HasValue && color.Name.LocalName == "sysClr")
            return rgb ?? ParseHexColor((string)color.Attribute("lastClr"));
        if (color.Name.LocalName == "sysClr")
            return ParseHexColor((string)color.Attribute("lastClr")) ?? rgb;
        if (color.Name.LocalName == "schemeClr")
        {
            var scheme = (string)color.Attribute("val");
            var mapped = scheme switch
            {
                "tx1" => "dk1",
                "bg1" => "lt1",
                "tx2" => "dk2",
                "bg2" => "lt2",
                _ => scheme
            };
            if (mapped != null && theme.Colors.TryGetValue(mapped, out var schemeColor))
                return schemeColor;
        }
        if (color.Name.LocalName == "prstClr"
            && PresetColors.TryGetValue((string)color.Attribute("val") ?? string.Empty, out var preset))
        {
            return preset;
        }
        return null;
    }

    private sealed class PresentationTheme
    {
        public Dictionary<string, uint> Colors { get; } = new(StringComparer.OrdinalIgnoreCase);
    }
}
