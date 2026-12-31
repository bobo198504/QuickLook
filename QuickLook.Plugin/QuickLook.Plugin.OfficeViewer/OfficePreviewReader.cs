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
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading;
using System.Xml;
using System.Xml.Linq;

namespace QuickLook.Plugin.OfficeViewer;

/// <summary>
/// Builds a capped, visual snapshot of an Open XML document without starting Office or a COM server.
/// Parsing is deliberately read-only and never extracts the whole package or embedded media tree.
/// </summary>
internal static partial class OfficePreviewReader
{
    private const long MaxFileBytes = 250L * 1024 * 1024;
    private const long MaxXmlPartBytes = 8L * 1024 * 1024;
    private const long MaxMetaPartBytes = 2L * 1024 * 1024;
    private const long MaxImageBytes = 3L * 1024 * 1024;
    private const long MaxImagesTotalBytes = 12L * 1024 * 1024;
    private const long MaxThumbnailBytes = 4L * 1024 * 1024;
    private const int MaxParts = 100_000;
    private const int MaxWordParagraphs = 320;
    private const int MaxWordCharacters = 50_000;
    private const int MaxWordTableRows = 40;
    private const int MaxWordTableColumns = 12;
    private const int MaxWordImages = 12;
    private const int MaxSheetRows = 160;
    private const int MaxSheetColumns = 45;
    private const int MaxCells = 7_000;
    private const int MaxSlides = 40;
    private const int MaxSlideShapes = 120;
    private const int MaxSlideTextCharacters = 4_000;

    private static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;

    private static readonly byte[] OleSignature =
    [
        0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1
    ];

    internal static FastOfficeKind GetKind(string path)
    {
        return Path.GetExtension(path).ToLowerInvariant() switch
        {
            ".docx" or ".docm" or ".dotx" or ".dotm" => FastOfficeKind.Word,
            ".xlsx" or ".xlsm" or ".xltx" or ".xltm" or ".xls" or ".xlsb" => FastOfficeKind.Excel,
            ".pptx" or ".pptm" or ".ppsx" or ".ppsm" or ".potx" or ".potm" => FastOfficeKind.PowerPoint,
            _ => FastOfficeKind.None
        };
    }

    internal static OfficePreviewContent Read(string path, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();

        var result = new OfficePreviewContent { Kind = GetKind(path) };
        try
        {
            var fileInfo = new FileInfo(path);
            if (!fileInfo.Exists)
            {
                result.Error = "The file no longer exists.";
                return result;
            }

            if (fileInfo.Length > MaxFileBytes)
            {
                result.Error = "This file is larger than the 250 MB fast-preview limit.";
                return result;
            }

            if (result.Kind == FastOfficeKind.Excel && IsLegacyBinarySpreadsheet(path))
            {
                ReadLegacySpreadsheet(path, result, cancellationToken);
                return result;
            }

            if (StartsWithOleSignature(path))
            {
                result.Error = "This document is encrypted or uses a legacy Office format.";
                return result;
            }

            using var stream = new FileStream(
                path,
                FileMode.Open,
                FileAccess.Read,
                FileShare.ReadWrite | FileShare.Delete);
            using var package = new PreviewPackage(stream);
            ReadThumbnail(package, result, cancellationToken);

            switch (result.Kind)
            {
                case FastOfficeKind.Word:
                    ReadWord(package, result, cancellationToken);
                    break;
                case FastOfficeKind.Excel:
                    ReadSpreadsheet(package, result, cancellationToken);
                    break;
                case FastOfficeKind.PowerPoint:
                    ReadPresentation(package, result, cancellationToken);
                    break;
                default:
                    result.Error = "Fast visual preview is not available for this Office format.";
                    break;
            }
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch (Exception e) when (e is IOException
                                  || e is InvalidDataException
                                  || e is UnauthorizedAccessException
                                  || e is XmlException
                                  || e is NotSupportedException
                                  || e is ArgumentException
                                  || e is FormatException
                                  || e is OverflowException)
        {
            result.Word = null;
            result.Spreadsheet = null;
            result.Presentation = null;
            result.Error = "This Office Open XML package could not be read.";
        }

        return result;
    }

    private static void ReadThumbnail(
        PreviewPackage package,
        OfficePreviewContent result,
        CancellationToken token)
    {
        var relationships = ReadRelationships(package, "_rels/.rels", token);
        var thumbnail = FindRelationshipTarget(relationships, "/thumbnail");
        if (string.IsNullOrEmpty(thumbnail))
            return;

        result.Thumbnail = package.ReadBytes(
            thumbnail, MaxThumbnailBytes, token, out var truncated);
        if (truncated)
            result.Thumbnail = null;
    }

    private static bool StartsWithOleSignature(string path)
    {
        var signature = new byte[8];
        using var stream = new FileStream(
            path,
            FileMode.Open,
            FileAccess.Read,
            FileShare.ReadWrite | FileShare.Delete);
        return stream.Read(signature, 0, signature.Length) == signature.Length
               && signature.SequenceEqual(OleSignature);
    }

    private static bool IsLegacyBinarySpreadsheet(string path)
    {
        return Path.GetExtension(path).ToLowerInvariant() is ".xls" or ".xlsb";
    }

    private static List<OfficeRelationship> ReadRelationships(
        PreviewPackage package,
        string part,
        CancellationToken token)
    {
        var relationships = new List<OfficeRelationship>();
        var bytes = package.ReadBytes(part, MaxMetaPartBytes, token, out _);
        if (bytes == null)
            return relationships;

        var document = LoadXml(bytes);
        var sourcePart = GetSourcePartFromRelationships(part);
        foreach (var element in document.Root?.Elements() ?? Enumerable.Empty<XElement>())
        {
            token.ThrowIfCancellationRequested();
            if (element.Name.LocalName != "Relationship")
                continue;

            var id = (string)element.Attribute("Id");
            var type = (string)element.Attribute("Type");
            var target = (string)element.Attribute("Target");
            var mode = (string)element.Attribute("TargetMode");
            if (string.IsNullOrEmpty(id)
                || string.IsNullOrEmpty(type)
                || string.IsNullOrEmpty(target)
                || string.Equals(mode, "External", StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            relationships.Add(new OfficeRelationship
            {
                Id = id,
                Type = type,
                Target = ResolvePartPath(sourcePart, target)
            });
        }

        return relationships;
    }

    private static string FindRelationshipTarget(
        IEnumerable<OfficeRelationship> relationships,
        string typeSuffix)
    {
        return relationships.FirstOrDefault(r =>
            r.Type.EndsWith(typeSuffix, StringComparison.OrdinalIgnoreCase))?.Target;
    }

    private static string GetRelationshipsPart(string part)
    {
        var slash = part.LastIndexOf('/');
        return slash < 0
            ? $"_rels/{part}.rels"
            : $"{part.Substring(0, slash + 1)}_rels/{part.Substring(slash + 1)}.rels";
    }

    private static string GetSourcePartFromRelationships(string relationshipsPart)
    {
        var normalized = relationshipsPart.TrimStart('/');
        if (normalized == "_rels/.rels")
            return string.Empty;

        var marker = normalized.LastIndexOf("/_rels/", StringComparison.Ordinal);
        if (marker < 0)
            return string.Empty;

        var file = normalized.Substring(marker + "/_rels/".Length);
        if (file.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
            file = file.Substring(0, file.Length - 5);
        return $"{normalized.Substring(0, marker + 1)}{file}";
    }

    private static string ResolvePartPath(string sourcePart, string target)
    {
        if (target.StartsWith("/", StringComparison.Ordinal))
            return NormalizePartPath(target);

        var slash = sourcePart.LastIndexOf('/');
        var directory = slash < 0 ? string.Empty : sourcePart.Substring(0, slash + 1);
        return NormalizePartPath(directory + target);
    }

    private static string NormalizePartPath(string path)
    {
        var parts = new List<string>();
        foreach (var part in path.Replace('\\', '/').Split('/'))
        {
            if (part.Length == 0 || part == ".")
                continue;
            if (part == "..")
            {
                if (parts.Count > 0)
                    parts.RemoveAt(parts.Count - 1);
                continue;
            }
            parts.Add(part);
        }
        return string.Join("/", parts);
    }

    private static XDocument LoadXml(byte[] bytes)
    {
        var settings = new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            IgnoreComments = true,
            IgnoreProcessingInstructions = true,
            CloseInput = true,
            MaxCharactersFromEntities = 0
        };
        using var stream = new MemoryStream(bytes, writable: false);
        using var reader = XmlReader.Create(stream, settings);
        return XDocument.Load(reader, LoadOptions.None);
    }

    private static string NormalizeWhitespace(string text)
    {
        if (string.IsNullOrEmpty(text))
            return string.Empty;

        var builder = new StringBuilder(text.Length);
        var pendingSpace = false;
        foreach (var ch in text)
        {
            if (char.IsWhiteSpace(ch))
            {
                pendingSpace = builder.Length > 0;
                continue;
            }
            if (pendingSpace)
            {
                builder.Append(' ');
                pendingSpace = false;
            }
            builder.Append(ch);
        }
        return builder.ToString();
    }

    private static bool IsTrue(XElement element, string attributeName = "val")
    {
        if (element == null)
            return false;
        var attribute = element.Attribute(attributeName);
        if (attribute == null)
            return true;
        return attribute.Value is "1" or "true" or "on" or "True";
    }

    private static bool? ReadBooleanProperty(XElement element, string attributeName = "val")
    {
        if (element == null)
            return null;
        var attribute = element.Attribute(attributeName);
        if (attribute == null)
            return true;
        return attribute.Value is "1" or "true" or "on" or "True"
            ? true
            : attribute.Value is "0" or "false" or "off" or "False" ? false : null;
    }

    private static double ReadDouble(string value, double fallback = 0)
    {
        return double.TryParse(value, NumberStyles.Float, Invariant, out var parsed)
            ? parsed
            : fallback;
    }

    private static int ReadInt(string value, int fallback = 0)
    {
        return int.TryParse(value, NumberStyles.Integer, Invariant, out var parsed)
            ? parsed
            : fallback;
    }

    private static uint? ParseHexColor(string value)
    {
        if (string.IsNullOrWhiteSpace(value))
            return null;

        value = value.Trim().TrimStart('#');
        if (value.Length == 6)
            value = "FF" + value;
        if (value.Length != 8
            || !uint.TryParse(value, NumberStyles.HexNumber, Invariant, out var argb))
        {
            return null;
        }
        return argb;
    }

    private static double EmuToDip(double emu) => emu / 9525.0;

    private sealed class PreviewPackage : IDisposable
    {
        private readonly ZipArchive _archive;
        private readonly Dictionary<string, ZipArchiveEntry> _entries =
            new(StringComparer.OrdinalIgnoreCase);

        public PreviewPackage(Stream stream)
        {
            _archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
            if (_archive.Entries.Count > MaxParts)
                throw new InvalidDataException("The Office package contains too many parts.");

            foreach (var entry in _archive.Entries)
            {
                var name = NormalizePartPath(entry.FullName);
                if (name.Length > 0)
                    _entries[name] = entry;
            }
        }

        public bool Contains(string part) => _entries.ContainsKey(NormalizePartPath(part));

        public byte[] ReadBytes(string part, long maxBytes, CancellationToken token, out bool truncated)
        {
            truncated = false;
            if (!_entries.TryGetValue(NormalizePartPath(part), out var entry))
                return null;

            using var input = entry.Open();
            using var output = new MemoryStream();
            var buffer = new byte[64 * 1024];
            while (true)
            {
                token.ThrowIfCancellationRequested();
                var read = input.Read(buffer, 0, buffer.Length);
                if (read == 0)
                    break;

                var remaining = maxBytes - output.Length;
                if (remaining <= 0)
                {
                    truncated = true;
                    break;
                }

                var write = (int)Math.Min(read, remaining);
                output.Write(buffer, 0, write);
                if (write < read)
                {
                    truncated = true;
                    break;
                }
            }
            return output.ToArray();
        }

        public void Dispose()
        {
            _archive.Dispose();
        }
    }

    private sealed class OfficeRelationship
    {
        public string Id { get; set; }

        public string Type { get; set; }

        public string Target { get; set; }
    }
}
