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

using QuickLook.Common.ExtensionMethods;
using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows;
using Size = System.Windows.Size;

namespace QuickLook.Plugin.ImageViewer.Helpers;

/// <summary>
/// Gets the cached Windows shell thumbnail for a first, screen-sized image while the full image
/// is still being decoded on a worker thread.
/// </summary>
internal static class FastThumbnailProvider
{
    private const int MaxThumbnailSide = 1600;
    private static readonly Guid ShellItem2Guid = new("7E9FB0D3-919F-4307-AB2E-9B1860310C93");

    [DllImport("shell32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern int SHCreateItemFromParsingName(
        [MarshalAs(UnmanagedType.LPWStr)] string path,
        nint pbc,
        ref Guid riid,
        [MarshalAs(UnmanagedType.Interface)] out IShellItem shellItem);

    [DllImport("gdi32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool DeleteObject(nint hObject);

    public static System.Windows.Media.Imaging.BitmapSource Get(string fileName, Size renderSize)
    {
        try
        {
            var width = GetRequestedSide(renderSize.Width);
            var height = GetRequestedSide(renderSize.Height);

            // The Windows thumbnail cache is the fastest path. If Explorer has not cached this
            // image yet, ask the registered thumbnail provider for a bounded scaled decode.
            using var bitmap = GetBitmap(fileName, width, height, ThumbnailOptions.InCacheOnly)
                ?? GetBitmap(fileName, width, height, ThumbnailOptions.None);
            if (bitmap == null)
                return null;

            var source = bitmap.ToBitmapSource();
            source?.Freeze();
            return source;
        }
        catch
        {
            return null;
        }
    }

    private static int GetRequestedSide(double value)
    {
        if (double.IsNaN(value) || double.IsInfinity(value) || value <= 0)
            return 1024;
        return Math.Min(MaxThumbnailSide, Math.Max(64, (int)Math.Ceiling(value)));
    }

    private static Bitmap GetBitmap(
        string fileName,
        int width,
        int height,
        ThumbnailOptions options)
    {
        var hBitmap = GetHBitmap(Path.GetFullPath(fileName), width, height, options);
        if (hBitmap == IntPtr.Zero)
            return null;

        try
        {
            return GetBitmapFromHBitmap(hBitmap);
        }
        finally
        {
            DeleteObject(hBitmap);
        }
    }

    private static nint GetHBitmap(
        string fileName,
        int width,
        int height,
        ThumbnailOptions options)
    {
        var riid = ShellItem2Guid;
        var result = SHCreateItemFromParsingName(fileName, IntPtr.Zero, ref riid, out var shellItem);
        if (result != 0)
            return IntPtr.Zero;

        try
        {
            var size = new NativeSize { Width = width, Height = height };
            var hr = ((IShellItemImageFactory)shellItem).GetImage(
                size,
                options | ThumbnailOptions.BiggerSizeOk | ThumbnailOptions.ThumbnailOnly,
                out var hBitmap);
            return hr == HResult.Ok ? hBitmap : IntPtr.Zero;
        }
        finally
        {
            Marshal.ReleaseComObject(shellItem);
        }
    }

    private static unsafe Bitmap GetBitmapFromHBitmap(nint nativeHBitmap)
    {
        var source = Image.FromHbitmap(nativeHBitmap);
        if (Image.GetPixelFormatSize(source.PixelFormat) < 32)
            return source;

        var bounds = new Rectangle(0, 0, source.Width, source.Height);
        var sourceData = source.LockBits(bounds, ImageLockMode.ReadOnly, source.PixelFormat);
        var result = new Bitmap(source.Width, source.Height, PixelFormat.Format32bppArgb);
        var resultData = result.LockBits(bounds, ImageLockMode.WriteOnly, PixelFormat.Format32bppArgb);

        try
        {
            var hasAlpha = false;
            var allTransparent = true;
            for (var y = 0; y < source.Height; y++)
            {
                var sourceRow = (int*)((byte*)sourceData.Scan0 + sourceData.Stride * y);
                var resultRow = (int*)((byte*)resultData.Scan0 + resultData.Stride * y);
                for (var x = 0; x < source.Width; x++)
                {
                    var pixel = sourceRow[x];
                    var alpha = (pixel >> 24) & 0xFF;
                    if (alpha != 0)
                        allTransparent = false;
                    if (alpha is > 0 and < 255)
                        hasAlpha = true;
                    resultRow[x] = pixel;
                }
            }

            if (allTransparent)
            {
                for (var y = 0; y < source.Height; y++)
                {
                    var resultRow = (int*)((byte*)resultData.Scan0 + resultData.Stride * y);
                    for (var x = 0; x < source.Width; x++)
                        resultRow[x] |= unchecked((int)0xFF000000);
                }
            }
            else if (!hasAlpha)
            {
                result.UnlockBits(resultData);
                source.UnlockBits(sourceData);
                result.Dispose();
                return source;
            }
        }
        catch
        {
            result.UnlockBits(resultData);
            source.UnlockBits(sourceData);
            result.Dispose();
            source.Dispose();
            throw;
        }

        result.UnlockBits(resultData);
        source.UnlockBits(sourceData);
        source.Dispose();
        return result;
    }

    [Flags]
    private enum ThumbnailOptions
    {
        None = 0x00,
        BiggerSizeOk = 0x01,
        ThumbnailOnly = 0x08,
        InCacheOnly = 0x10
    }

    [ComImport]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    [Guid("43826d1e-e718-42ee-bc55-a1e261c37bfe")]
    private interface IShellItem
    {
        void BindToHandler(nint pbc, ref Guid bhid, ref Guid riid, out nint ppv);
    }

    [ComImport]
    [Guid("bcc18b79-ba16-442f-80c4-8a59c30c463b")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IShellItemImageFactory
    {
        [PreserveSig]
        HResult GetImage(
            [In, MarshalAs(UnmanagedType.Struct)] NativeSize size,
            [In] ThumbnailOptions flags,
            [Out] out nint hBitmap);
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct NativeSize
    {
        private int _width;
        private int _height;

        public int Width
        {
            set => _width = value;
        }

        public int Height
        {
            set => _height = value;
        }
    }

    private enum HResult
    {
        Ok = 0x0000
    }
}
