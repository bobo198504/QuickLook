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

using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using QuickLook.Common.NativeMethods;
using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Interop;

namespace QuickLook.Helpers;

/// <summary>
/// Reads the current selection from Arke through its public, read-only integration API.
/// Arke only pushes Switch messages for previews that it opened itself. When a preview starts
/// elsewhere and focus moves to Arke, this bridge lets QuickLook follow Arke's selection too.
/// </summary>
internal sealed class ArkeBridge : IDisposable
{
    private const int WmCopyData = 0x004A;
    private const nuint ArkeMagic = 0x454B5241;
    private const uint SmtoBlock = 0x0001;
    private const uint SmtoAbortIfHung = 0x0002;
    private const uint ApiTimeoutMilliseconds = 200;
    private static readonly IntPtr HwndMessage = new(-3);
    private static readonly byte[] StateRequest =
        Encoding.UTF8.GetBytes("{\"v\":1,\"cmd\":\"state\"}");
    private static readonly Lazy<ArkeBridge> Instance = new(() => new ArkeBridge());

    private readonly HwndSource _receiver;
    private int _busy;
    private byte[] _reply;

    private ArkeBridge()
    {
        var parameters = new HwndSourceParameters("QuickLook.ArkeBridge")
        {
            ParentWindow = HwndMessage,
            WindowStyle = 0,
            Width = 0,
            Height = 0,
        };
        _receiver = new HwndSource(parameters);
        _receiver.AddHook(ReceiveReply);
    }

    internal static ArkeBridge GetInstance()
    {
        return Instance.Value;
    }

    internal bool TryGetSelection(nint foregroundWindow, out string selection)
    {
        selection = null;

        if (!IsArkeWindow(foregroundWindow)
            || Interlocked.CompareExchange(ref _busy, 1, 0) != 0)
        {
            return false;
        }

        _reply = null;
        var request = GCHandle.Alloc(StateRequest, GCHandleType.Pinned);
        try
        {
            var data = new CopyDataStruct
            {
                Data = ArkeMagic,
                Size = (nuint)StateRequest.Length,
                Pointer = request.AddrOfPinnedObject(),
            };

            var sent = SendMessageTimeout(
                foregroundWindow,
                WmCopyData,
                _receiver.Handle,
                ref data,
                SmtoBlock | SmtoAbortIfHung,
                ApiTimeoutMilliseconds,
                out _);

            var reply = Volatile.Read(ref _reply);
            if (sent == IntPtr.Zero || reply == null)
                return false;

            selection = ExtractSelection(reply, foregroundWindow);
            return !string.IsNullOrWhiteSpace(selection);
        }
        finally
        {
            request.Free();
            Volatile.Write(ref _busy, 0);
        }
    }

    private nint ReceiveReply(nint hwnd, int message, nint wParam, nint lParam, ref bool handled)
    {
        if (message != WmCopyData || lParam == IntPtr.Zero)
            return IntPtr.Zero;

        var data = Marshal.PtrToStructure<CopyDataStruct>(lParam);
        var size = data.Size > int.MaxValue ? int.MaxValue : (int)data.Size;
        if (data.Data != ArkeMagic || data.Pointer == IntPtr.Zero || size <= 0 || size > 8 * 1024 * 1024)
            return IntPtr.Zero;

        var reply = new byte[size];
        Marshal.Copy(data.Pointer, reply, 0, size);
        Volatile.Write(ref _reply, reply);
        handled = true;
        return new IntPtr(1);
    }

    private static bool IsArkeWindow(nint window)
    {
        if (window == IntPtr.Zero)
            return false;

        var className = new StringBuilder(64);
        return User32.GetClassName(window, className, className.Capacity) > 0
               && string.Equals(className.ToString(), "ArkeWindow", StringComparison.Ordinal);
    }

    private static string ExtractSelection(byte[] reply, nint foregroundWindow)
    {
        try
        {
            var state = JObject.Parse(Encoding.UTF8.GetString(reply));
            if (state["error"] != null || state["windows"] is not JArray windows)
                return null;

            var window = FindWindow(windows, foregroundWindow)
                         ?? FindActive(windows);
            if (window?["tabs"] is not JArray tabs)
                return null;

            var tab = FindActive(tabs);
            if (tab?["panes"] is not JArray panes)
                return null;

            var pane = FindActive(panes);
            return pane?["selection"] is JArray { Count: > 0 } selection
                   && selection[0].Type == JTokenType.String
                ? selection[0].Value<string>()
                : null;
        }
        catch (JsonException)
        {
            return null;
        }
    }

    private static JObject FindWindow(JArray windows, nint foregroundWindow)
    {
        foreach (var token in windows)
        {
            if (token is JObject window
                && TryParseHandle(window.Value<string>("hwnd"), out var handle)
                && handle == foregroundWindow)
            {
                return window;
            }
        }

        return null;
    }

    private static JObject FindActive(JArray items)
    {
        foreach (var token in items)
        {
            if (token is JObject item && item.Value<bool?>("active") == true)
                return item;
        }

        return items.Count > 0 ? items[0] as JObject : null;
    }

    private static bool TryParseHandle(string text, out nint handle)
    {
        handle = IntPtr.Zero;
        if (string.IsNullOrEmpty(text)
            || !text.StartsWith("0x", StringComparison.OrdinalIgnoreCase)
            || !ulong.TryParse(text.Substring(2), NumberStyles.HexNumber,
                CultureInfo.InvariantCulture, out var value))
        {
            return false;
        }

        handle = unchecked((nint)(long)value);
        return true;
    }

    public void Dispose()
    {
        _receiver.RemoveHook(ReceiveReply);
        _receiver.Dispose();
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct CopyDataStruct
    {
        public nuint Data;
        public nuint Size;
        public nint Pointer;
    }

    [DllImport("user32.dll", SetLastError = true)]
    private static extern nint SendMessageTimeout(
        nint hWnd, int message, nint wParam, ref CopyDataStruct lParam,
        uint flags, uint timeout, out nint result);
}
