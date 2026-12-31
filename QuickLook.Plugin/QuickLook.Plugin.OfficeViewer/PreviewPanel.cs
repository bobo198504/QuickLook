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

using QuickLook.Common.Helpers;
using QuickLook.Common.Plugin;
using System;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Forms.Integration;
using System.Windows.Threading;

namespace QuickLook.Plugin.OfficeViewer;

public class PreviewPanel : WindowsFormsHost, IDisposable
{
    private PreviewHandlerHost _control;
    private bool _disposed;

    public new void Dispose()
    {
        if (_disposed)
            return;

        _disposed = true;
        var dispatcher = Application.Current?.Dispatcher;
        if (dispatcher == null || dispatcher.CheckAccess())
        {
            DisposeCore();
            return;
        }

        dispatcher.BeginInvoke(new Action(DisposeCore));
    }

    public void PreviewFile(string file, ContextObject context)
    {
        _control = new PreviewHandlerHost();
        Child = _control;

        // Let the window and busy indicator paint before the Office preview server blocks this thread.
        Application.Current.Dispatcher.BeginInvoke(new Action(() =>
        {
            if (_disposed || _control == null)
                return;

            try
            {
                _control.Open(file);
            }
            catch (Exception e)
            {
                ProcessHelper.WriteLog($"Full Office preview failed: {e}");
            }
            finally
            {
                if (!_disposed)
                    context.IsBusy = false;
            }
        }), DispatcherPriority.ApplicationIdle);
    }

    private void DisposeCore()
    {
        Child = null;
        _control?.Dispose();
        _control = null;

        base.Dispose();
    }

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool SetForegroundWindow(nint hWnd);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool SetActiveWindow(nint hWnd);
}
