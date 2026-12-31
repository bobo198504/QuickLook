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

using QuickLook.Common.NativeMethods;
using QuickLook.Helpers;
using System;
using System.Diagnostics;
using System.Threading;
using System.Threading.Tasks;

namespace QuickLook;

internal class FocusMonitor
{
    private static FocusMonitor _instance;

    public bool IsRunning { get; private set; }

    public void Start()
    {
        if (IsRunning)
            return;

        IsRunning = true;

        ArkeBridge arke = null;
        try
        {
            // The bridge owns a message-only window, so create it on this UI thread.
            arke = ArkeBridge.GetInstance();
        }
        catch (Exception e)
        {
            Debug.WriteLine($"Unable to initialize Arke integration: {e}");
        }

        new Task(() =>
        {
            var last = string.Empty;

            while (IsRunning)
            {
                Thread.Sleep(500);

                var focus = NativeMethods.QuickLook.GetFocusedWindowType();
                var foreground = User32.GetForegroundWindow();
                string path;

                if (focus == NativeMethods.QuickLook.FocusedWindowType.Invalid)
                {
                    if (arke?.TryGetSelection(foreground, out var arkePath) == true)
                    {
                        path = arkePath;
                    }
                    else
                    {
                        continue;
                    }
                }
                else
                {
                    path = NativeMethods.QuickLook.GetCurrentSelection();
                }

                if (string.IsNullOrWhiteSpace(path))
                    continue;

                if (IsRunning && last != path)
                {
                    last = path;
                    PipeServerManager.SendMessage(PipeMessages.Switch, path);
                }
            }
        }).Start();
    }

    public void Stop()
    {
        IsRunning = false;
    }

    internal static FocusMonitor GetInstance()
    {
        return _instance ??= new FocusMonitor();
    }
}
