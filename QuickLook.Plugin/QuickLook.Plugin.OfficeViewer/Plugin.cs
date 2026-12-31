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
using System.IO;
using System.Linq;
using System.Threading;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;
using UnblockZoneIdentifier;

namespace QuickLook.Plugin.OfficeViewer;

public sealed class Plugin : IViewer
{
    private static readonly string[] Extensions =
    [
        ".doc", ".docx", ".docm", ".odt",
        ".xls", ".xlsx", ".xlsm", ".xlsb", ".ods",
        ".ppt", ".pptx", ".odp",
        ".vsd", ".vsdx",
    ];

    private PreviewPanel _panel;
    private FastOfficePreviewPanel _fastPanel;
    private string _preparedFastPath;

    public int Priority => -1;

    public void Init()
    {
        if (Application.Current?.Dispatcher is { } dispatcher)
        {
            dispatcher.BeginInvoke(
                new Action(FastOfficePreviewPanel.Prewarm),
                DispatcherPriority.ApplicationIdle);
        }
    }

    public bool CanHandle(string path)
    {
        if (Directory.Exists(path))
            return false;

        if (!Extensions.Any(path.ToLower().EndsWith))
            return false;

        if (SettingHelper.Get("UseFastOfficePreview", true, "QuickLook.Plugin.OfficeViewer")
            && OfficePreviewReader.GetKind(path) != FastOfficeKind.None)
        {
            return true;
        }

        var previewHandler = ShellExRegister.GetPreviewHandlerGUID(Path.GetExtension(path));
        if (previewHandler == Guid.Empty)
            return false;

        var checkPreviewHandler = SettingHelper.Get("CheckPreviewHandler", true, "QuickLook.Plugin.OfficeViewer");
        if (!checkPreviewHandler)
            return true;

        if (!string.IsNullOrWhiteSpace(CLSIDRegister.GetName(previewHandler.ToString("B"))))
        {
            return true;
        }
        else
        {
            // Legacy: No more recovering registries for MS Office.
            // TODO: Add a setting page to let users choose the fallback preview handler if the current one is not working.
#if false
            // To restore the preview handler CLSID to MS Office
            // if running with administrative privileges
            if (ShellExRegister.IsRunAsAdmin())
            {
                var fileExtension = Path.GetExtension(path);
                var fallbackHandler = fileExtension switch
                {
                    ".doc" or ".docx" or ".docm" or ".odt" => CLSIDRegister.MicrosoftWord,
                    ".xls" or ".xlsx" or ".xlsm" or ".xlsb" or ".ods" => CLSIDRegister.MicrosoftExcel,
                    ".ppt" or ".pptx" or ".odp" => CLSIDRegister.MicrosoftPowerPoint,
                    ".vsd" or ".vsdx" => CLSIDRegister.MicrosoftVisio,
                    _ => null,
                };

                if (fallbackHandler == null)
                    return false;

                if (!string.IsNullOrWhiteSpace(CLSIDRegister.GetName(fallbackHandler)))
                {
                    // Admin requested
                    ShellExRegister.SetPreviewHandlerGUID(fileExtension, new Guid(fallbackHandler));
                    return true;
                }
            }
#endif
        }

        return false;
    }

    public void Prepare(string path, ContextObject context)
    {
        context.SetPreferredSizeFit(new Size { Width = 1200, Height = 800 }, 0.8d);

        if (SettingHelper.Get("UseFastOfficePreview", true, "QuickLook.Plugin.OfficeViewer")
            && OfficePreviewReader.GetKind(path) != FastOfficeKind.None)
        {
            ShowFastPreview(path, context);
        }
    }

    public void View(string path, ContextObject context)
    {
        // The native visual preview only reads the Open XML package as data. It never loads
        // macros, ActiveX or embedded OLE objects, so Protected View's Office automation
        // restriction does not apply. Checking this first also lets read-only and downloaded
        // documents preview without trying to modify their Zone.Identifier stream.
        if (SettingHelper.Get("UseFastOfficePreview", true, "QuickLook.Plugin.OfficeViewer")
            && OfficePreviewReader.GetKind(path) != FastOfficeKind.None)
        {
            if (_fastPanel == null || _preparedFastPath != path)
                ShowFastPreview(path, context);
            context.IsBusy = false;
            return;
        }

        // MS Office interface does not allow loading of protected view (It's also possible that I haven't found a way)
        // Therefore, we need to predict in advance and then let users choose whether to lift the protection
        if (ZoneIdentifierManager.IsZoneBlocked(path))
        {
            context.Title = $"[PROTECTED VIEW] {Path.GetFileName(path)}";
            var alwaysUnblockProtectedView = SettingHelper.Get("AlwaysUnblockProtectedView", false, "QuickLook.Plugin.OfficeViewer");

            if (alwaysUnblockProtectedView)
            {
                _ = ZoneIdentifierManager.UnblockZone(path);
            }
            else
            {
                MessageBoxResult result = MessageBox.Show(
                    """
                    Be careful - files from the Internet can contain viruses.
                    The Office interface prevents loading in Protected View.

                    Would you like OfficeViewer-Native to unblock the ZoneIdentifier of Internet?
                    """,
                    "PROTECTED VIEW",
                    MessageBoxButton.YesNo,
                    MessageBoxImage.Question
                );

                if (result == MessageBoxResult.Yes)
                {
                    _ = ZoneIdentifierManager.UnblockZone(path);
                }
                else
                {
                    context.ViewerContent = new Label()
                    {
                        Content = "The Office interface prevents loading in Protected View.",
                        VerticalAlignment = VerticalAlignment.Center,
                        HorizontalAlignment = HorizontalAlignment.Center,
                    };
                    context.Title = $"[PROTECTED VIEW] {Path.GetFileName(path)}";
                    context.IsBusy = false;
                    return;
                }
            }
        }

        ShowFullPreview(path, context);
    }

    private void ShowFastPreview(string path, ContextObject context)
    {
        _panel?.Dispose();
        _panel = null;

        _fastPanel?.Dispose();
        var content = OfficePreviewReader.Read(path, CancellationToken.None);
        _fastPanel = new FastOfficePreviewPanel(content);
        _fastPanel.FullPreviewRequested += (_, _) => ShowFullPreview(path, context);
        _preparedFastPath = path;

        context.ViewerContent = _fastPanel;
        context.Title = Path.GetFileName(path);
        context.IsBusy = false;
    }

    private void ShowFullPreview(string path, ContextObject context)
    {
        _fastPanel?.Dispose();
        _fastPanel = null;
        _preparedFastPath = null;

        try
        {
            _panel = new PreviewPanel();
            context.IsBusy = true;
            context.ViewerContent = _panel;
            context.Title = Path.GetFileName(path);
            _panel.PreviewFile(path, context);
        }
        catch (Exception e)
        {
            context.ViewerContent = new Label()
            {
                Content = e.ToString(),
                VerticalAlignment = VerticalAlignment.Center,
                HorizontalAlignment = HorizontalAlignment.Center,
            };
            context.IsBusy = false;
        }
    }

    public void Cleanup()
    {
        _fastPanel?.Dispose();
        _fastPanel = null;
        _preparedFastPath = null;

        _panel?.Dispose();
        _panel = null;
    }
}
