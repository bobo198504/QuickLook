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
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace QuickLook.Plugin.OfficeViewer;

internal sealed class FastOfficePreviewPanel : UserControl, IDisposable
{
    public FastOfficePreviewPanel(OfficePreviewContent content)
    {
        Focusable = false;

        var status = new TextBlock
        {
            Text = string.IsNullOrEmpty(content.Error) ? content.Summary : content.Error,
            FontSize = 12,
            VerticalAlignment = VerticalAlignment.Center,
            TextTrimming = TextTrimming.CharacterEllipsis,
            Margin = new Thickness(0, 0, 12, 0)
        };
        status.SetResourceReference(TextBlock.ForegroundProperty, "WindowTextForeground");

        var fullPreviewButton = new Button
        {
            Content = "Full Office preview",
            Padding = new Thickness(12, 5, 12, 5),
            Background = Brushes.Transparent,
            BorderThickness = new Thickness(1),
            Cursor = System.Windows.Input.Cursors.Hand
        };
        fullPreviewButton.SetResourceReference(Control.ForegroundProperty, "WindowTextForeground");
        fullPreviewButton.SetResourceReference(Control.BorderBrushProperty, "WindowTextForeground");
        fullPreviewButton.Click += OnFullPreviewClick;

        var header = new DockPanel
        {
            LastChildFill = true,
            Margin = new Thickness(16, 10, 16, 8)
        };
        DockPanel.SetDock(fullPreviewButton, Dock.Right);
        header.Children.Add(fullPreviewButton);
        header.Children.Add(status);

        var body = CreateBody(content);
        var root = new Grid();
        root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        root.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });
        Grid.SetRow(header, 0);
        Grid.SetRow(body, 1);
        root.Children.Add(header);
        root.Children.Add(body);
        Content = root;
    }

    public event EventHandler FullPreviewRequested;

    /// <summary>
    /// Initializes WPF control templates and JIT paths while QuickLook is idle, before the first preview.
    /// The panel is never attached to a presentation source, so prewarming cannot show a window.
    /// </summary>
    public static void Prewarm()
    {
        try
        {
            var samples = new[]
            {
                new OfficePreviewContent
                {
                    Kind = FastOfficeKind.Word,
                    Word = new WordPreviewDocument
                    {
                        Blocks =
                        {
                            new WordParagraphBlock
                            {
                                Inlines = { new WordTextInline { Text = "Prewarm" } }
                            }
                        }
                    }
                },
                new OfficePreviewContent
                {
                    Kind = FastOfficeKind.Excel,
                    Spreadsheet = new SpreadsheetPreviewDocument
                    {
                        RowCount = 1,
                        ColumnCount = 1,
                        ColumnWidths = [64],
                        RowHeights = [22],
                        Cells = { new SpreadsheetCell { Text = "Prewarm" } }
                    }
                },
                new OfficePreviewContent
                {
                    Kind = FastOfficeKind.PowerPoint,
                    Presentation = new PresentationPreviewDocument
                    {
                        Slides =
                        {
                            new SlidePreview
                            {
                                Shapes =
                                {
                                    new SlideShape
                                    {
                                        Width = 0.5,
                                        Height = 0.5,
                                        Paragraphs =
                                        {
                                            new SlideTextParagraph
                                            {
                                                Runs = { new SlideTextRun { Text = "Prewarm" } }
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
            };
            foreach (var sample in samples)
            {
                using var panel = new FastOfficePreviewPanel(sample);
                panel.Measure(new Size(900, 620));
                panel.Arrange(new Rect(0, 0, 900, 620));
                panel.UpdateLayout();
                // UpdateLayout warms measure/arrange, but custom OnRender paths only JIT when
                // WPF actually records a visual. Record a tiny off-screen frame while idle so
                // the first real spreadsheet/slide does not pay that one-time cost.
                var warmFrame = new RenderTargetBitmap(96, 96, 96, 96, PixelFormats.Pbgra32);
                warmFrame.Render(panel);
            }
        }
        catch
        {
            // Prewarming is opportunistic; the normal preview path remains the source of truth.
        }
    }

    public void Dispose()
    {
        FullPreviewRequested = null;
    }

    private static UIElement CreateBody(OfficePreviewContent content)
    {
        if (content.Word != null)
            return WordSnapshotRenderer.Create(content.Word);
        if (content.Spreadsheet != null)
            return CreateScrollablePaper(new SpreadsheetSurface(content.Spreadsheet));
        if (content.Presentation != null)
            return CreateScrollablePaper(new PresentationSurface(content.Presentation));
        if (content.Thumbnail is { Length: > 0 })
            return CreateThumbnailFallback(content);

        var message = new TextBlock
        {
            Text = string.IsNullOrEmpty(content.Error)
                ? "Visual preview is not available for this document."
                : content.Error,
            FontSize = 14,
            TextWrapping = TextWrapping.Wrap,
            HorizontalAlignment = HorizontalAlignment.Center,
            VerticalAlignment = VerticalAlignment.Center,
            Margin = new Thickness(36)
        };
        message.SetResourceReference(TextBlock.ForegroundProperty, "WindowTextForeground");
        return message;
    }

    private static UIElement CreateScrollablePaper(UIElement surface)
    {
        return new ScrollViewer
        {
            Content = surface,
            Background = Brushes.White,
            HorizontalScrollBarVisibility = ScrollBarVisibility.Auto,
            VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
            CanContentScroll = false,
            Focusable = false
        };
    }

    private static UIElement CreateThumbnailFallback(OfficePreviewContent content)
    {
        try
        {
            using var stream = new MemoryStream(content.Thumbnail, writable: false);
            var bitmap = new BitmapImage();
            bitmap.BeginInit();
            bitmap.CacheOption = BitmapCacheOption.OnLoad;
            bitmap.DecodePixelWidth = 960;
            bitmap.StreamSource = stream;
            bitmap.EndInit();
            bitmap.Freeze();
            return new Border
            {
                Background = Brushes.White,
                Padding = new Thickness(24),
                Child = new Image
                {
                    Source = bitmap,
                    Stretch = Stretch.Uniform,
                    HorizontalAlignment = HorizontalAlignment.Center,
                    VerticalAlignment = VerticalAlignment.Center
                }
            };
        }
        catch
        {
            return CreateScrollablePaper(new PresentationSurface(new PresentationPreviewDocument()));
        }
    }

    private void OnFullPreviewClick(object sender, RoutedEventArgs e)
    {
        FullPreviewRequested?.Invoke(this, EventArgs.Empty);
    }
}
