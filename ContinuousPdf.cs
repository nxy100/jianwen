using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;

internal sealed partial class EditorWindow
{
    private Canvas pages;
    private ScrollViewer scroll;
    private double[] offsets;
    private bool rendering;
    private readonly Dictionary<int, Border> visiblePages = new Dictionary<int, Border>();

    private int PageAt(double position)
    {
        int match = Array.BinarySearch(offsets, position);
        return Math.Max(0, match < 0 ? ~match - 1 : match);
    }

    private void LayoutPages(double scale)
    {
        bool initial = offsets == null;
        double center = scroll.VerticalOffset + scroll.ViewportHeight / 2 - pages.Margin.Top;
        int anchor = initial ? 0 : PageAt(center);
        double relative = initial ? 0 : (center - offsets[anchor]) / zoom;
        double horizontal = (scroll.HorizontalOffset + scroll.ViewportWidth / 2) * scale / zoom;
        scale = Math.Max(.1, Math.Min(4, scale));
        zoom = scale;
        pages.Children.Clear();
        visiblePages.Clear();
        offsets = new double[view.sizes.Length];
        double height = 0;
        for (int page = 0; page < offsets.Length; page++)
        {
            offsets[page] = height;
            height += view.sizes[page][1] * scale * 96 / 72 + 10;
        }
        pages.Width = view.sizes.Max(size => size[0]) * scale * 96 / 72;
        pages.Height = height - 10;
        scroll.ScrollToVerticalOffset(initial ? 0 : offsets[anchor] + relative * scale + pages.Margin.Top - scroll.ViewportHeight / 2);
        scroll.ScrollToHorizontalOffset(initial ? 0 : horizontal - scroll.ViewportWidth / 2);
        Find<TextBlock>("Zoom").Text = scale.ToString("P0");
        Find<Button>("Smaller").IsEnabled = scale > .25;
        Find<Button>("Larger").IsEnabled = scale < 4;
        RefreshPages();
    }

    private void RemovePage(int number)
    {
        Border panel;
        if (!visiblePages.TryGetValue(number, out panel)) return;
        pages.Children.Remove(panel);
        visiblePages.Remove(number);
    }

    private void RefreshEditedPage(int number, bool undo)
    {
        Find<Button>("UndoNote").IsEnabled = undo;
        RemovePage(number);
        RefreshPages();
    }

    private void RefreshPages()
    {
        double top = scroll.VerticalOffset - pages.Margin.Top;
        int first = Math.Max(0, PageAt(top) - 1);
        int last = Math.Min(offsets.Length - 1, PageAt(top + scroll.ViewportHeight) + 1);
        index = PageAt(top + scroll.ViewportHeight / 2);
        Find<TextBlock>("PageNumber").Text = (index + 1) + " / " + offsets.Length;
        foreach (int old in visiblePages.Keys.ToArray())
            if (old < first || old > last) RemovePage(old);
        for (int page = first; page <= last; page++)
        {
            if (visiblePages.ContainsKey(page)) continue;
            int number = page;
            var size = view.sizes[number];
            var panel = new Border { Width = size[0] * zoom * 96 / 72, Height = size[1] * zoom * 96 / 72,
                Background = Brushes.White };
            Canvas.SetLeft(panel, (pages.Width - panel.Width) / 2);
            Canvas.SetTop(panel, offsets[number]);
            if (number == 0 && slides && engine.Cover != null)
                panel.Background = new ImageBrush(engine.Cover) { Stretch = Stretch.Uniform };
            panel.MouseLeftButtonDown += (sender, args) => {
                if (reading || slides || !(panel.Child is Image)) return;
                var point = args.GetPosition(panel);
                TryOffice(() => AddText(number, point.X * size[0] / panel.ActualWidth, point.Y * size[1] / panel.ActualHeight));
            };
            pages.Children.Add(panel);
            visiblePages.Add(number, panel);
        }
        if (!rendering)
        {
            rendering = true;
            Window.Dispatcher.BeginInvoke(new Action(RenderPages));
        }
    }

    private async void RenderPages()
    {
        try
        {
            while (pdf)
            {
                var next = visiblePages.Where(pair => pair.Value.Child == null).OrderBy(pair => Math.Abs(pair.Key - index)).FirstOrDefault();
                if (next.Value == null) return;
                Engine reader = engine;
                double scale = zoom;
                try
                {
                    var bitmap = await Task.Run(() => {
                        var data = reader.Render(next.Key, scale);
                        if (data == null) return null;
                        using (var buffer = new MemoryStream(data))
                        {
                            var frame = BitmapFrame.Create(buffer, BitmapCreateOptions.None, BitmapCacheOption.OnLoad);
                            frame.Freeze();
                            return frame;
                        }
                    });
                    if (next.Value.Parent == pages)
                    {
                        next.Value.Background = Brushes.White;
                        next.Value.Child = new Image { Source = bitmap, Stretch = Stretch.Fill };
                    }
                }
                catch (Exception error)
                {
                    if (next.Value.Parent == pages) next.Value.Child = new TextBlock { Text = "页面加载失败：" + error.Message, Margin = new Thickness(20) };
                }
            }
        }
        finally { rendering = false; }
    }
}
