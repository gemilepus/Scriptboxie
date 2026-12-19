using System;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Shapes;

namespace Metro
{
    public class SnipOverlay : Window
    {
        private readonly TaskCompletionSource<Rect?> _tcs = new TaskCompletionSource<Rect?>();

        private readonly Rectangle _dimTop;
        private readonly Rectangle _dimBottom;
        private readonly Rectangle _dimLeft;
        private readonly Rectangle _dimRight;
        private readonly Rectangle _selectionBorder;
        private readonly Border _sizeBorder;
        private readonly TextBlock _sizeLabel;

        private Point _dragStart;
        private bool _dragging;
        private bool _finished;

        public SnipOverlay()
        {
            WindowStyle = WindowStyle.None;
            AllowsTransparency = true;
            ResizeMode = ResizeMode.NoResize;
            WindowStartupLocation = WindowStartupLocation.Manual;
            Topmost = true;
            ShowInTaskbar = false;
            Cursor = Cursors.Cross;
            Background = Brushes.Transparent;
            Title = "Snip";

            Left = SystemParameters.VirtualScreenLeft;
            Top = SystemParameters.VirtualScreenTop;
            Width = SystemParameters.VirtualScreenWidth;
            Height = SystemParameters.VirtualScreenHeight;

            Canvas canvas = new Canvas();

            Brush dimBrush = new SolidColorBrush(Color.FromArgb(0x66, 0, 0, 0));
            _dimTop = MakeDimBlock(dimBrush);
            _dimBottom = MakeDimBlock(dimBrush);
            _dimLeft = MakeDimBlock(dimBrush);
            _dimRight = MakeDimBlock(dimBrush);

            _selectionBorder = new Rectangle
            {
                Stroke = Brushes.White,
                StrokeThickness = 1.5,
                StrokeDashArray = new DoubleCollection(new double[] { 4, 2 }),
                Fill = Brushes.Transparent,
                IsHitTestVisible = false,
                Visibility = Visibility.Collapsed
            };

            _sizeLabel = new TextBlock
            {
                Foreground = Brushes.White,
                FontSize = 12,
                IsHitTestVisible = false
            };
            _sizeBorder = new Border
            {
                Background = new SolidColorBrush(Color.FromArgb(0x99, 0, 0, 0)),
                CornerRadius = new CornerRadius(3),
                Padding = new Thickness(5, 2, 5, 2),
                Child = _sizeLabel,
                IsHitTestVisible = false,
                Visibility = Visibility.Collapsed
            };

            canvas.Children.Add(_dimTop);
            canvas.Children.Add(_dimBottom);
            canvas.Children.Add(_dimLeft);
            canvas.Children.Add(_dimRight);
            canvas.Children.Add(_selectionBorder);
            canvas.Children.Add(_sizeBorder);
            Content = canvas;

            _dimTop.Width = SystemParameters.VirtualScreenWidth;
            _dimTop.Height = SystemParameters.VirtualScreenHeight;

            MouseLeftButtonDown += SnipOverlay_MouseLeftButtonDown;
            MouseMove += SnipOverlay_MouseMove;
            MouseLeftButtonUp += SnipOverlay_MouseLeftButtonUp;
            KeyDown += SnipOverlay_KeyDown;
            Closed += (s, e) => _tcs.TrySetResult(null); // safety net: closed without a result = cancel
        }

        private static Rectangle MakeDimBlock(Brush brush)
        {
            return new Rectangle { Fill = brush, IsHitTestVisible = false };
        }

        public async Task<Rect?> SelectAsync()
        {
            Show();
            Activate();
            Focus();
            return await _tcs.Task;
        }

        private void SnipOverlay_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            _dragStart = e.GetPosition(this);
            _dragging = true;
            CaptureMouse();
            Focus();
        }

        private void SnipOverlay_MouseMove(object sender, MouseEventArgs e)
        {
            if (!_dragging) return;
            UpdateSelection(_dragStart, e.GetPosition(this));
        }

        private void SnipOverlay_MouseLeftButtonUp(object sender, MouseButtonEventArgs e)
        {
            if (!_dragging) return;
            _dragging = false;
            ReleaseMouseCapture();

            Rect? sel = ToPhysicalScreenRect(_dragStart, e.GetPosition(this));
            Finish(sel);
        }

        private void SnipOverlay_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Escape) Finish(null);
        }

        private void Finish(Rect? result)
        {
            if (_finished) return;
            _finished = true;
            _tcs.TrySetResult(result);
            Close();
        }

        private void UpdateSelection(Point p1, Point p2)
        {
            double left = Math.Min(p1.X, p2.X);
            double top = Math.Min(p1.Y, p2.Y);
            double w = Math.Abs(p1.X - p2.X);
            double h = Math.Abs(p1.Y - p2.Y);
            if (w < 1 || h < 1) return;

            double winW = ActualWidth;
            double winH = ActualHeight;

            Canvas.SetLeft(_dimTop, 0); Canvas.SetTop(_dimTop, 0);
            _dimTop.Width = winW; _dimTop.Height = top;

            Canvas.SetLeft(_dimBottom, 0); Canvas.SetTop(_dimBottom, top + h);
            _dimBottom.Width = winW; _dimBottom.Height = Math.Max(0, winH - top - h);

            Canvas.SetLeft(_dimLeft, 0); Canvas.SetTop(_dimLeft, top);
            _dimLeft.Width = left; _dimLeft.Height = h;

            Canvas.SetLeft(_dimRight, left + w); Canvas.SetTop(_dimRight, top);
            _dimRight.Width = Math.Max(0, winW - left - w); _dimRight.Height = h;

            Canvas.SetLeft(_selectionBorder, left);
            Canvas.SetTop(_selectionBorder, top);
            _selectionBorder.Width = w;
            _selectionBorder.Height = h;
            _selectionBorder.Visibility = Visibility.Visible;

            DpiScale dpi = VisualTreeHelper.GetDpi(this);
            int physW = (int)Math.Round(w * dpi.DpiScaleX);
            int physH = (int)Math.Round(h * dpi.DpiScaleY);
            _sizeLabel.Text = physW + " \u00d7 " + physH;
            _sizeBorder.Visibility = Visibility.Visible;

            double labelW = _sizeBorder.ActualWidth > 0 ? _sizeBorder.ActualWidth : 70;
            double labelH = _sizeBorder.ActualHeight > 0 ? _sizeBorder.ActualHeight : 22;
            double lx = left + w + 8;
            double ly = top + h + 8;
            if (lx + labelW > winW) lx = Math.Max(0, left - labelW - 8);
            if (ly + labelH > winH) ly = Math.Max(0, top - labelH - 8);
            Canvas.SetLeft(_sizeBorder, lx);
            Canvas.SetTop(_sizeBorder, ly);
        }

        private Rect? ToPhysicalScreenRect(Point p1, Point p2)
        {
            double left = Math.Min(p1.X, p2.X);
            double top = Math.Min(p1.Y, p2.Y);
            double w = Math.Abs(p1.X - p2.X);
            double h = Math.Abs(p1.Y - p2.Y);
            if (w < 4 || h < 4) return null;

            DpiScale dpi = VisualTreeHelper.GetDpi(this);
            double vsLeft = SystemParameters.VirtualScreenLeft;
            double vsTop = SystemParameters.VirtualScreenTop;

            int px = (int)Math.Round((vsLeft + left) * dpi.DpiScaleX);
            int py = (int)Math.Round((vsTop + top) * dpi.DpiScaleY);
            int pw = (int)Math.Round(w * dpi.DpiScaleX);
            int ph = (int)Math.Round(h * dpi.DpiScaleY);
            return new Rect(px, py, pw, ph);
        }
    }
}