using System;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Animation;
using System.Windows.Threading;

namespace Metro
{
    public class Toast : Window
    {
        private const int GWL_EXSTYLE = -20;
        private const int WS_EX_TRANSPARENT = 0x00000020;
        private const int WS_EX_TOOLWINDOW = 0x00000080;
        private const int WS_EX_NOACTIVATE = 0x08000000;
        private const int SW_SHOWNOACTIVATE = 4;

        [DllImport("user32.dll")]
        private static extern int GetWindowLong(IntPtr hWnd, int nIndex);
        [DllImport("user32.dll")]
        private static extern int SetWindowLong(IntPtr hWnd, int nIndex, int dwNewLong);
        [DllImport("user32.dll")]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        private static Toast _current;
        private readonly TextBlock _text;
        private readonly DispatcherTimer _timer;
        private readonly DoubleAnimation _fade;
        private bool _closing;

        private readonly Border _border;

        private static Brush AccentBrush()
        {
            object b = Application.Current != null ? Application.Current.TryFindResource("MahApps.Brushes.AccentBase") : null;
            if (b is SolidColorBrush) return (SolidColorBrush)b;
            b = Application.Current != null ? Application.Current.TryFindResource("MahApps.Brushes.Highlight") : null;
            if (b is SolidColorBrush) return (SolidColorBrush)b;
            return new SolidColorBrush(Colors.Orange);
        }

        private static Brush GrayBrush()
        {
            return new SolidColorBrush(Color.FromRgb(0x80, 0x80, 0x80));
        }

        private Toast()
        {
            WindowStyle = WindowStyle.None;
            AllowsTransparency = true;
            Background = Brushes.Transparent;
            ShowInTaskbar = false;
            ShowActivated = false;
            Focusable = false;
            IsHitTestVisible = false;
            Topmost = true;
            SizeToContent = SizeToContent.WidthAndHeight;
            Left = -10000;
            Top = -10000;

            var border = _border = new Border
            {
                CornerRadius = new CornerRadius(8),
                Background = AccentBrush(),
                BorderBrush = new SolidColorBrush(Color.FromArgb(0x66, 0x00, 0x00, 0x00)),
                BorderThickness = new Thickness(1),
                Padding = new Thickness(16, 8, 16, 8),
                Child = _text = new TextBlock
                {
                    Foreground = Brushes.White,
                    FontWeight = FontWeights.Bold,
                    FontSize = 16,
                    TextAlignment = TextAlignment.Center,
                    VerticalAlignment = VerticalAlignment.Center,
                }
            };
            Content = border;

            _fade = new DoubleAnimation(1, 0, TimeSpan.FromMilliseconds(300));
            _fade.Completed += (s, e) =>
            {
                if (_closing)
                {
                    Hide();
                }
            };

            _timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(1500) };
            _timer.Tick += (s, e) =>
            {
                _timer.Stop();
                _closing = true;
                BeginAnimation(OpacityProperty, _fade);
            };
        }

        protected override void OnSourceInitialized(EventArgs e)
        {
            base.OnSourceInitialized(e);
            IntPtr hwnd = new WindowInteropHelper(this).Handle;
            int ex = GetWindowLong(hwnd, GWL_EXSTYLE);
            SetWindowLong(hwnd, GWL_EXSTYLE, ex | WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW | WS_EX_TRANSPARENT);
            ShowWindow(hwnd, SW_SHOWNOACTIVATE);
        }

        public static void Show(string text) => Show(text, true);

        public static void Show(string text, bool on)
        {
            if (_current == null) _current = new Toast();
            Toast t = _current;

            t._closing = false;
            t._timer.Stop();
            t.BeginAnimation(OpacityProperty, null);
            t.Opacity = 1;
            t._border.Background = on ? AccentBrush() : GrayBrush();
            t._text.Text = text;

            if (!t.IsVisible) t.Show();
            t.Reposition();
            t._timer.Start();
        }

        public static void Dismiss()
        {
            if (_current == null) return;
            Toast t = _current;
            t._timer.Stop();
            t._closing = false;
            t.BeginAnimation(OpacityProperty, null);
            t.Opacity = 0;
            t.Hide();
        }

        internal static void Warm()
        {
            Toast warm = new Toast();
            warm.Show();
            warm.Close();
        }

        private void Reposition()
        {
            const double margin = 12;
            Rect wa = SystemParameters.WorkArea;
            Left = wa.Right - ActualWidth - margin;
            Top = wa.Bottom - ActualHeight - margin;
        }
    }
}
