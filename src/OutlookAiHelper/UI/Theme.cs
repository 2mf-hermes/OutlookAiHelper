using System.Windows;
using System.Windows.Media;

namespace OutlookAiHelper.UI
{
    /// <summary>
    /// Morandi + Apple-inspired tokens. Quiet, professional, no AI-cliché neon.
    /// Window chrome is native Windows; everything inside uses this system.
    /// </summary>
    public static class Theme
    {
        // Morandi neutrals
        public static readonly Color Canvas = Color.FromRgb(0xEC, 0xEA, 0xE6);
        public static readonly Color CanvasTop = Color.FromRgb(0xF3, 0xF1, 0xED);
        public static readonly Color Surface = Color.FromRgb(0xF9, 0xF7, 0xF4);
        public static Color Card = Colors.White;
        public static readonly Color Label = Color.FromRgb(0x3F, 0x3B, 0x38);
        public static readonly Color SecondaryLabel = Color.FromRgb(0x6F, 0x69, 0x63);
        public static readonly Color TertiaryLabel = Color.FromRgb(0x9A, 0x93, 0x8B);
        public static readonly Color Separator = Color.FromRgb(0xD9, 0xD4, 0xCD);
        public static readonly Color Fill = Color.FromRgb(0xE6, 0xE2, 0xDB);

        // Accents — Outlook-aligned blue + Morandi neutrals
        public static readonly Color Accent = Color.FromRgb(0x00, 0x78, 0xD4); // Microsoft Outlook / Fluent
        public static readonly Color AccentDeep = Color.FromRgb(0x03, 0x64, 0xB8);
        public static readonly Color AccentSoft = Color.FromRgb(0x8F, 0xA6, 0xB5); // blue-gray
        public static readonly Color Rose = Color.FromRgb(0xC4, 0xA5, 0x9B);
        public static readonly Color Gold = Color.FromRgb(0xC2, 0xA8, 0x78);

        public static readonly Color Danger = Color.FromRgb(0xB8, 0x6B, 0x62);
        public static Color Ink = Label;
        public static Color InkMuted = SecondaryLabel;
        // A binding keeps each template brush live when WPF seals its style.
        private static readonly SolidColorBrush[] ColorsByRole = {
            new SolidColorBrush(Ink), new SolidColorBrush(InkMuted), new SolidColorBrush(Card),
            new SolidColorBrush(Fill), new SolidColorBrush(Separator), new SolidColorBrush(Accent),
            new SolidColorBrush(Danger), new SolidColorBrush(Gold), new SolidColorBrush(Canvas),
            new SolidColorBrush(AccentDeep), new SolidColorBrush(Colors.White), new SolidColorBrush(Fill)
        };
        private static Brush Paint(int slot)
        {
            var brush = new SolidColorBrush();
            System.Windows.Data.BindingOperations.SetBinding(brush, SolidColorBrush.ColorProperty,
                new System.Windows.Data.Binding("Color") { Source = ColorsByRole[slot], Mode = System.Windows.Data.BindingMode.OneWay });
            return brush;
        }
        public static Brush ControlFill { get { return Paint(3); } }
        public static Brush Hairline { get { return Paint(4); } }
        public static Brush Backdrop { get { return Paint(8); } }
        public static Brush PrimaryFill { get { return Paint(9); } }
        public static Brush OnPrimary { get { return Paint(10); } }
        public static void SetMode(bool dark)
        {
            Card=SystemParameters.HighContrast?SystemColors.WindowColor:dark?Color.FromRgb(30,31,34):Colors.White;
            Ink=SystemParameters.HighContrast?SystemColors.WindowTextColor:dark?Color.FromRgb(243,244,247):Color.FromRgb(30,32,36);
            InkMuted=SystemParameters.HighContrast?Ink:dark?Color.FromRgb(189,194,204):Color.FromRgb(80,87,98);
            var hc = SystemParameters.HighContrast;
            ColorsByRole[0].Color = Ink;
            ColorsByRole[1].Color = InkMuted;
            ColorsByRole[2].Color = Card;
            ColorsByRole[3].Color = hc ? Card : dark ? Color.FromRgb(51,53,58) : Color.FromRgb(238,240,244);
            ColorsByRole[4].Color = hc ? Ink : dark ? Color.FromRgb(77,79,84) : Color.FromRgb(210,214,220);
            ColorsByRole[5].Color = hc ? Ink : dark ? Color.FromRgb(130,194,255) : Color.FromRgb(0,86,177);
            ColorsByRole[6].Color = hc ? Ink : dark ? Color.FromRgb(255,149,142) : Color.FromRgb(175,38,32);
            ColorsByRole[7].Color = hc ? Ink : dark ? Color.FromRgb(255,205,117) : Color.FromRgb(130,78,0);
            ColorsByRole[8].Color = hc ? Card : dark ? Color.FromRgb(19,20,22) : Color.FromRgb(245,246,248);
            ColorsByRole[9].Color = hc ? SystemColors.HighlightColor : Color.FromRgb(0,95,192);
            ColorsByRole[10].Color = hc ? SystemColors.HighlightTextColor : Colors.White;
            ColorsByRole[11].Color = hc ? Card : dark ? Color.FromRgb(36,63,92) : Color.FromRgb(222,237,255);
            var app = System.Windows.Application.Current;
            if (app != null)
            {
                app.Resources["MailField"] = ControlFill;
                app.Resources["MailPopup"] = SurfaceBrush;
                app.Resources["MailLine"] = Hairline;
                app.Resources["MailLabel"] = InkBrush;
                app.Resources["MailHover"] = RowSelectedBrush;
                app.Resources["MailCheck"] = PrimaryFill;
                app.Resources["MailCheckInk"] = OnPrimary;
            }
        }

        public static Brush InkBrush
        {
            get { return Paint(0); }
        }

        public static Brush MutedBrush
        {
            get { return Paint(1); }
        }

        public static Brush SecondaryBrush
        {
            get { return Paint(1); }
        }

        public static Brush AccentBrush
        {
            get { return Paint(5); }
        }

        public static Brush DangerBrush
        {
            get { return Paint(6); }
        }

        /// <summary>Long-waiting (but not yet overdue) follow-ups.</summary>
        public static Brush WarningBrush
        {
            get { return Paint(7); }
        }

        /// <summary>Soft rose wash marking a follow-up row that is past its due date.</summary>
        public static Brush OverdueRowBrush
        {
            get { return new SolidColorBrush(Color.FromArgb(0x1C, Danger.R, Danger.G, Danger.B)); }
        }

        /// <summary>Accent wash behind the sidebar's unfinished-count badge.</summary>
        public static Brush BadgeTintBrush
        {
            get { return new SolidColorBrush(Color.FromArgb(0x2E, Accent.R, Accent.G, Accent.B)); }
        }

        public static Brush SurfaceBrush
        {
            get { return Paint(2); }
        }

        /// <summary>Soft accent wash for the row the right-hand panel is showing.</summary>
        public static Brush RowSelectedBrush
        {
            get { return Paint(11); }
        }


        public static FontFamily UiFont
        {
            get
            {
                return new FontFamily(
                    "SF Pro Text, SF Pro Display, Segoe UI Variable Text, Segoe UI, Microsoft JhengHei UI, Microsoft YaHei UI");
            }
        }

        public static UIElement AmbientField()
        {
            var grid = new System.Windows.Controls.Grid();
            var wash = new LinearGradientBrush
            {
                StartPoint = new Point(0.5, 0),
                EndPoint = new Point(0.5, 1)
            };
            wash.GradientStops.Add(new GradientStop(CanvasTop, 0.0));
            wash.GradientStops.Add(new GradientStop(Canvas, 0.55));
            wash.GradientStops.Add(new GradientStop(Color.FromRgb(0xE8, 0xE5, 0xE0), 1.0));
            grid.Background = wash;
            return grid;
        }
    }
}
