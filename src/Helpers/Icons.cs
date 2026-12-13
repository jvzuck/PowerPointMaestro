namespace Loupedeck.PowerPointBuilderPlugin
{
    using System;

    // Shared button images.
    internal static class Icons
    {
        public static readonly BitmapColor ButtonGray = new BitmapColor(45, 45, 45);

        // A theme-color swatch. themeRgb: 0xRRGGBB by theme index read from the deck, or null
        // for Office's default colors. ThemeIndex 0 draws a "none" button with noneLabel.
        public static BitmapImage Swatch(ColorDef color, Int32[] themeRgb, String noneLabel, PluginImageSize imageSize)
        {
            using (var builder = new BitmapBuilder(imageSize))
            {
                if (color.ThemeIndex == 0)
                {
                    builder.Clear(BitmapColor.Black);
                    builder.DrawText(noneLabel, BitmapColor.White);
                    return builder.ToImage();
                }

                var rgb = themeRgb != null ? themeRgb[color.ThemeIndex] : color.FallbackRgb;
                var r = (rgb >> 16) & 0xFF;
                var g = (rgb >> 8) & 0xFF;
                var b = rgb & 0xFF;
                builder.Clear(new BitmapColor(r, g, b));

                // Dark text on light swatches, light text on dark ones.
                var luminance = (0.299 * r) + (0.587 * g) + (0.114 * b);
                builder.DrawText(color.Name, luminance > 150 ? BitmapColor.Black : BitmapColor.White);
                return builder.ToImage();
            }
        }

        public static readonly BitmapColor Accent = new BitmapColor(90, 160, 255);

        // An empty black button (spacer in grid layouts).
        public static BitmapImage Blank(PluginImageSize imageSize)
        {
            using (var builder = new BitmapBuilder(imageSize))
            {
                builder.Clear(BitmapColor.Black);
                return builder.ToImage();
            }
        }

        // Rotate Point button: a box outline with a dot at the anchor position (accent when chosen).
        public static BitmapImage AnchorPoint(Single anchorX, Single anchorY, Boolean selected, PluginImageSize imageSize)
        {
            using (var builder = new BitmapBuilder(imageSize))
            {
                builder.Clear(BitmapColor.Black);
                var w = builder.Width;
                var h = builder.Height;
                var inset = w / 4;
                var boxW = w - (2 * inset);
                var boxH = h - (2 * inset);
                var gray = new BitmapColor(110, 110, 110);
                builder.DrawRectangle(inset, inset, boxW, boxH, gray);

                var x = inset + (Int32)(anchorX * boxW);
                var y = inset + (Int32)(anchorY * boxH);
                builder.FillCircle(x, y, Math.Max(3, w / 10), selected ? Accent : BitmapColor.White);
                return builder.ToImage();
            }
        }

        // Insert Table grid cell: filled when it's inside the chosen size.
        public static BitmapImage TableCell(Boolean included, PluginImageSize imageSize)
        {
            using (var builder = new BitmapBuilder(imageSize))
            {
                builder.Clear(BitmapColor.Black);
                var w = builder.Width;
                var h = builder.Height;
                var pad = w / 10;
                if (included)
                {
                    builder.FillRectangle(pad, pad, w - (2 * pad), h - (2 * pad), Accent);
                }
                else
                {
                    builder.DrawRectangle(pad, pad, w - (2 * pad), h - (2 * pad), new BitmapColor(90, 90, 90));
                }

                return builder.ToImage();
            }
        }

        // An icon with a red line through it, for features not available on this computer.
        public static BitmapImage Unavailable(String fileName, PluginImageSize imageSize)
        {
            using (var builder = new BitmapBuilder(imageSize))
            {
                builder.Clear(BitmapColor.Black);
                builder.SetBackgroundImage(Read(fileName));
                var w = builder.Width;
                var h = builder.Height;
                var red = new BitmapColor(230, 50, 50);
                builder.DrawLine(w / 8, h / 8, w - (w / 8), h - (h / 8), red, Math.Max(3, w / 14));
                return builder.ToImage();
            }
        }

        // An icon from the Icons folder (embedded in the plugin).
        public static BitmapImage Read(String fileName) => PluginResources.ReadImage(fileName);

        // A dark-red button with a short problem message, e.g. "No slideshow running".
        public static BitmapImage Message(String text, PluginImageSize imageSize)
        {
            using (var builder = new BitmapBuilder(imageSize))
            {
                builder.Clear(new BitmapColor(120, 30, 30));
                builder.DrawText(text ?? "Error", BitmapColor.White);
                return builder.ToImage();
            }
        }

        // A font sample: a big "Aa" drawn in the font itself, with a short label underneath.
        // The SDK draws text with SkiaSharp, which finds fonts by name among those installed
        // on this computer (Windows or Mac). A font that isn't installed falls back to the default.
        public static BitmapImage FontSample(String fontName, String label, PluginImageSize imageSize, BitmapColor background)
        {
            using (var builder = new BitmapBuilder(imageSize))
            {
                builder.Clear(background);
                var w = builder.Width;
                var h = builder.Height;

                builder.DrawText("Aa", x: 0, y: 0, width: w, height: (Int32)(h * 0.72), color: BitmapColor.White,
                    fontSize: (Int32)(h * 0.42), fontName: fontName);

                builder.DrawText(label, x: 0, y: (Int32)(h * 0.68), width: w, height: (Int32)(h * 0.30),
                    color: new BitmapColor(200, 200, 200), fontSize: (Int32)(h * 0.15));

                return builder.ToImage();
            }
        }

        // A plain button with a text label.
        public static BitmapImage Label(String text, PluginImageSize imageSize, BitmapColor background)
        {
            using (var builder = new BitmapBuilder(imageSize))
            {
                builder.Clear(background);
                builder.DrawText(text, BitmapColor.White);
                return builder.ToImage();
            }
        }
    }
}
