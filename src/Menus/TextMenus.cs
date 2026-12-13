namespace Loupedeck.PowerPointBuilderPlugin
{
    using System;
    using System.Collections.Generic;
    using System.Linq;

    // Text: bold / italic / underline, alignment, bullets and text color, with dials for font size
    // and line spacing. Works on highlighted text, or all the text in the selected shapes.
    // Stays open so you can apply several; Text Color opens the theme colors and comes back.
    public class TextMenu : Menu, IStepMenu
    {
        private const String SizeDial = "size";
        private const String SpacingDial = "spacing";

        private Boolean _pickingColor;
        private Int32[] _themeRgb;

        public Boolean CanStepBack => this._pickingColor;

        public override void Open()
        {
            this._pickingColor = false;
            if (!this.PowerPoint.TryGetThemeColors(out this._themeRgb))
            {
                this._themeRgb = null;
            }
        }

        public override IEnumerable<MenuItem> Items()
        {
            if (this._pickingColor)
            {
                return ShapeCatalog.Colors
                    .Where(c => c.ThemeIndex != 0)
                    .Select(c => new MenuItem("c:" + c.Key, c.Name, size => Icons.Swatch(c, this._themeRgb, "", size)));
            }

            return new[]
            {
                new MenuItem("bold", "Bold", _ => Icons.Read("text_bold.png")),
                new MenuItem("italic", "Italic", _ => Icons.Read("text_italic.png")),
                new MenuItem("underline", "Underline", _ => Icons.Read("text_underline.png")),
                new MenuItem("color", "Text Color", _ => Icons.Read("text_color.png")),
                new MenuItem("left", "Align Left", _ => Icons.Read("text_align_left.png")),
                new MenuItem("center", "Center", _ => Icons.Read("text_align_center.png")),
                new MenuItem("right", "Align Right", _ => Icons.Read("text_align_right.png")),
                new MenuItem("bullets", "Bullets", _ => Icons.Read("text_bullets.png")),
            };
        }

        public override void Pick(String id)
        {
            if (id.StartsWith("c:"))
            {
                var color = ShapeCatalog.FindColor(id.Substring(2));
                this.Run(p => p.SetTextColor(color), finish: false);
                this._pickingColor = false;
                this.Host.Refresh();
                return;
            }

            Func<IPowerPoint, String> action = id switch
            {
                "bold" => p => p.ToggleBold(),
                "italic" => p => p.ToggleItalic(),
                "underline" => p => p.ToggleUnderline(),
                "left" => p => p.AlignTextLeft(),
                "center" => p => p.AlignTextCenter(),
                "right" => p => p.AlignTextRight(),
                "bullets" => p => p.ToggleBullets(),
                _ => null,
            };

            if (id == "color")
            {
                this._pickingColor = true;
                this.Host.Refresh();
            }
            else if (action != null)
            {
                this.Run(action, finish: false);
            }
        }

        public override Boolean Back()
        {
            if (!this._pickingColor)
            {
                return false;
            }

            this._pickingColor = false;
            return true;
        }

        public override IEnumerable<String> Dials() => new[] { SizeDial, SpacingDial };

        public override void Turn(String dial, Int32 diff)
        {
            if (dial == SizeDial)
            {
                this.PowerPoint.ChangeFontSize(diff);
            }
            else
            {
                this.PowerPoint.ChangeLineSpacing(diff);
            }

            this.Host.DialValueChanged(dial);
        }

        public override String DialName(String dial) => dial == SizeDial ? "Font Size" : "Line Spacing";

        public override String DialValue(String dial)
        {
            return dial == SizeDial ? this.PowerPoint.DescribeFontSize() : this.PowerPoint.DescribeLineSpacing();
        }

        public override BitmapImage DialImage(String dial) => Icons.Read(dial == SizeDial ? "dial_font_size.png" : "dial_line_spacing.png");
    }

    // Jump to Slide: one button per slide with its number and title. During a slideshow it jumps
    // there with PowerPoint staying in the background; while editing it goes to that slide.
    public class JumpMenu : Menu
    {
        private List<String> _titles = new List<String>();

        public override void Open()
        {
            if (!this.PowerPoint.TryGetSlideTitles(out this._titles))
            {
                this._titles = new List<String>();
            }
        }

        public override IEnumerable<MenuItem> Items()
        {
            if (this._titles.Count == 0)
            {
                yield return new MenuItem("none", "No deck open");
                yield break;
            }

            for (var i = 0; i < this._titles.Count; i++)
            {
                var label = $"{i + 1}\n{Shorten(this._titles[i], 24)}";
                yield return new MenuItem("s:" + (i + 1), label);
            }
        }

        public override void Pick(String id)
        {
            if (id == "none")
            {
                this.Host.Done();
                return;
            }

            var index = Int32.Parse(id.Substring(2));
            this.Run(p => p.JumpToSlide(index), finish: true);
        }

        private static String Shorten(String text, Int32 max) => text.Length <= max ? text : text.Substring(0, max - 1) + "…";
    }
}
