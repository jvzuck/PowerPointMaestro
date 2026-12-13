namespace Loupedeck.PowerPointBuilderPlugin
{
    using System;
    using System.Collections.Generic;
    using System.Linq;

    // New Shape: Basic / Arrows / Lines -> shape -> theme color -> created and selected.
    public class NewShapeMenu : Menu, IStepMenu
    {
        private String _category;
        private ShapeDef _shape;
        private Int32[] _themeRgb;

        public Boolean CanStepBack => this._category != null;

        public override void Open()
        {
            this._category = null;
            this._shape = null;
            if (!this.PowerPoint.TryGetThemeColors(out this._themeRgb))
            {
                this._themeRgb = null;
            }
        }

        public override IEnumerable<MenuItem> Items()
        {
            if (this._category == null)
            {
                return ShapeCatalog.Categories.Select(c => new MenuItem("k:" + c.Key, c.Name, _ => Icons.Read(c.Icon)));
            }

            if (this._shape == null)
            {
                return ShapeCatalog.InCategory(this._category).Select(s => new MenuItem("s:" + s.Key, s.Name, _ => Icons.Read(s.Icon)));
            }

            return ShapeCatalog.Colors
                .Where(c => !(this._shape.IsLine && c.ThemeIndex == 0)) // no "No Fill" for lines
                .Select(c => new MenuItem("c:" + c.Key, c.Name, size => Icons.Swatch(c, this._themeRgb, "No Fill", size)));
        }

        public override void Pick(String id)
        {
            var key = id.Substring(2);
            switch (id[0])
            {
                case 'k':
                    this._category = key;
                    this.Host.Refresh();
                    break;
                case 's':
                    this._shape = ShapeCatalog.FindShape(key);
                    this.Host.Refresh();
                    break;
                case 'c':
                    var color = ShapeCatalog.FindColor(key);
                    var shape = this._shape;
                    this.Run(p => p.AddShape(shape, color), finish: true);
                    break;
            }
        }

        public override Boolean Back()
        {
            if (this._shape != null)
            {
                this._shape = null;
                return true;
            }

            if (this._category != null)
            {
                this._category = null;
                return true;
            }

            return false;
        }
    }

    // New Text: font samples ("Aa" in each font); the Size dial sets the size first (remembered).
    public class NewTextMenu : Menu
    {
        private const String SizeDial = "size";
        private static readonly BitmapColor ThemeFontColor = new BitmapColor(40, 70, 120);

        private Int32 _sizeIndex = TextCatalog.DefaultSizeIndex;
        private String _themeHeading;
        private String _themeBody;

        public override void Open()
        {
            if (!this.PowerPoint.TryGetThemeFontNames(out this._themeHeading, out this._themeBody))
            {
                this._themeHeading = null;
                this._themeBody = null;
            }
        }

        public override IEnumerable<MenuItem> Items()
        {
            foreach (var font in TextCatalog.Fonts)
            {
                var drawWith = font.Key switch
                {
                    "heading" => this._themeHeading,
                    "body" => this._themeBody,
                    _ => font.FaceName,
                };
                var label = font.Key switch
                {
                    "heading" => "Heading",
                    "body" => "Body",
                    _ => font.Name,
                };
                var background = font.IsTheme ? ThemeFontColor : Icons.ButtonGray;
                yield return new MenuItem("f:" + font.Key, label, size => drawWith == null
                    ? Icons.Label(label, size, background)
                    : Icons.FontSample(drawWith, label, size, background));
            }
        }

        public override void Pick(String id)
        {
            var font = TextCatalog.FindFont(id.Substring(2));
            var size = TextCatalog.Sizes[this._sizeIndex];
            this.Run(p => p.AddTextBox(font, size), finish: true);
        }

        public override IEnumerable<String> Dials() => new[] { SizeDial };

        public override void Turn(String dial, Int32 diff)
        {
            this._sizeIndex = Math.Clamp(this._sizeIndex + diff, 0, TextCatalog.Sizes.Count - 1);
            this.Host.DialValueChanged(dial);
        }

        public override String DialName(String dial) => "Size";

        public override String DialValue(String dial) => $"{TextCatalog.Sizes[this._sizeIndex]:0} pt";
    }

    // WordArt: PowerPoint's 20 gallery styles, numbered as in the gallery (left to right, top to
    // bottom). Applies to the selected text, or new "Your Text". Stays open to try styles.
    public class WordArtMenu : Menu
    {
        private const Int32 StyleCount = 20;

        public override IEnumerable<MenuItem> Items()
        {
            for (var i = 0; i < StyleCount; i++)
            {
                var number = (i + 1).ToString();
                yield return new MenuItem("w:" + i, "Style " + number, size => Icons.Label(number, size, Icons.ButtonGray));
            }
        }

        public override void Pick(String id)
        {
            var style = Int32.Parse(id.Substring(2));
            this.Run(p => p.ApplyWordArt(style), finish: false);
        }
    }

    // Insert Table: tap a cell for columns × rows, dials to go past 3, then Insert.
    //   [Back]   [1,1] [2,1] [3,1]
    //   [Insert] [1,2] [2,2] [3,2]
    //   [size]   [1,3] [2,3] [3,3]
    public class TableMenu : Menu
    {
        private const String ColumnsDial = "columns";
        private const String RowsDial = "rows";

        private Int32 _columns = 3;
        private Int32 _rows = 2;

        public override IEnumerable<MenuItem> Items()
        {
            for (var row = 1; row <= 3; row++)
            {
                if (row == 2)
                {
                    yield return new MenuItem("insert", "Insert", _ => Icons.Read("table_insert.png"));
                }
                else if (row == 3)
                {
                    yield return new MenuItem("size", "Size", size => Icons.Label($"{this._columns} × {this._rows}", size, Icons.ButtonGray));
                }

                for (var col = 1; col <= 3; col++)
                {
                    var c = col;
                    var r = row;
                    yield return new MenuItem($"cell:{c}:{r}", $"{c} × {r}", size => Icons.TableCell(c <= this._columns && r <= this._rows, size));
                }
            }
        }

        public override void Pick(String id)
        {
            if (id == "insert")
            {
                this.Run(p => p.InsertTable(this._rows, this._columns), finish: true);
                return;
            }

            if (id.StartsWith("cell:"))
            {
                var parts = id.Split(':');
                this._columns = Int32.Parse(parts[1]);
                this._rows = Int32.Parse(parts[2]);
                this.Host.RedrawButtons();
                this.Host.DialValueChanged(ColumnsDial);
                this.Host.DialValueChanged(RowsDial);
            }
        }

        public override IEnumerable<String> Dials() => new[] { ColumnsDial, RowsDial };

        public override void Turn(String dial, Int32 diff)
        {
            if (dial == ColumnsDial)
            {
                this._columns = Math.Clamp(this._columns + diff, 1, 20);
            }
            else
            {
                this._rows = Math.Clamp(this._rows + diff, 1, 30);
            }

            this.Host.DialValueChanged(dial);
            this.Host.RedrawButtons();
        }

        public override String DialName(String dial) => dial == ColumnsDial ? "Columns" : "Rows";

        public override String DialValue(String dial) => dial == ColumnsDial ? this._columns.ToString() : this._rows.ToString();
    }

    // New Slide: one button per layout in the deck's slide master; adds after the current slide.
    public class NewSlideMenu : Menu
    {
        private List<String> _layouts = new List<String>();

        public override void Open()
        {
            if (!this.PowerPoint.TryGetLayoutNames(out this._layouts))
            {
                this._layouts = new List<String>();
            }
        }

        public override IEnumerable<MenuItem> Items()
        {
            if (this._layouts.Count == 0)
            {
                yield return new MenuItem("none", "No deck open");
                yield break;
            }

            for (var i = 0; i < this._layouts.Count; i++)
            {
                yield return new MenuItem("l:" + (i + 1), this._layouts[i]);
            }
        }

        public override void Pick(String id)
        {
            if (id == "none")
            {
                this.Host.Done();
                return;
            }

            var layoutIndex = Int32.Parse(id.Substring(2));
            this.Run(p => p.NewSlide(layoutIndex), finish: true);
        }
    }

    // Transition: type, then direction/style for types that have them.
    public class TransitionMenu : Menu, IStepMenu
    {
        private TransitionDef _picked;

        public Boolean CanStepBack => this._picked != null;

        public override void Open() => this._picked = null;

        public override IEnumerable<MenuItem> Items() =>
            this._picked == null
                ? TransitionCatalog.Transitions.Select(t => new MenuItem("t:" + t.Key, t.Name))
                : this._picked.Variants.Select((v, i) => new MenuItem("v:" + i, v.Name));

        public override void Pick(String id)
        {
            if (id.StartsWith("t:"))
            {
                var transition = TransitionCatalog.Find(id.Substring(2));
                if (transition.Variants == null)
                {
                    this.Run(p => p.SetTransition(transition.Effect), finish: true);
                    return;
                }

                this._picked = transition;
                this.Host.Refresh();
                return;
            }

            var variant = this._picked.Variants[Int32.Parse(id.Substring(2))];
            this.Run(p => p.SetTransition(variant.Effect), finish: true);
        }

        public override Boolean Back()
        {
            if (this._picked == null)
            {
                return false;
            }

            this._picked = null;
            return true;
        }
    }

    // Slide Show: Beginning / Current / End.
    public class SlideShowMenu : Menu
    {
        public override IEnumerable<MenuItem> Items()
        {
            yield return new MenuItem("begin", "Beginning", _ => Icons.Read("slideshow_beginning.png"));
            yield return new MenuItem("current", "Current", _ => Icons.Read("slideshow_current.png"));
            yield return new MenuItem("end", "End", _ => Icons.Read("icon_end_show.png"));
        }

        public override void Pick(String id)
        {
            if (id == "end")
            {
                this.Run(p => p.EndShow(), finish: true);
                return;
            }

            this.Run(p => p.StartSlideShow(fromCurrent: id == "current"), finish: true);
        }
    }
}
