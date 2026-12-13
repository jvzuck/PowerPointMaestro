namespace Loupedeck.PowerPointBuilderPlugin
{
    using System;
    using System.Collections.Generic;
    using System.Linq;

    // Align: 8 align/distribute buttons plus a toggle for "relative to slide".
    // One selected shape always aligns to the slide. Stays open so you can align several ways.
    public class AlignMenu : Menu
    {
        private Boolean _toSlide;

        public override IEnumerable<MenuItem> Items()
        {
            foreach (var a in ArrangeCatalog.Aligns)
            {
                yield return new MenuItem("a:" + a.Key, a.Name, _ => Icons.Read(a.Icon));
            }

            yield return new MenuItem("to", this._toSlide ? "To Slide" : "To Selection",
                _ => Icons.Read(this._toSlide ? "align_to_slide.png" : "align_to_selection.png"));
        }

        public override void Pick(String id)
        {
            if (id == "to")
            {
                this._toSlide = !this._toSlide;
                this.Host.Refresh();
                return;
            }

            var align = ArrangeCatalog.FindAlign(id.Substring(2));
            this.Run(p => p.Align(align, this._toSlide), finish: false);
        }
    }

    // Merge Shapes: the shape you selected first is the primary one (its formatting wins).
    public class MergeMenu : Menu
    {
        public override IEnumerable<MenuItem> Items() =>
            ArrangeCatalog.Merges.Select(m => new MenuItem("m:" + m.Key, m.Name, _ => Icons.Read(m.Icon)));

        public override void Pick(String id)
        {
            var merge = ArrangeCatalog.FindMerge(id.Substring(2));
            this.Run(p => p.Merge(merge), finish: true);
        }
    }

    // Picture Shape: crop the selected picture to a shape, centered, as large as possible, unstretched.
    public class PictureShapeMenu : Menu
    {
        public override IEnumerable<MenuItem> Items() =>
            PictureShapeCatalog.Shapes.Select(s => new MenuItem("p:" + s.Key, s.Name, _ => Icons.Read(s.Icon)));

        public override void Pick(String id)
        {
            var shape = PictureShapeCatalog.Find(id.Substring(2));
            this.Run(p => p.ShapePicture(shape), finish: true);
        }
    }

    // Shared by Fill and Line: theme-color swatches read from the deck when the menu opens.
    public abstract class SwatchMenu : Menu
    {
        private Int32[] _themeRgb;

        protected abstract String NoneLabel { get; }

        public override void Open()
        {
            if (!this.PowerPoint.TryGetThemeColors(out this._themeRgb))
            {
                this._themeRgb = null;
            }
        }

        public override IEnumerable<MenuItem> Items() =>
            ShapeCatalog.Colors.Select(c => new MenuItem("c:" + c.Key, c.Name, size => Icons.Swatch(c, this._themeRgb, this.NoneLabel, size)));
    }

    // Fill: turn the Transparency dial first if you like; picking the color applies it and finishes.
    public class FillMenu : SwatchMenu
    {
        private const String TransparencyDial = "transparency";

        protected override String NoneLabel => "No Fill";

        public override void Pick(String id)
        {
            var color = ShapeCatalog.FindColor(id.Substring(2));
            this.Run(p => p.SetFill(color), finish: true);
        }

        public override IEnumerable<String> Dials() => new[] { TransparencyDial };

        public override void Turn(String dial, Int32 diff)
        {
            if (dial != TransparencyDial)
            {
                return;
            }

            var current = this.PowerPoint.GetFillTransparency() ?? 0f;
            var next = Math.Clamp((MathF.Round(current * 20f) + diff) / 20f, 0f, 1f); // 5% steps
            this.Run(p => p.SetFillTransparency(next), finish: false);
            this.Host.DialValueChanged(dial);
        }

        public override String DialName(String dial) => "Transparency";

        public override String DialValue(String dial)
        {
            var t = this.PowerPoint.GetFillTransparency();
            return t.HasValue ? $"{t.Value * 100:0}%" : "—";
        }
    }

    // Line: turn the Weight and Dash dials first; picking the color applies it and finishes.
    public class LineMenu : SwatchMenu
    {
        private const String WeightDial = "weight";
        private const String DashDial = "dash";
        private Int32 _dashIndex;

        protected override String NoneLabel => "No Line";

        public override void Pick(String id)
        {
            var color = ShapeCatalog.FindColor(id.Substring(2));
            this.Run(p => p.SetLineColor(color), finish: true);
        }

        public override IEnumerable<String> Dials() => new[] { WeightDial, DashDial };

        public override void Turn(String dial, Int32 diff)
        {
            if (dial == WeightDial)
            {
                var weights = ArrangeCatalog.LineWeights;
                var index = NearestIndex(weights, this.PowerPoint.GetLineWeight() ?? 1f);
                var next = weights[Math.Clamp(index + diff, 0, weights.Count - 1)];
                this.Run(p => p.SetLineWeight(next), finish: false);
            }
            else if (dial == DashDial)
            {
                this._dashIndex = Math.Clamp(this._dashIndex + diff, 0, ArrangeCatalog.Dashes.Count - 1);
                var dash = ArrangeCatalog.Dashes[this._dashIndex];
                this.Run(p => p.SetLineDash(dash.Style), finish: false);
            }

            this.Host.DialValueChanged(dial);
        }

        public override String DialName(String dial) => dial == WeightDial ? "Weight" : "Dash";

        public override String DialValue(String dial)
        {
            if (dial == DashDial)
            {
                return ArrangeCatalog.Dashes[this._dashIndex].Name;
            }

            var w = this.PowerPoint.GetLineWeight();
            return w.HasValue ? $"{w.Value:0.##} pt" : "—";
        }

        private static Int32 NearestIndex(IReadOnlyList<Single> values, Single target)
        {
            var best = 0;
            for (var i = 1; i < values.Count; i++)
            {
                if (Math.Abs(values[i] - target) < Math.Abs(values[best] - target))
                {
                    best = i;
                }
            }

            return best;
        }
    }

    // Animation: Entrance / Emphasis / Exit / Motion Path -> effect -> (direction for Fly and Wipe).
    // The Start dial (On Click / With Previous / After Previous) is remembered.
    public class AnimationMenu : Menu, IStepMenu
    {
        private const String StartDial = "start";

        private String _category;
        private AnimationDef _effect;
        private Int32 _triggerIndex;

        public Boolean CanStepBack => this._category != null;

        public override void Open()
        {
            this._category = null;
            this._effect = null;
        }

        public override IEnumerable<MenuItem> Items()
        {
            if (this._category == null)
            {
                return AnimationCatalog.Categories.Select(c => new MenuItem("k:" + c.Key, c.Name, _ => Icons.Read(c.Icon)));
            }

            if (this._effect == null)
            {
                return AnimationCatalog.Effects.Where(e => e.Category == this._category).Select(e => new MenuItem("e:" + e.Key, e.Name));
            }

            return AnimationCatalog.Directions.Select(d => new MenuItem("d:" + d.Key, d.Name, _ => Icons.Read(d.Icon)));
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

                case 'e':
                    var effect = AnimationCatalog.FindEffect(key);
                    if (effect.HasDirection)
                    {
                        this._effect = effect;
                        this.Host.Refresh();
                    }
                    else
                    {
                        this.Apply(effect, 0);
                    }

                    break;

                case 'd':
                    this.Apply(this._effect, AnimationCatalog.FindDirection(key).Value);
                    break;
            }
        }

        public override Boolean Back()
        {
            if (this._effect != null)
            {
                this._effect = null;
                return true;
            }

            if (this._category != null)
            {
                this._category = null;
                return true;
            }

            return false;
        }

        private void Apply(AnimationDef effect, Int32 direction)
        {
            var trigger = AnimationCatalog.Triggers[this._triggerIndex].Value;
            this.Run(p => p.AddAnimation(effect, direction, trigger), finish: true);
        }

        public override IEnumerable<String> Dials() => new[] { StartDial };

        public override void Turn(String dial, Int32 diff)
        {
            this._triggerIndex = Math.Clamp(this._triggerIndex + diff, 0, AnimationCatalog.Triggers.Count - 1);
            this.Host.DialValueChanged(dial);
        }

        public override String DialName(String dial) => "Start";

        public override String DialValue(String dial) => AnimationCatalog.Triggers[this._triggerIndex].Name;
    }

    // Rotate Point: the point the Rotate dial turns around, as a 3×3 grid beside the Back button:
    //   [Back] [TL] [T] [TR]
    //   [    ] [L ] [C] [R ]
    //   [    ] [BL] [B] [BR]
    public class RotatePointMenu : Menu
    {
        private static readonly (String Key, String Name, Single X, Single Y)[] Points =
        {
            ("tl", "Top Left", 0f, 0f), ("t", "Top", 0.5f, 0f), ("tr", "Top Right", 1f, 0f),
            ("l", "Left", 0f, 0.5f), ("c", "Center", 0.5f, 0.5f), ("r", "Right", 1f, 0.5f),
            ("bl", "Bottom Left", 0f, 1f), ("b", "Bottom", 0.5f, 1f), ("br", "Bottom Right", 1f, 1f),
        };

        public override IEnumerable<MenuItem> Items()
        {
            for (var row = 0; row < 3; row++)
            {
                if (row > 0)
                {
                    yield return new MenuItem("blank" + row, " ", Icons.Blank); // left column spacer
                }

                for (var col = 0; col < 3; col++)
                {
                    var p = Points[(row * 3) + col];
                    var selected = p.Name == Transform.AnchorName;
                    yield return new MenuItem("p:" + p.Key, p.Name, size => Icons.AnchorPoint(p.X, p.Y, selected, size));
                }
            }
        }

        public override void Pick(String id)
        {
            foreach (var p in Points.Where(p => "p:" + p.Key == id))
            {
                Transform.AnchorX = p.X;
                Transform.AnchorY = p.Y;
                Transform.AnchorName = p.Name;
                this.Host.Done();
            }
        }
    }
}
