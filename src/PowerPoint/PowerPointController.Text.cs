namespace Loupedeck.PowerPointBuilderPlugin
{
    using System;
    using System.Collections.Generic;

    // Copy/paste formatting, stepping through objects, width/height, text formatting, and
    // slide titles for Jump to Slide.
    public sealed partial class WindowsPowerPoint : IPowerPoint
    {
        private const Int32 PpAlignLeft = 1;
        private const Int32 PpAlignCenter = 2;
        private const Int32 PpAlignRight = 3;

        // --- Copy / paste formatting (PowerPoint's Format Painter, without the cursor) ---------

        // Remembers the first selected shape's formatting (fill, line, effects, text style).
        public String CopyFormat() => RunOnSelection(range => range.Item(1).PickUp());

        // Applies the copied formatting to every selected shape.
        public String PasteFormat() => RunOnSelectionChecked(range =>
        {
            try
            {
                range.Apply();
                return null;
            }
            catch (Exception)
            {
                return "Copy a format first";
            }
        });

        // --- Name object -----------------------------------------------------------------------

        // Opens (or closes) PowerPoint's Selection Pane, which lists every object on the slide with
        // the selected one highlighted. Double-click a name there (or press F2) to rename it.
        // Uses PowerPoint's own command, so nothing Windows-specific is involved.
        public String ToggleSelectionPane() => RunRibbonCommand("SelectionPane");

        // --- Select next / previous object ----------------------------------------------------

        // Selects the next (delta > 0) or previous shape on the slide, in stacking order (back to front),
        // including ones hidden behind others. With nothing selected, starts at the first or last shape.
        public String SelectRelative(Int32 delta) => RunOnSlide((slide, _, _) =>
        {
            dynamic shapes = slide.Shapes;
            Int32 count = shapes.Count;
            if (count == 0)
            {
                return;
            }

            var current = 0;
            try
            {
                dynamic range = GetSelectedShapes(out _);
                if (range != null)
                {
                    current = range.Item(1).ZOrderPosition;
                }
            }
            catch (Exception)
            {
                current = 0;
            }

            Int32 target;
            if (current == 0)
            {
                target = delta > 0 ? 1 : count;
            }
            else
            {
                target = (((current - 1 + delta) % count) + count) % count + 1; // wraps around
            }

            shapes.Item(target).Select();
        });

        // Name of the first selected shape (e.g. "Rectangle 3"), or null.
        public String DescribeSelectedName()
        {
            try
            {
                dynamic range = GetSelectedShapes(out _);
                return range == null ? null : (String)range.Item(1).Name;
            }
            catch (Exception)
            {
                return null;
            }
        }

        // --- Width / height --------------------------------------------------------------------

        // Changes width (or height) only, around each shape's center, even when its aspect ratio
        // is locked (the lock is put back afterwards).
        public String ChangeSize(Single dWidth, Single dHeight) => RunOnSelection(range =>
        {
            Int32 count = range.Count;
            for (var i = 1; i <= count; i++)
            {
                dynamic shape = range.Item(i);
                Int32 locked = shape.LockAspectRatio;
                shape.LockAspectRatio = MsoFalse;

                if (dWidth != 0)
                {
                    Single w = shape.Width;
                    var newW = Math.Max(1f, w + dWidth);
                    shape.Left = (Single)shape.Left - ((newW - w) / 2);
                    shape.Width = newW;
                }

                if (dHeight != 0)
                {
                    Single h = shape.Height;
                    var newH = Math.Max(1f, h + dHeight);
                    shape.Top = (Single)shape.Top - ((newH - h) / 2);
                    shape.Height = newH;
                }

                shape.LockAspectRatio = locked;
            }
        });

        public Single? GetWidth() => ReadFirst(first => (Single)first.Width);

        public Single? GetHeight() => ReadFirst(first => (Single)first.Height);

        // --- Text formatting ---------------------------------------------------------------------

        // The text to format: the highlighted text if you've selected some, otherwise all the text
        // in each selected shape (or in the shape the cursor is in).
        private static List<dynamic> GetTextRanges(out String problem)
        {
            problem = null;
            var ranges = new List<dynamic>();
            dynamic app = GetRunningApp();
            if (app == null || app.Windows.Count == 0)
            {
                problem = "No deck open";
                return ranges;
            }

            dynamic selection = app.ActiveWindow.Selection;
            Int32 type = selection.Type;
            if (type == PpSelectionText)
            {
                dynamic selected = selection.TextRange;
                Int32 length = selected.Length;
                ranges.Add(length > 0 ? selected : selection.ShapeRange.Item(1).TextFrame.TextRange);
                return ranges;
            }

            if (type == PpSelectionShapes)
            {
                dynamic shapes = selection.ShapeRange;
                Int32 count = shapes.Count;
                for (var i = 1; i <= count; i++)
                {
                    dynamic shape = shapes.Item(i);
                    Int32 hasText = shape.HasTextFrame;
                    if (hasText == MsoTrue)
                    {
                        ranges.Add(shape.TextFrame.TextRange);
                    }
                }
            }

            if (ranges.Count == 0)
            {
                problem = "Select some text";
            }

            return ranges;
        }

        private static String RunOnText(Action<dynamic> action)
        {
            try
            {
                var ranges = GetTextRanges(out var problem);
                if (problem != null)
                {
                    return problem;
                }

                foreach (var range in ranges)
                {
                    action(range);
                }

                return null;
            }
            catch (Exception)
            {
                return "Can't format that";
            }
        }

        // Bold / italic / underline: on if any of it is off, otherwise off (like PowerPoint's buttons).
        public String ToggleBold() => ToggleFont(font => font.Bold, (font, value) => font.Bold = value);

        public String ToggleItalic() => ToggleFont(font => font.Italic, (font, value) => font.Italic = value);

        public String ToggleUnderline() => ToggleFont(font => font.Underline, (font, value) => font.Underline = value);

        private static String ToggleFont(Func<dynamic, dynamic> read, Action<dynamic, Int32> write)
        {
            try
            {
                var ranges = GetTextRanges(out var problem);
                if (problem != null)
                {
                    return problem;
                }

                var allOn = true;
                foreach (var range in ranges)
                {
                    Int32 state = read(range.Font);
                    allOn &= state == MsoTrue;
                }

                foreach (var range in ranges)
                {
                    write(range.Font, allOn ? MsoFalse : MsoTrue);
                }

                return null;
            }
            catch (Exception)
            {
                return "Can't format that";
            }
        }

        public String AlignTextLeft() => RunOnText(r => r.ParagraphFormat.Alignment = PpAlignLeft);

        public String AlignTextCenter() => RunOnText(r => r.ParagraphFormat.Alignment = PpAlignCenter);

        public String AlignTextRight() => RunOnText(r => r.ParagraphFormat.Alignment = PpAlignRight);

        public String ToggleBullets() => RunOnText(r =>
        {
            Int32 visible = r.ParagraphFormat.Bullet.Visible;
            r.ParagraphFormat.Bullet.Visible = visible == MsoTrue ? MsoFalse : MsoTrue;
        });

        public String SetTextColor(ColorDef color) => RunOnText(r => r.Font.Color.ObjectThemeColor = color.ThemeIndex);

        // Font size up/down by whole points (minimum 4 pt).
        public String ChangeFontSize(Int32 diff) => RunOnText(r =>
        {
            Single size = r.Font.Size;
            r.Font.Size = Math.Max(4f, MathF.Round(size) + diff);
        });

        // Line spacing in lines (1.0, 1.1, ...), in 0.1 steps between 0.5 and 3.
        public String ChangeLineSpacing(Int32 diff) => RunOnText(r =>
        {
            r.ParagraphFormat.LineRuleWithin = MsoTrue; // measure in lines, not points
            Single spacing = r.ParagraphFormat.SpaceWithin;
            r.ParagraphFormat.SpaceWithin = Math.Clamp(MathF.Round(spacing * 10f + diff) / 10f, 0.5f, 3f);
        });

        public String DescribeFontSize() => DescribeText(r =>
        {
            Single size = r.Font.Size;
            return size > 0 ? $"{size:0.#} pt" : "mixed";
        });

        public String DescribeLineSpacing() => DescribeText(r =>
        {
            Int32 rule = r.ParagraphFormat.LineRuleWithin;
            Single spacing = r.ParagraphFormat.SpaceWithin;
            return rule == MsoTrue ? $"{spacing:0.0#} lines" : $"{spacing:0} pt";
        });

        private static String DescribeText(Func<dynamic, String> describe)
        {
            try
            {
                var ranges = GetTextRanges(out var problem);
                return problem != null ? null : describe(ranges[0]);
            }
            catch (Exception)
            {
                return null;
            }
        }

        // --- Slide titles / jump ------------------------------------------------------------------

        // Each slide's title (or "Slide n" when it has none), in order.
        public Boolean TryGetSlideTitles(out List<String> titles)
        {
            titles = new List<String>();
            try
            {
                dynamic app = GetRunningApp();
                if (app == null)
                {
                    return false;
                }

                dynamic presentation = app.SlideShowWindows.Count > 0
                    ? app.SlideShowWindows.Item(1).Presentation
                    : app.ActivePresentation;
                dynamic slides = presentation.Slides;
                Int32 count = slides.Count;
                for (var i = 1; i <= count; i++)
                {
                    titles.Add(SlideTitle(slides.Item(i)) ?? $"Slide {i}");
                }

                return true;
            }
            catch (Exception)
            {
                return false;
            }
        }

        private static String SlideTitle(dynamic slide)
        {
            try
            {
                Int32 hasTitle = slide.Shapes.HasTitle;
                if (hasTitle != MsoTrue)
                {
                    return null;
                }

                String text = slide.Shapes.Title.TextFrame.TextRange.Text;
                text = text?.Replace('\r', ' ').Replace('\v', ' ').Trim();
                return String.IsNullOrEmpty(text) ? null : text;
            }
            catch (Exception)
            {
                return null;
            }
        }

        // Goes to slide number index: in the running slideshow if there is one (PowerPoint stays in
        // the background), otherwise in the editing window.
        public String JumpToSlide(Int32 index)
        {
            try
            {
                dynamic app = GetRunningApp();
                if (app == null)
                {
                    return "PowerPoint isn't running";
                }

                if (app.SlideShowWindows.Count > 0)
                {
                    app.SlideShowWindows.Item(1).View.GotoSlide(index);
                    return null;
                }

                if (app.Windows.Count == 0)
                {
                    return "No deck open";
                }

                app.ActiveWindow.View.GotoSlide(index);
                return null;
            }
            catch (Exception)
            {
                return "Couldn't go there";
            }
        }
    }
}
