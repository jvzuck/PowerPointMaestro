namespace Loupedeck.PowerPointBuilderPlugin
{
    using System;

    // What the user is doing right now, for the PowerPoint Smart folder.
    public enum EditContext
    {
        NoDeck,     // PowerPoint not running or no deck open
        Slide,      // editing, nothing selected
        Shape,      // one shape selected
        Text,       // one shape with text, or the cursor in text
        Picture,    // one picture selected
        Group,      // one group selected
        Multiple,   // two or more shapes selected
        Show,       // a slideshow is running
    }

    public sealed partial class WindowsPowerPoint : IPowerPoint
    {
        private const Int32 MsoPicture = 13;
        private const Int32 MsoLinkedPicture = 11;
        private const Int32 MsoPlaceholder = 14;

        // One quick look at PowerPoint: the context plus the selection count and whether it's a group.
        public EditContext GetContext(out Int32 count, out Boolean isGroup)
        {
            count = 0;
            isGroup = false;
            try
            {
                dynamic app = GetRunningApp();
                if (app == null || app.Windows.Count == 0)
                {
                    return app != null && app.SlideShowWindows.Count > 0 ? EditContext.Show : EditContext.NoDeck;
                }

                if (app.SlideShowWindows.Count > 0)
                {
                    return EditContext.Show;
                }

                dynamic selection = app.ActiveWindow.Selection;
                Int32 type = selection.Type;
                if (type != PpSelectionShapes && type != PpSelectionText)
                {
                    return EditContext.Slide;
                }

                dynamic range = selection.ShapeRange;
                count = range.Count;
                if (count > 1)
                {
                    return EditContext.Multiple;
                }

                if (type == PpSelectionText)
                {
                    return EditContext.Text; // cursor is in a shape's text
                }

                dynamic shape = range.Item(1);
                Int32 shapeType = shape.Type;
                if (shapeType == MsoGroup)
                {
                    isGroup = true;
                    return EditContext.Group;
                }

                if (shapeType == MsoPicture || shapeType == MsoLinkedPicture || IsPicturePlaceholder(shape, shapeType))
                {
                    return EditContext.Picture;
                }

                Int32 hasTextFrame = shape.HasTextFrame;
                if (hasTextFrame == MsoTrue)
                {
                    Int32 hasText = shape.TextFrame.HasText;
                    if (hasText == MsoTrue)
                    {
                        return EditContext.Text;
                    }
                }

                return EditContext.Shape;
            }
            catch (Exception)
            {
                return EditContext.NoDeck;
            }
        }

        private static Boolean IsPicturePlaceholder(dynamic shape, Int32 shapeType)
        {
            if (shapeType != MsoPlaceholder)
            {
                return false;
            }

            try
            {
                Int32 contained = shape.PlaceholderFormat.ContainedType;
                return contained == MsoPicture;
            }
            catch (Exception)
            {
                return false;
            }
        }

        // --- Small actions used by the Smart screens -------------------------------------

        public String DeleteSelection() => RunOnSelection(range => range.Delete());

        // Moves the selection by the given points (dials: 1 pt per tick).
        public String Nudge(Single dx, Single dy) => RunOnSelection(range =>
        {
            if (dx != 0)
            {
                range.IncrementLeft(dx);
            }

            if (dy != 0)
            {
                range.IncrementTop(dy);
            }
        });

        // Goes forward/back through slides in the editing window.
        public String GoToSlideRelative(Int32 delta) => RunOnSlide((slide, _, _) =>
        {
            Int32 index = slide.SlideIndex;
            Int32 count = slide.Parent.Slides.Count;
            var target = Math.Clamp(index + delta, 1, count);
            if (target != index)
            {
                GetRunningApp().ActiveWindow.View.GotoSlide(target);
            }
        });

        // "Slide 3 / 12" for the editing window, or null.
        public String DescribeSlidePosition()
        {
            try
            {
                dynamic slide = GetCurrentSlide(out _);
                if (slide == null)
                {
                    return null;
                }

                Int32 index = slide.SlideIndex;
                Int32 count = slide.Parent.Slides.Count;
                return $"{index}/{count}";
            }
            catch (Exception)
            {
                return null;
            }
        }
    }
}
