namespace Loupedeck.PowerPointBuilderPlugin
{
    using System;

    // Selection-aware actions (Duplicate, Group/Ungroup), rotation around an anchor point,
    // Insert Table and starting the slideshow.
    public sealed partial class WindowsPowerPoint : IPowerPoint
    {
        private const Int32 MsoGroup = 6;

        // --- What's selected (polled by SelectionWatcher) ----------------------------------

        // count: number of selected shapes (0 = none / no deck). isGroup: exactly one group selected.
        public void GetSelectionState(out Int32 count, out Boolean isGroup)
        {
            count = 0;
            isGroup = false;
            try
            {
                dynamic range = GetSelectedShapes(out _);
                if (range == null)
                {
                    return;
                }

                count = range.Count;
                if (count == 1)
                {
                    Int32 type = range.Item(1).Type;
                    isGroup = type == MsoGroup;
                }
            }
            catch (Exception)
            {
                count = 0;
                isGroup = false;
            }
        }

        // --- Smart actions -----------------------------------------------------------------

        // Shapes selected: duplicate them (like Ctrl+D). Nothing selected: duplicate the slide.
        public String Duplicate()
        {
            this.GetSelectionState(out var count, out _);
            if (count == 0)
            {
                return this.DuplicateSlide();
            }

            return RunOnSelection(range =>
            {
                dynamic copies = range.Duplicate();
                TrySelect(copies);
            });
        }

        // One group selected: ungroup it. Otherwise group the selection.
        public String GroupOrUngroup()
        {
            this.GetSelectionState(out var count, out var isGroup);
            return count == 1 && isGroup ? this.Ungroup() : this.Group();
        }

        // --- Rotation around an anchor point -----------------------------------------------

        // anchorX/anchorY: 0..1 across the shape's own box (0.5, 0.5 = center; 0, 0 = top-left).
        // PowerPoint always rotates around the center, so for other anchors each shape is rotated
        // and then moved so its anchor point stays exactly where it was.
        public String RotateSelectionAround(Single degrees, Single anchorX, Single anchorY)
        {
            if (Math.Abs(anchorX - 0.5f) < 0.001f && Math.Abs(anchorY - 0.5f) < 0.001f)
            {
                return this.RotateSelection(degrees);
            }

            return RunOnSelection(range =>
            {
                Int32 count = range.Count;
                for (var i = 1; i <= count; i++)
                {
                    RotateShapeAround(range.Item(i), degrees, anchorX, anchorY);
                }
            });
        }

        // Back to 0°, keeping the anchor point in place.
        public String ResetRotationAround(Single anchorX, Single anchorY) => RunOnSelection(range =>
        {
            Int32 count = range.Count;
            for (var i = 1; i <= count; i++)
            {
                dynamic shape = range.Item(i);
                Single rotation = shape.Rotation;
                RotateShapeAround(shape, -rotation, anchorX, anchorY);
            }
        });

        private static void RotateShapeAround(dynamic shape, Single degrees, Single anchorX, Single anchorY)
        {
            Single left = shape.Left;
            Single top = shape.Top;
            Single width = shape.Width;
            Single height = shape.Height;
            Single rotation = shape.Rotation;

            // Anchor offset from the center, in the shape's own (unrotated) frame.
            var offsetX = (anchorX - 0.5) * width;
            var offsetY = (anchorY - 0.5) * height;
            var centerX = left + (width / 2.0);
            var centerY = top + (height / 2.0);

            // Where the anchor is on the slide now (y points down, so positive angles turn clockwise).
            var a = rotation * Math.PI / 180.0;
            var anchorOnSlideX = centerX + (offsetX * Math.Cos(a)) - (offsetY * Math.Sin(a));
            var anchorOnSlideY = centerY + (offsetX * Math.Sin(a)) + (offsetY * Math.Cos(a));

            // New center that keeps the anchor fixed after rotating.
            var newRotation = rotation + degrees;
            var b = newRotation * Math.PI / 180.0;
            var newCenterX = anchorOnSlideX - ((offsetX * Math.Cos(b)) - (offsetY * Math.Sin(b)));
            var newCenterY = anchorOnSlideY - ((offsetX * Math.Sin(b)) + (offsetY * Math.Cos(b)));

            shape.Rotation = (Single)(((newRotation % 360) + 360) % 360);
            shape.Left = (Single)(newCenterX - (width / 2.0));
            shape.Top = (Single)(newCenterY - (height / 2.0));
        }

        // --- Insert table ----------------------------------------------------------------------

        // Adds a rows × columns table centered on the current slide and selects it.
        public String InsertTable(Int32 rows, Int32 columns) => RunOnSlide((slide, slideW, slideH) =>
        {
            var width = Math.Min(slideW * 0.85f, columns * 110f);
            var height = Math.Min(slideH * 0.85f, rows * 30f);
            dynamic table = slide.Shapes.AddTable(rows, columns, (slideW - width) / 2, (slideH - height) / 2, width, height);
            TrySelect(table);
        });

        // --- WordArt -------------------------------------------------------------------------

        // Applies WordArt style number styleIndex (0 = first style in PowerPoint's WordArt gallery,
        // counting left to right, top to bottom) to the selected text boxes/shapes. With nothing
        // selected, adds "Your Text" in the middle of the slide first.
        public String ApplyWordArt(Int32 styleIndex)
        {
            this.GetSelectionState(out var count, out _);
            if (count == 0)
            {
                var error = RunOnSlide((slide, slideW, slideH) =>
                {
                    dynamic box = slide.Shapes.AddTextbox(MsoTextOrientationHorizontal, slideW / 2, slideH / 2, 300, 80);
                    box.TextFrame.WordWrap = MsoFalse;
                    box.TextFrame.AutoSize = PpAutoSizeShapeToFitText;
                    box.TextFrame.TextRange.Text = "Your Text";
                    box.TextFrame.TextRange.Font.Size = 60f;
                    Single w = box.Width;
                    Single h = box.Height;
                    box.Left = (slideW - w) / 2;
                    box.Top = (slideH - h) / 2;
                    TrySelect(box);
                });
                if (error != null)
                {
                    return error;
                }
            }

            return RunOnSelectionChecked(range =>
            {
                Int32 shapes = range.Count;
                var applied = 0;
                for (var i = 1; i <= shapes; i++)
                {
                    dynamic shape = range.Item(i);
                    Int32 hasText = shape.HasTextFrame;
                    if (hasText == MsoTrue)
                    {
                        shape.TextFrame2.WordArtformat = styleIndex;
                        applied++;
                    }
                }

                return applied == 0 ? "Select some text" : null;
            });
        }

        // --- Slideshow -----------------------------------------------------------------------

        // Starts the slideshow from the first slide or the current one (like F5 / Shift+F5),
        // without changing the deck's saved show settings.
        public String StartSlideShow(Boolean fromCurrent)
        {
            try
            {
                dynamic app = GetRunningApp();
                if (app == null)
                {
                    return "PowerPoint isn't running";
                }

                if (app.Presentations.Count == 0)
                {
                    return "No deck open";
                }

                // "From current" needs a current slide (Normal view); "from beginning" works from any view.
                dynamic slide = GetCurrentSlide(out var problem);
                if (slide == null && fromCurrent)
                {
                    return problem;
                }

                dynamic presentation = slide != null ? slide.Parent : app.ActivePresentation;
                Int32 start = fromCurrent ? (Int32)slide.SlideIndex : 1;
                dynamic window = presentation.SlideShowSettings.Run();
                window.View.GotoSlide(start);
                return null;
            }
            catch (Exception)
            {
                return "Couldn't start show";
            }
        }
    }
}
