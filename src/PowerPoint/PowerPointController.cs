namespace Loupedeck.PowerPointBuilderPlugin
{
    using System;
    using System.Runtime.InteropServices;
    using System.Runtime.Versioning;

    // The only class that talks to PowerPoint. Every action goes through here,
    // so the Mac version later is a second implementation of the same methods.
    //
    // Uses late-bound COM ("dynamic"): no Office interop assemblies to install or ship,
    // and it works with any installed PowerPoint version. Attaches to the running
    // instance only - it never launches PowerPoint and never brings it to the front.
    [SupportedOSPlatform("windows")]
    public sealed partial class WindowsPowerPoint : IPowerPoint
    {
        // Everything works on Windows.
        public Boolean IsAvailable(String feature) => true;

        private const Int32 PpViewNormal = 9;
        private const Int32 PpViewSlide = 1;
        private const Int32 MsoFalse = 0;
        private const Int32 MsoTrue = -1;

        // --- Attaching to the running PowerPoint -------------------------------------

        // Marshal.GetActiveObject was removed in .NET 5+, so call the Win32 APIs directly.
        [DllImport("ole32.dll", CharSet = CharSet.Unicode)]
        private static extern Int32 CLSIDFromProgID(String progId, out Guid clsid);

        [DllImport("oleaut32.dll")]
        private static extern Int32 GetActiveObject(ref Guid clsid, IntPtr reserved,
            [MarshalAs(UnmanagedType.IUnknown)] out Object instance);

        private static dynamic GetRunningApp()
        {
            if (CLSIDFromProgID("PowerPoint.Application", out var clsid) != 0)
            {
                return null; // PowerPoint not installed
            }

            return GetActiveObject(ref clsid, IntPtr.Zero, out var app) == 0 ? app : null; // null = not running
        }

        // Returns the slide currently shown in the editing window, or null with a reason.
        private static dynamic GetCurrentSlide(out String problem)
        {
            problem = null;
            dynamic app = GetRunningApp();
            if (app == null)
            {
                problem = "PowerPoint isn't running";
                return null;
            }

            if (app.Windows.Count == 0)
            {
                problem = "No deck open";
                return null;
            }

            dynamic window = app.ActiveWindow;
            Int32 viewType = window.ViewType;
            if (viewType != PpViewNormal && viewType != PpViewSlide)
            {
                problem = "Switch to Normal view";
                return null;
            }

            return window.View.Slide;
        }

        // --- Reading the deck -------------------------------------------------------

        // Reads the current slide's theme colors as 0xRRGGBB, indexed by MsoThemeColorIndex (1-10).
        // Returns false if PowerPoint or a slide isn't available.
        public Boolean TryGetThemeColors(out Int32[] rgbByThemeIndex)
        {
            rgbByThemeIndex = new Int32[11];
            try
            {
                dynamic slide = GetCurrentSlide(out _);
                if (slide == null)
                {
                    return false;
                }

                dynamic scheme = slide.ThemeColorScheme;
                for (var i = 1; i <= 10; i++)
                {
                    Int32 bgr = scheme.Colors(i).RGB; // Office stores colors as 0xBBGGRR
                    rgbByThemeIndex[i] = BgrToRgb(bgr);
                }

                return true;
            }
            catch (Exception)
            {
                return false;
            }
        }

        // --- Building ---------------------------------------------------------------

        private const Int32 MsoArrowheadNone = 1;
        private const Int32 MsoArrowheadTriangle = 2;
        private const Int32 MsoLineDash = 4;
        private const Int32 MsoConnectorElbow = 2;
        private const Int32 MsoConnectorCurve = 3;
        private const Int32 MsoTextOrientationHorizontal = 1;
        private const Int32 PpAutoSizeShapeToFitText = 1;
        private const Int32 MsoScaleFromMiddle = 1;
        private const Int32 PpSelectionShapes = 2;
        private const Int32 PpSelectionText = 3;

        // Adds a shape or line centered on the current slide in a theme color
        // (linked to the theme, so it follows theme changes), and selects it.
        // Returns null on success, or a short message for the device's screen.
        public String AddShape(ShapeDef shape, ColorDef color) => RunOnSlide((slide, slideW, slideH) =>
        {
            var left = (slideW - shape.Width) / 2;
            var top = (slideH - shape.Height) / 2;
            dynamic added;

            if (shape.IsLine)
            {
                if (shape.Line == LineStyle.Elbow || shape.Line == LineStyle.Curved)
                {
                    var connectorType = shape.Line == LineStyle.Elbow ? MsoConnectorElbow : MsoConnectorCurve;
                    added = slide.Shapes.AddConnector(connectorType, left, top, left + shape.Width, top + shape.Height);
                }
                else
                {
                    added = slide.Shapes.AddLine(left, top, left + shape.Width, top);
                }

                dynamic line = added.Line;
                line.Weight = 2.25f;
                line.ForeColor.ObjectThemeColor = color.ThemeIndex == 0 ? 1 : color.ThemeIndex; // No Fill makes no sense for a line
                if (shape.Line == LineStyle.Arrow || shape.Line == LineStyle.DoubleArrow)
                {
                    line.EndArrowheadStyle = MsoArrowheadTriangle;
                }

                line.BeginArrowheadStyle = shape.Line == LineStyle.DoubleArrow ? MsoArrowheadTriangle : MsoArrowheadNone;
                if (shape.Line == LineStyle.Dashed)
                {
                    line.DashStyle = MsoLineDash;
                }
            }
            else
            {
                added = slide.Shapes.AddShape(shape.TypeId, left, top, shape.Width, shape.Height);
                if (color.ThemeIndex == 0)
                {
                    added.Fill.Visible = MsoFalse;
                }
                else
                {
                    added.Fill.Visible = MsoTrue;
                    added.Fill.Solid();
                    added.Fill.ForeColor.ObjectThemeColor = color.ThemeIndex;
                }
            }

            TrySelect(added);
        });

        // Adds a text box that grows with its text, centered on the slide, with "Text" selected
        // so typing replaces it. Theme fonts stay linked to the theme.
        public String AddTextBox(FontDef font, Single size) => RunOnSlide((slide, slideW, slideH) =>
        {
            dynamic box = slide.Shapes.AddTextbox(MsoTextOrientationHorizontal, slideW / 2, slideH / 2, 200, 40);
            dynamic frame = box.TextFrame;
            frame.WordWrap = MsoFalse;
            frame.AutoSize = PpAutoSizeShapeToFitText;

            dynamic range = frame.TextRange;
            range.Text = "Text";
            range.Font.Size = size;
            range.Font.Name = font.FaceName;

            // Re-center now that the box has sized itself to the text.
            Single w = box.Width;
            Single h = box.Height;
            box.Left = (slideW - w) / 2;
            box.Top = (slideH - h) / 2;

            try
            {
                range.Select(); // text selected: just start typing
            }
            catch (COMException)
            {
                TrySelect(box);
            }
        });

        // The deck's theme heading and body font names, for labeling the grid.
        public Boolean TryGetThemeFontNames(out String heading, out String body)
        {
            heading = null;
            body = null;
            try
            {
                dynamic slide = GetCurrentSlide(out _);
                if (slide == null)
                {
                    return false;
                }

                dynamic scheme = slide.Design.SlideMaster.Theme.ThemeFontScheme;
                heading = scheme.MajorFont.Item(1).Name; // 1 = msoThemeLatin
                body = scheme.MinorFont.Item(1).Name;
                return true;
            }
            catch (Exception)
            {
                return false;
            }
        }

        // --- Transforming the selection (dials) ---------------------------------------

        // Rotates every selected shape by the given degrees.
        public String RotateSelection(Single degrees) => RunOnSelection(range => range.IncrementRotation(degrees));

        // Sets rotation back to 0 on every selected shape.
        public String ResetRotation() => RunOnSelection(range => range.Rotation = 0f);

        // Scales every selected shape around its own center (1.02 = 2% bigger).
        public String ScaleSelection(Single factor) => RunOnSelection(range =>
        {
            range.ScaleWidth(factor, MsoFalse, MsoScaleFromMiddle);
            range.ScaleHeight(factor, MsoFalse, MsoScaleFromMiddle);
        });

        // Rotation of the first selected shape, e.g. "45°", or null if nothing is selected.
        public String DescribeRotation() => DescribeSelection(first =>
        {
            Single r = first.Rotation;
            return $"{r:0}°";
        });

        // Size of the first selected shape in inches, e.g. "2.00 × 1.50".
        public String DescribeSize() => DescribeSelection(first =>
        {
            Single w = first.Width;
            Single h = first.Height;
            return $"{w / 72:0.00} × {h / 72:0.00}";
        });

        // --- Helpers ------------------------------------------------------------------

        private static String RunOnSlide(Action<dynamic, Single, Single> action)
        {
            try
            {
                dynamic slide = GetCurrentSlide(out var problem);
                if (slide == null)
                {
                    return problem;
                }

                dynamic pageSetup = slide.Parent.PageSetup;
                Single slideW = pageSetup.SlideWidth;
                Single slideH = pageSetup.SlideHeight;
                action(slide, slideW, slideH);
                return null;
            }
            catch (COMException ex) when ((UInt32)ex.HResult == 0x8001010A) // RPC_E_SERVERCALL_RETRYLATER
            {
                return "PowerPoint is busy";
            }
            catch (Exception)
            {
                return "Couldn't add it";
            }
        }

        // The selected shapes (also when the cursor is inside a shape's text), or null.
        private static dynamic GetSelectedShapes(out String problem)
        {
            problem = null;
            dynamic app = GetRunningApp();
            if (app == null)
            {
                problem = "PowerPoint isn't running";
                return null;
            }

            if (app.Windows.Count == 0)
            {
                problem = "No deck open";
                return null;
            }

            dynamic selection = app.ActiveWindow.Selection;
            Int32 type = selection.Type;
            if (type != PpSelectionShapes && type != PpSelectionText)
            {
                problem = "Select a shape";
                return null;
            }

            return selection.ShapeRange;
        }

        private static String RunOnSelection(Action<dynamic> action)
        {
            try
            {
                dynamic range = GetSelectedShapes(out var problem);
                if (range == null)
                {
                    return problem;
                }

                action(range);
                return null;
            }
            catch (COMException ex) when ((UInt32)ex.HResult == 0x8001010A)
            {
                return "PowerPoint is busy";
            }
            catch (Exception)
            {
                return "Can't change that";
            }
        }

        private static String DescribeSelection(Func<dynamic, String> describe)
        {
            try
            {
                dynamic range = GetSelectedShapes(out _);
                return range == null ? null : describe(range.Item(1));
            }
            catch (Exception)
            {
                return null;
            }
        }

        private static void TrySelect(dynamic shape)
        {
            try
            {
                shape.Select(); // ready for the next action (nudge, rotate, scale, type)
            }
            catch (COMException)
            {
                // Selecting can fail if PowerPoint is busy; the item still exists.
            }
        }

        // --- Presenting --------------------------------------------------------------
        // All of these act on the running slideshow window through COM, so PowerPoint
        // stays in the background (e.g. behind Zoom while screen sharing).
        // Works for full-screen shows and "Browsed by an individual (window)" shows.

        private const Int32 PpSlideShowRunning = 1;
        private const Int32 PpSlideShowBlackScreen = 3;
        private const Int32 PpSlideShowWhiteScreen = 4;

        private static dynamic GetSlideShowView(out String problem)
        {
            problem = null;
            dynamic app = GetRunningApp();
            if (app == null)
            {
                problem = "PowerPoint isn't running";
                return null;
            }

            if (app.SlideShowWindows.Count == 0)
            {
                problem = "No slideshow running";
                return null;
            }

            return app.SlideShowWindows.Item(1).View;
        }

        // Runs one slideshow action and turns any failure into a short message (null = success).
        private static String RunOnShow(Action<dynamic> action)
        {
            try
            {
                dynamic view = GetSlideShowView(out var problem);
                if (view == null)
                {
                    return problem;
                }

                action(view);
                return null;
            }
            catch (COMException ex) when ((UInt32)ex.HResult == 0x8001010A) // RPC_E_SERVERCALL_RETRYLATER
            {
                return "PowerPoint is busy";
            }
            catch (Exception)
            {
                return "Slideshow error";
            }
        }

        // Next build step, or next slide if the current slide has no builds left
        // (same as pressing the space bar / clicker).
        public String Next() => RunOnShow(view => view.Next());

        // Previous build step, or previous slide.
        public String Previous() => RunOnShow(view => view.Previous());

        // Jump to the next visible slide, skipping any remaining builds on this one.
        public String NextSlide() => RunOnShow(view =>
        {
            dynamic slides = view.Slide.Parent.Slides;
            Int32 count = slides.Count;
            Int32 index = view.Slide.SlideIndex;
            for (var i = index + 1; i <= count; i++)
            {
                if (!IsHidden(slides.Item(i)))
                {
                    view.GotoSlide(i);
                    return;
                }
            }
        });

        // Jump to the previous visible slide (starts it from the beginning of its builds).
        public String PreviousSlide() => RunOnShow(view =>
        {
            dynamic slides = view.Slide.Parent.Slides;
            Int32 index = view.Slide.SlideIndex;
            for (var i = index - 1; i >= 1; i--)
            {
                if (!IsHidden(slides.Item(i)))
                {
                    view.GotoSlide(i);
                    return;
                }
            }
        });

        // Ends the running slideshow (like pressing Esc).
        public String EndShow() => RunOnShow(view => view.Exit());

        // Toggles a black screen (like pressing B during a show).
        public String ToggleBlack() => RunOnShow(view =>
        {
            Int32 state = view.State;
            view.State = state == PpSlideShowBlackScreen ? PpSlideShowRunning : PpSlideShowBlackScreen;
        });

        // Toggles a white screen (like pressing W during a show) - gentler than black on a shared screen.
        public String ToggleWhite() => RunOnShow(view =>
        {
            Int32 state = view.State;
            view.State = state == PpSlideShowWhiteScreen ? PpSlideShowRunning : PpSlideShowWhiteScreen;
        });

        // Current slide number and total, for showing "12/40" on the device. False if no show is running.
        public Boolean TryGetShowPosition(out Int32 current, out Int32 total)
        {
            current = 0;
            total = 0;
            try
            {
                dynamic view = GetSlideShowView(out _);
                if (view == null)
                {
                    return false;
                }

                current = view.Slide.SlideIndex;
                total = view.Slide.Parent.Slides.Count;
                return true;
            }
            catch (Exception)
            {
                return false;
            }
        }

        private static Boolean IsHidden(dynamic slide)
        {
            Int32 hidden = slide.SlideShowTransition.Hidden;
            return hidden == MsoTrue;
        }

        private static Int32 BgrToRgb(Int32 bgr)
        {
            var r = bgr & 0xFF;
            var g = (bgr >> 8) & 0xFF;
            var b = (bgr >> 16) & 0xFF;
            return (r << 16) | (g << 8) | b;
        }
    }
}
