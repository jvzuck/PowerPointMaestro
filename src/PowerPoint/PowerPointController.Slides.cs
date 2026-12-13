namespace Loupedeck.PowerPointBuilderPlugin
{
    using System;
    using System.Collections.Generic;
    using System.Runtime.InteropServices;
    using System.Threading.Tasks;

    // Slides (duplicate, new from layout, transitions) and PowerPoint's own dialogs and modes
    // (insert picture/video/audio from file, background removal).
    public sealed partial class WindowsPowerPoint : IPowerPoint
    {
        private const Int32 PpSelectionSlides = 1;

        // --- Slides ------------------------------------------------------------------------

        // Duplicates the current slide and goes to the copy.
        public String DuplicateSlide() => RunOnSlide((slide, _, _) =>
        {
            dynamic copy = slide.Duplicate();
            Int32 index = copy.SlideIndex;
            GetRunningApp().ActiveWindow.View.GotoSlide(index);
        });

        // Names of the layouts available for the current slide's master, in order.
        public Boolean TryGetLayoutNames(out List<String> names)
        {
            names = new List<String>();
            try
            {
                dynamic slide = GetCurrentSlide(out _);
                if (slide == null)
                {
                    return false;
                }

                dynamic layouts = slide.CustomLayout.Design.SlideMaster.CustomLayouts;
                Int32 count = layouts.Count;
                for (var i = 1; i <= count; i++)
                {
                    names.Add((String)layouts.Item(i).Name);
                }

                return true;
            }
            catch (Exception)
            {
                return false;
            }
        }

        // Adds a slide after the current one using layout number layoutIndex (1-based) and goes to it.
        public String NewSlide(Int32 layoutIndex) => RunOnSlide((slide, _, _) =>
        {
            dynamic layout = slide.CustomLayout.Design.SlideMaster.CustomLayouts.Item(layoutIndex);
            Int32 index = slide.SlideIndex;
            slide.Parent.Slides.AddSlide(index + 1, layout);
            GetRunningApp().ActiveWindow.View.GotoSlide(index + 1);
        });

        // --- Transitions ---------------------------------------------------------------------

        // Applies to the slides selected in the thumbnail pane, or else the current slide.
        public String SetTransition(Int32 effect)
        {
            try
            {
                dynamic app = GetRunningApp();
                if (app == null)
                {
                    return "PowerPoint isn't running";
                }

                if (app.Windows.Count == 0)
                {
                    return "No deck open";
                }

                dynamic selection = app.ActiveWindow.Selection;
                Int32 type = selection.Type;
                if (type == PpSelectionSlides)
                {
                    selection.SlideRange.SlideShowTransition.EntryEffect = effect;
                    return null;
                }

                return RunOnSlide((slide, _, _) => slide.SlideShowTransition.EntryEffect = effect);
            }
            catch (COMException)
            {
                return "Couldn't set it";
            }
        }

        // --- PowerPoint's own commands (dialogs and modes) -------------------------------------

        // Opens PowerPoint's "Insert Picture from This Device" dialog.
        public String InsertPicture() => RunRibbonCommand("PictureInsertFromFile");

        // Opens PowerPoint's "Insert Video from This Device" dialog.
        public String InsertVideo() => RunRibbonCommand("MovieFromFileInsert");

        // Opens PowerPoint's "Insert Audio from This Device" dialog.
        public String InsertAudio() => RunRibbonCommand("SoundInsertFromFile");

        // Enters PowerPoint's Remove Background mode for the selected picture
        // (fine-tune with Mark Areas, then Keep Changes, in PowerPoint).
        public String RemoveBackground()
        {
            dynamic range = null;
            try
            {
                range = GetSelectedShapes(out var problem);
                if (range == null)
                {
                    return "Select a picture";
                }
            }
            catch (Exception)
            {
                return "Select a picture";
            }

            return RunRibbonCommand("PictureBackgroundRemoval");
        }

        // Runs a ribbon command by its Office ID on a background thread: commands that open a
        // dialog don't return until the dialog closes, and the Loupedeck buttons shouldn't freeze meanwhile.
        // PowerPoint is brought to the front first so the dialog appears on top.
        private static String RunRibbonCommand(String idMso)
        {
            dynamic app = GetRunningApp();
            if (app == null)
            {
                return "PowerPoint isn't running";
            }

            if (app.Windows.Count == 0)
            {
                return "No deck open";
            }

            Task.Run(() =>
            {
                try
                {
                    app.ActiveWindow.Activate();
                    app.CommandBars.ExecuteMso(idMso);
                }
                catch (Exception)
                {
                    // Command not available right now (e.g. wrong selection); nothing to report back.
                }
            });

            return null;
        }
    }
}
