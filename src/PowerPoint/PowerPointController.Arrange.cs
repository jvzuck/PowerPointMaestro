namespace Loupedeck.PowerPointBuilderPlugin
{
    using System;
    using System.Runtime.InteropServices;

    // Arrange, group, align, merge, fill and line: everything that acts on the current selection.
    public sealed partial class WindowsPowerPoint : IPowerPoint
    {
        private const Int32 MsoBringToFront = 0;
        private const Int32 MsoSendToBack = 1;
        private const Int32 MsoNoLineVisible = 0;

        // --- Arrange -------------------------------------------------------------------

        public String BringToFront() => RunOnSelection(range => range.ZOrder(MsoBringToFront));

        public String SendToBack() => RunOnSelection(range => range.ZOrder(MsoSendToBack));

        // --- Group -------------------------------------------------------------------------

        public String Group() => RunOnSelectionChecked(range =>
        {
            Int32 count = range.Count;
            if (count < 2)
            {
                return "Select 2+ shapes";
            }

            dynamic group = range.Group();
            TrySelect(group);
            return null;
        });

        public String Ungroup() => RunOnSelectionChecked(range =>
        {
            try
            {
                dynamic parts = range.Ungroup();
                TrySelect(parts);
                return null;
            }
            catch (COMException)
            {
                return "Not a group";
            }
        });

        // --- Align ---------------------------------------------------------------------

        // Number of selected shapes (0 if none), used to decide "align to slide" automatically.
        public Int32 SelectionCount()
        {
            try
            {
                dynamic range = GetSelectedShapes(out _);
                return range == null ? 0 : (Int32)range.Count;
            }
            catch (Exception)
            {
                return 0;
            }
        }

        // Aligns or distributes the selection. One shape always aligns to the slide.
        public String Align(AlignDef align, Boolean toSlide) => RunOnSelectionChecked(range =>
        {
            Int32 count = range.Count;
            var relativeToSlide = toSlide || count == 1;
            if (align.IsDistribute && !relativeToSlide && count < 3)
            {
                return "Select 3+ to distribute";
            }

            var relative = relativeToSlide ? MsoTrue : MsoFalse;
            if (align.IsDistribute)
            {
                range.Distribute(align.Command, relative);
            }
            else
            {
                range.Align(align.Command, relative);
            }

            return null;
        });

        // --- Merge shapes ------------------------------------------------------------------

        // Union, Combine, Fragment, Intersect, Subtract. The first shape you selected is the
        // "primary" one: the result takes its formatting, and Subtract cuts the others out of it.
        public String Merge(MergeDef merge) => RunOnSelectionChecked(range =>
        {
            Int32 count = range.Count;
            if (count < 2)
            {
                return "Select 2+ shapes";
            }

            try
            {
                range.MergeShapes(merge.Command, range.Item(1));
                return null;
            }
            catch (COMException)
            {
                return "Shapes must overlap";
            }
        });

        // --- Fill ----------------------------------------------------------------------------

        public String SetFill(ColorDef color) => RunOnSelection(range =>
        {
            if (color.ThemeIndex == 0)
            {
                range.Fill.Visible = MsoFalse;
                return;
            }

            range.Fill.Visible = MsoTrue;
            range.Fill.Solid();
            range.Fill.ForeColor.ObjectThemeColor = color.ThemeIndex;
        });

        // 0 = opaque, 1 = fully transparent.
        public String SetFillTransparency(Single transparency) => RunOnSelection(range => range.Fill.Transparency = transparency);

        public Single? GetFillTransparency() => ReadFirst(first => (Single)first.Fill.Transparency);

        // --- Line (outline) ------------------------------------------------------------------

        public String SetLineColor(ColorDef color) => RunOnSelection(range =>
        {
            if (color.ThemeIndex == 0)
            {
                range.Line.Visible = MsoNoLineVisible;
                return;
            }

            range.Line.Visible = MsoTrue;
            range.Line.ForeColor.ObjectThemeColor = color.ThemeIndex;
        });

        public String SetLineWeight(Single points) => RunOnSelection(range =>
        {
            range.Line.Visible = MsoTrue;
            range.Line.Weight = points;
        });

        public String SetLineDash(Int32 dashStyle) => RunOnSelection(range =>
        {
            range.Line.Visible = MsoTrue;
            range.Line.DashStyle = dashStyle;
        });

        public Single? GetLineWeight() => ReadFirst(first => (Single)first.Line.Weight);

        // --- Helpers ---------------------------------------------------------------------------

        // Like RunOnSelection, but the action can return its own message (null = success).
        private static String RunOnSelectionChecked(Func<dynamic, String> action)
        {
            try
            {
                dynamic range = GetSelectedShapes(out var problem);
                return range == null ? problem : (String)action(range);
            }
            catch (COMException ex) when ((UInt32)ex.HResult == 0x8001010A)
            {
                return "PowerPoint is busy";
            }
            catch (Exception)
            {
                return "Can't do that here";
            }
        }

        // Reads a value from the first selected shape, or null.
        private static T? ReadFirst<T>(Func<dynamic, T> read)
            where T : struct
        {
            try
            {
                dynamic range = GetSelectedShapes(out _);
                return range == null ? null : read(range.Item(1));
            }
            catch (Exception)
            {
                return null;
            }
        }
    }
}
