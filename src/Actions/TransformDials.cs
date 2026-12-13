namespace Loupedeck.PowerPointBuilderPlugin
{
    using System;

    // Dials that act on whatever is selected in PowerPoint (one or several shapes,
    // text boxes, lines, pictures). The display shows the first selected item's value,
    // or "Select a shape".
    //
    // Note: each tick is one PowerPoint change, so Undo steps back one tick at a time.

    internal static class Transform
    {
        public static readonly IPowerPoint PowerPoint = PowerPoints.Create();

        // The point the Rotate dial turns around, as 0..1 across each shape's box (set by the
        // Rotate Point folder). 0.5, 0.5 = center (PowerPoint's normal behavior).
        public static Single AnchorX { get; set; } = 0.5f;

        public static Single AnchorY { get; set; } = 0.5f;

        public static String AnchorName { get; set; } = "Center";

        public static String Run(Func<IPowerPoint, String> action) =>
            action(PowerPoint);

        public static String Describe(Func<IPowerPoint, String> describe) =>
            describe(PowerPoint);

        // Points to inches, e.g. "2.50 in", or null.
        public static String Inches(Single? points) => points.HasValue ? $"{points.Value / 72:0.00} in" : null;
    }

    // Turn to rotate; press to reset to 0°.
    public class RotateDial : PluginDynamicAdjustment
    {
        // Degrees per tick. Spinning faster sends more ticks, so big turns stay quick.
        private const Single DegreesPerTick = 1f;

        private String _lastError;

        public RotateDial()
            : base(displayName: "Rotate", description: "Rotate the selected shapes around the Rotate Point; press to reset to 0°", groupName: Groups.Objects, hasReset: true)
        {
        }

        protected override void ApplyAdjustment(String actionParameter, Int32 diff)
        {
            this._lastError = Transform.Run(p => p.RotateSelectionAround(diff * DegreesPerTick, Transform.AnchorX, Transform.AnchorY));
            this.AdjustmentValueChanged();
        }

        protected override void RunCommand(String actionParameter)
        {
            this._lastError = Transform.Run(p => p.ResetRotationAround(Transform.AnchorX, Transform.AnchorY));
            this.AdjustmentValueChanged();
        }

        // e.g. "45° · Top Left" when rotating around a corner.
        protected override String GetAdjustmentValue(String actionParameter)
        {
            var rotation = Transform.Describe(p => p.DescribeRotation());
            if (rotation == null)
            {
                return this._lastError ?? "Select a shape";
            }

            return Transform.AnchorName == "Center" ? rotation : $"{rotation} · {Transform.AnchorName}";
        }

        protected override BitmapImage GetAdjustmentImage(String actionParameter, PluginImageSize imageSize) => Icons.Read("dial_rotate.png");
    }

    // Turn to scale around each shape's center (aspect ratio kept). Shows size in inches.
    public class ScaleDial : PluginDynamicAdjustment
    {
        // Each tick scales by this much (1.02 = 2%).
        private const Double FactorPerTick = 1.02;

        private String _lastError;

        public ScaleDial()
            : base(displayName: "Scale", description: "Scale the selected shapes around their centers", groupName: Groups.Objects, hasReset: false)
        {
        }

        protected override void ApplyAdjustment(String actionParameter, Int32 diff)
        {
            var factor = (Single)Math.Pow(FactorPerTick, diff);
            this._lastError = Transform.Run(p => p.ScaleSelection(factor));
            this.AdjustmentValueChanged();
        }

        protected override String GetAdjustmentValue(String actionParameter) =>
            Transform.Describe(p => p.DescribeSize()) ?? this._lastError ?? "Select a shape";

        protected override BitmapImage GetAdjustmentImage(String actionParameter, PluginImageSize imageSize) => Icons.Read("dial_scale.png");
    }

    // Turn to select the next / previous object on the slide (back to front, wrapping around),
    // including ones hidden behind others. Shows the selected object's name.
    public class SelectDial : PluginDynamicAdjustment
    {
        public SelectDial()
            : base(displayName: "Select Object", description: "Step through the objects on the slide", groupName: Groups.Objects, hasReset: false)
        {
        }

        protected override void ApplyAdjustment(String actionParameter, Int32 diff)
        {
            Transform.Run(p => p.SelectRelative(Math.Sign(diff)));
            this.AdjustmentValueChanged();
        }

        protected override String GetAdjustmentValue(String actionParameter) =>
            Transform.Describe(p => p.DescribeSelectedName()) ?? "—";

        protected override BitmapImage GetAdjustmentImage(String actionParameter, PluginImageSize imageSize) => Icons.Read("dial_select.png");
    }

    // Width only (around the center), even for shapes with a locked aspect ratio. 1 pt per tick.
    public class WidthDial : PluginDynamicAdjustment
    {
        public WidthDial()
            : base(displayName: "Width", description: "Change the width of the selected shapes", groupName: Groups.Objects, hasReset: false)
        {
        }

        protected override void ApplyAdjustment(String actionParameter, Int32 diff)
        {
            Transform.Run(p => p.ChangeSize(diff, 0));
            this.AdjustmentValueChanged();
        }

        protected override String GetAdjustmentValue(String actionParameter) =>
            Transform.Describe(p => Transform.Inches(p.GetWidth())) ?? "Select a shape";

        protected override BitmapImage GetAdjustmentImage(String actionParameter, PluginImageSize imageSize) => Icons.Read("dial_width.png");
    }

    // Height only (around the center), even for shapes with a locked aspect ratio. 1 pt per tick.
    public class HeightDial : PluginDynamicAdjustment
    {
        public HeightDial()
            : base(displayName: "Height", description: "Change the height of the selected shapes", groupName: Groups.Objects, hasReset: false)
        {
        }

        protected override void ApplyAdjustment(String actionParameter, Int32 diff)
        {
            Transform.Run(p => p.ChangeSize(0, diff));
            this.AdjustmentValueChanged();
        }

        protected override String GetAdjustmentValue(String actionParameter) =>
            Transform.Describe(p => Transform.Inches(p.GetHeight())) ?? "Select a shape";

        protected override BitmapImage GetAdjustmentImage(String actionParameter, PluginImageSize imageSize) => Icons.Read("dial_height.png");
    }

    // Moves to the next / previous slide in the editing window (Normal view): turn right for the
    // next slide, left for the previous one. Shows "3/12". A fast spin moves at most 3 slides at once.
    public class EditSlideDial : PluginDynamicAdjustment
    {
        public EditSlideDial()
            : base(displayName: "Slide (editing)", description: "Move through slides while editing", groupName: Groups.SlidesInsert, hasReset: false)
        {
        }

        protected override void ApplyAdjustment(String actionParameter, Int32 diff)
        {
            Transform.Run(p => p.GoToSlideRelative(Math.Clamp(diff, -3, 3)));
            this.AdjustmentValueChanged();
        }

        protected override String GetAdjustmentValue(String actionParameter) =>
            Transform.Describe(p => p.DescribeSlidePosition()) ?? "—";

        protected override BitmapImage GetAdjustmentImage(String actionParameter, PluginImageSize imageSize) => Icons.Read("dial_slide.png");
    }
}
