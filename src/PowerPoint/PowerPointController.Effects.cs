namespace Loupedeck.PowerPointBuilderPlugin
{
    using System;
    using System.Runtime.InteropServices;

    // Animations on the selection, and "picture to shape" cropping.
    public sealed partial class WindowsPowerPoint : IPowerPoint
    {
        private const Int32 MsoAnimateLevelNone = 0;
        private const Int32 MsoAnimTriggerWithPrevious = 2;
        private const Int32 MsoMergeUnion = 1;
        private const Int32 MsoMergeIntersect = 3;
        private const Int32 MsoShapeOval = 9;
        private const Int32 MsoShapeTrapezoid = 3;

        // --- Animation -------------------------------------------------------------------

        // Adds the effect to every selected shape. The first one starts with the chosen trigger
        // (On Click / With Previous / After Previous); the rest animate together with it.
        // direction: an MsoAnimDirection value, or 0 for the effect's default.
        public String AddAnimation(AnimationDef animation, Int32 direction, Int32 trigger) => RunOnSelectionChecked(range =>
        {
            dynamic slide = GetCurrentSlide(out var problem);
            if (slide == null)
            {
                return problem;
            }

            dynamic sequence = slide.TimeLine.MainSequence;
            Int32 count = range.Count;
            for (var i = 1; i <= count; i++)
            {
                dynamic effect = sequence.AddEffect(range.Item(i), animation.EffectId, MsoAnimateLevelNone,
                    i == 1 ? trigger : MsoAnimTriggerWithPrevious);

                if (animation.Category == "exit")
                {
                    effect.Exit = MsoTrue;
                }

                if (direction != 0)
                {
                    SetDirection(effect, direction);
                }
            }

            return null;
        });

        // Effects disagree on which constants mean "from the top/bottom" (Fly uses Top/Bottom,
        // Wipe uses Down/Up), so try the natural one first and fall back to its counterpart.
        private static void SetDirection(dynamic effect, Int32 direction)
        {
            try
            {
                effect.EffectParameters.Direction = direction;
                return;
            }
            catch (COMException)
            {
            }

            var alternate = direction switch
            {
                AnimationCatalog.DirTop => AnimationCatalog.DirDown,
                AnimationCatalog.DirBottom => AnimationCatalog.DirUp,
                _ => 0,
            };

            if (alternate != 0)
            {
                try
                {
                    effect.EffectParameters.Direction = alternate;
                }
                catch (COMException)
                {
                    // Keep the effect's default direction.
                }
            }
        }

        // --- Picture to shape ------------------------------------------------------------------

        // Crops the selected picture to the shape's proportions (centered, as large as possible,
        // never stretched), then gives it that outline. Ordinary shapes stay a re-croppable picture;
        // the keyhole has no built-in shape, so it's built and intersected with the picture instead.
        public String ShapePicture(PictureShapeDef target) => RunOnSelectionChecked(range =>
        {
            Int32 count = range.Count;
            if (count != 1)
            {
                return "Select one picture";
            }

            dynamic picture = range.Item(1);
            dynamic crop;
            try
            {
                crop = picture.PictureFormat.Crop;
            }
            catch (Exception)
            {
                return "Select a picture";
            }

            // Largest box with the target's aspect ratio that fits inside the picture, centered.
            Single left = picture.Left;
            Single top = picture.Top;
            Single width = picture.Width;
            Single height = picture.Height;
            Single boxW = width;
            Single boxH = height;
            if (width / height > target.Aspect)
            {
                boxW = height * target.Aspect;
            }
            else
            {
                boxH = width / target.Aspect;
            }

            var boxLeft = left + ((width - boxW) / 2);
            var boxTop = top + ((height - boxH) / 2);

            crop.ShapeLeft = boxLeft;
            crop.ShapeTop = boxTop;
            crop.ShapeWidth = boxW;
            crop.ShapeHeight = boxH;

            if (!target.IsKeyhole)
            {
                picture.AutoShapeType = target.TypeId;
                TrySelect(picture);
                return null;
            }

            // Keyhole = circle on top + trapezoid below, merged, then intersected with the picture.
            dynamic slide = picture.Parent;
            dynamic shapes = slide.Shapes;
            var circleSize = boxW;
            dynamic circle = shapes.AddShape(MsoShapeOval, boxLeft + ((boxW - circleSize) / 2), boxTop, circleSize, circleSize);
            var stemTop = boxTop + (circleSize * 0.6f);
            dynamic stem = shapes.AddShape(MsoShapeTrapezoid, boxLeft + (boxW * 0.2f), stemTop, boxW * 0.6f, boxTop + boxH - stemTop);

            shapes.Range(new Object[] { (String)circle.Name, (String)stem.Name }).MergeShapes(MsoMergeUnion);
            dynamic keyhole = shapes.Item((Int32)shapes.Count); // the merge result is the newest shape

            shapes.Range(new Object[] { (String)picture.Name, (String)keyhole.Name }).MergeShapes(MsoMergeIntersect, picture);
            TrySelect(shapes.Item((Int32)shapes.Count));
            return null;
        });
    }
}
