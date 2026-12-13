namespace Loupedeck.PowerPointBuilderPlugin
{
    // Standalone folder buttons for the editing menus (menus are in Menus/EditMenus.cs).
    // Put these on any page you like; the PowerPoint Smart folder offers the same menus by context.

    public class AlignFolder : MenuFolder
    {
        public AlignFolder() : base("Align", "folder_align.png", new AlignMenu(), Groups.Objects)
        {
        }
    }

    public class MergeShapesFolder : MenuFolder
    {
        public MergeShapesFolder() : base("Merge Shapes", "folder_merge.png", new MergeMenu(), Groups.Objects, Features.Merge)
        {
        }
    }

    public class PictureShapeFolder : MenuFolder
    {
        public PictureShapeFolder() : base("Picture Shape", "folder_picture_shape.png", new PictureShapeMenu(), Groups.Objects, Features.PictureShape)
        {
        }
    }

    public class FillFolder : MenuFolder
    {
        public FillFolder() : base("Fill", "folder_fill.png", new FillMenu(), Groups.Objects)
        {
        }
    }

    public class LineFolder : MenuFolder
    {
        public LineFolder() : base("Line", "folder_line.png", new LineMenu(), Groups.Objects)
        {
        }
    }

    public class AnimationFolder : MenuFolder
    {
        public AnimationFolder() : base("Animation", "folder_animation.png", new AnimationMenu(), Groups.Objects)
        {
        }
    }

    public class RotatePointFolder : MenuFolder
    {
        public RotatePointFolder() : base("Rotate Point", "folder_rotate_point.png", new RotatePointMenu(), Groups.Objects)
        {
        }
    }
}
