namespace Loupedeck.PowerPointBuilderPlugin
{
    // Standalone folder buttons for the slide and insert menus (menus are in Menus/InsertMenus.cs).

    public class NewSlideFolder : MenuFolder
    {
        public NewSlideFolder() : base("New Slide", "folder_new_slide.png", new NewSlideMenu(), Groups.SlidesInsert)
        {
        }
    }

    public class TransitionFolder : MenuFolder
    {
        public TransitionFolder() : base("Transition", "folder_transition.png", new TransitionMenu(), Groups.SlidesInsert)
        {
        }
    }

    public class TableFolder : MenuFolder
    {
        public TableFolder() : base("Insert Table", "folder_table.png", new TableMenu(), Groups.SlidesInsert, Features.Table)
        {
        }
    }

    public class SlideShowFolder : MenuFolder
    {
        public SlideShowFolder() : base("Slide Show", "folder_slideshow.png", new SlideShowMenu(), Groups.SlidesInsert)
        {
        }
    }

    public class WordArtFolder : MenuFolder
    {
        public WordArtFolder() : base("WordArt", "folder_wordart.png", new WordArtMenu(), Groups.SlidesInsert)
        {
        }
    }

    public class TextFormatFolder : MenuFolder
    {
        public TextFormatFolder() : base("Text", "folder_text_format.png", new TextMenu(), Groups.Objects)
        {
        }
    }

    // Also handy in a Zoom profile: jump to any slide during a screen-shared show.
    public class JumpToSlideFolder : MenuFolder
    {
        public JumpToSlideFolder() : base("Jump to Slide", "folder_jump.png", new JumpMenu(), Groups.SlidesInsert)
        {
        }
    }
}
