namespace Loupedeck.PowerPointBuilderPlugin
{
    // Standalone New Text button (the menu itself is in Menus/InsertMenus.cs).
    public class NewTextFolder : MenuFolder
    {
        public NewTextFolder() : base("New Text", "folder_text.png", new NewTextMenu(), Groups.SlidesInsert)
        {
        }
    }
}
