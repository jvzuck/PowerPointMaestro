namespace Loupedeck.PowerPointBuilderPlugin
{
    // Standalone New Shape button (the menu itself is in Menus/InsertMenus.cs).
    public class NewShapeFolder : MenuFolder
    {
        public NewShapeFolder() : base("New Shape", "folder_shape.png", new NewShapeMenu(), Groups.SlidesInsert)
        {
        }
    }
}
