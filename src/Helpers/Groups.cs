namespace Loupedeck.PowerPointBuilderPlugin
{
    using System;

    // The groups actions are listed under in Loupedeck's action panel. All start with "PowerPoint:"
    // so they sort together. Renaming a group doesn't affect buttons already assigned.
    internal static class Groups
    {
        public const String Smart = "PowerPoint: Smart";
        public const String SlidesInsert = "PowerPoint: Slides & Insert";
        public const String Objects = "PowerPoint: Objects";
        public const String Slideshow = "PowerPoint: Slideshow";
    }
}
