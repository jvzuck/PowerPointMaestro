namespace Loupedeck.PowerPointBuilderPlugin
{
    using System;
    using System.Collections.Generic;
    using System.Linq;

    // One entry per font on the New Text grid.
    // FaceName is what PowerPoint gets: "+mj-lt" / "+mn-lt" are PowerPoint's codes for the
    // theme's heading and body fonts, so those text boxes follow the deck's theme.
    public sealed record FontDef(String Key, String Name, String FaceName, Boolean IsTheme = false);

    public static class TextCatalog
    {
        // Order = order on the touch grid (11 per page beside Back). Edit freely:
        // FaceName must match the font's name exactly as PowerPoint's font menu shows it.
        public static readonly IReadOnlyList<FontDef> Fonts = new List<FontDef>
        {
            new("heading",  "Theme Heading",   "+mj-lt", IsTheme: true),
            new("body",     "Theme Body",      "+mn-lt", IsTheme: true),
            new("arial",    "Arial",           "Arial"),
            new("calibri",  "Calibri",         "Calibri"),
            new("segoe",    "Segoe UI",        "Segoe UI"),
            new("verdana",  "Verdana",         "Verdana"),
            new("trebuchet","Trebuchet",       "Trebuchet MS"),
            new("georgia",  "Georgia",         "Georgia"),
            new("times",    "Times New Roman", "Times New Roman"),
            new("garamond", "Garamond",        "Garamond"),
            new("courier",  "Courier New",     "Courier New"),
        };

        // The size dial steps through these (points).
        public static readonly IReadOnlyList<Single> Sizes = new List<Single>
        {
            8, 10, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 72, 96,
        };

        public const Int32 DefaultSizeIndex = 7; // 24 pt

        public static FontDef FindFont(String key) => Fonts.FirstOrDefault(f => f.Key == key);
    }
}
