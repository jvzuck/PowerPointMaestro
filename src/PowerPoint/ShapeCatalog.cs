namespace Loupedeck.PowerPointBuilderPlugin
{
    using System;
    using System.Collections.Generic;
    using System.Linq;

    // How a line item is drawn. Shapes use None.
    public enum LineStyle { None, Straight, Arrow, DoubleArrow, Dashed, Elbow, Curved }

    // The first screen of New Shape.
    public sealed record CategoryDef(String Key, String Name, String Icon);

    // One entry per shape or line offered on the device.
    // TypeId is PowerPoint's MsoAutoShapeType value (shapes only).
    // Width/Height are the default size in points (72 pt = 1 inch).
    public sealed record ShapeDef(String Key, String Name, String Category, Int32 TypeId, Single Width, Single Height, String Icon,
        LineStyle Line = LineStyle.None)
    {
        public Boolean IsLine => this.Line != LineStyle.None;
    }

    // One entry per color swatch.
    // ThemeIndex is PowerPoint's MsoThemeColorIndex (1-10), so the shape stays
    // linked to the deck's theme. ThemeIndex 0 means "No Fill" (shapes only).
    public sealed record ColorDef(String Key, String Name, Int32 ThemeIndex, Int32 FallbackRgb);

    public static class ShapeCatalog
    {
        public static readonly IReadOnlyList<CategoryDef> Categories = new List<CategoryDef>
        {
            new("basic",  "Basic",  "cat_basic.png"),
            new("arrows", "Arrows", "cat_arrows.png"),
            new("lines",  "Lines",  "cat_lines.png"),
        };

        // Order = order on the touch grid. The CT shows 11 per page next to the Back button;
        // anything beyond that spills onto a second page automatically.
        public static readonly IReadOnlyList<ShapeDef> Shapes = new List<ShapeDef>
        {
            // Basic
            new("rect",      "Rectangle",      "basic", 1,   144, 144, "shape_rect.png"),
            new("rrect",     "Rounded",        "basic", 5,   144, 144, "shape_rrect.png"),
            new("oval",      "Oval",           "basic", 9,   144, 144, "shape_oval.png"),
            new("triangle",  "Triangle",       "basic", 7,   144, 144, "shape_triangle.png"),
            new("rtriangle", "Right Triangle", "basic", 8,   144, 144, "shape_rtriangle.png"),
            new("diamond",   "Diamond",        "basic", 4,   144, 144, "shape_diamond.png"),
            new("pentagon",  "Pentagon",       "basic", 12,  150, 144, "shape_pentagon.png"),
            new("hexagon",   "Hexagon",        "basic", 10,  158, 144, "shape_hexagon.png"),
            new("octagon",   "Octagon",        "basic", 6,   144, 144, "shape_octagon.png"),
            new("star",      "Star",           "basic", 92,  144, 144, "shape_star.png"),
            new("callout",   "Callout",        "basic", 105, 216, 108, "shape_callout.png"),

            // Arrows
            new("arrow",      "Right",       "arrows", 33, 216, 108, "shape_arrow.png"),
            new("larrow",     "Left",        "arrows", 34, 216, 108, "shape_larrow.png"),
            new("uarrow",     "Up",          "arrows", 35, 108, 216, "shape_uarrow.png"),
            new("darrow",     "Down",        "arrows", 36, 108, 216, "shape_darrow.png"),
            new("lrarrow",    "Left-Right",  "arrows", 37, 252, 108, "shape_lrarrow.png"),
            new("udarrow",    "Up-Down",     "arrows", 38, 108, 252, "shape_udarrow.png"),
            new("chevron",    "Chevron",     "arrows", 52, 144, 108, "shape_chevron.png"),
            new("homeplate",  "Pentagon",    "arrows", 51, 216, 108, "shape_homeplate.png"),
            new("bent",       "Bent",        "arrows", 41, 144, 144, "shape_bent.png"),
            new("uturn",      "U-Turn",      "arrows", 42, 144, 144, "shape_uturn.png"),
            new("curved",     "Curved",      "arrows", 45, 72,  144, "shape_curved.png"),

            // Lines (TypeId unused; Width/Height = start-to-end span)
            new("line",     "Line",         "lines", 0, 216, 0,   "line_straight.png", LineStyle.Straight),
            new("aline",    "Arrow",        "lines", 0, 216, 0,   "line_arrow.png",    LineStyle.Arrow),
            new("dline",    "Double Arrow", "lines", 0, 216, 0,   "line_double.png",   LineStyle.DoubleArrow),
            new("dashed",   "Dashed",       "lines", 0, 216, 0,   "line_dashed.png",   LineStyle.Dashed),
            new("elbow",    "Elbow",        "lines", 0, 216, 108, "line_elbow.png",    LineStyle.Elbow),
            new("curve",    "Curved",       "lines", 0, 216, 108, "line_curved.png",   LineStyle.Curved),
        };

        // Fallback RGB values are Office's default theme, used only if the deck can't be read.
        public static readonly IReadOnlyList<ColorDef> Colors = new List<ColorDef>
        {
            new("accent1", "Accent 1", 5,  0x4472C4),
            new("accent2", "Accent 2", 6,  0xED7D31),
            new("accent3", "Accent 3", 7,  0xA5A5A5),
            new("accent4", "Accent 4", 8,  0xFFC000),
            new("accent5", "Accent 5", 9,  0x5B9BD5),
            new("accent6", "Accent 6", 10, 0x70AD47),
            new("dark1",   "Dark 1",   1,  0x000000),
            new("light1",  "Light 1",  2,  0xFFFFFF),
            new("dark2",   "Dark 2",   3,  0x44546A),
            new("light2",  "Light 2",  4,  0xE7E6E6),
            new("nofill",  "No Fill",  0,  0x000000),
        };

        public static IEnumerable<ShapeDef> InCategory(String category) => Shapes.Where(s => s.Category == category);

        public static CategoryDef FindCategory(String key) => Categories.FirstOrDefault(c => c.Key == key);

        public static ShapeDef FindShape(String key) => Shapes.FirstOrDefault(s => s.Key == key);

        public static ColorDef FindColor(String key) => Colors.FirstOrDefault(c => c.Key == key);
    }
}
