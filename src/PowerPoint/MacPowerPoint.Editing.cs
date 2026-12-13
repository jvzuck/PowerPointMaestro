namespace Loupedeck.PowerPointBuilderPlugin
{
    using System;
    using System.Collections.Generic;
    using System.Globalization;
    using System.Linq;
    using System.Threading.Tasks;

    // Mac editing features, written against PowerPoint for Mac's own scripting dictionary.
    // Option values (shape types, transitions, animations, theme colors...) are translated to their
    // AppleScript names with MacEnums, generated from that dictionary.
    public sealed partial class MacPowerPoint
    {
        // --- Script building blocks ------------------------------------------------------

        // Number as AppleScript wants it (always a dot for decimals).
        private static String N(Double value) => value.ToString("0.###", CultureInfo.InvariantCulture);

        // Text as an AppleScript string literal.
        private static String Q(String text) => "\"" + (text ?? String.Empty).Replace("\\", "\\\\").Replace("\"", "\\\"") + "\"";

        // Sets sld (current slide), slideW and slideH (slide size) - or returns "nodeck".
        private const String CurrentSlide = @"
if (count of document windows) is 0 then return ""nodeck""
set sld to slide of view of document window 1
set slideW to width of custom layout of sld
set slideH to height of custom layout of sld
";

        // Sets sel, rng (selected shapes), n (how many) and shps - or returns "nosel".
        // shps holds the same shapes looked up on the slide itself (by stacking position): PowerPoint
        // for Mac lets you read shapes through the selection, but changes must go through the slide.
        private const String Selected = @"
if (count of document windows) is 0 then return ""nodeck""
set sel to selection of document window 1
set selType to selection type of sel
if selType is not selection type shapes and selType is not selection type text then return ""nosel""
set rng to shape range of sel
set n to count of shapes of rng
if n is 0 then return ""nosel""
set sld to slide of view of document window 1
set shps to {}
repeat with i from 1 to n
    set end of shps to shape (z order position of shape i of rng) of sld
end repeat
";

        // Sets trs to the text to format: highlighted text, or all the text in the selected shapes.
        private const String SelectedText = @"
if (count of document windows) is 0 then return ""nodeck""
set sel to selection of document window 1
set selType to selection type of sel
set trs to {}
set sld to slide of view of document window 1
if selType is selection type text then
    set tr to text range of sel
    if text length of tr is 0 then set tr to text range of text frame of (shape (z order position of shape 1 of shape range of sel) of sld)
    set end of trs to tr
else if selType is selection type shapes then
    set rng to shape range of sel
    repeat with i from 1 to count of shapes of rng
        set shp to shape (z order position of shape i of rng) of sld
        if has text frame of shp then set end of trs to text range of text frame of shp
    end repeat
end if
if (count of trs) is 0 then return ""notext""
";

        private static String Edit(String script, Int32 timeoutMs = 5000)
        {
            var result = AppleScript.Run(AppleScript.TellPowerPoint(script + "\nreturn \"ok\""), out var error, timeoutMs);
            return InterpretEdit(result, error);
        }

        private static String InterpretEdit(String result, String error) => result switch
        {
            "nosel" => "Select a shape",
            "need2" => "Select 2+ shapes",
            "need3" => "Select 3+ to distribute",
            "notext" => "Select some text",
            "nogroup" => "Not a group",
            "onepic" => "Select one picture",
            "nopicture" => "Couldn't add the picture",
            "noformat" => "Copy a format first",
            "notable" => "Table: not on Mac",
            "cancel" => null,
            _ => Interpret(result, error),
        };

        // Runs a read-only script and returns its text, or null.
        private static String Read(String script) => AppleScript.Run(AppleScript.TellPowerPoint(script), out _);

        private static String ThemeName(Int32 themeIndex) => MacEnums.Name(MacEnums.ThemeColor, themeIndex);

        // Applies a theme color by setting its exact color. PowerPoint for Mac shows theme colors from
        // the wrong slot when they're set by theme index (blue comes out green) while still reporting
        // the color that was asked for, so the plugin reads the theme's real colors and sets those
        // directly. The trade-off: colors applied this way don't follow later theme changes.
        // Falls back to the theme index only if the theme's colors can't be read.
        //   target: e.g. "fill format of shp"; themeProperty/colorProperty: e.g. "fore color theme index"/"fore color"
        private String ThemeColorLines(String target, String themeProperty, String colorProperty, Int32 themeIndex)
        {
            var rgb = this.ThemeRgb(themeIndex);
            if (!rgb.HasValue)
            {
                return $"set {themeProperty} of {target} to {ThemeName(themeIndex)}";
            }

            return $"set {colorProperty} of {target} to {{{(rgb.Value >> 16) & 0xFF}, {(rgb.Value >> 8) & 0xFF}, {rgb.Value & 0xFF}}}";
        }

        // The theme's real colors (0xRRGGBB), read at most every few seconds.
        private static Int32[] _themeRgbCache;
        private static DateTime _themeRgbWhen;

        private Int32? ThemeRgb(Int32 themeIndex)
        {
            if (themeIndex < 1 || themeIndex > 10)
            {
                return null;
            }

            if (_themeRgbCache == null || (DateTime.UtcNow - _themeRgbWhen).TotalSeconds > 5)
            {
                _themeRgbCache = this.TryGetThemeColors(out var colors) ? colors : null;
                _themeRgbWhen = DateTime.UtcNow;
            }

            return _themeRgbCache?[themeIndex];
        }

        // --- Context ---------------------------------------------------------------------

        public EditContext GetContext(out Int32 count, out Boolean isGroup)
        {
            count = 0;
            isGroup = false;
            var result = Read(@"
if (count of slide show windows) > 0 then return ""show|0""
if (count of document windows) is 0 then return ""nodeck|0""
set sel to selection of document window 1
set selType to selection type of sel
if selType is selection type text then return ""text|1""
if selType is not selection type shapes then return ""slide|0""
set rng to shape range of sel
set n to count of shapes of rng
if n is 0 then return ""slide|0""
if n > 1 then return ""multi|"" & n
set shp to shape 1 of rng
set t to shape type of shp
if t is shape type group then return ""group|1""
if t is shape type picture or t is shape type linked picture then return ""picture|1""
if t is shape type place holder then
    try
        if contained type of place holder format of shp is shape type picture then return ""picture|1""
    end try
end if
if has text frame of shp then
    try
        if has text of text frame of shp then return ""text|1""
    end try
end if
return ""shape|1""");

            var parts = result?.Split('|');
            if (parts == null || parts.Length != 2)
            {
                return EditContext.NoDeck;
            }

            Int32.TryParse(parts[1], out count);
            isGroup = parts[0] == "group";
            return parts[0] switch
            {
                "show" => EditContext.Show,
                "slide" => EditContext.Slide,
                "text" => EditContext.Text,
                "multi" => EditContext.Multiple,
                "group" => EditContext.Group,
                "picture" => EditContext.Picture,
                "shape" => EditContext.Shape,
                _ => EditContext.NoDeck,
            };
        }

        public void GetSelectionState(out Int32 count, out Boolean isGroup) => this.GetContext(out count, out isGroup);

        public Int32 SelectionCount()
        {
            this.GetContext(out var count, out _);
            return count;
        }

        // --- Theme ------------------------------------------------------------------------

        public Boolean TryGetThemeColors(out Int32[] rgbByThemeIndex)
        {
            rgbByThemeIndex = new Int32[11];
            var result = Read(@"
set sch to theme color scheme of theme of slide master of active presentation
set outList to {}
repeat with i from 1 to 10
    set end of outList to (RGB of theme color i of sch) as text
end repeat
set AppleScript's text item delimiters to "",""
return outList as text");

            var parts = result?.Split(',');
            if (parts == null || parts.Length != 10)
            {
                return false;
            }

            for (var i = 0; i < 10; i++)
            {
                if (!Int32.TryParse(parts[i], out var bgr))
                {
                    return false;
                }

                rgbByThemeIndex[i + 1] = (bgr & 0xFF) << 16 | (bgr & 0xFF00) | ((bgr >> 16) & 0xFF); // 0xBBGGRR -> 0xRRGGBB
            }

            return true;
        }

        public Boolean TryGetThemeFontNames(out String heading, out String body)
        {
            heading = null;
            body = null;
            var result = Read(@"
set fs to theme font scheme of theme of slide master of active presentation
try
    return (name of theme font 1 of major theme font of fs) & ""|"" & (name of theme font 1 of minor theme font of fs)
end try
return """"");

            var parts = result?.Split('|');
            if (parts == null || parts.Length != 2 || parts[0].Length == 0)
            {
                return false;
            }

            heading = parts[0];
            body = parts[1];
            return true;
        }

        // --- New shape / text -------------------------------------------------------------------

        public String AddShape(ShapeDef shape, ColorDef color)
        {
            var theme = color.ThemeIndex == 0 ? null : ThemeName(color.ThemeIndex);
            String body;

            if (shape.IsLine)
            {
                if (shape.Line == LineStyle.Elbow || shape.Line == LineStyle.Curved)
                {
                    return "Not on Mac yet";
                }

                body = $@"
set newShape to make new line shape at end of sld with properties {{left position:(slideW - {N(shape.Width)}) / 2, top:slideH / 2, width:{N(shape.Width)}, height:0}}
set lf to line format of newShape
set line weight of lf to 2.25
{this.ThemeColorLines("lf", "fore color theme index", "fore color", color.ThemeIndex == 0 ? 1 : color.ThemeIndex)}
set end arrowhead style of lf to {(shape.Line is LineStyle.Arrow or LineStyle.DoubleArrow ? "triangle arrowhead" : "no arrowhead")}
set begin arrowhead style of lf to {(shape.Line == LineStyle.DoubleArrow ? "triangle arrowhead" : "no arrowhead")}
{(shape.Line == LineStyle.Dashed ? "set dash style of lf to line dash style dash" : "")}";
            }
            else
            {
                var typeName = MacEnums.Name(MacEnums.AutoShape, shape.TypeId);
                if (typeName == null)
                {
                    return "Not on Mac yet";
                }

                body = $@"
set newShape to make new shape at end of sld with properties {{auto shape type:{typeName}, left position:(slideW - {N(shape.Width)}) / 2, top:(slideH - {N(shape.Height)}) / 2, width:{N(shape.Width)}, height:{N(shape.Height)}}}
{(theme == null ? "set visible of fill format of newShape to false" : "set visible of fill format of newShape to true\n" + this.ThemeColorLines("fill format of newShape", "fore color theme index", "fore color", color.ThemeIndex))}";
            }

            return Edit(CurrentSlide + body + "\ntry\n    select newShape\nend try");
        }

        public String AddTextBox(FontDef font, Single size)
        {
            var fontLine = font.IsTheme
                ? $"try\n    set font name of font of tr to {Q(font.FaceName)}\nend try"
                : $"set font name of font of tr to {Q(font.FaceName)}";
            return Edit(CurrentSlide + $@"
set tb to make new text box at end of sld with properties {{left position:slideW / 2, top:slideH / 2, width:200, height:40}}
set word wrap of text frame of tb to false
set auto size of text frame of tb to shape to fit text
set tr to text range of text frame of tb
set content of tr to ""Text""
set font size of font of tr to {N(size)}
{fontLine}
set left position of tb to (slideW - (width of tb)) / 2
set top of tb to (slideH - (height of tb)) / 2
try
    select tb
end try");
        }

        public String ApplyWordArt(Int32 styleIndex)
        {
            var effect = MacEnums.Name(MacEnums.TextEffect, styleIndex);
            if (effect == null)
            {
                return "Not on Mac yet";
            }

            return Edit(@"
if (count of document windows) is 0 then return ""nodeck""
set sel to selection of document window 1
set selType to selection type of sel
set targets to {}
if selType is selection type shapes or selType is selection type text then
    set rng to shape range of sel
    set sld to slide of view of document window 1
    repeat with i from 1 to count of shapes of rng
        set shp to shape (z order position of shape i of rng) of sld
        if has text frame of shp then set end of targets to shp
    end repeat
end if
if (count of targets) is 0 then
    " + CurrentSlide.Replace("\n", "\n    ") + @"
    set tb to make new text box at end of sld with properties {left position:slideW / 2, top:slideH / 2, width:300, height:80}
    set word wrap of text frame of tb to false
    set auto size of text frame of tb to shape to fit text
    set content of text range of text frame of tb to ""Your Text""
    set font size of font of text range of text frame of tb to 60
    set left position of tb to (slideW - (width of tb)) / 2
    set top of tb to (slideH - (height of tb)) / 2
    set end of targets to tb
    try
        select tb
    end try
end if
repeat with shp in targets
    set wordart format of text frame of shp to " + effect + @"
end repeat");
        }

        // --- Arrange, group, align, delete, duplicate ----------------------------------------

        private static String ForEachSelected(String perShape) => Selected + $@"
repeat with i from 1 to n
    set shp to item i of shps
    {perShape.Replace("\n", "\n    ")}
end repeat";

        public String BringToFront() => Edit(ForEachSelected("z order shp z order position bring shape to front"));

        public String SendToBack() => Edit(ForEachSelected("z order shp z order position send shape to back"));

        public String Group() => Edit(Selected + @"
if n < 2 then return ""need2""
set grp to group rng
try
    select grp
end try");

        public String Ungroup() => Edit(Selected + @"
if shape type of shape 1 of rng is not shape type group then return ""nogroup""
ungroup rng");

        public String GroupOrUngroup()
        {
            this.GetContext(out var count, out var isGroup);
            return count == 1 && isGroup ? this.Ungroup() : this.Group();
        }

        public String Align(AlignDef align, Boolean toSlide)
        {
            var command = align.IsDistribute
                ? $"distribute rng distribute type {MacEnums.Name(MacEnums.Distribute, align.Command)} relative to slide rel"
                : $"align rng align type {MacEnums.Name(MacEnums.Align, align.Command)} relative to slide rel";
            return Edit(Selected + $@"
set rel to {(toSlide ? "true" : "false")}
if n is 1 then set rel to true
{(align.IsDistribute ? "if (not rel) and n < 3 then return \"need3\"" : "")}
{command}");
        }

        public String DeleteSelection() => Edit(Selected + @"
repeat with i from n to 1 by -1
    delete item i of shps
end repeat");

        public String Duplicate()
        {
            this.GetContext(out var count, out _);
            return count == 0 ? this.DuplicateSlide() : Edit(ForEachSelected("duplicate shp"));
        }

        // --- Fill and line -------------------------------------------------------------------

        public String SetFill(ColorDef color) => color.ThemeIndex == 0
            ? Edit(ForEachSelected("set visible of fill format of shp to false"))
            : Edit(ForEachSelected("set visible of fill format of shp to true\n" + this.ThemeColorLines("fill format of shp", "fore color theme index", "fore color", color.ThemeIndex)));

        public String SetFillTransparency(Single transparency) =>
            Edit(ForEachSelected($"set transparency of fill format of shp to {N(transparency)}"));

        public Single? GetFillTransparency() => ReadNumber(Selected + "return transparency of fill format of shape 1 of rng");

        public String SetLineColor(ColorDef color) => color.ThemeIndex == 0
            ? Edit(ForEachSelected("set line weight of line format of shp to 0\ntry\n    set transparency of line format of shp to 1\nend try"))
            : Edit(ForEachSelected("set transparency of line format of shp to 0\n" + this.ThemeColorLines("line format of shp", "fore color theme index", "fore color", color.ThemeIndex)));

        public String SetLineWeight(Single points) =>
            Edit(ForEachSelected($"set transparency of line format of shp to 0\nset line weight of line format of shp to {N(points)}"));

        public String SetLineDash(Int32 dashStyle) =>
            Edit(ForEachSelected($"set dash style of line format of shp to {MacEnums.Name(MacEnums.DashStyle, dashStyle) ?? "line dash style solid"}"));

        public Single? GetLineWeight() => ReadNumber(Selected + "return line weight of line format of shape 1 of rng");

        private static Single? ReadNumber(String script)
        {
            var result = Read(script);
            return Single.TryParse(result, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) ? value : null;
        }

        // --- Rotate, scale, size, move -------------------------------------------------------

        private String RotateNow(Single degrees) =>
            Edit(ForEachSelected($"set r to (rotation of shp) + ({N(degrees)})\nset r to r - 360 * (round (r / 360) rounding down)\nset rotation of shp to r"));

        public String ResetRotation() => Edit(ForEachSelected("set rotation of shp to 0"));

        // AppleScript has no sine/cosine, so for an off-center anchor the plugin reads the shapes,
        // does the math here, and writes the new rotation and position back.
        private String RotateAroundNow(Single degrees, Single anchorX, Single anchorY)
        {
            if (Math.Abs(anchorX - 0.5f) < 0.001f && Math.Abs(anchorY - 0.5f) < 0.001f)
            {
                return this.RotateNow(degrees);
            }

            return RotateAround(anchorX, anchorY, rotation => rotation + degrees);
        }

        public String ResetRotationAround(Single anchorX, Single anchorY) => RotateAround(anchorX, anchorY, _ => 0);

        private static String RotateAround(Single anchorX, Single anchorY, Func<Double, Double> newRotation)
        {
            var result = Read(Selected + @"
set outList to {}
repeat with i from 1 to n
    set shp to shape i of rng
    set end of outList to ((left position of shp) as text) & "","" & ((top of shp) as text) & "","" & ((width of shp) as text) & "","" & ((height of shp) as text) & "","" & ((rotation of shp) as text)
end repeat
set AppleScript's text item delimiters to "";""
return outList as text");

            if (result == null || result == "nosel" || result == "nodeck")
            {
                return result == null ? "PowerPoint said no" : InterpretEdit(result, null);
            }

            var updates = new List<String>();
            var index = 1;
            foreach (var item in result.Split(';'))
            {
                var v = item.Split(',').Select(s => Double.Parse(s, CultureInfo.InvariantCulture)).ToArray();
                Double left = v[0], top = v[1], width = v[2], height = v[3], rotation = v[4];
                var offsetX = (anchorX - 0.5) * width;
                var offsetY = (anchorY - 0.5) * height;
                var a = rotation * Math.PI / 180.0;
                var anchorOnSlideX = left + (width / 2) + (offsetX * Math.Cos(a)) - (offsetY * Math.Sin(a));
                var anchorOnSlideY = top + (height / 2) + (offsetX * Math.Sin(a)) + (offsetY * Math.Cos(a));
                var target = newRotation(rotation);
                var b = target * Math.PI / 180.0;
                var newLeft = anchorOnSlideX - ((offsetX * Math.Cos(b)) - (offsetY * Math.Sin(b))) - (width / 2);
                var newTop = anchorOnSlideY - ((offsetX * Math.Sin(b)) + (offsetY * Math.Cos(b))) - (height / 2);
                var normalized = ((target % 360) + 360) % 360;
                updates.Add($"set shp to item {index} of shps\nset rotation of shp to {N(normalized)}\nset left position of shp to {N(newLeft)}\nset top of shp to {N(newTop)}");
                index++;
            }

            return Edit(Selected + String.Join("\n", updates));
        }

        private String ScaleNow(Single factor) => Edit(ForEachSelected($@"set w to width of shp
set h to height of shp
set lockState to lock aspect ratio of shp
set lock aspect ratio of shp to false
set width of shp to w * {N(factor)}
set height of shp to h * {N(factor)}
set left position of shp to (left position of shp) - (w * {N(factor)} - w) / 2
set top of shp to (top of shp) - (h * {N(factor)} - h) / 2
set lock aspect ratio of shp to lockState"));

        private String ChangeSizeNow(Single dWidth, Single dHeight) => Edit(ForEachSelected($@"set lockState to lock aspect ratio of shp
set lock aspect ratio of shp to false
if {N(dWidth)} is not 0 then
    set w to width of shp
    set nw to w + ({N(dWidth)})
    if nw < 1 then set nw to 1
    set left position of shp to (left position of shp) - (nw - w) / 2
    set width of shp to nw
end if
if {N(dHeight)} is not 0 then
    set h to height of shp
    set nh to h + ({N(dHeight)})
    if nh < 1 then set nh to 1
    set top of shp to (top of shp) - (nh - h) / 2
    set height of shp to nh
end if
set lock aspect ratio of shp to lockState"));

        private String NudgeNow(Single dx, Single dy) => Edit(ForEachSelected(
            $"set left position of shp to (left position of shp) + ({N(dx)})\nset top of shp to (top of shp) + ({N(dy)})"));

        public Single? GetWidth() => CachedNumber("width", () => ReadNumber(Selected + "return width of shape 1 of rng"));

        public Single? GetHeight() => CachedNumber("height", () => ReadNumber(Selected + "return height of shape 1 of rng"));

        public String DescribeRotation() => Cached("rotation", () =>
        {
            var r = ReadNumber(Selected + "return rotation of shape 1 of rng");
            return r.HasValue ? $"{r.Value:0}°" : null;
        });

        public String DescribeSize() => Cached("size", this.DescribeSizeNow);

        private String DescribeSizeNow()
        {
            var result = Read(Selected + "return ((width of shape 1 of rng) as text) & \",\" & ((height of shape 1 of rng) as text)");
            var parts = result?.Split(',');
            if (parts == null || parts.Length != 2
                || !Double.TryParse(parts[0], NumberStyles.Float, CultureInfo.InvariantCulture, out var w)
                || !Double.TryParse(parts[1], NumberStyles.Float, CultureInfo.InvariantCulture, out var h))
            {
                return null;
            }

            return $"{w / 72:0.00} × {h / 72:0.00}";
        }

        // --- Select, name, copy/paste format ---------------------------------------------------

        private String SelectNow(Int32 delta) => Edit(CurrentSlide + $@"
set total to count of shapes of sld
if total is 0 then return ""ok""
set cur to 0
try
    set sel to selection of document window 1
    if selection type of sel is selection type shapes or selection type of sel is selection type text then
        set cur to z order position of shape 1 of shape range of sel
    end if
end try
if cur is 0 then
    if {delta} > 0 then
        set target to 1
    else
        set target to total
    end if
else
    set target to ((cur - 1 + ({delta}) + total) mod total) + 1
end if
select shape target of sld");

        public String DescribeSelectedName() => Cached("name", () => Read(Selected + "return name of shape 1 of rng") is String name && name != "nosel" && name != "nodeck" ? name : null);

        public String CopyFormat() => Edit(Selected + "pick up item 1 of shps");

        public String PasteFormat() => Edit(Selected + @"
try
    repeat with i from 1 to n
        apply item i of shps
    end repeat
on error
    return ""noformat""
end try");

        // --- Text formatting -----------------------------------------------------------------------

        private static String ForEachText(String perRange) => SelectedText + $@"
repeat with tr in trs
    {perRange.Replace("\n", "\n    ")}
end repeat";

        private static String ToggleFontProperty(String property) => Edit(SelectedText + $@"
set allOn to true
repeat with tr in trs
    if {property} of font of tr is not true then set allOn to false
end repeat
repeat with tr in trs
    set {property} of font of tr to (not allOn)
end repeat");

        public String ToggleBold() => ToggleFontProperty("bold");

        public String ToggleItalic() => ToggleFontProperty("italic");

        public String ToggleUnderline() => ToggleFontProperty("underline");

        public String AlignTextLeft() => Edit(ForEachText("set alignment of paragraph format of tr to paragraph align left"));

        public String AlignTextCenter() => Edit(ForEachText("set alignment of paragraph format of tr to paragraph align center"));

        public String AlignTextRight() => Edit(ForEachText("set alignment of paragraph format of tr to paragraph align right"));

        public String ToggleBullets() => Edit(ForEachText(
            "set bf to bullet format of paragraph format of tr\nset visible of bf to not (visible of bf)"));

        public String SetTextColor(ColorDef color) => Edit(ForEachText(this.ThemeColorLines("font of tr", "font color theme index", "font color", color.ThemeIndex)));

        private String FontSizeNow(Int32 diff) => Edit(ForEachText($@"set cur to (get font size of font of tr) as real
set s to (round cur) + ({diff})
if s < 4 then set s to 4
set font size of font of tr to s"));

        private String LineSpacingNow(Int32 diff) => Edit(ForEachText($@"set pf to paragraph format of tr
set line rule within of pf to true
set cur to (get space within of pf) as real
set sp to ((round (cur * 10)) + ({diff})) / 10
if sp < 0.5 then set sp to 0.5
if sp > 3 then set sp to 3
set space within of pf to sp"));

        public String DescribeFontSize() => Cached("fontsize", () =>
        {
            var size = ReadNumber(SelectedText + "return font size of font of item 1 of trs");
            return size.HasValue ? $"{size.Value:0.#} pt" : null;
        });

        public String DescribeLineSpacing() => Cached("spacing", () =>
        {
            var spacing = ReadNumber(SelectedText + "return space within of paragraph format of item 1 of trs");
            return spacing.HasValue ? $"{spacing.Value:0.0#} lines" : null;
        });

        // --- Slides ------------------------------------------------------------------------------

        public Boolean TryGetSlideTitles(out List<String> titles)
        {
            titles = new List<String>();
            var result = Read(@"
if (count of slide show windows) > 0 then
    set pres to presentation of slide show window 1
else
    if (count of presentations) is 0 then return """"
    set pres to active presentation
end if
set outList to {}
repeat with s in slides of pres
    set t to """"
    try
        repeat with ph in place holders of s
            set pt to placeholder type of ph
            if pt is placeholder type title placeholder or pt is placeholder type center title placeholder then
                set t to content of text range of text frame of ph
                exit repeat
            end if
        end repeat
    end try
    set AppleScript's text item delimiters to {return, linefeed, character id 11}
    set pieces to text items of t
    set AppleScript's text item delimiters to "" ""
    set end of outList to pieces as text
end repeat
set AppleScript's text item delimiters to linefeed
return outList as text");

            if (String.IsNullOrEmpty(result))
            {
                return false;
            }

            var lines = result.Split('\n');
            for (var i = 0; i < lines.Length; i++)
            {
                var title = lines[i].Trim();
                titles.Add(title.Length > 0 ? title : $"Slide {i + 1}");
            }

            return true;
        }

        public String DuplicateSlide() => Edit(CurrentSlide + @"
set idx to slide index of sld
duplicate sld
go to slide (view of document window 1) number (idx + 1)");

        // PowerPoint for Mac's scripting can't read a deck's own layout names, so New Slide offers the
        // standard layouts; PowerPoint matches each to the deck's corresponding layout.
        private static readonly (String Name, String Layout)[] MacLayouts =
        {
            ("Title Slide", "slide layout title slide"),
            ("Title and Content", "slide layout text slide"),
            ("Section Header", "slide layout section header"),
            ("Two Content", "slide layout two objects"),
            ("Comparison", "slide layout comparison"),
            ("Title Only", "slide layout title only"),
            ("Blank", "slide layout blank"),
            ("Content with Caption", "slide layout content with caption"),
            ("Picture with Caption", "slide layout picture with caption"),
        };

        public Boolean TryGetLayoutNames(out List<String> names)
        {
            names = MacLayouts.Select(l => l.Name).ToList();
            return true;
        }

        public String NewSlide(Int32 layoutIndex)
        {
            if (layoutIndex < 1 || layoutIndex > MacLayouts.Length)
            {
                return "Not on Mac yet";
            }

            var layout = MacLayouts[layoutIndex - 1].Layout;
            return Edit(CurrentSlide + $@"
set idx to slide index of sld
try
    make new slide at after sld with properties {{layout:{layout}}}
    set target to idx + 1
on error
    make new slide at end of active presentation with properties {{layout:{layout}}}
    set target to count of slides of active presentation
end try
go to slide (view of document window 1) number target");
        }

        public String SetTransition(Int32 effect)
        {
            var name = effect == 0 ? (MacEnums.Name(MacEnums.EntryEffect, 0) ?? "entry effect none") : MacEnums.Name(MacEnums.EntryEffect, effect);
            if (name == null)
            {
                return "Not on Mac yet";
            }

            // Slides are changed through the presentation (by slide number), not through the selection
            // or the view: PowerPoint for Mac reads through those but won't always change through them.
            return Edit(@"
if (count of document windows) is 0 then return ""nodeck""
set idxList to {}
try
    set sel to selection of document window 1
    if selection type of sel is selection type slides then
        set picked to slide index of slide range of sel
        if class of picked is list then
            set idxList to picked
        else
            set idxList to {picked}
        end if
    end if
end try
if idxList is {} then set idxList to {slide index of (slide of view of document window 1)}
repeat with idx in idxList
    set entry effect of slide show transition of slide (idx as integer) of active presentation to " + name + @"
end repeat");
        }

        // Adds a rows x columns table in the middle of the slide (same size rules as on Windows).
        // PowerPoint for Mac's dictionary has a "shape table" with row and column counts but doesn't
        // document creating one; if PowerPoint refuses, the button says so.
        public String InsertTable(Int32 rows, Int32 columns)
        {
            var result = Edit(CurrentSlide + $@"
set tblW to slideW * 0.85
if tblW > {columns} * 110 then set tblW to {columns} * 110
set tblH to slideH * 0.85
if tblH > {rows} * 30 then set tblH to {rows} * 30
set tbl to missing value
try
    set tbl to make new shape table at end of sld with properties {{number of rows:{rows}, number of columns:{columns}}}
end try
if tbl is missing value then return ""notable""
try
    set width of tbl to tblW
    set height of tbl to tblH
    set left position of tbl to (slideW - tblW) / 2
    set top of tbl to (slideH - tblH) / 2
end try
try
    select tbl
end try");
            return result;
        }

        // Asks for a picture file with the standard Mac file dialog, then adds it to the slide.
        // Runs in the background: the dialog waits for you, and the Loupedeck shouldn't.
        public String InsertPicture()
        {
            Task.Run(() => Edit("activate\n" + CurrentSlide + @"
try
    set f to choose file with prompt ""Insert Picture"" of type {""public.image""}
on error
    return ""cancel""
end try
try
    set pic to make new picture at end of sld with properties {file name:(POSIX path of f), left position:slideW / 4, top:slideH / 4}
    try
        select pic
    end try
on error
    return ""nopicture""
end try", timeoutMs: 600000));
            return null;
        }

        public String InsertVideo() => InsertMedia("Insert Video", "public.movie");

        public String InsertAudio() => InsertMedia("Insert Audio", "public.audio");

        // Asks for a video or audio file, then adds it to the slide. PowerPoint for Mac's dictionary
        // has media objects but doesn't document creating them, so this tries the two kinds it lists.
        // Runs in the background like Insert Picture, so a failure only shows up in the log.
        private static String InsertMedia(String prompt, String fileType)
        {
            Task.Run(() => Edit("activate\n" + CurrentSlide + $@"
try
    set f to choose file with prompt ""{prompt}"" of type {{""{fileType}""}}
on error
    return ""cancel""
end try
set mediaPath to POSIX path of f
set clip to missing value
try
    set clip to make new media2 object at end of sld with properties {{file name:mediaPath, left position:slideW / 4, top:slideH / 4}}
end try
if clip is missing value then
    try
        set clip to make new media object at end of sld with properties {{file name:mediaPath, left position:slideW / 4, top:slideH / 4}}
    end try
end if
if clip is missing value then error ""PowerPoint wouldn't add the media file""
try
    select clip
end try", timeoutMs: 600000));
            return null;
        }

        // --- Picture shape ------------------------------------------------------------------------

        // Crops the selected picture to the shape's proportions (centered, as large as possible, never
        // stretched), then gives it that outline. PowerPoint for Mac measures crops in the picture's
        // original size, so the script first finds the current scale (by briefly showing the picture at
        // 100%) and converts. The keyhole needs Merge Shapes, which the Mac can't script.
        public String ShapePicture(PictureShapeDef target)
        {
            if (target.IsKeyhole)
            {
                return "Not on Mac";
            }

            var shapeName = MacEnums.Name(MacEnums.AutoShape, target.TypeId);
            if (shapeName == null)
            {
                return "Not on Mac yet";
            }

            return Edit(Selected + $@"
if n is not 1 then return ""onepic""
set pic to item 1 of shps
set picType to shape type of pic
if picType is not shape type picture and picType is not shape type linked picture then return ""onepic""
set pf to picture format of pic
set cl to crop left of pf
set ct to crop top of pf
set cr to crop right of pf
set cb to crop bottom of pf
set lockState to lock aspect ratio of pic
set lock aspect ratio of pic to false
set w0 to width of pic
set h0 to height of pic
set l0 to left position of pic
set t0 to top of pic
scale width pic factor 1 relative to original size true scale scale from top left
scale height pic factor 1 relative to original size true scale scale from top left
set vw to width of pic
set vh to height of pic
set width of pic to w0
set height of pic to h0
set left position of pic to l0
set top of pic to t0
set sx to w0 / vw
set sy to h0 / vh
set aspect to {N(target.Aspect)}
if (w0 / h0) > aspect then
    set boxW to h0 * aspect
    set boxH to h0
else
    set boxW to w0
    set boxH to w0 / aspect
end if
set dx to ((w0 - boxW) / 2) / sx
set dy to ((h0 - boxH) / 2) / sy
set crop left of pf to cl + dx
set crop right of pf to cr + dx
set crop top of pf to ct + dy
set crop bottom of pf to cb + dy
set auto shape type of pic to {shapeName}
set lock aspect ratio of pic to lockState
try
    select pic
end try");
        }

        // --- Animation ---------------------------------------------------------------------------

        public String AddAnimation(AnimationDef animation, Int32 direction, Int32 trigger)
        {
            var fx = MacEnums.Name(MacEnums.AnimEffect, animation.EffectId);
            var first = MacEnums.Name(MacEnums.Trigger, trigger);
            if (fx == null || first == null)
            {
                return "Not on Mac yet";
            }

            var directionLines = String.Empty;
            if (direction != 0)
            {
                var dir = MacEnums.Name(MacEnums.AnimDirection, direction);
                var alternate = direction switch
                {
                    AnimationCatalog.DirTop => MacEnums.Name(MacEnums.AnimDirection, AnimationCatalog.DirDown),
                    AnimationCatalog.DirBottom => MacEnums.Name(MacEnums.AnimDirection, AnimationCatalog.DirUp),
                    _ => null,
                };
                directionLines = $"try\n    set direction of effect parameters of eff to {dir}\non error\n" +
                    (alternate != null ? $"    try\n        set direction of effect parameters of eff to {alternate}\n    end try\n" : "") +
                    "end try";
            }

            return Edit(ForEachSelected($@"if i is 1 then
    set eff to add effect (main sequence of timeline of (slide of view of document window 1)) for shp fx {fx} trigger {first}
else
    set eff to add effect (main sequence of timeline of (slide of view of document window 1)) for shp fx {fx} trigger with previous
end if
{(animation.Category == "exit" ? "set exit animation of eff to true" : "")}
{directionLines}"));
        }
    }
}
