namespace Loupedeck.PowerPointBuilderPlugin
{
    using System;
    using System.Collections.Generic;

    // Everything the plugin asks of PowerPoint. Two versions implement it:
    //   WindowsPowerPoint (PowerPointController*.cs) - talks to PowerPoint through COM
    //   MacPowerPoint (MacPowerPoint*.cs)          - talks to PowerPoint through AppleScript
    // Actions that return String return null on success, or a short message for the device.
    public interface IPowerPoint
    {
        // --- Feature availability
        // False for features this computer's PowerPoint can't do (keys in Features below); their
        // buttons are shown crossed out.
        Boolean IsAvailable(String feature);

        // --- Building, theme, presenting
        Boolean TryGetThemeColors(out Int32[] rgbByThemeIndex);
        String AddShape(ShapeDef shape, ColorDef color);
        String AddTextBox(FontDef font, Single size);
        Boolean TryGetThemeFontNames(out String heading, out String body);
        String RotateSelection(Single degrees);
        String ResetRotation();
        String ScaleSelection(Single factor);
        String DescribeRotation();
        String DescribeSize();
        String Next();
        String Previous();
        String NextSlide();
        String PreviousSlide();
        String EndShow();
        String ToggleBlack();
        String ToggleWhite();
        Boolean TryGetShowPosition(out Int32 current, out Int32 total);

        // --- Context and small selection actions
        EditContext GetContext(out Int32 count, out Boolean isGroup);
        String DeleteSelection();
        String Nudge(Single dx, Single dy);
        String GoToSlideRelative(Int32 delta);
        String DescribeSlidePosition();

        // --- Arrange, group, align, merge, fill, line
        String BringToFront();
        String SendToBack();
        String Group();
        String Ungroup();
        Int32 SelectionCount();
        String Align(AlignDef align, Boolean toSlide);
        String Merge(MergeDef merge);
        String SetFill(ColorDef color);
        String SetFillTransparency(Single transparency);
        Single? GetFillTransparency();
        String SetLineColor(ColorDef color);
        String SetLineWeight(Single points);
        String SetLineDash(Int32 dashStyle);
        Single? GetLineWeight();

        // --- Selection-aware actions, rotation anchor, table, WordArt, slideshow start
        void GetSelectionState(out Int32 count, out Boolean isGroup);
        String Duplicate();
        String GroupOrUngroup();
        String RotateSelectionAround(Single degrees, Single anchorX, Single anchorY);
        String ResetRotationAround(Single anchorX, Single anchorY);
        String InsertTable(Int32 rows, Int32 columns);
        String ApplyWordArt(Int32 styleIndex);
        String StartSlideShow(Boolean fromCurrent);

        // --- Format painter, select, size, text formatting, slide titles
        String CopyFormat();
        String PasteFormat();
        String ToggleSelectionPane();
        String SelectRelative(Int32 delta);
        String DescribeSelectedName();
        String ChangeSize(Single dWidth, Single dHeight);
        Single? GetWidth();
        Single? GetHeight();
        String ToggleBold();
        String ToggleItalic();
        String ToggleUnderline();
        String AlignTextLeft();
        String AlignTextCenter();
        String AlignTextRight();
        String ToggleBullets();
        String SetTextColor(ColorDef color);
        String ChangeFontSize(Int32 diff);
        String ChangeLineSpacing(Int32 diff);
        String DescribeFontSize();
        String DescribeLineSpacing();
        Boolean TryGetSlideTitles(out List<String> titles);
        String JumpToSlide(Int32 index);

        // --- Slides, transitions, PowerPoint dialogs
        String DuplicateSlide();
        Boolean TryGetLayoutNames(out List<String> names);
        String NewSlide(Int32 layoutIndex);
        String SetTransition(Int32 effect);
        String InsertPicture();
        String InsertVideo();
        String InsertAudio();
        String RemoveBackground();

        // --- Animation, picture shape
        String AddAnimation(AnimationDef animation, Int32 direction, Int32 trigger);
        String ShapePicture(PictureShapeDef target);
    }

    // Feature keys for IsAvailable.
    public static class Features
    {
        public const String Merge = "merge";
        public const String SelectionPane = "selectionpane";
        public const String RemoveBackground = "removebg";
        public const String Video = "video";
        public const String Audio = "audio";
        public const String Table = "table";
        public const String PictureShape = "pictureshape";
    }

    // Picks the right version for the computer the plugin is running on.
    public static class PowerPoints
    {
        public static IPowerPoint Create() => OperatingSystem.IsWindows() ? new WindowsPowerPoint() : new MacPowerPoint();
    }
}
