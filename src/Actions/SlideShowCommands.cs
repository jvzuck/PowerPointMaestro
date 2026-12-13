namespace Loupedeck.PowerPointBuilderPlugin
{
    using System;

    // Slideshow buttons that work with PowerPoint in the background (e.g. behind Zoom).
    // Because the plugin is API-only, these can be added to your Zoom profile too.
    // Each shows an icon, or a red message ("No slideshow running") if the last press failed.
    // The dial versions are in SlideShowDials.cs.

    internal static class SlideShow
    {
        private static readonly IPowerPoint PowerPoint = PowerPoints.Create();

        public static String Run(Func<IPowerPoint, String> action) =>
            action(PowerPoint);

        // "12/40", or null when no slideshow is running.
        public static String Position() =>
            PowerPoint.TryGetShowPosition(out var current, out var total)
                ? $"{current}/{total}"
                : null;
    }

    // Base for the five buttons: runs one action, then shows its icon or the error.
    public abstract class SlideShowButton : PluginDynamicCommand
    {
        private readonly Func<IPowerPoint, String> _action;
        private readonly String _icon;
        private String _lastError;

        protected SlideShowButton(String displayName, String description, String icon, Func<IPowerPoint, String> action)
            : base(displayName: displayName, description: description, groupName: Groups.Slideshow)
        {
            this._icon = icon;
            this._action = action;
        }

        protected override void RunCommand(String actionParameter)
        {
            this._lastError = SlideShow.Run(this._action);
            this.ActionImageChanged();
        }

        protected override BitmapImage GetCommandImage(String actionParameter, PluginImageSize imageSize) =>
            this._lastError != null ? Icons.Message(this._lastError, imageSize) : Icons.Read(this._icon);
    }

    public class NextCommand : SlideShowButton
    {
        public NextCommand() : base("Next", "Next build or slide (PowerPoint stays in the background)", "icon_next.png", p => p.Next())
        {
        }
    }

    public class PreviousCommand : SlideShowButton
    {
        public PreviousCommand() : base("Previous", "Previous build or slide (PowerPoint stays in the background)", "icon_previous.png", p => p.Previous())
        {
        }
    }

    public class NextSlideCommand : SlideShowButton
    {
        public NextSlideCommand() : base("Next Slide", "Jump to the next slide, skipping remaining builds", "icon_next_slide.png", p => p.NextSlide())
        {
        }
    }

    public class PreviousSlideCommand : SlideShowButton
    {
        public PreviousSlideCommand() : base("Previous Slide", "Jump to the previous slide", "icon_previous_slide.png", p => p.PreviousSlide())
        {
        }
    }

    public class BlackScreenCommand : SlideShowButton
    {
        public BlackScreenCommand() : base("Black Screen", "Toggle a black screen during the slideshow", "icon_black.png", p => p.ToggleBlack())
        {
        }
    }

    public class EndShowCommand : SlideShowButton
    {
        public EndShowCommand() : base("End Show", "End the slideshow", "icon_end_show.png", p => p.EndShow())
        {
        }
    }

    public class WhiteScreenCommand : SlideShowButton
    {
        public WhiteScreenCommand() : base("White Screen", "Toggle a white screen during the slideshow", "icon_white.png", p => p.ToggleWhite())
        {
        }
    }
}
