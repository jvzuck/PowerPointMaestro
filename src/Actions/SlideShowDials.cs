namespace Loupedeck.PowerPointBuilderPlugin
{
    using System;

    // Dial versions of the slideshow controls. Turn right = forward, left = back.
    // The dial's display shows the slide position ("12/40") or a problem message.
    // Like the buttons, they work with PowerPoint in the background and can go in your Zoom profile.

    public abstract class SlideShowDial : PluginDynamicAdjustment
    {
        // A fast spin can report several ticks at once; cap it so you never fly through the deck.
        private const Int32 MaxStepsPerTurn = 3;

        private readonly Func<IPowerPoint, String> _forward;
        private readonly Func<IPowerPoint, String> _back;
        private readonly String _icon;
        private String _lastError;

        protected SlideShowDial(String displayName, String description, String icon, Boolean hasReset,
            Func<IPowerPoint, String> forward, Func<IPowerPoint, String> back)
            : base(displayName: displayName, description: description, groupName: Groups.Slideshow, hasReset: hasReset)
        {
            this._icon = icon;
            this._forward = forward;
            this._back = back;
        }

        protected override void ApplyAdjustment(String actionParameter, Int32 diff)
        {
            var steps = Math.Min(Math.Abs(diff), MaxStepsPerTurn);
            var action = diff > 0 ? this._forward : this._back;
            for (var i = 0; i < steps; i++)
            {
                this._lastError = SlideShow.Run(action);
                if (this._lastError != null)
                {
                    break;
                }
            }

            this.AdjustmentValueChanged();
        }

        protected void ShowResult(String error)
        {
            this._lastError = error;
            this.AdjustmentValueChanged();
        }

        protected override String GetAdjustmentValue(String actionParameter) => this._lastError ?? SlideShow.Position() ?? "No show";

        protected override BitmapImage GetAdjustmentImage(String actionParameter, PluginImageSize imageSize) => Icons.Read(this._icon);
    }

    // Steps through builds and slides, like a clicker. Pressing the dial toggles a black screen.
    public class SlideStepDial : SlideShowDial
    {
        public SlideStepDial()
            : base("Next / Previous (dial)", "Turn to step through builds and slides; press for black screen", "dial_step.png", hasReset: true,
                p => p.Next(), p => p.Previous())
        {
        }

        protected override void RunCommand(String actionParameter) => this.ShowResult(SlideShow.Run(p => p.ToggleBlack()));
    }

    // Jumps whole slides, skipping builds and hidden slides.
    public class SlideJumpDial : SlideShowDial
    {
        public SlideJumpDial()
            : base("Next / Previous Slide (dial)", "Turn to jump whole slides, skipping builds", "dial_slide.png", hasReset: false,
                p => p.NextSlide(), p => p.PreviousSlide())
        {
        }
    }
}
