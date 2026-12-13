namespace Loupedeck.PowerPointBuilderPlugin
{
    using System;
    using System.Collections.Generic;
    using System.Linq;

    // One button on a menu screen. Image null = a plain text button.
    public sealed record MenuItem(String Id, String Label, Func<PluginImageSize, BitmapImage> Image = null);

    // What a menu can ask of the folder showing it (a standalone folder or the PowerPoint Smart folder).
    public interface IMenuHost
    {
        IPowerPoint PowerPoint { get; }

        // Rebuild the current screen (after the menu changed step).
        void Refresh();

        // Redraw button images without changing the screen (e.g. moving a highlight).
        void RedrawButtons();

        // Show a red message button; tapping it returns to the menu.
        void ShowMessage(String message);

        // The menu finished its job: a standalone folder closes, the Smart folder goes back home.
        void Done();

        // Open another menu on top of this one (the Smart folder uses this for its sub-menus).
        void Open(Menu menu);

        // A dial's displayed value changed.
        void DialValueChanged(String dial);
    }

    // A touch menu: one or more screens of buttons, plus optional dials.
    // The same menu works on its own button (standalone folder) or inside the Smart folder.
    public abstract class Menu
    {
        public IMenuHost Host { get; set; }

        protected IPowerPoint PowerPoint => this.Host.PowerPoint;

        // Called each time the menu is shown from the start.
        public virtual void Open()
        {
        }

        // Buttons for the current step.
        public abstract IEnumerable<MenuItem> Items();

        // A button was tapped.
        public abstract void Pick(String id);

        // Back was pressed: go to the previous step and return true, or return false to leave the menu.
        public virtual Boolean Back() => false;

        // Dial names for the current step (none by default).
        public virtual IEnumerable<String> Dials() => Enumerable.Empty<String>();

        public virtual void Turn(String dial, Int32 diff)
        {
        }

        // Pressing a dial (none by default).
        public virtual void Press(String dial)
        {
        }

        public virtual String DialName(String dial) => dial;

        public virtual String DialValue(String dial) => null;

        public virtual BitmapImage DialImage(String dial) => null;

        // Runs a PowerPoint action: a problem shows as a message; on success, finish ends the menu.
        protected void Run(Func<IPowerPoint, String> action, Boolean finish)
        {
            var error = action(this.PowerPoint);
            if (error != null)
            {
                this.Host.ShowMessage(error);
            }
            else if (finish)
            {
                this.Host.Done();
            }
        }
    }
}
