namespace Loupedeck.PowerPointBuilderPlugin
{
    using System;
    using System.Collections.Generic;

    // Not available on the Mac. Actions answer "Not on Mac" (shown on the device).
    //   Merge shapes, Selection Pane, Remove Background: PowerPoint for Mac's scripting has no command for them.
    public sealed partial class MacPowerPoint
    {
        // Features PowerPoint for Mac can't do; their buttons are shown crossed out.
        private static readonly HashSet<String> Unavailable = new HashSet<String>
        {
            Features.Merge, Features.SelectionPane, Features.RemoveBackground,
        };

        public Boolean IsAvailable(String feature) => !Unavailable.Contains(feature);

        public String Merge(MergeDef merge) => "Not on Mac";

        public String RemoveBackground() => "Not on Mac";

        public String ToggleSelectionPane() => "Not on Mac";
    }
}
