namespace Loupedeck.PowerPointBuilderPlugin
{
    using System;

    // This class contains the plugin-level logic of the Loupedeck plugin.

    public class PowerPointBuilderPlugin : Plugin
    {
        // Gets a value indicating whether this is an API-only plugin.
        public override Boolean UsesApplicationApiOnly => true;

        // Gets a value indicating whether this is a Universal plugin or an Application plugin.
        // false = Application plugin, linked to PowerPoint (see PowerPointBuilderApplication).
        public override Boolean HasNoApplication => false;

        // Initializes a new instance of the plugin class.
        public PowerPointBuilderPlugin()
        {
            // Initialize the plugin log.
            PluginLog.Init(this.Log);

            // Initialize the plugin resources.
            PluginResources.Init(this.Assembly);
        }

        // This method is called when the plugin is loaded.
        public override void Load()
        {
        }

        // This method is called when the plugin is unloaded.
        public override void Unload()
        {
        }
    }
}
