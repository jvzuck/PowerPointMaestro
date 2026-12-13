namespace Loupedeck.PowerPointBuilderPlugin
{
    using System;
    using System.Threading;

    // One-press editing buttons. Each shows its icon; if something's wrong it shows a red
    // message ("Select 2+ shapes") for a few seconds, then goes back to its icon.
    public abstract class EditButton : PluginDynamicCommand
    {
        private const Int32 MessageMilliseconds = 2500;

        private readonly Func<IPowerPoint, String> _action;
        private readonly String _icon;
        private String _lastError;
        private Timer _clearTimer;

        protected EditButton(String displayName, String description, String icon, Func<IPowerPoint, String> action,
            String groupName = Groups.Objects, String feature = null)
            : base(displayName: displayName, description: description, groupName: groupName)
        {
            this._icon = icon;
            this._action = action;
            this._feature = feature;
        }

        private readonly String _feature;

        private Boolean Available => this._feature == null || Transform.PowerPoint.IsAvailable(this._feature);

        protected override void RunCommand(String actionParameter)
        {
            this._lastError = Transform.Run(this._action);
            this.ActionImageChanged();

            if (this._lastError != null)
            {
                this._clearTimer?.Dispose();
                this._clearTimer = new Timer(_ =>
                {
                    this._lastError = null;
                    this.ActionImageChanged();
                }, null, MessageMilliseconds, Timeout.Infinite);
            }
        }

        // The icon to show right now. Buttons that change with the selection override this.
        protected virtual String CurrentIcon => this._icon;

        // True for buttons whose icon depends on what's selected in PowerPoint.
        protected virtual Boolean WatchesSelection => false;

        private Boolean _watching;

        protected override BitmapImage GetCommandImage(String actionParameter, PluginImageSize imageSize)
        {
            if (this.WatchesSelection && !this._watching)
            {
                this._watching = true;
                SelectionWatcher.Subscribe(() => this.ActionImageChanged());
            }

            if (this._lastError != null)
            {
                return Icons.Message(this._lastError, imageSize);
            }

            return this.Available ? Icons.Read(this.CurrentIcon) : Icons.Unavailable(this.CurrentIcon, imageSize);
        }
    }

    public class BringToFrontCommand : EditButton
    {
        public BringToFrontCommand()
            : base("Bring to Front", "Bring the selected shapes to the front", "icon_front.png", p => p.BringToFront())
        {
        }
    }

    public class SendToBackCommand : EditButton
    {
        public SendToBackCommand()
            : base("Send to Back", "Send the selected shapes to the back", "icon_back.png", p => p.SendToBack())
        {
        }
    }

    // Groups the selection, or ungroups it when a single group is selected.
    // The icon switches to Ungroup as soon as you select a group.
    public class GroupCommand : EditButton
    {
        public GroupCommand()
            : base("Group / Ungroup", "Group the selected shapes, or ungroup a selected group", "icon_group.png", p => p.GroupOrUngroup())
        {
        }

        protected override Boolean WatchesSelection => true;

        protected override String CurrentIcon =>
            SelectionWatcher.Count == 1 && SelectionWatcher.IsGroup ? "icon_ungroup.png" : "icon_group.png";
    }

    public class UngroupCommand : EditButton
    {
        public UngroupCommand()
            : base("Ungroup", "Ungroup the selected group", "icon_ungroup.png", p => p.Ungroup())
        {
        }
    }

    // Duplicates the selected shapes, or the current slide when nothing is selected.
    // The icon shows which one will happen.
    public class DuplicateSlideCommand : EditButton
    {
        public DuplicateSlideCommand()
            : base("Duplicate", "Duplicate the selected shapes, or the slide if nothing is selected", "icon_duplicate_slide.png", p => p.Duplicate())
        {
        }

        protected override Boolean WatchesSelection => true;

        protected override String CurrentIcon =>
            SelectionWatcher.Count > 0 ? "icon_duplicate_object.png" : "icon_duplicate_slide.png";
    }

    public class InsertPictureCommand : EditButton
    {
        public InsertPictureCommand()
            : base("Insert Picture", "Insert a picture from a file (opens PowerPoint's dialog)", "icon_insert_picture.png", p => p.InsertPicture(), Groups.SlidesInsert)
        {
        }
    }

    public class InsertVideoCommand : EditButton
    {
        public InsertVideoCommand()
            : base("Insert Video", "Insert a video from a file (opens PowerPoint's dialog)", "icon_insert_video.png", p => p.InsertVideo(), Groups.SlidesInsert, Features.Video)
        {
        }
    }

    public class InsertAudioCommand : EditButton
    {
        public InsertAudioCommand()
            : base("Insert Audio", "Insert audio from a file (opens PowerPoint's dialog)", "icon_insert_audio.png", p => p.InsertAudio(), Groups.SlidesInsert, Features.Audio)
        {
        }
    }

    public class RemoveBackgroundCommand : EditButton
    {
        public RemoveBackgroundCommand()
            : base("Remove Background", "Open Remove Background for the selected picture", "icon_remove_bg.png", p => p.RemoveBackground(), feature: Features.RemoveBackground)
        {
        }
    }

    // Copy Format / Paste Format: PowerPoint's Format Painter without the paintbrush cursor.
    // Select the shape whose look you like, press Copy Format; select others, press Paste Format.
    public class CopyFormatCommand : EditButton
    {
        public CopyFormatCommand()
            : base("Copy Format", "Copy the selected shape's formatting", "icon_copy_format.png", p => p.CopyFormat())
        {
        }
    }

    public class PasteFormatCommand : EditButton
    {
        public PasteFormatCommand()
            : base("Paste Format", "Apply the copied formatting to the selected shapes", "icon_paste_format.png", p => p.PasteFormat())
        {
        }
    }

    // Name Object: opens PowerPoint's Selection Pane (press again to close it). The selected object
    // is highlighted there; double-click its name, or press F2, to rename it.
    public class NameObjectCommand : EditButton
    {
        public NameObjectCommand()
            : base("Name Object", "Open the Selection Pane to rename objects", "icon_name.png", p => p.ToggleSelectionPane(), feature: Features.SelectionPane)
        {
        }
    }
}
