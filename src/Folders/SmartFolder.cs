namespace Loupedeck.PowerPointBuilderPlugin
{
    using System;
    using System.Collections.Generic;
    using System.Linq;

    // PowerPoint Smart: one folder whose buttons and dials follow what you're doing in PowerPoint.
    // Put it on a button in your PowerPoint profile and work from it:
    //   nothing selected -> insert / slide actions      one shape -> fill, line, align, animate...
    //   text -> + WordArt      picture -> picture shape, remove background...
    //   group -> ungroup...    several shapes -> group, align, merge...    slideshow -> show controls
    // Sub-menus (Fill, Align, ...) open inside it; finishing one, or Back, returns to the main screen,
    // which then updates as your selection changes.
    public class SmartFolder : MenuHostFolder
    {
        private readonly SmartHomeMenu _home = new SmartHomeMenu();
        private Boolean _active;
        private Boolean _subscribed;

        public SmartFolder() : base("PowerPoint Smart", Groups.Smart)
        {
        }

        protected override String FolderIcon => "folder_smart.png";

        protected override Menu Root => this._home;

        protected override Boolean HasExitButton => true;

        public override void Done() => this.PopToRoot();

        public override Boolean Activate()
        {
            this._active = true;
            if (!this._subscribed)
            {
                this._subscribed = true;
                SelectionWatcher.Subscribe(this.OnSelectionChanged);
            }

            return base.Activate();
        }

        public override Boolean Deactivate()
        {
            this._active = false;
            return base.Deactivate();
        }

        // The main screen follows the selection; a sub-menu that's open is left alone.
        private void OnSelectionChanged()
        {
            if (this._active && this.IsAtRoot && this._home.ContextChanged())
            {
                this.Refresh();
            }
        }
    }

    // The Smart folder's main screen: different buttons and dials for each context.
    public class SmartHomeMenu : Menu
    {
        // Sub-menus are kept, so dial settings (text size, table size, animation start...) are remembered.
        private readonly AlignMenu _align = new AlignMenu();
        private readonly MergeMenu _merge = new MergeMenu();
        private readonly PictureShapeMenu _pictureShape = new PictureShapeMenu();
        private readonly FillMenu _fill = new FillMenu();
        private readonly LineMenu _line = new LineMenu();
        private readonly AnimationMenu _animation = new AnimationMenu();
        private readonly RotatePointMenu _rotatePoint = new RotatePointMenu();
        private readonly NewShapeMenu _newShape = new NewShapeMenu();
        private readonly NewTextMenu _newText = new NewTextMenu();
        private readonly WordArtMenu _wordArt = new WordArtMenu();
        private readonly TableMenu _table = new TableMenu();
        private readonly NewSlideMenu _newSlide = new NewSlideMenu();
        private readonly TransitionMenu _transition = new TransitionMenu();
        private readonly SlideShowMenu _slideShow = new SlideShowMenu();
        private readonly TextMenu _text = new TextMenu();
        private readonly JumpMenu _jump = new JumpMenu();

        private EditContext _context = EditContext.NoDeck;
        private List<Entry> _entries = new List<Entry>();

        // A main-screen button: either runs an action or opens a sub-menu.
        private sealed record Entry(String Id, String Label, String Icon, Func<IPowerPoint, String> Action = null, Menu SubMenu = null, String Feature = null);

        public override void Open() => this.ReadContext();

        // Re-reads the context; true if it changed (the screen then needs rebuilding).
        public Boolean ContextChanged()
        {
            var before = this._context;
            this.ReadContext();
            return before != this._context;
        }

        private void ReadContext()
        {
            this._context = this.PowerPoint.GetContext(out _, out _);
            this._entries = this.EntriesFor(this._context).ToList();
        }

        public override IEnumerable<MenuItem> Items() =>
            this._entries.Select(e => new MenuItem(e.Id, e.Label, e.Icon == null ? null : (Func<PluginImageSize, BitmapImage>)(size =>
                this.Available(e) ? Icons.Read(e.Icon) : Icons.Unavailable(e.Icon, size))));

        private Boolean Available(Entry e) => e.Feature == null || this.PowerPoint.IsAvailable(e.Feature);

        public override void Pick(String id)
        {
            var entry = this._entries.FirstOrDefault(e => e.Id == id);
            if (entry != null && !this.Available(entry))
            {
                this.Host.ShowMessage("Not on Mac");
                return;
            }

            if (entry?.SubMenu != null)
            {
                this.Host.Open(entry.SubMenu);
            }
            else if (entry?.Action != null)
            {
                this.Run(entry.Action, finish: false);
            }
        }

        // --- Buttons per context ------------------------------------------------------------

        private IEnumerable<Entry> EntriesFor(EditContext context)
        {
            switch (context)
            {
                case EditContext.Show:
                    yield return new Entry("next", "Next", "icon_next.png", p => p.Next());
                    yield return new Entry("prev", "Previous", "icon_previous.png", p => p.Previous());
                    yield return new Entry("nextslide", "Next Slide", "icon_next_slide.png", p => p.NextSlide());
                    yield return new Entry("prevslide", "Previous Slide", "icon_previous_slide.png", p => p.PreviousSlide());
                    yield return new Entry("black", "Black Screen", "icon_black.png", p => p.ToggleBlack());
                    yield return new Entry("white", "White Screen", "icon_white.png", p => p.ToggleWhite());
                    yield return new Entry("end", "End Show", "icon_end_show.png", p => p.EndShow());
                    yield return new Entry("jump", "Jump to Slide", "folder_jump.png", SubMenu: this._jump);
                    yield break;

                case EditContext.NoDeck:
                    yield return new Entry("nodeck", "Open a deck", null);
                    yield break;

                case EditContext.Slide:
                    yield return new Entry("newshape", "New Shape", "folder_shape.png", SubMenu: this._newShape);
                    yield return new Entry("newtext", "New Text", "folder_text.png", SubMenu: this._newText);
                    yield return new Entry("picture", "Insert Picture", "icon_insert_picture.png", p => p.InsertPicture());
                    yield return new Entry("table", "Insert Table", "folder_table.png", SubMenu: this._table, Feature: Features.Table);
                    yield return new Entry("wordart", "WordArt", "folder_wordart.png", SubMenu: this._wordArt);
                    yield return new Entry("newslide", "New Slide", "folder_new_slide.png", SubMenu: this._newSlide);
                    yield return new Entry("dupslide", "Duplicate Slide", "icon_duplicate_slide.png", p => p.DuplicateSlide());
                    yield return new Entry("jump", "Jump to Slide", "folder_jump.png", SubMenu: this._jump);
                    yield return new Entry("transition", "Transition", "folder_transition.png", SubMenu: this._transition);
                    yield return new Entry("show", "Slide Show", "folder_slideshow.png", SubMenu: this._slideShow);
                    yield return new Entry("video", "Insert Video", "icon_insert_video.png", p => p.InsertVideo(), Feature: Features.Video);
                    yield return new Entry("audio", "Insert Audio", "icon_insert_audio.png", p => p.InsertAudio(), Feature: Features.Audio);
                    yield break;
            }

            // Something is selected.
            if (context == EditContext.Text)
            {
                yield return new Entry("text", "Text", "folder_text_format.png", SubMenu: this._text);
            }

            if (context == EditContext.Picture)
            {
                yield return new Entry("pshape", "Picture Shape", "folder_picture_shape.png", SubMenu: this._pictureShape, Feature: Features.PictureShape);
                yield return new Entry("removebg", "Remove Background", "icon_remove_bg.png", p => p.RemoveBackground(), Feature: Features.RemoveBackground);
            }
            else if (context == EditContext.Multiple)
            {
                yield return new Entry("group", "Group", "icon_group.png", p => p.Group());
                yield return new Entry("merge", "Merge Shapes", "folder_merge.png", SubMenu: this._merge, Feature: Features.Merge);
            }
            else if (context == EditContext.Group)
            {
                yield return new Entry("ungroup", "Ungroup", "icon_ungroup.png", p => p.Ungroup());
            }

            if (context != EditContext.Picture)
            {
                yield return new Entry("fill", "Fill", "folder_fill.png", SubMenu: this._fill);
            }

            yield return new Entry("line", "Line", "folder_line.png", SubMenu: this._line);

            if (context == EditContext.Text)
            {
                yield return new Entry("wordart", "WordArt", "folder_wordart.png", SubMenu: this._wordArt);
            }

            yield return new Entry("align", "Align", "folder_align.png", SubMenu: this._align);
            yield return new Entry("animation", "Animation", "folder_animation.png", SubMenu: this._animation);
            yield return new Entry("copyformat", "Copy Format", "icon_copy_format.png", p => p.CopyFormat());
            yield return new Entry("pasteformat", "Paste Format", "icon_paste_format.png", p => p.PasteFormat());
            yield return new Entry("front", "Bring to Front", "icon_front.png", p => p.BringToFront());
            yield return new Entry("back", "Send to Back", "icon_back.png", p => p.SendToBack());
            yield return new Entry("duplicate", "Duplicate", "icon_duplicate_object.png", p => p.Duplicate());
            yield return new Entry("rotatepoint", "Rotate Point", "folder_rotate_point.png", SubMenu: this._rotatePoint);

            yield return new Entry("name", "Name Object", "icon_name.png", p => p.ToggleSelectionPane(), Feature: Features.SelectionPane);

            yield return new Entry("delete", "Delete", "icon_delete.png", p => p.DeleteSelection());
        }

        // --- Dials per context ------------------------------------------------------------------

        private const String StepDial = "step";
        private const String JumpDial = "jump";
        private const String SlideDial = "slide";
        private const String RotateDial = "rotate";
        private const String ScaleDial = "scale";
        private const String SelectDial = "select";
        private const String WidthDial = "width";
        private const String HeightDial = "height";
        private const String MoveDial = "move";

        private Boolean _moveVertical; // the Move dial's axis; press the dial to switch

        private Boolean HasSelection => this._context is EditContext.Shape or EditContext.Text or EditContext.Picture
            or EditContext.Group or EditContext.Multiple;

        public override IEnumerable<String> Dials()
        {
            if (this._context == EditContext.Show)
            {
                return new[] { StepDial, JumpDial };
            }

            if (this._context == EditContext.Slide)
            {
                return new[] { SlideDial, SelectDial };
            }

            return this.HasSelection
                ? new[] { SelectDial, RotateDial, ScaleDial, WidthDial, HeightDial, MoveDial }
                : Array.Empty<String>();
        }

        public override void Turn(String dial, Int32 diff)
        {
            var p = this.PowerPoint;
            switch (dial)
            {
                case StepDial:
                    StepRepeated(diff, () => diff > 0 ? p.Next() : p.Previous());
                    break;
                case JumpDial:
                    StepRepeated(diff, () => diff > 0 ? p.NextSlide() : p.PreviousSlide());
                    break;
                case SlideDial:
                    p.GoToSlideRelative(Math.Clamp(diff, -3, 3));
                    break;
                case RotateDial:
                    p.RotateSelectionAround(diff * 1f, Transform.AnchorX, Transform.AnchorY);
                    break;
                case ScaleDial:
                    p.ScaleSelection((Single)Math.Pow(1.02, diff));
                    break;
                case SelectDial:
                    p.SelectRelative(Math.Sign(diff)); // the main screen then follows the new selection
                    break;
                case WidthDial:
                    p.ChangeSize(diff, 0);
                    break;
                case HeightDial:
                    p.ChangeSize(0, diff);
                    break;
                case MoveDial:
                    p.Nudge(this._moveVertical ? 0 : diff, this._moveVertical ? diff : 0);
                    break;
            }

            this.Host.DialValueChanged(dial);
        }

        // Pressing a dial: Step = black screen, Rotate = back to 0°, Move = switch ←→ / ↑↓.
        public override void Press(String dial)
        {
            if (dial == StepDial)
            {
                this.PowerPoint.ToggleBlack();
            }
            else if (dial == RotateDial)
            {
                this.PowerPoint.ResetRotationAround(Transform.AnchorX, Transform.AnchorY);
                this.Host.DialValueChanged(dial);
            }
            else if (dial == MoveDial)
            {
                this._moveVertical = !this._moveVertical;
                this.Host.DialValueChanged(dial);
            }
        }

        private static void StepRepeated(Int32 diff, Func<String> step)
        {
            for (var i = 0; i < Math.Min(Math.Abs(diff), 3); i++)
            {
                if (step() != null)
                {
                    break;
                }
            }
        }

        public override String DialName(String dial) => dial switch
        {
            StepDial => "Next / Prev",
            JumpDial => "Slides",
            SlideDial => "Slide",
            RotateDial => "Rotate",
            ScaleDial => "Scale",
            SelectDial => "Select",
            WidthDial => "Width",
            HeightDial => "Height",
            MoveDial => "Move",
            _ => dial,
        };

        public override String DialValue(String dial)
        {
            var p = this.PowerPoint;
            switch (dial)
            {
                case StepDial:
                case JumpDial:
                    return p.TryGetShowPosition(out var current, out var total) ? $"{current}/{total}" : null;
                case SlideDial:
                    return p.DescribeSlidePosition();
                case RotateDial:
                    var rotation = p.DescribeRotation();
                    return rotation == null || Transform.AnchorName == "Center" ? rotation : $"{rotation} · {Transform.AnchorName}";
                case ScaleDial:
                    return p.DescribeSize();
                case SelectDial:
                    return p.DescribeSelectedName() ?? "—";
                case WidthDial:
                    return Transform.Inches(p.GetWidth());
                case HeightDial:
                    return Transform.Inches(p.GetHeight());
                case MoveDial:
                    return this._moveVertical ? "↑↓ (press: ←→)" : "←→ (press: ↑↓)";
                default:
                    return null;
            }
        }

        public override BitmapImage DialImage(String dial) => dial switch
        {
            StepDial => Icons.Read("dial_step.png"),
            JumpDial or SlideDial => Icons.Read("dial_slide.png"),
            RotateDial => Icons.Read("dial_rotate.png"),
            ScaleDial => Icons.Read("dial_scale.png"),
            SelectDial => Icons.Read("dial_select.png"),
            WidthDial => Icons.Read("dial_width.png"),
            HeightDial => Icons.Read("dial_height.png"),
            MoveDial => Icons.Read(this._moveVertical ? "dial_move_v.png" : "dial_move_h.png"),
            _ => null,
        };
    }
}
