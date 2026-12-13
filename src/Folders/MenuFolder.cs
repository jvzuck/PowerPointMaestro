namespace Loupedeck.PowerPointBuilderPlugin
{
    using System;
    using System.Collections.Generic;
    using System.Linq;

    // A folder that shows menus (see Menus/Menu.cs). It draws its own navigation:
    //   top-left button: Back (previous step / previous menu) or Exit (leave the folder)
    //   long menus: 10 buttons per page plus a "More" button that pages through.
    // Assumes the 12-button touch area of the Loupedeck CT / Live.
    public abstract class MenuHostFolder : PluginDynamicFolder, IMenuHost
    {
        private const Int32 Slots = 12;
        private const String BackId = "__back";
        private const String MoreId = "__more";
        private const String MessageId = "__msg";
        private const String ExitId = "__exit";

        private readonly Stack<Menu> _stack = new Stack<Menu>();
        private List<MenuItem> _items = new List<MenuItem>();
        private Int32 _page;
        private String _message;

        protected MenuHostFolder(String displayName, String groupName)
        {
            // The docs say: set parameters only, run no other code in the constructor.
            this.DisplayName = displayName;
            this.GroupName = groupName;
        }

        public IPowerPoint PowerPoint { get; } = PowerPoints.Create();

        protected abstract String FolderIcon { get; }

        protected Menu Current => this._stack.Count > 0 ? this._stack.Peek() : null;

        protected Boolean IsAtRoot => this._stack.Count <= 1;

        // True: on the first screen the top-left button is a clearly different "Exit" button instead of
        // the Back arrow, so a Back press meant for a sub-menu that just finished doesn't leave the folder.
        protected virtual Boolean HasExitButton => false;

        // The menu shown when the folder opens.
        protected abstract Menu Root { get; }

        // --- IMenuHost -----------------------------------------------------------------

        public abstract void Done();

        public void Open(Menu menu)
        {
            menu.Host = this;
            this._stack.Push(menu);
            menu.Open();
            this.Rebuild();
        }

        public void Refresh() => this.Rebuild();

        public void RedrawButtons()
        {
            foreach (var item in this._items)
            {
                this.CommandImageChanged(item.Id);
            }
        }

        public void ShowMessage(String message)
        {
            this._message = message;
            this.ButtonActionNamesChanged();
        }

        public void DialValueChanged(String dial) => this.AdjustmentValueChanged(dial);

        // Goes back to the first menu (used by the Smart folder after a sub-menu finishes).
        protected void PopToRoot()
        {
            while (this._stack.Count > 1)
            {
                this._stack.Pop();
            }

            this.Current?.Open();
            this.Rebuild();
        }

        private void Rebuild()
        {
            this._message = null;
            this._page = 0;
            this._items = this.Current?.Items().ToList() ?? new List<MenuItem>();
            this.ButtonActionNamesChanged();
            this.EncoderActionNamesChanged();
        }

        // --- Plugin service plumbing ------------------------------------------------------

        public override PluginDynamicFolderNavigation GetNavigationArea(DeviceType _) => PluginDynamicFolderNavigation.None;

        public override BitmapImage GetButtonImage(PluginImageSize imageSize) => Icons.Read(this.FolderIcon);

        public override Boolean Activate()
        {
            this._stack.Clear();
            var root = this.Root;
            root.Host = this;
            this._stack.Push(root);
            root.Open();
            this._message = null;
            this._page = 0;
            this._items = root.Items().ToList();
            return base.Activate();
        }

        public override Boolean Deactivate()
        {
            this._message = null;
            return base.Deactivate();
        }

        public override IEnumerable<String> GetButtonPressActionNames(DeviceType deviceType)
        {
            if (this._message != null)
            {
                return new List<String> { this.CreateCommandName(MessageId) };
            }

            // Top-left: Exit at the very start, otherwise Back.
            var names = new List<String>();
            var canGoBack = !this.IsAtRoot || this.CurrentCanStepBack();
            names.Add(canGoBack ? this.CreateCommandName(BackId)
                : this.HasExitButton ? this.CreateCommandName(ExitId)
                : PluginDynamicFolder.NavigateUpActionName);

            var room = Slots - 1;
            if (this._items.Count <= room)
            {
                names.AddRange(this._items.Select(i => this.CreateCommandName(i.Id)));
                return names;
            }

            var perPage = room - 1;
            var pages = (this._items.Count + perPage - 1) / perPage;
            this._page %= pages;
            names.AddRange(this._items.Skip(this._page * perPage).Take(perPage).Select(i => this.CreateCommandName(i.Id)));
            names.Add(this.CreateCommandName(MoreId));
            return names;
        }

        public override void RunCommand(String actionParameter)
        {
            switch (actionParameter)
            {
                case MessageId:
                    this._message = null;
                    this.ButtonActionNamesChanged();
                    return;

                case MoreId:
                    this._page++;
                    this.ButtonActionNamesChanged();
                    return;

                case BackId:
                    this.GoBack();
                    return;

                case ExitId:
                    this.Close();
                    return;
            }

            if (actionParameter.StartsWith("press:"))
            {
                this.Current?.Press(actionParameter.Substring(6));
                return;
            }

            if (this._items.Any(i => i.Id == actionParameter))
            {
                this.Current.Pick(actionParameter);
            }
        }

        private void GoBack()
        {
            if (this.Current != null && this.Current.Back())
            {
                this.Rebuild();
                return;
            }

            if (this._stack.Count > 1)
            {
                this._stack.Pop();
                this.Rebuild();
            }
            else
            {
                this.Close();
            }
        }

        // Whether the current menu is past its first step (so Back should step back, not exit).
        private Boolean CurrentCanStepBack() => this.Current is IStepMenu step && step.CanStepBack;

        public override String GetCommandDisplayName(String actionParameter, PluginImageSize imageSize) =>
            actionParameter switch
            {
                MessageId => this._message,
                BackId => "Back",
                ExitId => "Exit",
                MoreId => "More",
                _ => this._items.FirstOrDefault(i => i.Id == actionParameter)?.Label,
            };

        public override BitmapImage GetCommandImage(String actionParameter, PluginImageSize imageSize)
        {
            switch (actionParameter)
            {
                case MessageId:
                    return Icons.Message(this._message, imageSize);
                case BackId:
                    return Icons.Read("nav_back.png");
                case ExitId:
                    return Icons.Read("nav_exit.png");
                case MoreId:
                    var perPage = Slots - 2;
                    var pages = (this._items.Count + perPage - 1) / perPage;
                    return Icons.Label($"More\n{(this._page % pages) + 1}/{pages}", imageSize, Icons.ButtonGray);
            }

            var item = this._items.FirstOrDefault(i => i.Id == actionParameter);
            if (item == null)
            {
                return null;
            }

            return item.Image != null ? item.Image(imageSize) : Icons.Label(item.Label, imageSize, Icons.ButtonGray);
        }

        // --- Dials ----------------------------------------------------------------------------

        public override IEnumerable<String> GetEncoderRotateActionNames(DeviceType deviceType) =>
            this.Current?.Dials().Select(d => this.CreateAdjustmentName(d)).ToList() ?? new List<String>();

        public override IEnumerable<String> GetEncoderPressActionNames(DeviceType deviceType) =>
            this.Current?.Dials().Select(d => this.CreateCommandName("press:" + d)).ToList() ?? new List<String>();

        public override void ApplyAdjustment(String actionParameter, Int32 diff) => this.Current?.Turn(actionParameter, diff);

        public override String GetAdjustmentDisplayName(String actionParameter, PluginImageSize imageSize) => this.Current?.DialName(actionParameter);

        public override String GetAdjustmentValue(String actionParameter) => this.Current?.DialValue(actionParameter);

        public override BitmapImage GetAdjustmentImage(String actionParameter, PluginImageSize imageSize) => this.Current?.DialImage(actionParameter);
    }

    // Menus with several steps (e.g. category -> shape -> color) implement this so the
    // top-left button shows Back instead of Exit once they're past their first step.
    public interface IStepMenu
    {
        Boolean CanStepBack { get; }
    }

    // A standalone folder showing one menu. Finishing the menu closes the folder.
    public abstract class MenuFolder : MenuHostFolder
    {
        private readonly Menu _menu;
        private readonly String _icon;
        private readonly String _feature;

        protected MenuFolder(String displayName, String icon, Menu menu, String groupName, String feature = null)
            : base(displayName, groupName)
        {
            this._menu = menu;
            this._icon = icon;
            this._feature = feature;
        }

        // Crossed out where this computer's PowerPoint can't do the feature.
        public override BitmapImage GetButtonImage(PluginImageSize imageSize) =>
            this._feature == null || this.PowerPoint.IsAvailable(this._feature)
                ? Icons.Read(this._icon)
                : Icons.Unavailable(this._icon, imageSize);

        protected override String FolderIcon => this._icon;

        protected override Menu Root => this._menu;

        public override void Done() => this.Close();
    }
}
