namespace Loupedeck.PowerPointBuilderPlugin
{
    using System;
    using System.Threading;

    // Checks PowerPoint's selection regularly so buttons can change with it
    // (Group <-> Ungroup, Duplicate Slide <-> Duplicate Object, the Smart folder's context). It only starts once a button
    // that needs it is shown, and each check is one quick call to the running PowerPoint.
    internal static class SelectionWatcher
    {
        // Twice a second on Windows (COM calls are quick); less often on the Mac, where each check
        // runs a small AppleScript.
        private static readonly Int32 IntervalMilliseconds = OperatingSystem.IsWindows() ? 500 : 1500;

        private static readonly Object Gate = new Object();
        private static Timer _timer;
        private static Int32 _busy;

        public static event Action Changed;

        // Number of selected shapes (0 = nothing selected, or no deck).
        public static Int32 Count { get; private set; }

        // True when exactly one group is selected.
        public static Boolean IsGroup { get; private set; }

        // What the user is doing (for the PowerPoint Smart folder).
        public static EditContext Context { get; private set; } = EditContext.NoDeck;

        public static void Subscribe(Action onChange)
        {
            lock (Gate)
            {
                Changed += onChange;
                _timer ??= new Timer(_ => Poll(), null, 0, IntervalMilliseconds);
            }
        }

        private static void Poll()
        {
            if (Interlocked.Exchange(ref _busy, 1) == 1)
            {
                return; // previous check still running
            }

            try
            {
                var context = Transform.PowerPoint.GetContext(out var count, out var isGroup);
                if (count != Count || isGroup != IsGroup || context != Context)
                {
                    Count = count;
                    IsGroup = isGroup;
                    Context = context;
                    Changed?.Invoke();
                }
            }
            catch (Exception)
            {
                // Never let a failed check stop the timer.
            }
            finally
            {
                Interlocked.Exchange(ref _busy, 0);
            }
        }
    }
}
