namespace Loupedeck.PowerPointBuilderPlugin
{
    using System;
    using System.Collections.Generic;
    using System.Threading.Tasks;

    // Keeps dials responsive on the Mac, where every PowerPoint change runs a small AppleScript
    // (a fraction of a second each):
    //   - Clicks are queued per dial. While one change runs, further clicks are added up and sent as
    //     one bigger step, so spinning fast makes a few larger moves instead of a backlog.
    //   - Dial readouts (angle, size, name...) reuse the last value read within half a second.
    public sealed partial class MacPowerPoint
    {
        private const Int32 ReadoutCacheMs = 500;

        private static readonly Object QueueGate = new Object();
        private static readonly Dictionary<String, Double> Pending = new Dictionary<String, Double>();
        private static readonly HashSet<String> Running = new HashSet<String>();

        private static readonly Object CacheGate = new Object();
        private static readonly Dictionary<String, (DateTime When, String Value)> Readouts = new Dictionary<String, (DateTime, String)>();

        // Adds amount to the dial's pending total; if nothing is running for that dial, starts a
        // background loop that applies totals until none are left. Returns at once.
        private static String Queue(String dial, Double amount, Func<Double, String> apply)
        {
            lock (QueueGate)
            {
                Pending[dial] = (Pending.TryGetValue(dial, out var p) ? p : 0) + amount;
                if (!Running.Add(dial))
                {
                    return null; // a change is already running; it will pick this up
                }
            }

            Task.Run(() =>
            {
                while (true)
                {
                    Double total;
                    lock (QueueGate)
                    {
                        total = Pending.TryGetValue(dial, out var p) ? p : 0;
                        Pending[dial] = 0;
                        if (total == 0)
                        {
                            Running.Remove(dial);
                            return;
                        }
                    }

                    apply(total);
                    ForgetReadouts(); // values changed: next readout asks PowerPoint again
                }
            });

            return null;
        }

        private static String Cached(String key, Func<String> read)
        {
            lock (CacheGate)
            {
                if (Readouts.TryGetValue(key, out var entry) && (DateTime.UtcNow - entry.When).TotalMilliseconds < ReadoutCacheMs)
                {
                    return entry.Value;
                }
            }

            var value = read();
            lock (CacheGate)
            {
                Readouts[key] = (DateTime.UtcNow, value);
            }

            return value;
        }

        private static Single? CachedNumber(String key, Func<Single?> read)
        {
            var text = Cached(key, () => read()?.ToString(System.Globalization.CultureInfo.InvariantCulture));
            return Single.TryParse(text, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var v) ? v : null;
        }

        private static void ForgetReadouts()
        {
            lock (CacheGate)
            {
                Readouts.Clear();
            }
        }

        // --- Dial actions (queued) -------------------------------------------------------

        public String RotateSelection(Single degrees) => Queue("rotate", degrees, total => this.RotateNow((Single)total));

        public String RotateSelectionAround(Single degrees, Single anchorX, Single anchorY) =>
            Queue("rotate", degrees, total => this.RotateAroundNow((Single)total, anchorX, anchorY));

        // Scale factors multiply, so they're added up as logarithms.
        public String ScaleSelection(Single factor) => Queue("scale", Math.Log(factor), total => this.ScaleNow((Single)Math.Exp(total)));

        public String ChangeSize(Single dWidth, Single dHeight) => dWidth != 0
            ? Queue("width", dWidth, total => this.ChangeSizeNow((Single)total, 0))
            : Queue("height", dHeight, total => this.ChangeSizeNow(0, (Single)total));

        public String Nudge(Single dx, Single dy) => dx != 0
            ? Queue("nudgex", dx, total => this.NudgeNow((Single)total, 0))
            : Queue("nudgey", dy, total => this.NudgeNow(0, (Single)total));

        public String SelectRelative(Int32 delta) => Queue("select", delta, total => this.SelectNow((Int32)total));

        public String ChangeFontSize(Int32 diff) => Queue("fontsize", diff, total => this.FontSizeNow((Int32)total));

        public String ChangeLineSpacing(Int32 diff) => Queue("spacing", diff, total => this.LineSpacingNow((Int32)total));
    }
}
