namespace Loupedeck.PowerPointBuilderPlugin
{
    using System;
    using System.Collections.Generic;
    using System.Linq;

    // Menus for the editing folders. Each list's order = order on the touch grid
    // (11 per page beside Back; longer lists page automatically). Numbers are PowerPoint's own constants.

    // Command: MsoAlignCmd (0-5) or MsoDistributeCmd (0-1, with IsDistribute).
    public sealed record AlignDef(String Key, String Name, Int32 Command, Boolean IsDistribute, String Icon);

    // Command: MsoMergeCmd.
    public sealed record MergeDef(String Key, String Name, Int32 Command, String Icon);

    // Effect: PpEntryEffect. Variants: direction/style choices offered on a second screen
    // (null = applies straight away).
    public sealed record TransitionDef(String Key, String Name, Int32 Effect, IReadOnlyList<TransitionVariant> Variants = null);

    public sealed record TransitionVariant(String Name, Int32 Effect);

    public sealed record AnimationCategoryDef(String Key, String Name, String Icon);

    // EffectId: MsoAnimEffect. HasDirection: offer From Left/Right/Top/Bottom before applying.
    public sealed record AnimationDef(String Key, String Name, String Category, Int32 EffectId, Boolean HasDirection = false);

    public sealed record DirectionDef(String Key, String Name, Int32 Value, String Icon);

    public sealed record TriggerDef(String Name, Int32 Value);

    // TypeId: MsoAutoShapeType. Aspect: width / height the picture is cropped to.
    public sealed record PictureShapeDef(String Key, String Name, Int32 TypeId, Single Aspect, String Icon, Boolean IsKeyhole = false);

    public sealed record DashDef(String Name, Int32 Style);

    public static class ArrangeCatalog
    {
        public static readonly IReadOnlyList<AlignDef> Aligns = new List<AlignDef>
        {
            new("left",   "Left",          0, false, "align_left.png"),
            new("center", "Center",        1, false, "align_center.png"),
            new("right",  "Right",         2, false, "align_right.png"),
            new("top",    "Top",           3, false, "align_top.png"),
            new("middle", "Middle",        4, false, "align_middle.png"),
            new("bottom", "Bottom",        5, false, "align_bottom.png"),
            new("disth",  "Distribute H",  0, true,  "distribute_h.png"),
            new("distv",  "Distribute V",  1, true,  "distribute_v.png"),
        };

        public static readonly IReadOnlyList<MergeDef> Merges = new List<MergeDef>
        {
            new("union",     "Union",     1, "merge_union.png"),
            new("combine",   "Combine",   2, "merge_combine.png"),
            new("fragment",  "Fragment",  5, "merge_fragment.png"),
            new("intersect", "Intersect", 3, "merge_intersect.png"),
            new("subtract",  "Subtract",  4, "merge_subtract.png"),
        };

        // Outline weight dial steps (points).
        public static readonly IReadOnlyList<Single> LineWeights = new List<Single>
        {
            0.25f, 0.5f, 0.75f, 1f, 1.5f, 2.25f, 3f, 4.5f, 6f, 8f, 12f,
        };

        // Dash dial steps (MsoLineDashStyle).
        public static readonly IReadOnlyList<DashDef> Dashes = new List<DashDef>
        {
            new("Solid", 1),
            new("Round Dot", 3),
            new("Square Dot", 2),
            new("Dash", 4),
            new("Dash Dot", 5),
            new("Long Dash", 7),
            new("Long Dash Dot", 8),
        };

        public static AlignDef FindAlign(String key) => Aligns.FirstOrDefault(a => a.Key == key);

        public static MergeDef FindMerge(String key) => Merges.FirstOrDefault(m => m.Key == key);
    }

    public static class TransitionCatalog
    {
        private static IReadOnlyList<TransitionVariant> V(params (String Name, Int32 Effect)[] variants) =>
            variants.Select(v => new TransitionVariant(v.Name, v.Effect)).ToList();

        public static readonly IReadOnlyList<TransitionDef> Transitions = new List<TransitionDef>
        {
            new("none",      "None",         0),
            new("fade",      "Fade",         1793, V(("Fade", 1793), ("Smoothly", 3849))),
            new("push",      "Push",         3853, V(("Left", 3853), ("Right", 3854), ("Up", 3855), ("Down", 3852))),
            new("wipe",      "Wipe",         2817, V(("Left", 2817), ("Right", 2819), ("Up", 2818), ("Down", 2820))),
            new("split",     "Split",        3587, V(("Vertical Out", 3587), ("Vertical In", 3588), ("Horizontal Out", 3585), ("Horizontal In", 3586))),
            new("reveal",    "Reveal",       3894),
            new("cover",     "Cover",        1281),
            new("uncover",   "Uncover",      2049),
            new("zoom",      "Zoom",         3345),
            new("randombars","Random Bars",  2305),
            new("flash",     "Flash",        3909),

            new("cube",      "Cube",         3914, V(("Left", 3914), ("Right", 3916), ("Up", 3915), ("Down", 3917))),
            new("flip",      "Flip",         3905, V(("Left", 3905), ("Right", 3907), ("Up", 3906), ("Down", 3908))),
            new("doors",     "Doors",        3884, V(("Vertical", 3884), ("Horizontal", 3885))),
            new("box",       "Box",          3922, V(("Left", 3922), ("Right", 3924), ("Up", 3923), ("Down", 3925))),
            new("gallery",   "Gallery",      3880, V(("Left", 3880), ("Right", 3881))),
            new("conveyor",  "Conveyor",     3882, V(("Left", 3882), ("Right", 3883))),
            new("pan",       "Pan",          3930, V(("Left", 3930), ("Right", 3932), ("Up", 3931), ("Down", 3933))),
            new("rotate",    "Rotate",       3918, V(("Left", 3918), ("Right", 3920), ("Up", 3919), ("Down", 3921))),
            new("orbit",     "Orbit",        3926, V(("Left", 3926), ("Right", 3928), ("Up", 3927), ("Down", 3929))),
            new("flythrough","Fly Through",  3890, V(("In", 3890), ("Out", 3891), ("In, Bounce", 3892), ("Out, Bounce", 3893))),
            new("ferris",    "Ferris Wheel", 3899, V(("Left", 3899), ("Right", 3900))),

            new("switch",    "Switch",       3901, V(("Left", 3901), ("Right", 3903), ("Up", 3902), ("Down", 3904))),
            new("vortex",    "Vortex",       3863, V(("Left", 3863), ("Right", 3865), ("Up", 3864), ("Down", 3866))),
            new("ripple",    "Ripple",       3867, V(("Center", 3867), ("Left Up", 3869), ("Right Up", 3868), ("Left Down", 3870), ("Right Down", 3871))),
            new("honeycomb", "Honeycomb",    3898),
            new("glitter",   "Glitter",      3876, V(("Hexagons Left", 3876), ("Hexagons Right", 3878), ("Hexagons Up", 3877), ("Hexagons Down", 3879),
                                                     ("Diamonds Left", 3872), ("Diamonds Right", 3874), ("Diamonds Up", 3873), ("Diamonds Down", 3875))),
            new("shred",     "Shred",        3910, V(("Strips In", 3910), ("Strips Out", 3911), ("Particles In", 3912), ("Particles Out", 3913))),
            new("wheel",     "Wheel",        3857, V(("1 Spoke", 3857), ("2 Spokes", 3858), ("3 Spokes", 3859), ("4 Spokes", 3860), ("8 Spokes", 3861), ("Reverse", 3862))),
        };

        public static TransitionDef Find(String key) => Transitions.FirstOrDefault(t => t.Key == key);
    }

    public static class AnimationCatalog
    {
        // MsoAnimDirection values.
        public const Int32 DirUp = 1;
        public const Int32 DirRight = 2;
        public const Int32 DirDown = 3;
        public const Int32 DirLeft = 4;
        public const Int32 DirTop = 10;
        public const Int32 DirBottom = 11;

        public static readonly IReadOnlyList<AnimationCategoryDef> Categories = new List<AnimationCategoryDef>
        {
            new("entrance", "Entrance", "anim_entrance.png"),
            new("emphasis", "Emphasis", "anim_emphasis.png"),
            new("exit",     "Exit",     "anim_exit.png"),
            new("motion",   "Motion Path", "anim_motion.png"),
        };

        public static readonly IReadOnlyList<AnimationDef> Effects = new List<AnimationDef>
        {
            // Entrance
            new("in_appear",  "Appear",       "entrance", 1),
            new("in_fade",    "Fade",         "entrance", 10),
            new("in_fly",     "Fly In",       "entrance", 2,  HasDirection: true),
            new("in_float",   "Float In",     "entrance", 30),
            new("in_split",   "Split",        "entrance", 16),
            new("in_wipe",    "Wipe",         "entrance", 22, HasDirection: true),
            new("in_wheel",   "Wheel",        "entrance", 21),
            new("in_zoom",    "Zoom",         "entrance", 23),
            new("in_grow",    "Grow & Turn",  "entrance", 31),
            new("in_bounce",  "Bounce",       "entrance", 26),
            new("in_swivel",  "Swivel",       "entrance", 19),
            new("in_bars",    "Random Bars",  "entrance", 14),
            new("in_fzoom",   "Faded Zoom",   "entrance", 48),
            new("in_expand",  "Expand",       "entrance", 50),

            // Emphasis
            new("em_spin",    "Spin",         "emphasis", 61),
            new("em_grow",    "Grow/Shrink",  "emphasis", 59),
            new("em_teeter",  "Teeter",       "emphasis", 80),
            new("em_transp",  "Transparency", "emphasis", 62),
            new("em_flicker", "Flicker",      "emphasis", 76),
            new("em_flash",   "Bold Flash",   "emphasis", 63),
            new("em_wave",    "Wave",         "emphasis", 82),
            new("em_desat",   "Desaturate",   "emphasis", 74),
            new("em_darken",  "Darken",       "emphasis", 73),
            new("em_lighten", "Lighten",      "emphasis", 78),

            // Exit (same effects played as exits)
            new("out_disappear", "Disappear",     "exit", 1),
            new("out_fade",      "Fade",          "exit", 10),
            new("out_fly",       "Fly Out",       "exit", 2,  HasDirection: true),
            new("out_float",     "Float Out",     "exit", 30),
            new("out_split",     "Split",         "exit", 16),
            new("out_wipe",      "Wipe",          "exit", 22, HasDirection: true),
            new("out_wheel",     "Wheel",         "exit", 21),
            new("out_zoom",      "Zoom",          "exit", 23),
            new("out_shrink",    "Shrink & Turn", "exit", 31),
            new("out_bounce",    "Bounce",        "exit", 26),
            new("out_swivel",    "Swivel",        "exit", 19),

            // Motion paths
            new("mo_down",   "Down",     "motion", 127),
            new("mo_left",   "Left",     "motion", 120),
            new("mo_right",  "Right",    "motion", 149),
            new("mo_up",     "Up",       "motion", 148),
            new("mo_circle", "Circle",   "motion", 86),
            new("mo_arc",    "Arc Down", "motion", 122),
        };

        public static readonly IReadOnlyList<DirectionDef> Directions = new List<DirectionDef>
        {
            new("left",   "From Left",   DirLeft,   "dir_left.png"),
            new("right",  "From Right",  DirRight,  "dir_right.png"),
            new("top",    "From Top",    DirTop,    "dir_top.png"),
            new("bottom", "From Bottom", DirBottom, "dir_bottom.png"),
        };

        // The "Start" dial (MsoAnimTriggerType).
        public static readonly IReadOnlyList<TriggerDef> Triggers = new List<TriggerDef>
        {
            new("On Click", 1),
            new("With Previous", 2),
            new("After Previous", 3),
        };

        public static AnimationCategoryDef FindCategory(String key) => Categories.FirstOrDefault(c => c.Key == key);

        public static AnimationDef FindEffect(String key) => Effects.FirstOrDefault(e => e.Key == key);

        public static DirectionDef FindDirection(String key) => Directions.FirstOrDefault(d => d.Key == key);
    }

    public static class PictureShapeCatalog
    {
        public static readonly IReadOnlyList<PictureShapeDef> Shapes = new List<PictureShapeDef>
        {
            new("circle",  "Circle",        9,   1.0f,  "pshape_circle.png"),
            new("rounded", "Rounded",       5,   1.0f,  "pshape_rounded.png"),
            new("heart",   "Heart",         21,  1.1f,  "pshape_heart.png"),
            new("keyhole", "Keyhole",       0,   0.62f, "pshape_keyhole.png", IsKeyhole: true),
            new("cloud",   "Cloud Callout", 108, 1.4f,  "pshape_cloud.png"),
            new("speech",  "Speech Bubble", 106, 1.33f, "pshape_speech.png"),
            new("larrow",  "Left Arrow",    34,  2.0f,  "pshape_larrow.png"),
            new("rarrow",  "Right Arrow",   33,  2.0f,  "pshape_rarrow.png"),
            new("star",    "Star",          92,  1.05f, "pshape_star.png"),
            new("hexagon", "Hexagon",       10,  1.15f, "pshape_hexagon.png"),
            new("diamond", "Diamond",       4,   1.0f,  "pshape_diamond.png"),
        };

        public static PictureShapeDef Find(String key) => Shapes.FirstOrDefault(s => s.Key == key);
    }
}
