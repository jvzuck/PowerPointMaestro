namespace Loupedeck.PowerPointBuilderPlugin
{
    using System;
    using System.Collections.Generic;

    // The Mac version of IPowerPoint: talks to PowerPoint for Mac through AppleScript.
    // This file: the slideshow controls and editing-window slide navigation.
    // MacPowerPoint.Editing.cs: selection, shapes, text, formatting, slides, animation.
    // MacPowerPoint.Pending.cs: what's not available on the Mac yet.
    public sealed partial class MacPowerPoint : IPowerPoint
    {
        private const String NotYet = "Not on Mac yet";

        // Shared AppleScript: "v" is the running show's view, or the script returns "noshow".
        private const String ShowView = @"
if (count of slide show windows) is 0 then return ""noshow""
set v to slide show view of slide show window 1
";

        // Runs a slideshow script and turns its answer into null (success) or a message.
        private static String RunShow(String body)
        {
            var result = AppleScript.Run(AppleScript.TellPowerPoint(ShowView + body + "\nreturn \"ok\""), out var error);
            return Interpret(result, error);
        }

        private static String Interpret(String result, String error)
        {
            if (result == null)
            {
                if (error != null && error.Contains("-1743"))
                {
                    return "Allow control in Settings"; // Automation permission denied
                }

                if (error != null && error.Contains("-600"))
                {
                    return "PowerPoint isn't running";
                }

                // Show PowerPoint's error number (the full message is in the log, see AppleScript.cs).
                var match = System.Text.RegularExpressions.Regex.Match(error ?? String.Empty, @"\((-?\d+)\)\s*$");
                return match.Success ? $"Mac error {match.Groups[1].Value}" : "PowerPoint said no";
            }

            return result switch
            {
                "noshow" => "No slideshow running",
                "nodeck" => "No deck open",
                "unsupported" => "Not on Mac yet",
                _ => null,
            };
        }

        // Current slide number during the show, using whichever property this PowerPoint has.
        private const String CurrentIndex = @"
set idx to 0
try
    set idx to slide index of slide of v
on error
    try
        set idx to current show position of v
    end try
end try
";

        // --- Presenting -----------------------------------------------------------------

        public String Next() => RunShow("go to next slide v");

        public String Previous() => RunShow("go to previous slide v");

        // Whole slide forward, skipping remaining builds: step until the slide number changes.
        public String NextSlide() => RunShow(CurrentIndex + @"
set startIdx to idx
repeat 60 times
    go to next slide v
    " + CurrentIndex.Replace("\n", "\n    ") + @"
    if idx is not startIdx then exit repeat
end repeat
");

        // Whole slide back: step back until the slide number changes.
        public String PreviousSlide() => RunShow(CurrentIndex + @"
set startIdx to idx
repeat 60 times
    go to previous slide v
    " + CurrentIndex.Replace("\n", "\n    ") + @"
    if idx is not startIdx then exit repeat
end repeat
");

        public String EndShow() => RunShow(@"
try
    exit slide show v
on error
    close slide show window 1
end try
");

        public String ToggleBlack() => RunShow(@"
try
    if slide state of v is slide show state black screen then
        set slide state of v to slide show state running
    else
        set slide state of v to slide show state black screen
    end if
on error
    return ""unsupported""
end try
");

        public String ToggleWhite() => RunShow(@"
try
    if slide state of v is slide show state white screen then
        set slide state of v to slide show state running
    else
        set slide state of v to slide show state white screen
    end if
on error
    return ""unsupported""
end try
");

        public Boolean TryGetShowPosition(out Int32 current, out Int32 total)
        {
            current = 0;
            total = 0;
            var result = AppleScript.Run(AppleScript.TellPowerPoint(ShowView + CurrentIndex + @"
set total to 0
try
    set total to count of slides of presentation of slide show window 1
on error
    set total to count of slides of active presentation
end try
return (idx as text) & ""/"" & (total as text)
"), out _);

            var parts = result?.Split('/');
            return parts != null && parts.Length == 2
                && Int32.TryParse(parts[0], out current) && Int32.TryParse(parts[1], out total) && current > 0;
        }

        // Jumps during a show (PowerPoint stays in the background). Tries "go to slide" first; if this
        // PowerPoint only allows that in editing windows, steps forward/back until it gets there.
        // Without a show, goes to the slide in the editing window.
        public String JumpToSlide(Int32 index)
        {
            var script = $@"
if (count of slide show windows) is 0 then
    if (count of document windows) is 0 then return ""nodeck""
    go to slide (view of document window 1) number {index}
    return ""ok""
end if
set v to slide show view of slide show window 1
try
    go to slide v number {index}
    return ""ok""
end try
{CurrentIndex}
repeat 300 times
    if idx = {index} then exit repeat
    if idx < {index} then
        go to next slide v
    else
        go to previous slide v
    end if
    {CurrentIndex.Replace("\n", "\n    ")}
end repeat
return ""ok""";
            return Interpret(AppleScript.Run(AppleScript.TellPowerPoint(script), out var error), error);
        }

        // Starts the show from the first slide or the slide selected in the editing window.
        public String StartSlideShow(Boolean fromCurrent)
        {
            var script = $@"
if (count of presentations) is 0 then return ""nodeck""
set startAt to 1
if {(fromCurrent ? "true" : "false")} then
    try
        set startAt to slide index of slide range of selection of document window 1
    on error
        try
            set startAt to slide index of slide of view of document window 1
        end try
    end try
end if
run slide show slide show settings of active presentation
delay 0.3
if startAt > 1 then
    set v to slide show view of slide show window 1
    try
        go to slide v number startAt
    on error
        repeat (startAt - 1) times
            go to next slide v
        end repeat
    end try
end if
return ""ok""";
            return Interpret(AppleScript.Run(AppleScript.TellPowerPoint(script), out var error), error);
        }

        // --- Editing window ---------------------------------------------------------------

        // Current slide number in the editing window, using whichever property this PowerPoint has.
        private const String EditIndex = @"
if (count of document windows) is 0 then return ""nodeck""
set idx to 0
try
    set idx to slide index of slide range of selection of document window 1
on error
    try
        set idx to slide index of slide of view of document window 1
    end try
end try
if idx is 0 then return ""nodeck""
set total to count of slides of active presentation
";

        public String GoToSlideRelative(Int32 delta)
        {
            var script = EditIndex + $@"
set target to idx + ({delta})
if target < 1 then set target to 1
if target > total then set target to total
if target is not idx then go to slide (view of document window 1) number target
return ""ok""";
            return Interpret(AppleScript.Run(AppleScript.TellPowerPoint(script), out var error), error);
        }

        public String DescribeSlidePosition()
        {
            var result = AppleScript.Run(AppleScript.TellPowerPoint(EditIndex + @"
return (idx as text) & ""/"" & (total as text)"), out _);
            return result != null && result.Contains('/') ? result : null;
        }
    }
}
