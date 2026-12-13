# PowerPoint Maestro

A Loupedeck CT / Live plugin for building and presenting PowerPoint decks from the console.
Pick a shape, then a color, and it appears on the slide. Turn a dial to rotate or resize it. And
run your slideshow from the Loupedeck while you're presenting in Zoom, Teams, Meet or Webex.
PowerPoint stays in the background the whole time.

Works on **Windows** and **Mac** (Microsoft PowerPoint 365 / 2021 or later).

## Present in Zoom, Teams and Meet without losing your place

When you share a slideshow in a video call, the call app is usually the one in front: you're
watching faces, chat and the participant list. Normally, advancing a slide means clicking back
into PowerPoint first, which pulls it to the front, hides the call and can steal keyboard focus
(or send your keypress to the wrong window).

PowerPoint Maestro talks to PowerPoint directly instead of sending keystrokes, so its slideshow
buttons and dials work while PowerPoint is behind everything else:

- **Next / Previous** step through animations and slides, like a presentation clicker.
- **Next Slide / Previous Slide** jump a whole slide, skipping any remaining animations.
- **Black Screen / White Screen** blank the shared screen and bring it back.
- **Jump to Slide** lists your slides by title; tap one to go straight there.
- **End Show** stops the slideshow.
- A **dial** steps through the show; the touch display shows where you are (e.g. `12/40`).
  Pressing it toggles black.

PowerPoint is never brought to the front, so your call window, chat and notes stay where they are.

**Put them in your call app's profile.** Loupedeck switches profiles to match the app in front,
which during a call is Zoom or Teams, not PowerPoint. So add the plugin to your Zoom (or Teams,
Meet, Webex...) profile and drag the *PowerPoint: Slideshow* actions onto it. They'll drive the
slideshow from there. The **PowerPoint Smart** folder also switches to these controls whenever a
slideshow is running.

Works with a full-screen slideshow or one shown in a window ("Browsed by an individual"), which
is handy for sharing just that window.

## Install

1. Install the Loupedeck software or Logi Options+ (either provides the Logi Plugin Service).
2. Install PowerPoint Maestro from the Marketplace, or double-click the `.lplug4` file.
3. In your **PowerPoint** profile, drag **PowerPoint Smart** (group *PowerPoint: Smart*) onto a button.
   That one button is all most people need.

**Mac only:** the first time the plugin controls PowerPoint, macOS asks whether Loupedeck (or Logi
Plugin Service) may control Microsoft PowerPoint. Click **OK**. If you clicked Don't Allow, turn it
back on in **System Settings → Privacy & Security → Automation**. Until then, buttons show
"Allow control in Settings".

## PowerPoint Smart

One folder whose buttons and dials follow what you're doing:

| You have… | Buttons | Dials |
|---|---|---|
| Nothing selected | New Shape, New Text, WordArt, Insert Picture / Video / Audio, Insert Table, New Slide, Duplicate Slide, Jump to Slide, Transition, Slide Show | Slide, Select |
| A shape | Fill, Line, Align, Animation, Copy / Paste Format, Bring to Front, Send to Back, Duplicate, Rotate Point, Name Object, Delete | Select, Rotate, Scale, Width, Height, Move |
| Text | the shape buttons plus Text (bold, italic, underline, alignment, bullets, color, size, spacing) and WordArt | as above |
| A picture | the shape buttons (except Fill) plus Picture Shape and Remove Background | as above |
| Several shapes | the shape buttons plus Group and Merge Shapes | as above |
| A group | the shape buttons plus Ungroup | as above |
| A running slideshow | Next, Previous, Next/Previous Slide, Black, White, End Show, Jump to Slide | Next/Prev (press: black), Slides |

- Sub-menus open inside the folder. When one finishes, you're back on the main screen.
- **Back** (top-left) steps back one screen. On the main screen the top-left button is **EXIT**,
  which leaves the folder.
- Dial presses: **Rotate** resets to 0°, **Move** switches between ←→ and ↑↓.
- A red button means something needs attention (for example "Select a shape"). Tap it to dismiss.

## Individual actions

Everything in the Smart folder is also available as separate buttons, folders and dials, grouped
under *PowerPoint: Slides & Insert*, *PowerPoint: Objects* and *PowerPoint: Slideshow*, so you can
lay out your own pages.

The slideshow actions can also go in a video-call app's profile; see
[Present in Zoom, Teams and Meet](#present-in-zoom-teams-and-meet-without-losing-your-place).

## Windows only

PowerPoint for Mac can't be told to do these from outside the app, so on the Mac their buttons are
crossed out:

- Merge Shapes (and the Keyhole picture shape, which uses it)
- Remove Background
- Name Object (opens the Selection Pane)

## Problems

- **Nothing happens:** make sure a deck is open in Normal view (not Slide Sorter) and PowerPoint
  isn't showing a dialog.
- **Mac:** failures are logged to `~/Library/Logs/PowerPointBuilder.log`. Please attach it when
  reporting a problem.
- Report bugs and suggestions at https://github.com/jvzuck/PowerPointMaestro/issues.

## Building from source

Requires the .NET 10 SDK and the Logi Plugin Service 6.4 or later.

```
cd src
dotnet build -c Release
logiplugintool pack ./bin/Release/ ./PowerPointBuilder_2_3.lplug4
logiplugintool verify ./PowerPointBuilder_2_3.lplug4
```

One build runs on both Windows and Mac: PowerPoint is driven through COM on Windows and AppleScript
on the Mac.

## License

MIT. See [LICENSE](LICENSE).
