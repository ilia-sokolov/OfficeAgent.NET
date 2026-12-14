# PowerPoint support

`OfficeAgent.PowerPoint` is a format module, registered exactly like the Word one.
A host that registers both serves either format from one client: the engine
routes each document to the module that can handle it, so nothing in the calling
code switches on file type.

```bash
dotnet add package OfficeAgent.Core
dotnet add package OfficeAgent.Word        # only when serving .docx too
dotnet add package OfficeAgent.PowerPoint
dotnet add package Microsoft.Extensions.DependencyInjection
```

```csharp
services
    .AddWordFormat()
    .AddPowerPointFormat()
    .AddFileSystemDocumentProvider("workspace", "/srv/officeagent/workspace", o =>
        o.AllowedExtensions = new[] { ".docx", ".pptx" })
    .AddOfficeAgent();
```

The connection's `AllowedExtensions` is what admits `.pptx`; the default is
`.docx` only.

## Addressing

A deck has no text flow, so anchors are scoped to the slide and the shape rather
than to a document-wide position.

| Anchor | Form | Notes |
| --- | --- | --- |
| Paragraph | `slide{slideId}/shape{shapeId}/p{n}` | `slide{slideId}/notes/shape{shapeId}/p{n}` for a speaker-notes body; `slide{slideId}/shape{shapeId}/r{row}c{col}/p{n}` inside a table cell |
| Slide node | `slide#{slideId}` | The target for inserting a table, image, text box, or comment |
| Shape node | `shape#{slideId}/{shapeId}` | Any shape by identity — what moving, resizing and deleting address |
| Table node | `table#{slideId}/{shapeId}` | |
| Image node | `image#{slideId}/{shapeId}` | |
| Comment node | `comment#{slideId}/{commentId}` | |
| Media node | `media#{slideId}/{shapeId}` | An embedded clip; remove it with `removeShape` on the matching shape path |
| Section node | `section#{guid}` | Named slide groups |
| Slot | a shape name, e.g. `ClientName` | What `fill` targets; qualified `slide256/ClientName` when the name repeats |

A picture appears twice — as `image#…` and as `shape#…` — because the verbs care
about different things: one about the picture, the other about the box it sits in.

Each node reports the `name` PowerPoint's Selection Pane shows for it, such as
`Revenue Chart` or `Logo`, so a template's own names say which shape is which.

`slideId` is the id from `p:sldIdLst`, which survives reordering — unlike a slide
number. Node paths are keyed by shape id rather than by ordinal for the same
reason: adding a table to an earlier slide must not silently retarget a path that
already exists.

The trailing `p{n}` is positional **within its own text body**, and `insert` adds
paragraphs — so inserting renumbers every later paragraph in that same body. The
module refuses a plan that would then address the body positionally rather than
guessing which line was meant; see [Anchor stability](#anchor-stability).

## Supported operations

| Verb | Target | Notes |
| --- | --- | --- |
| `changeText` | paragraph | Works across slides, table cells, and notes. An empty `expect` writes into an empty paragraph — the route to filling a new deck's placeholder. An empty `with` deletes the matched text. `mode: "Tracked"` is **refused** — PresentationML has no redline vocabulary |
| `format` | paragraph / image node / shape node / slide node | bold, italic, underline, `sizeHalfPoints`, `fontFamily`, `color`, `highlight`, `alignment`; `widthPx`/`heightPx` resizes an image; on a **shape** node `xPx`/`yPx`/`widthPx`/`heightPx` move and resize anything - text box, table frame, picture - and `fillColor`, `lineColor`, `lineWidthPx` and `verticalAlignment` (`top`/`middle`/`bottom`) paint it; on a **slide** node `fillColor` paints the background. `none` clears a fill or an outline. An empty `expect` styles the whole paragraph. Word-only measures (`styleId`, indents, spacing, borders, `pageBreakBefore`) are **refused**, not ignored |
| `backgroundImage` | none (every slide), or slide node | An image behind the slide, stretched to fill it. `opacity` 0–1 — set it for any photograph with text over it. No image at all clears the background. A flat colour is `format` with `fillColor` |
| `insertTable` | slide node | Placed below existing content, including a title or other placeholder that takes its position from the layout or master. `table.styleId` names a built-in look: `none` (no rules), `grid`, `themed` or `banded`. Left unset, PowerPoint draws its default boxed grid. Resizing the frame with `format` rescales the columns |
| `insertChart` | slide node | Adds a native clustered-column, bar, line, or pie chart with an editable embedded workbook, title, legend, placement, and alternative text |
| `updateChart` | chart node | Replaces the data and settings of a chart created by OfficeAgent |
| `setChartData` | chart node | Replaces the data of any native chart, including one made in PowerPoint, and keeps its type, colours, labels, axes and layout. Scatter, bubble, surface and stock charts are refused |
| `fillTable` | table node | Replaces every cell row by row, header included; the table grows or shrinks by rows, and each cell keeps its formatting. A table with merged cells is refused |
| `bindData` | shape, table or chart node | Names the node `xl:<range>` so [report refresh](report-refresh.md) updates it from a workbook |
| `removeTable` | table node | Removes the frame, not just the `a:tbl` |
| `insertTableRows` / `removeTableRows` | table node | `Start`/`End`/`Before`/`After`; negative indices count from the end |
| `insertTableColumns` / `removeTableColumns` | table node | Grid and rows stay in step |
| `insertImage` / `removeImage` | slide / image node | `base64Bytes` or a provider-backed `imageDocumentId`; `altText` is carried through. Placed below existing content, as `insertTable` is |
| `replaceImage` | image node, or the picture's shape node | New image in an existing picture or filled picture placeholder; frame, position and effects kept; `fit` `cover` or `contain` |
| `comment` (add) | slide node | |
| `comment` (resolve) | comment node | `"action": "Resolve"` |
| `fill` | slot (shape name) | Structured template population. `{ "tag": "ClientName" }`; a name reused across slides is refused as ambiguous until qualified `slide256/ClientName` |
| `copyStyles` | paragraph | Copies direct `a:pPr`/`a:rPr` from a source paragraph. `scope`: `run`, `paragraph`, `all` |
| `clearStyles` | paragraph | Strips direct formatting so the layout's styling shows through again. Keeps the language tag, which is not formatting |
| `section` | slide node (Add) / section node (Rename, Remove) | Named slide groups. Removing a section keeps its slides |
| `headerFooter` | none (every slide), or slide node | Footer text, slide number, date. `showFooter: false` removes the placeholder rather than blanking it. A slide has **no header** — see below |
| `insertMedia` | slide node | Embedded video or audio. `mediaType` must agree with `kind` |
| `transition` | none (every slide), or slide node | The effect played when the slide arrives, plus auto-advance. `none` removes it |
| `animate` | shape node | Entrance or exit effect. `trigger` places it in the slide's sequence; `none` removes the shape's animations |
| `insert` | paragraph | Adds a bullet or line beside an existing one. Inherits the neighbour's bullet and run styling; `level` (0-8) sets the depth. `styleId` is refused - a deck has no style table |
| `insertShape` | slide node | A free-standing text box with its own `xPx`/`yPx`/`widthPx`/`heightPx`; without `yPx` it goes below existing content, as `insertTable` does |
| `removeShape` | shape node | Any shape - text box, table frame, picture. Removing a *placeholder* is refused |
| `insertSlide` | none, or slide node | Adds a slide from one of the deck's layouts. `position` defaults to `End`; `Before`/`After` take a slide target |
| `removeSlide` | slide node | Takes the slide's notes with it. Refused when it would empty the deck |
| `moveSlide` | slide node | `position` + `relativeTo` |
| `duplicateSlide` | slide node | Copy gets its own slide id, shape ids, notes, charts (with their workbooks), SmartArt and comments, and shares the layout and pictures; lands after the original by default |
| `setProperty` | `docProperty` node | The deck's core properties: `core/title`, `core/creator`, `core/subject`, `core/keywords`, `core/category` and the rest, as for a Word document. `field` and `settings/*` targets are Word only |

Verbs the module does not implement — `defineStyle`, `revision`, `pageSetup`, `insertBreak` and `note` — are reported per-operation as
`unsupported-operation`, and nothing in the plan is applied. The slide, shape,
section, header-footer, media, transition and animation verbs run the other way:
a Word document reports *them* as unsupported.

## Comments

Comments use the Office 2021 model (`p188:cm` in a `PowerPointCommentPart`),
which is what current PowerPoint writes and the only one carrying a status that
can be resolved. Legacy `p:cm` comments have no resolved state, so they are not
surfaced as resolvable.

Resolving keeps the comment and any replies and changes only its status, so the
review trail survives. Resolving an already-resolved comment is refused rather
than silently repeated.

Repeated comments by the same author share one author entry; duplicating it would
make PowerPoint list the same person once per comment.

## Creating a deck

The module implements `IBlankDocumentFactory` for `.pptx`, so `create_document`
and `OfficeAgentClient.CreateAsync` work for decks — the extension of the
requested name selects the format:

```csharp
var deck = await client.CreateAsync("workspace", "review.pptx");
```

A new deck is one slide with an empty title placeholder, addressable as
`slide256/shape2/p0`, over the slide master, theme, and the five layouts
[Generating a deck](#generating-a-deck) names. That anchor is the PowerPoint
counterpart of a blank Word document's `auto-0000`.

Fill it with `changeText` and an empty `expect`:

```jsonc
[ { "op": "changeText",
    "target": { "paraId": "slide256/shape2/p0", "expect": "" },
    "with": "Quarterly Review", "mode": "Direct" } ]
```

The empty `expect` is still content-verified — it asserts the paragraph *is*
blank, so if the deck drifted and something is already there the operation fails
with `expect-mismatch` rather than overwriting it. Use it to fill a placeholder
that is already there; use `insert` to add a line beside one that has text.

### From a company template

`create_document` with `templateSource`, and `templateConnectionId` when the template is on
another connection, starts the deck as a copy of a template instead of a blank one;
`OfficeAgentClient.CreateFromTemplateAsync` does the same from C#. The plan is applied to the
copy and the template is only read. A `.potx` becomes a normal `.pptx` that PowerPoint opens as
a presentation, so `name` must end in `.pptx`; an ordinary `.pptx` works as a template too. A
`.potm`, or any template carrying a VBA project, is refused with `macro-enabled-document`.

```csharp
var template = await client.RegisterAsync("templates", "Northwind Board.potx");
var deck = await client.CreateFromTemplateAsync("workspace", "board-q3.pptx", template, plan);
```

The copy keeps the template's slides, layouts, masters and shape names, so the anchors from
inspecting the template work on it. [Building a deck from a template](#building-a-deck-from-a-template)
is the usual way to fill it.

## Plans do not need a format

`DocumentPlan.Format` defaults to `Unspecified`, so the plan shape the tools
document — a bare list of operations — applies to whichever format the document
turns out to be. Set `format` only to *assert* a format; a mismatch then fails
the plan with `contract-mismatch`.

## What is preserved

- **Character formatting.** Text replacement isolates the matched span through
  the shared text engine, so runs the span does not fully cover keep their
  formatting. Text that runs across several `a:r` elements is replaced as one
  edit.
- **Shape properties and layout.** Nothing rewrites a shape's style or
  placeholder relationship. A shape's transform changes only when a `format`
  explicitly moves or resizes it — and on a placeholder that means materialising
  a transform it previously inherited, which pins it against later layout
  changes. Everything else touches the text body, the table, or the shape tree
  only.
- **Slide layouts and masters.** Untouched. New shapes inherit from the layout
  the slide already points at.

## Footer, slide number, and date

```jsonc
[ { "op": "headerFooter",
    "footer": "Confidential — internal only",
    "showSlideNumber": true,
    "showDateTime": true } ]
```

No target applies it to every slide, which is what PowerPoint's *Apply to All*
does; a slide target changes only that slide, which is how the title slide is
kept clean. `showFooter: false` **removes** the placeholder rather than blanking
it — an empty placeholder still shows PowerPoint's editing prompt, so a "hidden"
footer left in place would stay visible.

The slide number is written as an `a:fld` field, not as text, so PowerPoint
renumbers it when slides move. The date is a field too unless `dateTime` supplies
a fixed string — that is the difference between the dialog's *Update
automatically* and *Fixed*.

Each item is a placeholder inheriting its position from the layout, so the module
first declares the three on the master and on every layout that lacks them. A
template that already defines them keeps its own placement.

**A slide has no header.** PresentationML carries a header flag on `p:hf`, but it
governs notes and handout pages — which is why PowerPoint greys the box out on
the Slide tab. A `header` is refused rather than written as a field nothing
renders.

## Embedded video and audio

```jsonc
[ { "op": "insertMedia",
    "target": { "kind": "slide", "path": "slide#257" },
    "kind": "Video", "mediaType": "mp4",
    "base64Bytes": "AAAAIGZ0eXBpc29t…",
    "widthPx": 480, "heightPx": 270,
    "posterBase64": "iVBORw0KGgo…", "altText": "Product walkthrough" } ]
```

`mediaType` is `mp4`, `m4v`, `mov`, `wmv`, `avi` for video and `mp3`, `m4a`,
`wav`, `wma` for audio. It must agree with `kind`: the element PowerPoint reads is
chosen by the declared kind, not by the bytes, so a mismatch would produce a deck
that silently plays nothing and is refused instead.

The bytes travel **inside** the package, so the deck still plays when it is mailed
on. That takes three relationships on one `p:pic`: the media part, a video or
audio reference to it, and a poster image for the frame. The `p14:media`
extension is what marks the clip embedded rather than linked; without it
PowerPoint treats the reference as a link to a file that is not there. Supply
`posterBase64` for the frame shown before playback — PowerPoint does not generate
one from the media.

Media is also reachable as `image#…`-style content: clips appear in
`inspect_document.nodes` under kind `media`, and are removed with `removeShape`
on the matching `shape#…` path.

## Transitions and animations

```jsonc
[ { "op": "transition", "effect": "push", "direction": "up", "durationMs": 700 },
  { "op": "animate",
    "target": { "kind": "shape", "path": "shape#257/2" },
    "effect": "fade", "kind": "Entrance", "trigger": "OnClick", "durationMs": 600 } ]
```

An untargeted `transition` applies to every slide - PowerPoint's *Apply To All*.
`advanceAfterMs` makes the deck self-running and `advanceOnClick: false` stops a
click skipping ahead. `p:transition` must sit between `p:clrMapOvr` and
`p:timing`, so it is inserted at that position rather than appended.

### What the trigger means

A slide's animations are a four-level time-node tree, not a list, and the trigger
decides which level an effect joins:

| `trigger` | Where it lands | Effect |
| --- | --- | --- |
| `OnClick` | a new click step in the main sequence | waits for a click |
| `WithPrevious` | the previous effect's own group | runs alongside it |
| `AfterPrevious` | a new group inside the current click | runs when the previous one ends |

Effects play in the order the operations are sent. Every `p:cTn/@id` must be
unique within the slide, so the tree is renumbered after each change - a
high-water mark would drift the moment an effect was removed, and duplicate ids
are the classic reason a hand-built timing tree opens as "repaired".

### Available effects

`appear`, `fade`, `wipe`, `blinds`, `checkerboard`, `circle`, `diamond`,
`dissolve`, `plus`, `randomBar`, `split`, `wedge`, `wheel`, `box` - each as an
`Entrance` or an `Exit`.

These are the effects PresentationML expresses as a filtered `p:animEffect`.
**Fly-in, zoom, grow and the motion paths are not available**: they need
interpolated position or scale properties rather than a filter, and are refused
by name rather than approximated with something that looks different from what
was asked for.

Transitions have a wider vocabulary - `cut`, `fade`, `push`, `wipe`, `split`,
`dissolve`, `checker`, `blinds`, `circle`, `diamond`, `plus`, `wedge`, `wheel`,
`randomBar`, `zoom`, `newsflash`, `comb`, `strips`, `cover`, `pull`, `random`.
`direction` (`up`/`down`/`left`/`right`) applies to `push` and `wipe`; `cover`
and `pull` take an eight-way direction the SDK does not surface as a typed enum,
so they run in their default direction.

## Sections

Sections are the named slide groups PowerPoint shows in the thumbnail pane, stored
in a `p14:sectionLst` extension on the presentation. They partition the deck in
presentation order: a section owns a **contiguous** run, and once a deck has any
section every slide belongs to exactly one.

```jsonc
[ { "op": "section", "action": "Add", "name": "Financials",
    "target": { "kind": "slide", "path": "slide#257" } } ]
```

Adding the first section to a deck whose slides do not all follow the target
creates a `Default Section` ahead of it, because slides belonging to no section
are what make PowerPoint offer to repair the file. Two sections cannot start at
one slide - the second would own nothing.

The grouping is maintained for you. Every verb that changes the slide list
reconciles it afterwards, so a slide inserted inside a section joins it, a
duplicate joins its original's, a moved slide joins wherever it lands, and a
removed slide leaves no dangling entry. A section is identified by the slide it
*starts* at, which is what keeps runs contiguous: a slide moved into the middle of
another section joins that section rather than splitting its own in two - a shape
PresentationML does not allow. Sections are also stored in the order their slides
appear, so `inspect_document` lists them the way the thumbnail pane shows them.

## Anchor stability

`Stabilize` is deliberately a no-op returning an empty alias map. Word assigns
`w14:paraId` there so that an operation which shifts paragraph offsets cannot
redirect a later operation's target. DrawingML has no equivalent identifier to
mint — `a:p` admits neither an id attribute nor an extension list — so the alias
map cannot be built, and `insert` genuinely does shift offsets.

The shift is therefore handled the other way round. The module implements
`IPlanValidatingModule`, and refuses any plan that both inserts a paragraph and
addresses that **same text body** at an equal or higher index:

```text
operation-conflict: 'slide257/shape3/p2' is addressed in the same plan that
inserts a paragraph at 'slide257/shape3/p1'. … Apply the insert, re-inspect,
then send the rest as a second plan.
```

Earlier paragraphs in that body, other shapes, and other slides are unaffected
and stay addressable in the same plan. Content verification would already catch
most of this — the renumbered line rarely carries the expected text — but not an
anchor with an empty `expect`, and not two lines that read alike. Splitting the
plan costs one round trip; guessing costs a wrong edit.

The slide verbs need none of that, because a paragraph id names its slide by the
durable id from `p:sldIdLst`, not by the slide's position:

- `insertSlide` and `duplicateSlide` mint an id above every existing one, so they
  cannot collide with an anchor already issued.
- `moveSlide` rewrites only the order of `p:sldIdLst`. Every id, and therefore
  every anchor, is untouched — which is the whole reason anchors key on the id.
- `removeSlide` invalidates anchors into the slide it removes, and only those.
  An operation later in the same plan that targets the removed slide fails with
  `anchor-not-found` at apply time and the whole plan is rolled back.

**If a paragraph-inserting verb is added to this module, that reasoning stops
holding** and a durable id scheme is required first — an empty alias map would
silently let one operation retarget another.

## Generating a deck

Several `insertSlide` operations in one plan author a deck end to end, so
`create_document` plus an initial plan produces a finished presentation in a
single call:

```jsonc
[ { "op": "changeText",
    "target": { "paraId": "slide256/shape2/p0", "expect": "" },
    "with": "FY27 Operating Plan", "mode": "Direct" },
  { "op": "insertSlide",
    "slide": { "layout": "titleAndContent",
               "title": "FY27 Priorities",
               "body": [ "Finish the billing migration by Q2",
                         "Rebuild the APAC pipeline" ],
               "notes": "Do not commit to a date beyond Q2." } },
  { "op": "insertSlide",
    "slide": { "layout": "sectionHeader", "title": "Financials" } } ]
```

| Layout | Placeholders |
| --- | --- |
| `title` | centred title + subtitle — the opening slide |
| `titleAndContent` | title + bulleted body. The default when `body` is supplied |
| `sectionHeader` | title + short standfirst |
| `titleOnly` | title. The default when only a `title` is supplied |
| `blank` | none. The default when neither is supplied |

These five names are resolved against the layouts **the deck itself defines**,
matched by PresentationML layout type. A deck created here ships all five; a deck
built from a corporate template is matched against that template's layouts, so its
styling wins. A layout the deck does not define falls back to the deck's first rather
than failing — a slide in the wrong layout is recoverable, a refused edit on
someone's template is just an obstacle.

### A template's own layouts

A company template usually defines layouts no generic name reaches: "Divider",
"Two Column With Logo", "Agenda". `layout` also takes any of them by the name
PowerPoint shows, ignoring case. `inspect_document` lists them under `layouts`,
each with its master and its placeholders:

```jsonc
"layouts": [
  { "name": "Two Column With Logo", "master": "Northwind",
    "placeholders": [ { "name": "Title 1",      "kind": "title" },
                      { "name": "Left Column",  "kind": "content" },
                      { "name": "Right Column", "kind": "content" },
                      { "name": "Logo",         "kind": "picture" } ] } ]
```

```json
{ "op": "insertSlide",
  "slide": { "layout": "Two Column With Logo",
             "title": "Why Northwind",
             "body": [ "Twelve years in logistics", "Offices in four countries" ] } }
```

- The five built-in names come first, so a template layout called "Blank" is
  reached by `blank` through its type, as before.
- A slide on a named layout gets **every placeholder the layout defines**, as
  PowerPoint's New Slide does, under the layout's own shape names. `title` fills
  the title, `body` the first content, body or subtitle placeholder, and the rest
  arrive empty. After applying, inspect again and fill them with `changeText`
  (`"expect": ""`) or `fill` by shape name. Picture, chart and table placeholders
  arrive as empty frames; date, footer and slide-number placeholders are left to
  `headerFooter`.
- Templates with several masters often repeat a name. An ambiguous name is refused
  with the qualified forms to use instead, such as `"Brand Two/Agenda"`, where the
  first part is the master's name as `layouts` reports it.
- An unknown name is refused with the deck's own layout names.

On any layout, a `title` with no title placeholder to go into, or a `body` with no
text placeholder, is refused rather than dropped.

An inserted slide carries no geometry of its own: its shapes name the layout's
placeholders and leave `p:spPr` empty, so position, size, font, and bullet
styling are inherited. Restyling the layout later restyles the slide, which would
not happen had the coordinates been baked in at creation time.

**A slide added by a plan cannot be edited by a later operation in that same
plan** — its slide id does not exist until the plan is applied, and `find`
targets resolve against the pre-edit document. Set its text through
`insertSlide`'s own `title`/`body`/`notes`, or apply, re-inspect, and edit.

### Building a deck from a template

A company template usually carries example slides as well as layouts: a chart slide, a
table slide, a team slide with photos. Reusing them keeps the template's look in a way new
slides cannot, so this is the flow the agent guidance follows:

1. `find_templates` with `format` `powerpoint` and a word from the request in `nameContains`,
   and again without it if nothing matches. Matches come best first: organization, then
   workgroup, then personal templates, then a connection's templates folder.
2. `create_document` with the match's `connectionId` and `source` as `templateConnectionId`
   and `templateSource`, and `planJson` `""`.
3. `inspect_document` the new deck. Each example slide shows its layout and what sits on it.
4. In a first plan, `duplicateSlide` the example that fits each slide you need, `moveSlide`
   the copies into order, and `removeSlide` the template's example slides you did not use,
   so the finished deck holds only your slides. Apply it.
5. Inspect again, then in a second plan change what is on the copies: text with
   `changeText` (an empty `expect` for an empty placeholder) or `fill` by shape name, tables
   with `fillTable`, charts with `setChartData`, and pictures with `replaceImage`, which keeps
   the frame's position, size and crop.

The two plans are needed because a slide duplicated in a plan cannot be edited in that same
plan. Insert a new chart, table or picture only when the template has nothing similar, and use
`insertSlide` with one of the deck's [own layout names](#a-templates-own-layouts) when no
example slide fits. Some content cannot be changed in place: `fillTable` refuses a table with
merged cells, `setChartData` refuses scatter, bubble, surface and stock charts, and SmartArt
cannot be edited. Report those slides for a manual touch rather than rebuilding them.

## One plan, one operation per target

The shared conflict rule keys an operation on its verb, its anchor, and (for positional
verbs) its slot — not on its payload. Two operations of the same verb on the same target
are therefore refused with `operation-conflict` even when they carry different content:

```jsonc
// Refused: both append to the same table, so both key the same.
[ { "op": "insertTableRows", "target": { "kind": "table", "path": "table#256/3" }, "rows": [["A","1"]] },
  { "op": "insertTableRows", "target": { "kind": "table", "path": "table#256/3" }, "rows": [["B","2"]] } ]
```

Merge them into one operation (`"rows": [["A","1"],["B","2"]]`), give them distinct
positions, or send separate plans.

This is shared engine behaviour rather than something specific to decks, and it is partly
protective: index-positioned operations are validated against the *pre-apply* document, so
a second operation's `rowIndex` would otherwise be read against a table the first one had
already resized.

## Known gaps

- `format` supports shape and slide fills, shape outlines, and shape geometry; it does not directly restyle the cells inside an existing table.
- Animations are limited to the effects PresentationML expresses as a filtered `p:animEffect`. Fly-in, zoom, grow and the motion paths are refused rather than approximated — see [available effects](#available-effects).
- A slide has no header. `p:hf` carries one, but it governs notes and handout pages, which is why PowerPoint greys the box out on the Slide tab.
- `defineStyle`, `revision`, `pageSetup`, `insertBreak` and `note` are not implemented; a deck has no style catalogue to define into - its look lives in the layout and master - no redline model, no page geometry to set per slide, and no footnotes. `setProperty` covers the core properties only.
- A deck refuses an explicit `"mode": "Tracked"` on any verb that carries one. An omitted mode is route-specific: inline and direct .NET operations resolve to `Direct`, while connection-addressed agent tools inherit `DefaultChangeMode`. Configure a deck connection as `Direct`; see [change mode](document-plans.md#change-mode).
- Legacy `p:cm` comments are neither read nor written.
- SmartArt and other diagrams cannot be edited: their text lives in diagram parts no verb reads or writes, so `changeText`, `fill` and `find` do not reach it. A diagram is a `shape#…` node that can be moved, resized or removed as a whole, and `replaceImage` refuses it.
- `updateChart` deliberately accepts only charts created by OfficeAgent. `setChartData` changes the data of any native chart, but refuses scatter and bubble charts, which plot numbers on both axes rather than values against categories, and surface and stock charts.
- `fillTable` refuses a table with merged cells, which have no single position to fill.
