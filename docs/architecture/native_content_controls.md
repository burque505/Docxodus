# Native content controls

`DocxSession` treats Word structured-document tags (`w:sdt`) as first-class live
objects. `ListContentControls()` walks every requested story part and returns controls
in package story order and outer-before-inner document order. Every entry includes its
native `w:id`, type, placement, tag, alias, lock, placeholder state, binding facts,
owning part/scope, nesting parent/depth, current text/list values, and mutation status.

## Identity and projection

The public anchor is `sdt:{scope}:{unid}`. For a unique, valid signed 32-bit
`w:sdtPr/w:id`, `unid` is a deterministic hash of that native id; the scope identifies
the owning story. It therefore survives value edits and a normal clean save/reopen,
even though `PtOpenXml:Unid` bookkeeping is stripped. Missing, invalid, or
package-wide duplicate native ids remain enumerable under deterministic diagnostic
anchors but are not mutable. Repeating-item clones receive fresh native ids before
their anchors are made public.

Mutation also requires an exact SDT envelope: one `w:sdtPr`, one `w:sdtContent`,
one `w:id`, no more than one mutually exclusive family marker, and at most one
`w:lock` carrying a native lock value. This envelope is deliberately **stricter than
`CT_SdtPr`**, where both `w:sdtPr` and `w:id` are `minOccurs="0"`: a spec-valid control
from a non-Word generator that omits either is enumerable but not mutable. The gate fails
closed — it never edits markup it cannot address — at the cost of refusing some
schema-legal input Word itself never emits. The same malformed-envelope gate applies through
ancestors, so a valid child cannot bypass a malformed outer lock. Malformed controls stay
enumerable under diagnostic anchors and fail before an undo snapshot. A repeating template
is cloneable only when every nested SDT satisfies the same invariant.

`sdt` is an AnchorIndex kind in both the WML projector and the immutable IR emitter.
The IR captures projector-order anchor facts while its private package is open, so
index parity also holds with `RetainSources=false`. The Markdown oracle indexes the outer
SDT. It prints an inline SDT's content in place, as `Grep` and the HTML render read it,
placeholder text included (issue #1386). Block-level SDTs project their contained paragraphs and
tables, including nested wrappers (#1405), as HTML and `ListBlocks` do. Edits inside a block SDT
produce a whole-document markdown patch because the wrapper projects several blocks.
`ListInlineSpans` additionally returns outer-to-inner `contentControlAnchorIds` for each
run.

## Mutations

The typed surface is deliberately operation-specific:

- `FillContentControlText` and `FillContentControlRichText`
- `SetContentControlChecked` and `SetContentControlDate`
- `SelectContentControlItem` for dropdowns and combo boxes
- `FillContentControlPicture`, using the native-image byte validation and relationship
  management shared with issue #453
- `AddRepeatingSectionItem` and `RemoveRepeatingSectionItem`

Fills preserve `w:sdt`, `w:sdtPr`, `w:sdtEndPr`, and metadata not owned by the
operation. Text fills retain representative run/paragraph properties and clear only
the showing-placeholder marker. Empty rich-text input normalizes to one schema-safe
empty paragraph or run payload, preserving the wrapper and placeholder definition while
clearing its showing-state marker. Picture fills replace the image relationship without
rebuilding the wrapper. Discovery and fill share the same picture topology gate: exactly
one canonical, embedded, mutable image must belong to the control, so `CanMutate` cannot
advertise zero-image, multi-image, linked, or unsupported picture controls as writable.
Repeating clones freshen every nested content-control id,
drawing `docPr` id, and `w14:paraId` — Word 2013+ stamps a paraId on essentially every
paragraph, so refusing to clone one would make the feature inert on real templates;
paraId is package-unique, so the clone mints fresh values from the same allocator native
comment authoring uses. `w14:textId` is deliberately copied verbatim: it is a hash of the
paragraph's text rather than an identity, and Word emits the same value for two paragraphs
with the same content. Clones still reject markup whose identity *is* semantic —
bookmark, comment, permission, custom XML container/range, move, and note-reference. The
clone gate also rejects every live tracked-revision carrier recognized by the revision
registry; duplicating such markup would duplicate its native revision ids and make later
resolution ambiguous. The final item cannot be removed.

Dropdown selection writes the selected item's native `w:lastValue` as well as its
displayed text. Combo boxes do the same for a listed item and also accept custom text;
custom text becomes both the displayed payload and `w:lastValue`. Checkbox fills honor
the selected `w14:checkedState`/`w14:uncheckedState` font on the produced glyph run.

Whole-content replacement and repeating-item removal use the same bookmark-removal
gate as other structural edits: crossing or externally referenced ranges fail before
history changes. Rich-text links are validated against the document that will remain
after replacement, so a payload cannot target a bookmark it simultaneously removes.
After a successful replacement/removal, owner-local hyperlink relationships are
promoted or reference-counted away and unreferenced image parts are swept. Undo/redo
restores that XML and package relationship topology together.

Every successful operation is one undo/redo step. Text, rich-text, checkbox, date,
dropdown, and combo-box fills support inline and block controls only. Row/cell controls
remain enumerable; picture and repeating-section operations use their own structural
shape checks instead of the text-placement rule. Empty and nested-SDT-only payloads derive
row/cell/block/inline placement from their nearest owning content-model boundary rather
than defaulting to block placement.

## Tracked fills (issue #763)

Under `render_inline` the operations that have a faithful native tracked representation
record one, and the rest refuse with an operation-specific reason:

| Operation | Tracked shape |
|-----------|---------------|
| `FillContentControlText`, `FillContentControlRichText` | The replaced runs become `w:del` (inline) or the first replaced paragraph hosts the deletion and the first inserted block while further old paragraphs take deleted marks and further new ones inserted marks (block) — Word's own shape for retyping a control. The wrapper and its properties are untouched; accept yields exactly the payload, reject exactly the original. |
| `FillContentControlPicture` | The run carrying the picture becomes `w:del` and a fresh run with the new blip `w:ins`; both media parts stay referenced until the revision resolves. |
| `AddRepeatingSectionItem` | The clone is a tracked content-control insertion: paired `w:customXmlInsRangeStart/End` cross its tags and its paragraphs are inserted content. An item containing a table or an inline nested control refuses. |
| `RemoveRepeatingSectionItem` | The item is a tracked content-control deletion (the shape `DeleteRange` uses) and stays live — reported in `Modified` — until the revision resolves. |
| `SetContentControlChecked`, `SetContentControlDate`, `SelectContentControlItem` | Refused: the state lives in `w:sdtPr` (`w14:checked`, `w:date`, `w:lastValue`), which no revision covers. |

Revision markup is transparent to the registry. Placement detection skips the custom-XML range
markers and reads an inline `w:ins`/`w:del` as the runs it wraps, so a control still lists as
inline or block after its own tracked fill instead of falling to `unknown placement` — a gap a
tracked `ReplaceTextAtSpan` through an inline control used to open too. Filling a control again
under tracking follows Word: runs inside the session author's own `w:ins` are un-inserted (the
first attempt leaves no trace), runs inside another author's insertion are deleted inside it, and
already-deleted runs stay as they are; accept yields the latest payload, reject the original. A
repeating section's default template is its last clone-safe item: the item a tracked add just
inserted carries revision ids and range markers no clone may repeat, so the pristine item before
it stays the template until the revision resolves, and the section stays writable meanwhile.

## Nested controls (issue #763)

A text or rich-text fill of a target that contains nested controls takes
`ContentControlFillOptions.NestedControls`:

- `Refuse` (default) fails with `ContentControlNestedFillUnsupported`, as before.
- `Preserve` keeps every nested control in place: the payload replaces only the direct
  payload children that neither are nor contain a nested control, at the position of the
  first replaced child. `ChildFills` (`{ anchorId: text }`) fills named nested text or
  rich-text controls in the same operation; each key must be a nested control of the
  target and must pass its own gates, or the whole call fails without mutating.
- `Replace` discards the whole payload, nested controls included; each removed control is
  reported in `Removed` (in `Modified` under tracking, where it stays live until the
  revision resolves). A locked or data-bound nested control refuses, so no protected
  control is discarded by implication. Under tracking, only block-level nested controls
  can be replaced; an inline nested control needs `Preserve`.

Checkbox, date, list and picture payloads are atomic, so those fills still refuse a target
with nested controls.

`ContentControlInfo.NestedControlAnchorIds` lists a control's nested controls, and
`ContentControlInfo.Operations` reports, per operation of the family — and per nested
policy when the target contains nested controls — whether it would succeed and why not,
evaluated by the same gate the operation applies (`GateContentControlOperation`) in the
same order. `CanMutate` remains the entry for the family's default operation and options.

## Anchor and receipt lifecycle

Typed fills preserve the selected wrapper identity and return that `sdt` anchor in
`Modified`. `AddRepeatingSectionItem` returns the fresh item anchor in `Created` and the
section anchor in `Modified`. `RemoveRepeatingSectionItem` returns the item anchor in
`Removed` and the section anchor in `Modified`. These identities remain usable through
undo/redo according to whether the corresponding wrapper is live.

Generic tracked `DeleteRange`/`DeleteSection` keeps a selected SDT wrapper live until
revision resolution. Its receipt therefore reports the wrapper `sdt` anchor and every
retained descendant anchor in `Modified`; a structural fall-through that is actually
removed appears in `Removed`.

## Locks, bindings, and nesting

Content locks are effective through ancestors **for the content-control operations on
this page**. Unless the session maintains controls (below), `w:lock` is not consulted by
the generic anchor-addressed surface: an op such as `ReplaceTextAtSpan` or `DeleteRange`
still edits through a `contentLocked` control. Honouring `w:lock` document-wide is a separate change to the generic
mutation path and is outside issue #452. A locked target or ancestor fails
without changing history. A whole-content replacement that would discard a nested
control is also refused; callers address the nested child directly.

`CanMutate` is the single honest answer to "would a mutation succeed?", and discovery
evaluates the same gates the mutation does, in the same order. That includes the
session-level ones: under `render_inline` tracked-change mode a checkbox, date or list
control reports `CanMutate: false` with the tracked reason (text, picture and repeating
operations record native revisions — see Tracked fills), and a whole-content replacement
whose bookmark ranges the fill would orphan — or that an internal hyperlink still targets
— is reported unmutable before it is attempted. A registry that advertised a mutation the
session is guaranteed to refuse is worse than no registry: an agent planning off it
builds a batch that cannot apply.

For repeating sections, `CanMutate` describes the default operation honestly: a
section must have a safe final clone template, and an item is removable only when it
is a direct child, at least one sibling item will remain, and its wrapper is not
locked. Orphaned/non-direct items and clone-sensitive templates remain enumerable with
the corresponding diagnostic.

Bindings fail closed unless the session maintains controls. Both `w:dataBinding` and the Office 2013
`w15:dataBinding` form are recognized. `bindingPolicy: "detach_target"` is the only
opt-in: it removes the selected control's own native binding element before the
mutation. It never removes an ancestor binding and never edits or regenerates a
Custom XML data part. A target inside a bound ancestor is always refused.

## Maintained controls

(dAHKxodus fork.) With `DocxSessionSettings.MaintainContentControls` (`maintainContentControls` on the wire,
`maintain_content_controls` in Python; off by default) every operation that changes what a content control holds leaves
the control as Word would, whichever operation it is: typed text, a typed fill, a replaced match, a deleted block. It is
meant for a session a person types in. With it off, the operations above work as described and the generic ones change a
control's text and nothing else.

What follows an edit is part of its undo step. The rules were measured: `docs/ooxml_corner_cases.md`, "Typing in content
controls".

| The edit | What follows |
|---|---|
| reaches into a placeholder that shows | It takes the whole placeholder, and text it puts there replaces it, in the formatting the control sets for its text (`w:sdtPr/w:rPr`). A placeholder is no text of the document, so its removal is never a tracked change. |
| takes all a control holds | The control shows its placeholder: the building block `w:placeholder` names in the glossary part, with its character style brought over when the document lacks it; else the placeholder it showed earlier in the session; else five spaces. While struck text is left in it, it shows none. |
| deletes text past both ends of a control | The control goes too. With tracking on it is marked as deleted, as `DeleteRange` marks one. |
| deletes the last paragraph a control is around | The control goes with it. A table cell, header, footer, note or text box that is left without the paragraph it needs gets an empty one. |
| changes a date's text | `w:fullDate` becomes the day the text writes out, and is removed when it writes none. |
| changes a bound control | The value is stored, and every other control bound to it, in any story, shows it: a date in its own format, a list by its item's display text, a check box by its glyph, an empty value by the placeholder. Of several bound controls one operation changes, the first decides. |
| puts text in a `w:temporary` control | The control goes and its text stays. |
| checks a box, sets a date or selects an item (`SetContentControlChecked`, `SetContentControlDate`, `SelectContentControlItem`) | As if it were typed: the control's own formatting, the stored value, the other controls. The paragraph stays the same one. An item whose value or display text is empty brings the placeholder back. |
| does one of those with changes tracked | They are refused without this setting. The old text is struck and the new inserted after it, a check box's new mark before the old one; choosing again replaces the insertion, and a check box turned back has no change left. Rejecting brings back the date, the state and the stored value too. |

An edit a control does not allow is refused, and the operation rolls back:

- `content_control_locked` for a change of locked content, or of a group's own text, and for deleting a control that is
  locked against it. A control inside a locked one or a group stays open unless it is locked itself.
- `content_control_wrong_type` for text in a check box, and for text in a drop-down list that is none of its items.

A typed fill of a bound control needs no `detach_target` then, since the stored value follows it, and a locked ancestor
does not lock the controls in it; `ListContentControls` reports both. A date control also reports `DateValue`, its day, and
`DateText`, that day in the control's own format, which Word shows once the caret leaves the control; a list reports `Items`,
each with its text, its value and whether choosing it brings the placeholder back; a check box `IsChecked`.

`EditResult.SettledBlocks` names the paragraphs changed this way, the edit's own among them when it was one. A client that
draws its edits itself draws those again.

### Stored values

`w:storeItemID` names a custom XML part or one of the two parts of document properties. An id the document does not have
is looked for in every custom XML part. `StoredValuePath` reads the paths Word writes and the ones templates written by hand
use. Two things cannot be stored: a value whose path it does not read, and formatted content (`w15:dataBinding`, which
stores a whole package as one XML text) that needs other parts, such as a picture or a link. Then the edited control loses
its binding, because Word shows the stored value when it opens a document, and the old one would replace the edit. Undo and
Redo bring back the stored values with the text.

### Which side of an edge

An offset at the edge of an inline control is both in the control and beside it. `ReplaceTextAtSpan` and
`ReplaceTextAtSpanWithFormat` take an optional `contentControlId`: a control's anchor id puts the text in that control, the
empty string directly in the paragraph. The empty string with a non-empty span and no text also removes a control the span
covers exactly, in the paragraph or around it alone, as a second Backspace does in Word.

A control that holds no text, as when all of it is struck through, has both its sides, and the place in it, at one offset.
There `"after <id>"` and `"before <id>"` put the text beside it. `deletedTextSide` is then its side of the struck text between
that control and the next one, so every place a caret can stand among struck text and struck controls has a name, but one
between two struck pieces with no control between them.

The render option `contentControls` (`WmlToHtmlConverterSettings.StampContentControls`) tells an editor where the edges are.
The converter leaves the controls out of its output and marks their text instead: `data-sdt` names the controls a run is
in, outermost first, and `data-sdt-kind` the kind of each with its flags (`Internal/ContentControlMarks.cs`). A control in a
`w:del`, struck with its paragraph, gets no marks: it is gone, and nothing goes in it any more.

### How it runs

Each operation calls `InvalidateProjectionCache` once its change is made, and that calls `KeepControls` before anything reads
the edited tree. So upkeep is part of the operation, and can still refuse it. What every control holds is noted before the
first edit; after that a channel of `PartChangeTracker` names the blocks that changed, so an edit costs the blocks it
touched and not the whole document. Updating fields refuses nothing (`ControlUpkeep.SettleOnly`), and a raw XML edit is
left as written (`ControlUpkeep.Leave`).

### In the browser editor

The editor turns both options on. `npm/src/content-controls.ts` reads a paragraph's marks. The edges of the controls in the
paragraph part its text into stretches, and a caret's *slot* is the number of edges before it; slot and offset together name
one place, though two slots can look the same on the page. `editor.ts` ("Content controls") does itself what a browser gets
wrong there: typing and deleting at an edge, arrow keys across one, Enter, Tab, clicks, pasting and composed text. A
paragraph with controls is drawn again when its typing is stored, and so are the paragraphs in `settledBlocks`, on every page.

A selection over a line's end, typed over or deleted, follows what Word was measured to do: a control it covers in its first
or last paragraph goes with the text, prompt or not, and one it starts or ends in stays with what is left in it. With changes
tracked the covered control stays, its text struck. A selection from or into a table does not follow this rule yet.

### Picking

`npm/src/control-picker.ts` draws the arrow button at the end of a list, a combo box or a date control that the caret is in,
the list and the calendar. None of them takes the focus: the caret stays where it is, and while a list or calendar is open
the keys go to it first. `editor.ts` ("Picking") opens it, by the button or Alt+Down, stores what was typed in the control before that, and
sends the choice as one operation, so as one step of Undo. Choosing what the control shows already sends nothing. A click on a
check box's mark, or Space in it, turns it. The rules are Word's: `docs/ooxml_corner_cases.md`, "Choosing in content controls".

The browser build has no culture data but English. For a date in another language it asks the page for the names
(`npm/src/date-names.ts`, `wasm/DocxodusWasm/DateNames.cs`), and the editor gives the browser's.

### Not done

- Opening a document changes nothing. A control whose text differs from the stored value shows its text; Word shows the
  stored value.
- Picture controls and repeating sections are not kept: they are as an edit leaves them.
- In the browser editor text pasted in an inline control, or in one that holds plain text, loses its formatting, and a picture
  control takes no picture.

## Transports

The shared JSON facade, WASM bridge, TypeScript package, Python host/client, and MCP
server expose the same typed operations. Options JSON is strict: the only fill option
is `bindingPolicy`, with `preserve` (default) or `detach_target`. The MCP grouped tool
is `docxodus_content_controls`; it advertises the same optional optimistic
`preconditions` guard as the other mutating tools, and its mutating actions participate in
`docxodus_mutations` apply/preview rollback, while `list` is read-only and rejected as
a batch step. Picture bytes cross JSON transports only as base64.

A date control holds a day, not a time, so filling one saves only the day, as the desktop word
processor does. The day saved is the day written in the value, whatever the computer's time zone.
Each of these saves 4 March 2032:

```python
session.set_content_control_date(anchor, "2032-03-04")
session.set_content_control_date(anchor, "2032-03-04T01:00:00+05:00")
session.set_content_control_date(anchor, "2032-03-04T23:30:00-12:00")
```

A .NET caller passing a date with an offset gets the day as written too. Without display text the
control shows the day the way it is set up to show dates, as the desktop word processor does when a
date is picked: a control showing the month's name in British English reads "4 March 2032", and one
with no language set uses US English. A control on a calendar other than the Gregorian one, or in a
language whose usual calendar is another one (such as Thai), shows 2032-03-04, and so does, in the
browser build, a format that needs month or day names in a language other than English when the page
offers none. Empty display text leaves the control showing nothing.

Failures are structured `EditErrorCode` values, including not found, malformed,
unsupported family/placement, wrong type, locked, bound, invalid value, unsafe nested
fill, and repeating-section constraint errors. Refused operations do not consume undo
history.
