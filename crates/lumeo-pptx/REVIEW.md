# lumeo-pptx: phase 4 correctness review

An independent read of the engine's code (not the area reports), looking for
bugs a model would hit on decks nobody tuned it on. Every confirmed finding
has a test in `tests/review.rs` that failed before its fix; each fix is its
own commit. Unconfirmed suspicions are listed at the end, marked as such:
they need PowerPoint (not installed here) or a deck that shows the effect.

Besides reading, the engine was run on a deck generated with python-pptx
(title, bullets with levels and notes, column/line/pie charts with embedded
workbooks, a table with a vertical merge, a group with a picture, a slide
link, a picture shared by two slides): set_chart_data (more and fewer
categories and series), insert row/column across the merge, duplicate,
copy_shape of a chart and of a grouped picture, replace_image of a shared
picture, delete_slide, apply_layout, add_slide, move_slide, append_deck and
import_slide in all three modes into a Paper fixture. All verified, reopened
in python-pptx with the expected chart caches and table text, no finding
there beyond the ones below.

## Confirmed and fixed

### 1. apply_layout leaves the animation of a placeholder it removes (medium)
- Input: a slide with an empty body placeholder that has an entrance
  effect, `apply_layout` to a layout without a body placeholder (e.g.
  "Title Only").
- What went wrong: the empty placeholder is removed (as PowerPoint does), but
  `p:timing` still targets its id (`p:spTgt spid`, `p:bldP spid`). PowerPoint
  reports such a file as needing repair. `verify` did not catch it.
- Fix: apply_layout removes the animation effects of the placeholders it
  removes, with the same code as delete_shape (`drop_animations_of`), and
  records `animation_removed`.
- Test: `apply_layout_drops_the_animation_of_a_removed_placeholder`.

### 2. add_section can give two sections the same id (low)
- Input: a deck without sections, `{"op":"add_section","name":"Default
  Section","slide":"s2"}`.
- What went wrong: the "Default Section" created for the slides before s2 and
  the new section both got the GUID derived from "section|Default Section|0".
  Section ids must be unique; PowerPoint merges or repairs.
- Fix: the new section's id is derived again when it equals the default
  section's.
- Test: `add_section_never_gives_two_sections_the_same_id`.

### 3. keep_look bakes colours from the wrong colour scheme (medium)
- Input: `import_slide`/`append_deck` with `"appearance": "keep_look"` from a
  deck whose theme has an `a:extraClrSchemeLst` with colour schemes (common
  in themes from template galleries).
- What went wrong: `Look::new` walked every descendant of the theme and let
  each `a:clrScheme` overwrite the colours, so the last extra scheme (not
  shown anywhere) won over the theme's own scheme: accent1 baked as the
  extra scheme's accent1.
- Fix: only the schemes that are children of `a:themeElements` are read.
- Test: `keep_look_uses_the_main_color_scheme_not_an_extra_one`.

### 4. delete_shape leaves what an mc:Fallback copy used (low)
- Input: `delete_shape` on a shape stored in `mc:AlternateContent` whose
  `mc:Fallback` copy shows its own picture (`r:embed` of another
  relationship), as PowerPoint writes for 3D models, ink and other newer
  objects.
- What went wrong: the whole block was removed, but the relationship ids
  were collected from the `mc:Choice` shape only, so the fallback's
  relationship and its picture part stayed in the package (unused data, and
  the picture of a deleted shape left in a file that may be shared).
- Fix: the ids are collected from everything removed.
- Test: `delete_shape_cleans_up_what_the_fallback_copy_used`.

### 5. append_deck can point two links at the same slide (high)
- Input: `append_deck` of a deck whose slide links to two other slides, with
  the relationships listed out of numeric order (rId3 before rId2; any tool
  that edits relationships can leave them so).
- What went wrong: the links were renumbered one at a time. The first got a
  fresh id (rId2) that the second link still used, and renumbering the
  second rewrote both, so "Tide tables" jumped to the Moorings slide. No
  warning; verify passes, the deck is just wrong.
- Fix: per part, every link gets its new relationship first and the ids are
  rewritten in one pass (links to slides not brought are removed before).
- Test: `append_deck_keeps_each_link_on_its_own_slide`.

### 6. append_deck's receipt misses the links it rewrites (low)
- Input: `append_deck` of a deck with links between its slides.
- What went wrong: the relinked hyperlinks were not in the receipt (every
  other reference rewrite is, as `repaired`), and a link removed because its
  target slide is not in the source's show was removed silently
  (import_slide warns).
- Fix: a `repaired` item `link_target` (source slide -> appended copy) per
  retargeted link, and a warning per removed one.
- Test: `append_deck_reports_the_links_it_retargets`.

## Unconfirmed

- (unconfirmed) Text in shapes that are not placeholders falls back to the
  master's `p:otherStyle` before the presentation's `p:defaultTextStyle`
  (`inherit::text_style_for`, the format read, keep_look's `dest_keys`).
  Whether PowerPoint uses otherStyle for ordinary text boxes is disputed;
  if it does not, effective sizes and colours reported for text boxes, and
  what keep_look writes, are wrong where the two styles differ. Needs a
  deck where they differ, opened in PowerPoint.
- (unconfirmed) `freeze_autofit` writes the shrunk size on runs, fields,
  breaks and the end mark of empty paragraphs, but not on the
  `a:endParaRPr` of a paragraph that has text and no size of its own; if
  PowerPoint lets the end mark's (unshrunk) size set the last line's
  height, the frozen text is taller than what was shown.
- (unconfirmed) `import_slide`/`append_deck` bring a table's custom style
  only when this deck has a `tableStyles.xml`; without one, the imported
  table names a style id the deck does not define (PowerPoint is expected to
  show it unstyled).
- (unconfirmed) `copy_shape` of a placeholder onto a slide that already has a
  placeholder of that type and idx gives the slide two of them; PowerPoint's
  handling of duplicate placeholder indexes is not known here (a warning is
  given about inherited formatting, not about the duplicate).
- (unconfirmed) `copy_shape` of a video or audio shape copies no `p:timing`
  media node (animations are not copied); PowerPoint may then show the media
  without its playback controls.
- (unconfirmed) `set_geometry` on a group whose `a:xfrm` has no
  `chOff`/`chExt` writes `off`/`ext` only (copy_shape's `write_rect` adds the
  child space first); how PowerPoint places the members then is not known.
  `Tree::to_slide_space` and `from_slide_space` also disagree when a group's
  `chExt` is 0 and its `ext` is not.
- (unconfirmed) `duplicate_slide` copies a slide's modern (threaded) comments
  part with the same comment ids, so two parts carry one id.
- (unconfirmed) `import_slide` refuses a source that is a byte-identical copy
  of the open deck ("this deck itself"), since it compares fingerprints, not
  paths; harmless, but the refusal names the wrong cause for a copy.
