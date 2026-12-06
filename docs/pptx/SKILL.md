---
name: lumeo-pptx
description: "Work with Microsoft PowerPoint `.pptx` files using the installed `lumeo-pptx` command line: read, edit and combine presentations, including slides, sections, custom shows, layouts, shapes, groups, pictures, tables, charts with their data, speaker notes, inherited formatting and deck comparisons. Use it for any PowerPoint task instead of installing or scripting another library."
---

# lumeo-pptx for PowerPoint

Edit PowerPoint files only with `lumeo-pptx`: never unzip the XML or rebuild the file with another library. Output: one line of JSON.

## Commands

```sh
lumeo-pptx outline deck.pptx                     # slides with titles, layouts, sections; custom shows
lumeo-pptx read deck.pptx s3                     # every shape: id, name, kind, group, z, placeholder, inches, text
lumeo-pptx read deck.pptx s3/shape:7             # paragraphs and runs; also s3/shape:9/r2/c3, s3/notes, layout:NAME
lumeo-pptx read deck.pptx slides                 # lists: sections layouts placeholders masters custom_shows notes charts chart_data images pictures tables parts
lumeo-pptx read deck.pptx format:s3/shape:7      # effective font, size, RGB colour, bullet, fill and line, each with where it came from
lumeo-pptx find deck.pptx "berth fees"           # --slide S, --shape SH, --match exact
lumeo-pptx diff before.pptx after.pptx --full    # content.changes: slide order, text, tables, notes, lists, ...
lumeo-pptx apply deck.pptx ops.json --out out/deck.pptx
lumeo-pptx schema pptx copy_shape set_chart_data # ops' fields, example, rules (several in one call)
```

`apply` runs all ops or none, verifies and saves to `--out` (or `--in-place`). Put every edit in one `apply`.

## Saying where

- Slides: `s3` (the third in show order) or the slide's title: `{"slide": "Harbor budget"}`. A title used twice is refused with each slide as an option.
- Shapes: `s3/shape:7` (7 is the PowerPoint shape id `read s3` shows; shapes inside groups have their own ids), or an anchor `{"slide": "s3", "shape": "Berth map"}` by name. Repeated names are refused with one ready op per shape: use the id. Text: `{"text": "third quarter", "slide": "s3", "shape"?: ..., "occurrence"?: 2}`; `"shape": "notes"` is the speaker notes.
- Ops match the exact text (add `"match": "normalized"` for other case, spacing or quotes). `find` counts what an op would match and lists near-misses under `variants`: change those only if the task names them.
- Lengths are inches (`2.5`) or strings with a unit: `"6cm"`, `"40pt"`, `"914400emu"`. Positions are slide coordinates, also for shapes in groups. Table rows and columns count from 1.

## Ops

`?` = optional. `lumeo-pptx schema pptx OP [OP ...]` prints ops with an example: ask for all you need at once.

- Text: `replace_text {target, with, all?}` rewrites only the characters that differ and keeps run formatting. `set_text {target, text? | paragraphs?}` replaces a shape's, cell's or the notes' whole text; `paragraphs` items can be `{"runs": [{"text": "Fees: ", "bold": true}, {"text": "unchanged"}]}`.
- Notes: `set_notes {slide, text? | paragraphs?}`. A slide without notes gets its own notes page; no other slide is touched, and reading never creates notes.
- Slides: `delete_slide {slide}`, `move_slide {slide, after? | before? | position?, section?}`, `duplicate_slide {slide, ...}` (right after the original, same section, own chart, workbook and notes), `add_slide {layout, title?, body?, after? | before? | position?, section?}`. Add `"section"` whenever the task names one: a slide placed where two sections meet is refused otherwise. To add a slide that looks like existing ones, `duplicate_slide` one and `set_text` its title and body.
- Sections and shows: `add_section {name, slide?}`, `rename_section`, `delete_section` (its slides join the section before), `set_custom_show {name, slides}`. Deleting a slide takes it out of its section and every custom show; new slides never join a custom show unless you set it.
- Layouts: `apply_layout {slide, layout, placeholders?, reset_formatting?}` links placeholders to the new layout and keeps explicit positions; list shapes in `reset_formatting` whose text should take the new layout's style. `read placeholders` lists each layout's slots.
- Other decks: `import_slide {source, slide, appearance, layout?, placeholders?, after?}` and `append_deck {source, appearance, layout?, after?}`. `appearance` is required:
  - `source_template`: keep the source's own layout, master and theme. Slides from the same template share one copy.
  - `destination_layout`: use this deck's `layout`. `{"slide": "X"}` means the layout slide X uses. Map placeholders with `placeholders` when asked.
  - `keep_look`: write the slide's current look (fonts, colours, positions) onto it over this deck's templates, so a later theme change leaves it alone.

  Notes, pictures, charts (with their own workbook) and links come along. The source file is never changed.
- Shapes: `delete_shape`, `rename_shape {target, name}`, `set_geometry {target, left?, top?, width?, height?}`, `arrange_shape {target, to: front|back|forward|backward | behind | in_front_of | z}` (stacking order only; a shape in a group moves among its group). `copy_shape {target, to?, name?, left?, top?, width?, height?}`: a copied chart gets its own chart and workbook, pictures share the image, links keep their targets; address the copy by its new name afterwards.
- Pictures: `replace_image {target, path}` embeds the file in its own format and keeps crop and frame. Only that picture changes, even when other pictures share the old image; `read pictures` shows which share it.
- Tables: `insert_table_row {target, after? | before?, values?, format_from?}`, `insert_table_column` (same), `delete_table_row {target, row}`, `delete_table_column {target, column}`, `merge_table_cells {target, from: "r1/c1", to: "r1/c5"}`. New cells copy the neighbour's formatting; a merge the new line falls inside grows by itself, but a heading merged across all columns must be extended with `merge_table_cells`. Numbers shift after inserts: plan later ops with the new numbers.
- Charts: `set_chart_data {target, categories, series: [{"name": "Ferries", "values": [14, 22, null]}]}` takes the whole data set and updates the chart and its embedded workbook together; type and formatting stay. A chart shared by several frames, or a workbook shared by several charts, is separated first; a chart without a workbook stays without one. Read the chart's address first.
- Text sizing: `freeze_autofit {target, min_size?}` turns shrink-to-fit into explicit sizes and line spacing at what is shown now, so later edits do not shrink it.

```json
[{"op":"replace_text","target":{"text":"third quarter","slide":"Harbor budget"},"with":"fourth quarter"},
 {"op":"set_chart_data","target":{"slide":"Harbor budget","shape":"Berth fees"},"categories":["Spring","Summer"],"series":[{"name":"2031","values":[41,57]}]},
 {"op":"move_slide","slide":"Harbor budget","after":"s1","section":"Finance"}]
```

## Reports

Some tasks ask for a JSON report rather than an edited deck. Build it from Lumeo's output: `read format:...` gives effective fonts, sizes, RGB colours (theme and colour map resolved; null means no single fixed colour) and list markers (`{kind, marker, font, size_pt}`). `diff A B --full` gives `content.changes` with `slide_title`, `shape_id`, `before` and `after` already in report shape; `not_shown` (renames, re-split runs, stacking of shapes that do not overlap) is for reference only. Write the report file with a short script that reads that JSON; never guess a value Lumeo reports as null.

## Before and after

- Read before you write: `outline`, then `read` the slide, the shape and the lists the task touches. Ops name things by what those reads show.
- Slide positions shift after deletes, moves and inserts: within one `apply`, prefer titles, names and ids.
- `apply` prints what `changed` (your edits, and what followed from them as side effects, such as unshared images or removed parts) and `warnings`: read them.
- Refused (exit 2, nothing written): `{"refusal":{kind, where, why, options}}`. `where` names the op (`ops[1]`); `options` hold corrected ops: run one as it is rather than working around the refusal.
