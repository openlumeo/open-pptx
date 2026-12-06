# lumeo-pptx: design note for the feature agents

This crate is the PowerPoint engine. The foundation gives you the deck model,
addressing, text editing, the copy machinery, id allocation, reads and verify.
You add ops, read targets and checks in the files named for your area; you
should not need to touch `ops/mod.rs`, `read/mod.rs`, `outline.rs` or
`verify.rs` (they already list your files).

| area | agent | your files |
|------|-------|------------|
| slide lifecycle (delete, move, add from layout, sections, custom shows, clone, apply layout) | A | `src/ops/slides.rs`, `src/read/slides.rs` |
| composition (import a slide, append a deck; three appearance modes) | B | `src/ops/compose.rs` |
| shapes (z-order, copy shape, replace image, group-aware targeting) | C | `src/ops/shapes.rs`, `src/read/shapes.rs` |
| tables and charts | D | `src/ops/tables.rs`, `src/ops/charts.rs`, `src/read/charts.rs` |
| formatting and diff (effective formatting, autofit freeze, deck diff) | E | `src/read/format.rs`, additions to `src/ops/text.rs`, `src/read/diff.rs` |

## The engine and its trees

`PptxEngine` holds the `Package` and a cache of parsed parts (lossless
`XmlDoc` trees from `lumeo_core::xmltree`).

- `engine.doc(part)` -> `Arc<XmlDoc>` (read). `engine.doc_mut(part)` ->
  `&mut XmlDoc` (edit; the part is written back by `flush`, only if its text
  changed). `engine.set_doc(part, tree)` installs a tree for a part you added.
- The dispatcher flushes after every op. Inside an op, call
  `engine.snapshot()` (flush + clone of the package) before you copy from the
  same deck.
- Namespaces are classes (`names::P`, `A`, `R`, `C`, `P14`...), so
  `doc.is(n, P, "sp")` works whatever prefix a file uses. Files from other
  tools redeclare `xmlns:a` on every element or use `ns0:`: create elements
  with `doc.new_element(context, A, "r", "a")` (it picks the prefix bound at
  `context`); if `A` is not bound there, declare it on the new element (see
  `ops/text.rs::add_shape_body`).
- Never rewrite a part you do not need to. Untouched parts stay
  byte-identical (tests check this with `changed_parts`).
- Schema child order matters (PowerPoint repairs files otherwise). Insert at
  the schema position, not at the end: e.g. `p:presentation` is
  `sldMasterIdLst, notesMasterIdLst, handoutMasterIdLst, sldIdLst, sldSz,
  notesSz, ..., custShowLst, ..., extLst`; `p:sld` is `cSld, clrMapOvr,
  transition, timing, extLst`; `a:rPr` children are ordered as in
  `text.rs::RPR_ORDER`.
- No clock, no randomness, no network: ids that look random (GUIDs) are
  derived from stable inputs (`ops/notes.rs::stable_guid`).

## The model (`pres.rs`, `shapes.rs`, `text.rs`, `inherit.rs`)

- `engine.pres()` -> `Pres`: `slides` (show order: `index` 1-based, `id` =
  `p:sldId/@id`, `rid`, `part`, `node`), `masters`, `notes_master`,
  `slide_size`, `notes_size`, `sections` (name, id, slide ids), and
  `custom_shows` (name, id, presentation relationship ids). Read fresh each
  call, so an op sees the ops before it.
- Chains: `layout_of(slide)`, `master_of(layout)`, `theme_of(master)`,
  `notes_of(slide)` (never creates), `layouts(&pres)` (every layout with name,
  type, master), `slide_title(slide)` (title placeholder, else a shape named
  like a title), `slide_hidden`.
- `shapes::tree(&doc)` -> `Tree { root, shapes }`: the shape tree flattened in
  z-order, groups included with their members after them (`parent`,
  `groups` = ids of enclosing groups, `z` = position among siblings), kind
  (`Kind::Shape/Group/Picture/Table/Chart/Diagram/Ole/Graphic/Connector/Ink`),
  placeholder (`ty`, `idx`, `has_idx`), stored `xfrm`, `txbody`,
  `graphic_uri`. `mc:AlternateContent`: the first `mc:Choice` is listed
  (`alternate: true`), the `mc:Fallback` copy is not. `to_slide_space` /
  `from_slide_space` convert through group transforms.
- `text::paragraphs(doc, body)` -> `Para { node, items, text }`; items are
  runs, line breaks (`\n` in the text), fields and other inline objects.
  `text::replace_range(doc, &para, start, end, new)` is the one text edit
  primitive (narrows to the differing characters, keeps formatting, refuses
  across a break or into a field). `text::set_paragraphs(doc, body, &[NewPara])`
  rewrites a body. `text::rpr_json`, `para_json`, `color_json` give stored
  formatting for reads.
- `inherit.rs`: `engine.placeholder_chain(part, &ph)` -> `Chain { layout,
  master }` (slide -> layout by idx then type; layout -> master by type
  family: title/ctrTitle -> title, body/subTitle/obj/chart/tbl/... -> body);
  `effective_xfrm` (own, else layout's, else master's);
  `text_style_for(ph)` (`titleStyle`/`bodyStyle`/`otherStyle`). Agent E builds
  effective run/paragraph formatting on this: shape lstStyle -> layout
  placeholder -> master placeholder -> master `p:txStyles` -> presentation
  `p:defaultTextStyle`, then the theme for `+mn-lt` fonts and scheme colors
  through the master's `p:clrMap` (and a slide/layout `p:clrMapOvr`).

## Addresses and anchors (`address.rs`)

```
s3                      slide 3 in show order
s3/shape:7              the shape whose p:cNvPr id is 7 (also inside groups)
s3/shape:7/p2           its paragraph 2
s3/shape:9/r2/c3[/p1]   a table cell (and its paragraph)
s3/notes[/p1]           the speaker notes (the notes page's body placeholder)
layout:NAME[/shape:2]   a layout by p:cSld name; master:2/layout:NAME when names repeat
master:1[/shape:3]      a slide master
```

Anchor objects: `{"slide": "s3" | 3 | "3" | title, "shape": id | "shape:7" |
name | text | "notes", "text", "in": ADDRESS, "occurrence", "match"}`.
Resolution functions (all refuse with `target_not_found` /
`ambiguous_target` and ready-to-run options):

- `resolve_slide(&pres, &value, op, "path.in.op")` -> `SlideRef`
- `resolve_layout(&pres, master, name, at)` -> `LayoutRef`
- `resolve_container(&pres, &Container, at)` -> `Place { part, label, slide, notes }`
- `shape_by_id(&place, id, at)`, `resolve_shape_in(&place, &value, op, path)`,
  `resolve_shape_target(&value, op, field)` -> `ShapeTarget { place, tree, index }`
- `resolve_body_target` (shape, cell or notes), `notes_target(&slide)`
- `search(&anchor, op, field)` / `resolve_text(...)` -> `Search { spots, docs,
  hits }` and the one `Hit`; `not_found_refusal` adds the normalized near
  misses and matches outside the scope as options.
- `with_field(op, "target.slide", value)` builds the option ops.

Use these in every op so targeting behaves the same everywhere. Shape ids are
the canonical address: reads list them, receipts use them.

## Package plumbing (`pkg.rs`) and ids (`alloc.rs`)

- `engine.rels(part)`, `rel(part, rid)`, `related(part, short_type)`,
  `add_rel(part, type, target, external)` (fresh `rIdN`, target written
  relative), `rel_to(part, type, target)` (reuse or add), `remove_rel`,
  `retarget_rel`, `incoming(part)`, `reachable()`.
- `engine.content_type(part)`, `ensure_type(part, ct)`, `add_part(name, bytes,
  ct)`, `remove_part(part)` (with its rels and override).
- `engine.drop_unused_rels(part, &rids)` removes the relationships of those
  ids that the part's XML no longer uses; `engine.prune(&targets)` then
  removes parts nothing reachable points at (and what only they reach), and
  nothing else. This is how `delete_shape` cleans up; a slide deletion is the
  same with the presentation's slide relationship.
- `pkg::rids_in(doc, node)` (every `r:*` id in a subtree), `pkg::remap_rids`.
- `alloc::ShapeIds::of(doc).take()` (unique per part, including fallback
  copies), `alloc::next_slide_id(pres_doc)` (>= 256),
  `alloc::next_master_layout_id(pres_doc, &[master docs])` (>= 2147483648,
  shared space), `alloc::next_rel_id`, `alloc::free_partname(pkg, dir, stem,
  ext)` (never collides, deleted names included), `alloc::split_partname`.

## The copy machinery (`copy.rs`)

```rust
pub enum Policy { Copy, Share, Map(String), Drop }
pub struct Edge<'a> { pub source: &'a str, pub rel: &'a Relationship, pub target: &'a str }
pub struct CopyOptions<'a> { pub policy: &'a dyn Fn(&Edge) -> Policy, pub dedup_binaries: bool }
pub struct Copied { pub root, pub parts /* src -> new */, pub linked, pub deduped, pub dropped }
pub fn copy_graph(dst: &mut PptxEngine, src: &Package, root: &str, opts: &CopyOptions) -> Result<Copied>
pub fn copy_rels_for(dst, dst_part, src: &Package, src_part, rids: &BTreeSet<String>, opts) -> Result<(BTreeMap<old, new rid>, Copied)>
pub fn default_policy(edge: &Edge, same_deck: bool) -> Policy
```

- Every copied part gets a fresh name in its source folder; its rels keep
  their ids (the XML refers to them) with new targets; content types are
  added; external targets are kept; a part reached twice is copied once (a
  notes page's back-pointer lands on the copied slide).
- `src` is another deck's `Package`, or `engine.snapshot()` for the same deck.
- The policy decides per relationship. Typical: clone slide =
  `default_policy(e, true)` (layout, notes master, pictures shared; notes,
  charts, workbooks, SmartArt, OLE copied). Import into another deck: map the
  layout (`Policy::Map(dst_layout)`) and the notes master, copy the rest
  (`default_policy(e, false)` drops links to other slides). Keep-source-
  formatting: `Copy` the layout too, then its master (`slideMaster`) and theme;
  register the new master in `p:sldMasterIdLst` with
  `next_master_layout_id`. `dedup_binaries: true` shares identical pictures.
- The copy is not registered: add the relationship and the XML that makes it
  reachable (`add_rel(presentation, rel::SLIDE, &copied.root)` + a `p:sldId`
  from `next_slide_id`; see `tests/copy.rs::append_slide`). Then fix what the
  copied XML says about the old place if needed (sections, custom shows).
- Shape copy: `copy_rels_for` for the ids `rids_in(shape)`, `deep_clone` the
  shape, `remap_rids`, a fresh id from `ShapeIds`, then insert it.

## Adding an op

1. In your `ops/<area>.rs`, write `fn my_op(engine: &mut PptxEngine, op:
   &Value, ctx: &mut OpCtx) -> Result<()>` and add an `OpSpec { name,
   required, optional, run, example, note }` to `OPS`. The dispatcher already
   rejects unknown/missing fields and op fields placed inside an anchor.
2. The example uses invented text (never text from Paper's tasks or
   fixtures); it must pass the op's own field check (a unit test checks).
   The note says the rules in a sentence or two for a model.
3. Record every change: `ctx.requested(location, what, before, after)`,
   `ctx.side_effect`, `ctx.shifted` (slide positions after a move),
   `ctx.repaired` (a reference rewritten to keep pointing at the same thing),
   `ctx.warn`. Locations are addresses (`s3/shape:7/p2`) or part names.
4. Refuse with a specific kind (`invalid_op`, `target_not_found`,
   `ambiguous_target`, `unsupported_structure`, ...), a `where`, a `why`
   written for a model, and options (ready-to-run ops) whenever the fix is
   knowable. A refused op leaves nothing behind (the session applies ops on a
   scratch copy).
5. The CLI help lists every op name from the schema; `--help` must stay
   within 40 lines and 2600 characters (`crates/lumeo-cli/tests/guide.rs`).
   The pptx op list has room for about one more line; when it overflows,
   shorten a help line elsewhere rather than raising the limits.

## Adding a read target or a check

In your `read/<area>.rs`: a `ReadTarget { name, about, list, summary }` in
`TARGETS` (`list(&ReadCtx) -> Vec<Value>`, paged by `read`; a `summary`
puts it in the outline) and a `CheckSpec { name, ok, failed, warn_only, run }`
in `CHECKS` (`run` returns one line per problem). Problems present when the
deck was opened are reported as warnings, new ones fail (`warn_only` checks
always warn). Address reads (`s3/shape:9` for a table, ...) live in
`read/content.rs`; if your area needs a richer read of an address, add a
function in your file and call it from there with a one-line change.

## What verify checks

lumeo-core: relationship targets exist, every part has a content type, XML is
well formed, the package reopens. This crate: `pptx.reachable` (every part
reachable from the root), `pptx.relationship_ids` (every `r:*` id in XML is
defined), `pptx.slide_ids` (unique, 256..2147483647, entries resolve, list
relationships have the right type), `pptx.shape_ids` (unique per slide,
layout, master, notes page), `pptx.notes_links` (one notes page per slide,
pointing back), `pptx.sections` (sections and custom shows name existing
slides; every slide in a section when sections exist), `pptx.chart_workbooks`
(warning: a workbook shared by charts).

## Tests

`tests/common/mod.rs` builds decks (`deck().slide(..).notes(..).part(..)`,
shape helpers `sp`, `ph`, `pic`, `grp`, `table`, `chart_frame`) and has
`session`, `commit`, `refused`, `reopen` (saves, reopens, asserts verify
passes) and `changed_parts`. Fixtures from Paper's MIT evals live in
`tests/corpus/paper-evals/` (`pptx--<task>--<file>.pptx`). The harness is
`bench/office-h2h/run_pptx_tasks.py` (Paper's graders, unmodified); specs are
`bench/office-h2h/pptx-tasks/<task>/lumeo.json`.
