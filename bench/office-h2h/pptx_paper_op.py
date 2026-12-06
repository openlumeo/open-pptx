"""paper-pptx 0.2.1: one operation, the way its guide (skill/pptx/SKILL.md and
references/paper-api-routing.md) recommends: open, target by unique name or
inspected anchor, edit through the guarded Paper API, save with
pptx.package.patch_save (keeps the bytes of unchanged parts). Prints one JSON line.

usage: pptx_paper_op.py OP IN OUT PARAMS_JSON
Slides are 0-based indexes ("slide"); shapes are named ("name") and found with
the group-aware *_by_name lookups, which refuse duplicates.

OP and PARAMS
  open_save      {}                                Presentation(IN).save(OUT) (no edit, no patch_save)
  replace_one    {find, new}                       inspect_text over every slide; the one block whose
                                                   text contains `find` -> replace_text_at(anchor).
                                                   0 or 2+ such blocks: reported as a refusal by this
                                                   script ("wrapper:not_found" / "wrapper:ambiguous"),
                                                   as a model following the guide would stop
  replace_all    {find, new, include_notes?}       pptx.edit.replace_text
  set_text       {slide, name, text}               shape.text_frame.text = text (upstream API)
  replace_image  {slide, name, image}              picture_by_name(name).replace_image(image)
  chart_data     {slide, name, categories, series} chart_by_name(name).replace_data_safe(categories,
                                                   [(name, values)...])
  set_geometry   {slide, name, left?, top?, width?, height?}   EMU; shape.left = ... (upstream API)
  delete_shape   {slide, name}                     slide.shapes.delete(shape_by_name(name))
  delete_slide   {slide}                           prs.slides.delete(slide)
  clone_slide    {slide}                           prs.slides.clone(slide)
  set_notes      {slide, text}                     slide.replace_notes_text(text)
  freeze_autofit {slide, name, min_pt?, resolve?}  shape.text_frame.normalize_autofit(min_font_size=Pt(min_pt),
                                                   resolve=resolve)
  rename_shape   {slide, name, new}                shape_by_name(name).name = new
  insert_row     {slide, name, after, copy_format_from?}   table_by_name(name).insert_row(after, ...)
  copy_shape     {slide, name, to}                 prs.slides[to].shapes.add_copy(shape_by_name(name))

A PaperRefusal (the library's documented "cannot guarantee this") is reported as
{"refused": true, "error_type", "message"}; any other exception as {"error": ...}.
"""
import json
import sys
import time

t0 = time.perf_counter()
op, src, out, params = sys.argv[1], sys.argv[2], sys.argv[3], json.loads(sys.argv[4])
res = {"op": op, "ok": False}


class WrapperRefusal(Exception):
    pass


try:
    from pptx import Presentation
    from pptx.errors import PaperRefusal
    from pptx.package import patch_save
    from pptx.util import Pt

    t_import = time.perf_counter()
    try:
        prs = Presentation(src)
        t_open = time.perf_counter()

        def slide():
            return prs.slides[params["slide"]]

        def shape():
            return slide().shapes.shape_by_name(params["name"])

        detail = None
        if op == "open_save":
            prs.save(out)
        else:
            if op == "replace_one":
                from pptx.edit import replace_text_at
                from pptx.inspect import inspect_text

                hits = []
                for s in prs.slides:
                    for b in inspect_text(s).blocks:
                        if params["find"] in b.text:
                            hits.append(b)
                if not hits:
                    raise WrapperRefusal("wrapper:not_found")
                if len(hits) > 1:
                    raise WrapperRefusal("wrapper:ambiguous (%d blocks)" % len(hits))
                r = replace_text_at(prs, hits[0].anchor, params["find"], params["new"])
                detail = {"replacements": r.replacements}
            elif op == "replace_all":
                from pptx.edit import replace_text

                r = replace_text(prs, params["find"], params["new"], include_notes=params.get("include_notes", False))
                detail = {"replacements": r.replacements}
            elif op == "set_text":
                shape().text_frame.text = params["text"]
            elif op == "replace_image":
                slide().shapes.picture_by_name(params["name"]).replace_image(params["image"])
            elif op == "chart_data":
                ch = slide().shapes.chart_by_name(params["name"])
                ch.replace_data_safe(params["categories"], [(s["name"], s["values"]) for s in params["series"]])
            elif op == "set_geometry":
                sh = shape()
                for k in ("left", "top", "width", "height"):
                    if k in params:
                        setattr(sh, k, params[k])
            elif op == "delete_shape":
                sl = slide()
                sl.shapes.delete(sl.shapes.shape_by_name(params["name"]))
            elif op == "delete_slide":
                prs.slides.delete(params["slide"])
            elif op == "clone_slide":
                prs.slides.clone(params["slide"])
            elif op == "set_notes":
                slide().replace_notes_text(params["text"])
            elif op == "freeze_autofit":
                mp = params.get("min_pt")
                shape().text_frame.normalize_autofit(min_font_size=Pt(mp) if mp else None, resolve=params.get("resolve", False))
            elif op == "rename_shape":
                shape().name = params["new"]
            elif op == "insert_row":
                t = slide().shapes.table_by_name(params["name"])
                t.insert_row(params["after"], copy_format_from=params.get("copy_format_from"))
            elif op == "copy_shape":
                sh = shape()
                prs.slides[params["to"]].shapes.add_copy(sh)
            else:
                raise SystemExit(f"unknown op {op}")
            t_edit = time.perf_counter()
            d = patch_save(src, prs, out)
            res["save"] = {"deltas": [f"{x.partname}:{x.change}" for x in d.deltas][:60], "delta_count": len(d.deltas)}
            res["phases_s"] = {"import": round(t_import - t0, 3), "open": round(t_open - t_import, 3),
                               "edit": round(t_edit - t_open, 3), "save": round(time.perf_counter() - t_edit, 3)}
        res["detail"] = detail
        res["ok"] = True
    except PaperRefusal as exc:
        res["refused"] = True
        res["error_type"] = type(exc).__name__
        res["message"] = str(exc)[:600]
    except WrapperRefusal as exc:
        res["refused"] = True
        res["error_type"] = str(exc)
        res["message"] = "stopped by the script, not by paper-pptx: " + str(exc)
except Exception as exc:  # noqa: BLE001
    res["error"] = f"{type(exc).__name__}: {str(exc)[:600]}"
res["seconds"] = round(time.perf_counter() - t0, 3)
print(json.dumps(res, default=str))
