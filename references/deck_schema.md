# Deck JSON schema

Use UTF-8 JSON with a nonempty `slides` array and an optional `deck_meta`
object. See the [five-slide input](../examples/minimal_demo/sample_deck_content.json)
for a complete example. Slide order is the order in the array.

```json
{
  "deck_meta": {
    "title": "Export a worksheet",
    "language": "en-US",
    "footer_text": "Worksheet practice",
    "highlight_terms": ["File", "Export", "PDF"]
  },
  "slides": [
    {"kind": "cover", "title": "Export a worksheet"},
    {
      "kind": "step",
      "step_id": "S01",
      "title": "Export the active sheet",
      "image": "screenshots/annotated/S01_export.png",
      "steps": ["Open File > Export.", "① Select PDF, then click Export."]
    }
  ]
}
```

## Shared fields

Every slide needs a nonempty `kind` and `title`. Use `module` for an
optional short heading label and `tip` for a recovery or verification note on
body slides. Supply each optional field only when it has content.
`image` points to a decodable file. Use PPTX-supported image formats such
as PNG and JPEG. Image paths resolve relative to the JSON parent by default
or to `--base-dir` if supplied.

`deck_meta` supports `title`, `subtitle`, `meta_lines` (strings shown on the
cover), `footer_text`, `language` and `highlight_terms`. The builder uses
`language` for automatically generated section labels. For slide text
highlighting, omit `highlight_terms` to use the default software vocabulary
or pass an empty array to highlight the callout badges only. In steps,
terms use bold navy and `① ② ③ ④ ⑤` use bold `#E52521`.

## Slide kinds

| Kind | Required fields beyond `kind` and `title` | Optional fields and aliases |
| --- | --- | --- |
| `cover` | — | `subtitle`, `meta` (newline-separated text). |
| `divider` | `number` (string such as `"01"`) | `subtitle`, `objectives`. |
| `overview` | `bullets` | `image`, `heading`. Alias `course_overview`. |
| `step` | `step_id`, `image`, `steps` | `heading`. Use unique IDs `S01` and onward. |
| `showcase` | `image`, `specs` or `bullets` | `heading`. Alias `map_showcase`. |
| `directory_rules` | `tree_lines`, `rules` | `tree_title`, `rules_title`. Alias `data_structure`. |
| `table` | `headers`, `rows` | `column_widths`. Aliases `data_portals`, `pitfalls_table`. |
| `two_column` | `left_title`, `left_items`, `right_title`, `right_items` | Alias `assignment`. |
| `image_bullets` | `image`, `bullets` | `heading`. Alias `cnlucc_grdc_ref`. |
| `merged_table` | `headers`, `rows` | `column_widths`, `swatches`. Merges adjacent equal labels in the first column. |
| `closing` | `items` | `closing_banner`, `image`. |

Supply arrays of nonblank strings for bullets, steps, headings in tables,
and other text lists. Each row in `rows` is an array of strings with one
entry per header. Use `\n` in a string for explicit line breaks.
`column_widths` contains positive relative weights. A swatch has a
`label` and a six-digit hex `color`, with an optional leading `#`.

The legacy kinds `cnlucc_table_1` and `cnlucc_table_2` load table rows
from `--cnlucc-json`. That file is an array of objects with the fields
`一级编号`, `一级名称`, `二级编号`, `二级名称`, and `含义`. Rows
with an empty secondary code are primary headings and are skipped.

## Archetypes and template precedence

1. `--template path/to/your_template.pptx`
2. An existing file at `SOFTWARE_TUTORIAL_PPT_TEMPLATE`
3. `~/.config/software-tutorial-ppt/local_template.pptx`
4. [The bundled academic template](../assets/default_academic_template.pptx)

`--no-local-template` skips entries 2 and 3. An explicit missing path is
an error. Default archetypes are **1 / 2 / 3** for three or more slides
and **1 / 2 / 5** for eight slides. For a shorter template, the final
available slide supplies missing roles. Override any role with
`--cover-slide`, `--divider-slide`, or `--content-slide`. Numbers are one-based.

Use clean archetype slides with static artwork, backgrounds, and masters.
For predictable placement, name editable shapes in the PowerPoint Selection
Pane as shown below. Shapes can use these names with any slide dimensions.
Keep text boxes and artwork from covering the content canvas.

| Archetype | Recognized names |
| --- | --- |
| Cover | `Tutorial cover title`, `Tutorial cover subtitle`, `Tutorial cover metadata` |
| Divider | `Tutorial section number`, `Tutorial divider title`, `Tutorial divider subtitle` |
| Body | `Tutorial content title`, `Tutorial module`, `Tutorial footer`, `Tutorial page` |
| Body canvas | `Tutorial content area` (optional rectangle marking the safe body bounds, consumed by the builder) |

The builder clones the template's slide XML and keeps its layout relationships,
master and theme. It omits archetype notes, comments, custom slide shows, and
links to source slides that would point outside the new deck. Use editable
slots for sample text that needs to be replaced. For complex private
templates, render a minimal deck to confirm the intended archetypes and
quiet zones before building a full lesson.

## Validation and QA output

`validate-schema` writes the slide count, validity, and error list to
`--output` (default `_qa/schema_validation.json`). `build` validates the
same fields and opens referenced images before creating a presentation.
Errors exit with code 1.

`export-qa` writes `slide_01.png` and onward, optional 3×3 contact sheets,
and `qa_summary.json`. Windows PowerPoint COM checks rendered text bounds
on slide objects and native table cells. The LibreOffice/Poppler fallback
reports image verification and marks PowerPoint text-bounds checks as
unavailable. Inspect the full-slide PNGs with either renderer.
