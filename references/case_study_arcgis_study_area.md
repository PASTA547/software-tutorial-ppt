# ArcGIS 10.8 and PowerPoint study-area tutorial

The [73-slide deck](../examples/arcgis_study_area_demo/ArcGIS10.8_StudyArea_Tutorial_Demo.pptx)
teaches a beginner to turn raw national GIS inputs into a three-panel
study-area figure for Henan Province. The public deck uses the bundled
navy-and-gold template. The original teaching screenshots and results
show the live workflow.

## Assignment and starting data

- Software: ArcMap 10.8 with the English UI, Spatial Analyst, and PowerPoint.
- Inputs: national administrative boundaries, elevation raster, and
  1 km CNLUCC 2020 raster.
- Result: a locator map, an elevation map, and a six-class land-use map,
  assembled in PowerPoint and exported as a 300 DPI composite.

The public repository includes the finished presentation. It does not
distribute the original raw data, ArcGIS projects, or the screenshot library
as a standalone teaching package. The course deck documents its data sources
and the checks students can apply to their own inputs.

## Sequence

1. Preview the final figure and review the data folder and class codes.
2. Open ArcMap, connect the data folder, and select and export the provincial
   boundary. Enable Spatial Analyst and extract the two rasters by mask.
3. Reclassify the extracted land-use raster using the CNLUCC mappings.
   Verify the output values before styling them.
4. Build the locator, elevation, and land-use layouts with the correct
   projection, map extents, legends, scale, and panel export settings.
5. Assemble the three exported maps in PowerPoint. Verify alignment, export
   dimensions, and DPI. End with a transfer exercise and a troubleshooting table.

| Slide | Teaching checkpoint |
| --- | --- |
| 1 | Course cover. |
| 2 | Objectives and final composite preview. |
| 27 | S18, map observed secondary raster codes to six classes in `Reclassify`. |
| 69 | Final Henan three-panel composite, 3318 × 2398 px. |

For the public example, the cover affiliation and machine-specific paths were
replaced in slide text and where visible in screenshots. Account details and
an institutional storage label were masked in PowerPoint screenshots. The
slide sequence retains all 52 numbered steps and
seven section dividers. Use the [minimal example](../examples/minimal_demo/sample_deck_content.json)
to reproduce the build and render pipeline with self-contained inputs.
