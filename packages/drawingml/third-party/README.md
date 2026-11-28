# Preset shape definitions

The shape data in `src/preset-data.ts`, `src/preset-names.ts`, and `src/connection-data.ts` is generated from Apache POI 5.4.1. The original XML is stored under `tools/data`. Regenerate it with `node tools/gen-presets.ts`. [Upstream XML](https://github.com/apache/poi/blob/REL_5_4_1/poi/src/main/resources/org/apache/poi/sl/draw/geom/presetShapeDefinitions.xml)

The generator extracts adjustment values, handle positions and ranges, guide formulas, text bounds, connection sites, and paths into TypeScript data. Ptica implements the rendering calculations. This directory includes the upstream Apache 2.0 license and copyright notices. [License](poi-LICENSE.txt) · [Notice](poi-NOTICE.txt)
