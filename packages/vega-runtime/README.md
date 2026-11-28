# Vega runtime for Vega-Lite

This internal adapter exposes the Vega modules used by the Vega-Lite extension. The workspace manifest pins the modules and resolves Vega through this package.

The standard Voronoi transform depends on `robust-predicates`, distributed under the Unlicense. The adapter instead uses BSD-3-Clause `d3-voronoi` with its bundled MIT notice. Validate dependency changes with the license check and nearest-point selection regression tests.
