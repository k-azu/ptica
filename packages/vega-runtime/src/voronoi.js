import { voronoi } from "d3-voronoi";
import { Transform } from "vega-dataflow";

/**
 * An error with the code that hosts branch on. This package depends on no Ptica package, so it cannot throw the
 * OperationError of @ptica/core; the Vega-Lite extension reports the error as OperationError("render-failed").
 */
class VoronoiError extends Error {
  code = "render-failed";
}

// Vega-Liteが生成する透明な選択領域を、許可ライセンスの計算実装で作る。
export class Voronoi extends Transform {
  static Definition = {
    type: "Voronoi",
    metadata: { modifies: true },
    params: [
      { name: "x", type: "field", required: true },
      { name: "y", type: "field", required: true },
      { name: "size", type: "number", array: true, length: 2 },
      { name: "extent", type: "array", array: true, length: 2 },
      { name: "as", type: "string", default: "path" },
    ],
  };

  constructor(params) {
    super(null, params);
  }

  transform(params, pulse) {
    const source = pulse.materialize(pulse.SOURCE).source;
    const as = params.as ?? "path";
    const extent =
      params.extent ??
      (params.size
        ? [[0, 0], params.size]
        : [
            [-1e5, -1e5],
            [1e5, 1e5],
          ]);
    if (!extent.flat().every(Number.isFinite) || extent[0][0] > extent[1][0] || extent[0][1] > extent[1][1])
      throw new VoronoiError("The voronoi extent must be a finite range with its minimum before its maximum.");
    const sites = [];
    for (const tuple of source) {
      tuple[as] = null;
      const x = Number(params.x(tuple)),
        y = Number(params.y(tuple));
      // 欠損値や重複点に選択領域がなくても、元のデータは保持する。
      if (Number.isFinite(x) && Number.isFinite(y)) sites.push({ tuple, x, y });
    }
    const diagram = voronoi()
      .x((site) => site.x)
      .y((site) => site.y)
      .extent(extent)(sites);
    for (const polygon of diagram.polygons()) {
      if (polygon?.length) polygon.data.tuple[as] = `M${polygon.map((point) => `${point[0]},${point[1]}`).join("L")}Z`;
    }
    this.value = diagram;
    // 点の追加・削除や寸法変更は、既存の点の選択領域にも影響する。
    return pulse.reflow(true).modifies(as);
  }
}
