// Vega-Liteで使う公式変換と、許可ライセンスで構成した近傍選択の変換を登録する。
import { transforms } from "vega-dataflow";
import * as encode from "vega-encode";
import * as geo from "vega-geo";
import * as regression from "vega-regression";
import * as standard from "vega-transforms";
import * as view from "vega-view-transforms";

import { Voronoi } from "./voronoi.js";

Object.assign(transforms, standard, view, encode, geo, regression, { voronoi: Voronoi });

export { loader } from "vega-loader";
export { parse } from "vega-parser";
export { hasOwnProperty, isObject, isString, logger, stringValue } from "vega-util";
export { View } from "vega-view";
