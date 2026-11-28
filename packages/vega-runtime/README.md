# Vega-Lite用のVega実行部

Vegaの公式モジュールを組み合わせる内部パッケージ。完全なVegaバンドルとのAPI互換は保証しない。依存の版とworkspace aliasは[package.json](package.json)を参照する。

標準のVoronoi変換は間接依存の`robust-predicates`がUnlicenseで許可対象外のため使わない。BSD-3-Clauseの`d3-voronoi`（MITの同梱記載あり）で置き換える。依存更新時もライセンス検査と近傍選択のテストで確認する。
