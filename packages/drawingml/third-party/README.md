# 標準図形の定義

`src/preset-data.ts`・`src/preset-names.ts`・`src/connection-data.ts` は Apache POI 5.4.1 の
[presetShapeDefinitions.xml](https://github.com/apache/poi/blob/REL_5_4_1/poi/src/main/resources/org/apache/poi/sl/draw/geom/presetShapeDefinitions.xml)
から `node tools/gen-presets.ts` で生成する。元データは `tools/data/` に保存した。
Apache-2.0 のライセンスと著作権表示は本ディレクトリに同梱する。

変更点: XML から調整値・調整ハンドルの位置と範囲・ガイド式・テキスト領域・接続点・パスを抽出し、TypeScript のデータに変換した。
描画の計算処理は cupptx で実装している。Apache POI のプログラム自体には依存しない。
