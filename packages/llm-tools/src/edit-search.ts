// 用途の文から操作を探す。LLMは「図形を追加し矢印でつなぐ」のような文で検索するので、部分一致ではなく語の重なりで並べる。
// 外部の辞書を使わず、同じ入力に同じ順序を返す。

/** 説明文に出ない言い換え。操作を探すときに使われる語だけを置く。 */
const ALIASES: Record<string, string> = {
  setSpeakerNotes: "発表者ノート スピーカーノート ノート 発表メモ 話す内容 notes speaker",
  setPlainText: "文字 文言 本文 テキスト 表 セル 入力 text",
  replaceAllText: "一括置換 用語 統一 検索 置換",
  setTextStyle: "文字色 文字サイズ 太字 斜体 下線 フォント 書式 セル font bold",
  setParagraphStyle: "中央揃え 右揃え 行間 箇条書き 段落 インデント bullet",
  setTableCellProps: "表 セル 枠線 罫線 背景 塗り 縦揃え 上下中央 余白 cell border",
  updateContent: "塗り 塗りつぶし 色 枠線 線 太さ 透明 図形 位置 サイズ 幅 高さ 大きさ 変更 縦揃え 余白 切り抜き fill",
  moveBy: "要素を右に 左に 上に 下に 水平 垂直 shift nudge offset 移動 ずらす 動かす 位置 move",
  align: "揃える 整列 左揃え align",
  distribute: "等間隔 均等 distribute",
  addContent:
    "図形 箱 四角形 枠 テキスト 文字 見出し タイトル 画像 追加 配置 SVG アイコン ラベル 縦横比 切り抜き crop path 独自要素 custom image",
  addShape: "図形 箱 四角形 円 shape",
  addTextBox: "テキストボックス 文字 ラベル textbox",
  composeSlide: "カード 横並び 横一列 列 行 レイアウト 配置 白紙 新しい 左右",
  addSlide: "スライド 追加 新しい 入力枠 slide",
  duplicateSlide: "スライド 複製 コピー duplicate",
  moveSlide: "スライド 順番 順序 入れ替え 並べ替え",
  deleteSlide: "スライド 削除 消す",
  deleteElement: "削除 消す 取り除く 要素 delete remove",
  moveElement: "別のスライド 移動 要素",
  addConnector: "矢印 コネクタ 接続線 カギ線 折れ線 つなぐ 接続 結ぶ 追従 connector arrow",
  annotateImage: "画像 スクリーンショット 注釈 囲む 赤枠 callout annotate",
  groupElements: "グループ化 まとめる group",
  reorderElements: "重ね順 前後 前面 背面 最前面 最背面 order",
  addTable: "表 テーブル 作成 table",
  pasteTableTsv: "表 セル 値 貼り付け 一括",
  resizeTableAxis: "表 行 列 幅 高さ 行高 列幅",
  changeTableAxis: "表 行 列 追加 挿入 削除",
  mergeTableCells: "表 セル 結合 merge",
  applyTablePreset: "表 書式 縞 見出し行",
  addImage: "画像 写真 image",
  fitImage: "画像 縦横比 歪み 引き伸ばし",
  setCustomData: "グラフ 独自要素 データ 値 系列 種類 custom chart",
  setTheme: "テーマ 配色 テーマ色 フォント theme",
  addStandardMaster: "マスター レイアウト 標準 master",
  addDesignContent: "マスター レイアウト 帯 フッター 入力枠 ロゴ placeholder",
  updateDesignContent: "マスター レイアウト 入力枠 変更",
  createMasterLayout: "レイアウト 作成",
  applyMasterLayout: "レイアウト 適用",
  setPageNumbering: "ページ番号 スライド番号",
  setHeaderFooter: "フッター 日付 ヘッダー",
  fitText: "はみ出し 文字 縮小 収める",
  setElementProps: "回転 代替テキスト 影 名前 不透明度 透明 rotation opacity",
  addSection: "セクション 章",
};

/** 漢字は2文字ずつ、カタカナ・英数字は語のまま取り出す。助詞などのひらがなは使わない。 */
function terms(text: string): Set<string> {
  const found = new Set<string>();
  const source = text
    .normalize("NFKC")
    .replace(/([a-z0-9])([A-Z])/gu, "$1 $2")
    .toLowerCase();
  for (const [word] of source.matchAll(/[a-z0-9]+|[ァ-ヶー]+|\p{Script=Han}+/gu)) {
    if (/^\p{Script=Han}/u.test(word)) {
      const chars = [...word];
      if (chars.length === 1) found.add(word);
      for (let i = 0; i + 1 < chars.length; i++) found.add(chars[i]! + chars[i + 1]!);
    } else found.add(word.replace(/ー$/u, ""));
  }
  return found;
}

/** どの操作にも使う動作の語。これだけでは操作を選ばない。 */
const GENERIC = new Set(["追加", "変更", "設定", "編集", "作成", "更新"]);

interface EditEntry {
  type: string;
  kind: string;
  description: string;
}

/** 用途に合う操作名を、合う順に最大5件返す。どの操作にも合う語（追加・変更など）だけの一致は返さない。 */
export function rankEdits(query: string, entries: readonly EditEntry[]): string[] {
  const wanted = terms(query);
  const plain = query.normalize("NFKC").toLowerCase();
  const docs = entries.map((entry) => ({
    entry,
    named: new RegExp(`(?<![a-z])${entry.type.toLowerCase()}(?![a-z])`, "u").test(plain),
    strong: terms(`${entry.type} ${ALIASES[entry.type] ?? ""}`),
    weak: terms(entry.description),
  }));
  const frequency = new Map<string, number>();
  for (const term of wanted) frequency.set(term, docs.filter((d) => d.strong.has(term) || d.weak.has(term)).length);
  const known = [...wanted].filter((term) => frequency.get(term));
  const distinct = new Set(known.filter((term) => !GENERIC.has(term) && frequency.get(term)! <= entries.length / 4));
  const rarity = (term: string) => Math.log(1 + entries.length / frequency.get(term)!);
  const covered = new Set<string>();
  const score = (d: (typeof docs)[number]) => {
    let total = d.named && !covered.has(d.entry.type) ? 20 : 0;
    for (const term of known) total += rarity(term) * (d.strong.has(term) ? 2 : d.weak.has(term) ? 1 : 0) * (covered.has(term) ? 0.25 : 1);
    // 同じ用途なら、単位と型を揃えた標準操作を先にする。
    return d.entry.kind === "command" ? total : total * 0.7;
  };
  let rest = docs.filter(
    (d) => d.named || [...distinct].some((term) => d.strong.has(term)) || [...distinct].filter((term) => d.weak.has(term)).length >= 2,
  );
  const result: string[] = [];
  let first = 0;
  // 1つの文に複数の用途が入るので、選んだ操作で説明できた語を軽くしながら選ぶ。
  while (rest.length && result.length < 5) {
    const best = rest.map((d) => ({ d, value: score(d) })).reduce((a, b) => (b.value > a.value ? b : a));
    first ||= best.value;
    if (best.value < first * 0.3) break;
    result.push(best.d.entry.type);
    for (const term of known) if (best.d.strong.has(term)) covered.add(term);
    rest = rest.filter((d) => d !== best.d);
  }
  return result;
}
