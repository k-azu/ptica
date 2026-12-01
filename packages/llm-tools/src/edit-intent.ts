// 依頼の語彙は用途ごとに重ねず、対象・動作・位置を組み合わせて検索する。
const vocabulary = {
  chart: /(?:グラフ|チャート|\bcharts?\b)/u,
  flowchart: /(?:フローチャート|\bflow[ -]?charts?\b)/u,
  table: ["表", "一覧表", "テーブル", "table", "tables"],
  createTable:
    /(?:表|テーブル)(?:を|の)(?:新規(?:に)?)?(?:作[るりっ成]|作製|追加|挿入)|\b(?:add|create|insert|build|make)\s+(?:(?:a|an|new|editable|native|simple|summary|data|inventory|[\w-]+-column)\s+)*table\b/u,
  cellAlignment:
    /(?:[左右](?:端)?[にへ]?(?:揃|そろ)|[左右]寄せ|\b(?:right|left)[ -]align(?:ed|ment)?\b|\balign\b[^.,;]*\b(?:right|left)\b)/u,
  cell: /(?:セル|\bcells?\b)/u,
  column: ["列", "カラム", "column", "columns"],
  row: ["行", "row", "rows"],
  slide: /(?:ページ|スライド|\b(?:pages?|slides?)\b)/u,
  duplicate: /(?:複製|コピー|\b(?:duplicate|copy)\b)/u,
  text: /(?:文言|文字列|数値|数字|文章|セル|\b(?:text|numbers?|cells?)\b)/u,
  replace: /(?:置換|置き換|修正|変更|直[すし]|訂正|\b(?:replace|update|correct)\b)/u,
  cards: /(?:指標カード|KPI|\bcards?\b)/iu,
  blank: /(?:白紙|空白|\bblank\b)/u,
  field: /(?:項目|欄|フィールド|\bfields?\b)/u,
  horizontalEdge: ["右", "左", "右端", "左端", "右側", "左側", "右隣", "左隣", "末尾", "right", "rightmost", "left", "leftmost", "end"],
  image: /(?:画像|写真|スクリーンショット|スクショ|キャプチャ|\b(?:images?|photos?|screenshots?)\b)/u,
  control: /(?:ボタン|入力欄|アイコン|チェックボックス|\b(?:buttons?|controls?|icons?)\b)/u,
  insert: /(?:追加|挿入|足[すし]|増や[すし]|加え|入れ|設け|\b(?:add|insert|append)\b)/u,
  create: /(?:作[るりっ]|作成|描[くきい]|置(?:く|いて|きたい)|載せ|配置|\b(?:create|place|make|draw|put)\b)/u,
  moveOrReplace: /(?:置き換|差し替|入れ替|取り替|並べ替|再配置|移動|\b(?:replace|swap|reorder|reposition|move)\b)/u,
  annotate: /(?:注釈|注記|\b(?:annotate|annotations?|callouts?)\b)/u,
  mark: /(?:(?<!範)囲|枠|ハイライト|\b(?:highlight|outline|circle|box)\b)/u,
  explain: /(?:説明|補足|ラベル|注釈|注記|\b(?:explain|label|caption|annotation)\b)/u,
};
type Term = keyof typeof vocabulary;
type Purpose =
  | "create-table"
  | "align-cells"
  | "chart"
  | "insert-column"
  | "insert-row"
  | "duplicate-slide"
  | "replace-text"
  | "compose-slide"
  | "annotate-image";
const segmenter = new Intl.Segmenter("ja", { granularity: "word" });

const rules: readonly {
  purpose: Purpose;
  anyOf: readonly (readonly Term[])[];
  exclude?: readonly Term[];
  label?: RegExp;
}[] = [
  { purpose: "create-table", anyOf: [["createTable"]] },
  { purpose: "insert-row", anyOf: [["table", "row", "insert"]], exclude: ["moveOrReplace"] },
  {
    purpose: "insert-column",
    anyOf: [
      ["column", "insert"],
      ["table", "horizontalEdge", "field", "insert"],
    ],
    exclude: ["moveOrReplace"],
    label: /^(?:add|insert)(?:a)?columns?$/u,
  },
  {
    purpose: "align-cells",
    anyOf: [
      ["cellAlignment", "table"],
      ["cellAlignment", "column"],
      ["cellAlignment", "cell"],
    ],
  },
  { purpose: "duplicate-slide", anyOf: [["slide", "duplicate"]] },
  {
    purpose: "compose-slide",
    anyOf: [
      ["slide", "blank", "create"],
      ["cards", "create"],
    ],
  },
  {
    purpose: "chart",
    anyOf: [
      ["chart", "insert"],
      ["chart", "create"],
    ],
    exclude: ["flowchart", "moveOrReplace"],
    label: /^(?:(?:(?:標準の?|ネイティブ|棒|折れ線|円|native|standard|bar)?(?:グラフ|チャート|charts?))+|addchart)$/u,
  },
  {
    purpose: "annotate-image",
    anyOf: [
      ["image", "annotate"],
      ["image", "mark"],
      ["control", "mark", "explain"],
    ],
  },
  { purpose: "replace-text", anyOf: [["text", "replace"]], exclude: ["insert", "duplicate"] },
];

/** 複数の依頼を探すとき、書式や位置を列挙しただけの句は操作の候補にしない。 */
export function hasEditAction(query: string): boolean {
  const text = query.normalize("NFKC").toLowerCase();
  return (
    [vocabulary.insert, vocabulary.create, vocabulary.duplicate, vocabulary.replace, vocabulary.moveOrReplace].some((action) =>
      action.test(text),
    ) ||
    /(?:編集|設定|変え|削除|消[すし]|動か[すし]|揃え|送[るりっ]|つな[ぐぎ]|結[ぶび]|\b(?:edit|set|change|delete|remove|send|align|connect)\b)/u.test(
      text,
    )
  );
}

export function cellAlignment(query: string): "left" | "right" {
  const phrase = query.normalize("NFKC").toLowerCase().match(vocabulary.cellAlignment)?.[0] ?? "";
  const direction = phrase.match(/左|右|\bleft\b|\bright\b/gu)?.at(-1);
  return direction === "左" || direction === "left" ? "left" : "right";
}

export function editPurpose(query: string): Purpose | undefined {
  const text = query.normalize("NFKC").toLowerCase();
  const words = new Set(Array.from(segmenter.segment(text), ({ segment }) => segment));
  const terms = new Set(
    Object.entries(vocabulary)
      .filter(([, entry]) => (entry instanceof RegExp ? entry.test(text) : entry.some((word) => words.has(word))))
      .map(([term]) => term),
  );
  const label = text.replace(/\s+/gu, "").replace(/[。.!?]+$/u, "");
  return rules.find(
    (rule) =>
      !rule.exclude?.some((term) => terms.has(term)) &&
      (rule.label?.test(label) || rule.anyOf.some((group) => group.every((term) => terms.has(term)))),
  )?.purpose;
}

// Interpret placement across clauses before individual edit intents are ranked.
export function sideBySideLayout(query: string): boolean {
  const text = query.normalize("NFKC").toLowerCase();
  const split =
    /(?:[二三\d]+(?:カラム|段組)|横並び|左右に分け|\b(?:two|three|\d+)[ -]columns?\b|\bside[ -]by[ -]side\b|\bbeside\b)/u.test(text) ||
    (/(?:左に|左側に|\bon the left\b)/u.test(text) && /(?:右に|右側に|\bon the right\b)/u.test(text));
  if (!split) return false;
  const contents = [
    vocabulary.chart,
    vocabulary.image,
    vocabulary.cards,
    /(?:箇条書き|本文|テキスト|\b(?:text|bullets?|headings?)\b)/u,
    /(?:表|テーブル|\btables?\b)/u,
  ];
  return vocabulary.slide.test(text) || /(?:レイアウト|\blayout\b)/u.test(text) || contents.filter((term) => term.test(text)).length >= 2;
}
