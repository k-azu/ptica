import { BASIC_GEOMETRIES } from "@ptica/core";
import type { PresetGeometry } from "@ptica/core/app-api";
import { presetOutline } from "@ptica/core/engine";

const groups: Record<string, string> = {
  四角形:
    "rect:四角形 roundRect:角丸四角形 round1Rect:1つの角が丸い四角形 round2SameRect:上の角が丸い四角形 round2DiagRect:対角の角が丸い四角形 snip1Rect:1つの角を切り取った四角形 snip2SameRect:上の角を切り取った四角形 snip2DiagRect:対角の角を切り取った四角形 snipRoundRect:角を丸めて切り取った四角形",
  基本図形:
    "ellipse:楕円 triangle:二等辺三角形 rtTriangle:直角三角形 parallelogram:平行四辺形 trapezoid:台形 nonIsoscelesTrapezoid:非対称の台形 diamond:ひし形 pentagon:五角形 hexagon:六角形 heptagon:七角形 octagon:八角形 decagon:十角形 dodecagon:十二角形 pie:円形 pieWedge:扇形 chord:弦 teardrop:涙形 frame:フレーム halfFrame:半フレーム corner:L字型 diagStripe:斜め縞 plus:十字形 plaque:額縁 can:円柱 cube:立方体 bevel:面取り donut:ドーナツ noSmoking:禁止 blockArc:アーチ arc:円弧 foldedCorner:メモ smileyFace:スマイル heart:ハート lightningBolt:稲妻 sun:太陽 moon:月 cloud:雲 bracePair:中かっこ bracketPair:大かっこ leftBrace:左中かっこ rightBrace:右中かっこ leftBracket:左大かっこ rightBracket:右大かっこ gear6:歯車6 gear9:歯車9 funnel:じょうご cornerTabs:コーナータブ squareTabs:四角形タブ plaqueTabs:額縁タブ chartPlus:図表プラス chartStar:図表スター chartX:図表クロス",
  "線・コネクタ":
    "line:直線 lineInv:逆向きの直線 straightConnector1:直線コネクタ bentConnector2:カギ線コネクタ2 bentConnector3:カギ線コネクタ3 bentConnector4:カギ線コネクタ4 bentConnector5:カギ線コネクタ5 curvedConnector2:曲線コネクタ2 curvedConnector3:曲線コネクタ3 curvedConnector4:曲線コネクタ4 curvedConnector5:曲線コネクタ5",
  ブロック矢印:
    "rightArrow:右矢印 leftArrow:左矢印 upArrow:上矢印 downArrow:下矢印 leftRightArrow:左右矢印 upDownArrow:上下矢印 quadArrow:四方向矢印 leftRightUpArrow:三方向矢印 leftUpArrow:直角矢印 bentArrow:屈折矢印 bentUpArrow:屈折上矢印 uturnArrow:Uターン矢印 stripedRightArrow:ストライプ矢印 notchedRightArrow:V字形矢印 homePlate:ホームベース chevron:山形 rightArrowCallout:右矢印吹き出し leftArrowCallout:左矢印吹き出し upArrowCallout:上矢印吹き出し downArrowCallout:下矢印吹き出し leftRightArrowCallout:左右矢印吹き出し upDownArrowCallout:上下矢印吹き出し quadArrowCallout:四方向矢印吹き出し curvedRightArrow:右カーブ矢印 curvedLeftArrow:左カーブ矢印 curvedUpArrow:上カーブ矢印 curvedDownArrow:下カーブ矢印 circularArrow:環状矢印 leftCircularArrow:左環状矢印 leftRightCircularArrow:双方向環状矢印 swooshArrow:スウッシュ矢印",
  数式: "mathPlus:加算 mathMinus:減算 mathMultiply:乗算 mathDivide:除算 mathEqual:等号 mathNotEqual:不等号",
  フローチャート:
    "flowChartProcess:処理 flowChartAlternateProcess:代替処理 flowChartDecision:判断 flowChartInputOutput:データ flowChartPredefinedProcess:定義済み処理 flowChartInternalStorage:内部記憶 flowChartDocument:書類 flowChartMultidocument:複数書類 flowChartTerminator:端子 flowChartPreparation:準備 flowChartManualInput:手入力 flowChartManualOperation:手作業 flowChartConnector:結合子 flowChartOffpageConnector:他ページ結合子 flowChartPunchedCard:カード flowChartPunchedTape:せん孔テープ flowChartSummingJunction:和接合 flowChartOr:論理和 flowChartCollate:照合 flowChartSort:分類 flowChartExtract:抜き出し flowChartMerge:組み合わせ flowChartOnlineStorage:記憶データ flowChartDelay:遅延 flowChartMagneticTape:順次アクセス記憶 flowChartMagneticDisk:磁気ディスク flowChartMagneticDrum:直接アクセス記憶 flowChartDisplay:表示 flowChartOfflineStorage:オフライン記憶",
  "星・リボン":
    "irregularSeal1:爆発1 irregularSeal2:爆発2 star4:星4 star5:星5 star6:星6 star7:星7 star8:星8 star10:星10 star12:星12 star16:星16 star24:星24 star32:星32 ribbon:下リボン ribbon2:上リボン ellipseRibbon:下カーブリボン ellipseRibbon2:上カーブリボン leftRightRibbon:左右リボン verticalScroll:縦巻き horizontalScroll:横巻き wave:波 doubleWave:小波",
  吹き出し:
    "wedgeRectCallout:四角形吹き出し wedgeRoundRectCallout:角丸四角形吹き出し wedgeEllipseCallout:楕円吹き出し cloudCallout:雲形吹き出し borderCallout1:線付き吹き出し1 borderCallout2:線付き吹き出し2 borderCallout3:線付き吹き出し3 accentCallout1:強調線付き吹き出し1 accentCallout2:強調線付き吹き出し2 accentCallout3:強調線付き吹き出し3 callout1:枠なし吹き出し1 callout2:枠なし吹き出し2 callout3:枠なし吹き出し3 accentBorderCallout1:枠と強調線付き吹き出し1 accentBorderCallout2:枠と強調線付き吹き出し2 accentBorderCallout3:枠と強調線付き吹き出し3",
  アクションボタン:
    "actionButtonBackPrevious:戻る actionButtonForwardNext:進む actionButtonBeginning:最初 actionButtonEnd:最後 actionButtonHome:ホーム actionButtonInformation:情報 actionButtonReturn:リターン actionButtonMovie:ビデオ actionButtonDocument:ドキュメント actionButtonSound:サウンド actionButtonHelp:ヘルプ actionButtonBlank:空白",
};
export const SHAPE_CATALOG = Object.entries(groups).flatMap(([category, list]) =>
  list.split(" ").map((item) => {
    const [geometry, label] = item.split(":") as [PresetGeometry, string];
    return { geometry, label, category };
  }),
);

/** A picture of a shape, from the definition that the slide draws it with. */
export function shapePicture(doc: Document, geometry: PresetGeometry): SVGSVGElement {
  const svg = doc.createElementNS("http://www.w3.org/2000/svg", "svg");
  svg.setAttribute("class", "pg-shape-picture");
  svg.setAttribute("viewBox", "-16 -16 132 112");
  svg.setAttribute("aria-hidden", "true");
  for (const { d, fill, stroke } of presetOutline(geometry, 100, 80).paths) {
    const path = doc.createElementNS("http://www.w3.org/2000/svg", "path");
    path.setAttribute("d", d);
    path.setAttribute("fill", fill === "none" ? "none" : "currentColor");
    path.setAttribute("fill-opacity", fill.startsWith("darken") ? "0.4" : "0.14");
    path.setAttribute("stroke", stroke ? "currentColor" : "none");
    path.setAttribute("stroke-width", "3");
    path.setAttribute("stroke-linejoin", "round");
    svg.append(path);
  }
  return svg;
}

/** Offers the basic shapes and those that an extension adds, and inserts the one that the person presses. */
export function shapeGallery(
  panel: HTMLElement,
  insert: (geometry: PresetGeometry | "autoConnector") => void,
  extra: readonly PresetGeometry[] = [],
): void {
  const shown = new Set<string>([...BASIC_GEOMETRIES, ...extra]);
  const doc = panel.ownerDocument;
  panel.classList.add("pg-shape-gallery");
  panel.setAttribute("aria-label", "図形一覧");
  const search = doc.createElement("input");
  search.type = "search";
  search.placeholder = "図形を検索";
  search.setAttribute("aria-label", "図形を検索");
  panel.append(search);
  const sections: { section: HTMLElement; buttons: HTMLButtonElement[] }[] = [];
  const items = [{ geometry: "autoConnector" as const, label: "自動折れ線コネクタ", category: "線・コネクタ" }, ...SHAPE_CATALOG];
  for (const category of Object.keys(groups)) {
    const section = doc.createElement("section"),
      heading = doc.createElement("h3"),
      grid = doc.createElement("div");
    heading.textContent = category;
    grid.className = "pg-shape-grid";
    const buttons: HTMLButtonElement[] = [];
    for (const item of items.filter((s) => s.category === category)) {
      const preview = item.geometry === "autoConnector" ? "bentConnector2" : item.geometry;
      if (!shown.has(preview)) continue;
      const button = doc.createElement("button");
      button.type = "button";
      button.title = item.label;
      button.setAttribute("aria-label", `${item.label}を挿入`);
      button.dataset.geometry = item.geometry;
      button.append(shapePicture(doc, preview));
      button.onclick = () => insert(item.geometry);
      grid.append(button);
      buttons.push(button);
    }
    if (!buttons.length) continue;
    section.append(heading, grid);
    panel.append(section);
    sections.push({ section, buttons });
  }
  panel.addEventListener("keydown", (event) => {
    event.stopPropagation();
    const buttons = [...panel.querySelectorAll<HTMLButtonElement>("button:not([hidden])")];
    const index = buttons.indexOf(doc.activeElement as HTMLButtonElement);
    if (doc.activeElement === search) {
      if (event.key === "ArrowDown") {
        event.preventDefault();
        buttons[0]?.focus();
      }
      return;
    }
    const delta = { ArrowLeft: -1, ArrowRight: 1, ArrowUp: -7, ArrowDown: 7 }[event.key];
    if (delta !== undefined || event.key === "Home" || event.key === "End") {
      event.preventDefault();
      const next =
        event.key === "Home"
          ? 0
          : event.key === "End"
            ? buttons.length - 1
            : Math.max(0, Math.min(buttons.length - 1, index + (delta ?? 0)));
      buttons[next]?.focus();
    }
  });
  const empty = doc.createElement("p");
  empty.textContent = "一致する図形がありません";
  empty.hidden = true;
  panel.append(empty);
  search.addEventListener("input", () => {
    const query = search.value.trim().toLowerCase();
    for (const { section, buttons } of sections) {
      for (const button of buttons)
        button.hidden = !`${button.title} ${button.dataset.geometry} ${section.querySelector("h3")!.textContent}`
          .toLowerCase()
          .includes(query);
      section.hidden = buttons.every((b) => b.hidden);
    }
    empty.hidden = sections.some(({ section }) => !section.hidden);
  });
}
