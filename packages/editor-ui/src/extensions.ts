import type { SlideCanvas } from "@ptica/canvas";
import type { CustomElement } from "@ptica/core";
import type { Operation, PresetGeometry, SlideElement } from "@ptica/extension-office/model";
import type { IconName } from "./editor-shell.ts";
import type { InspectorTab } from "./inspector-parts.ts";

/** 書式パネルの欄から編集するための口。操作は描画用の文書（canvas.editor.drawingDeck()）を基準に作る。 */
export interface EditorUiContext {
  readonly canvas: SlideCanvas;
  /** 描画用の文書で作った操作を保存用へ戻し、1つのUndo単位で適用する。 */
  edit(run: () => Operation[], label: string): void;
  /** 要素を選び、書式パネルの指定したタブを開く。 */
  selectTab(elementId: string, tab: string): void;
}

/** 基本要素（図形・画像・表・グループ）の書式パネルに足す欄。 */
export interface EditorUiElementTab {
  /** 組み込みのタブ（style・text・arrange）と同じ id なら、そのタブの先頭に節を足す。別の id ならタブを足す。 */
  tab: InspectorTab;
  when(element: SlideElement): boolean;
  render(host: HTMLElement, element: SlideElement, ui: EditorUiContext): void;
}

/** グループの中の要素など、親によって書式パネルの出し方を変える指定。 */
export interface EditorUiElementScope {
  /** タブの前に置く部品（親へ戻るボタンなど）。 */
  header?(host: HTMLElement, ui: EditorUiContext): void;
  /** スタイルのタブを出さない（親が書式を決める項目など）。 */
  hideStyle?: boolean;
  /** 配置のタブを出さない（親のレイアウトが配置を決める項目など）。 */
  hideArrange?: boolean;
}

/** 図形メニューの項目（作図モード・図解の挿入など）。 */
export interface EditorUiMenuItem {
  label: string;
  title?: string;
  /** 文書のモデルが対応するときだけ出す。省略時は常に出す。 */
  available?(canvas: SlideCanvas): boolean;
  run(canvas: SlideCanvas): void;
}

/** ツールバーに足すメニュー。 */
export interface EditorUiToolbarMenu {
  label: string;
  icon: IconName;
  available?(canvas: SlideCanvas): boolean;
  render(host: HTMLElement, canvas: SlideCanvas): void;
}

/**
 * 利用側の設定UI。正本の変更はCanvasのCommand/Operation APIへ渡す。
 * 参考実装（StandardEditor）の組み込みのOffice向けUI（editor-ui/office）も、この口だけで登録する。
 */
export interface EditorUiExtension {
  id: string;
  version: number;
  label: string;
  insert?: (canvas: SlideCanvas) => void;
  /**
   * 書式パネルに出すタブ。省略時は「スタイル」の1つ。StandardEditorはこの後ろに共通の「配置」を加える。
   * idは `style`・`text`・`data` など、組み込みの要素と揃えると利用者が開いていたタブを保てる。
   */
  propertyTabs?: readonly InspectorTab[];
  /**
   * 設定欄を描く。hostは先頭のタブ、tabsは propertyTabs の各タブの中身を入れる要素。
   * 見た目は書式パネルの他の節と揃えるため、PropertyFields（節・欄）と detailsBlock（節の中の詳細）を使う。
   * 欄の値を別の「適用」ボタンで反映する場合は、欄に data-pending-apply を付ける（変更のたびの描き直しで入力を失わない）。
   */
  properties?: (
    host: HTMLElement,
    element: CustomElement,
    canvas: SlideCanvas,
    tabs: Readonly<Record<string, HTMLElement>>,
  ) => (() => void) | undefined;
  /** 基本要素の書式パネルに足すタブ・節。 */
  elementTabs?: readonly EditorUiElementTab[];
  /** 要素の親（SmartArtのグループなど）によって書式パネルの出し方を変える。対象外なら undefined。 */
  elementScope?(element: SlideElement, parent: SlideElement | undefined): EditorUiElementScope | undefined;
  /** 範囲の階層に出す要素の名前（例: SmartArt）。対象外なら undefined。独自要素は label を使う。 */
  elementLabel?(element: SlideElement): string | undefined;
  /** 図形メニューに足す項目。 */
  shapeMenu?: readonly EditorUiMenuItem[];
  /** 図形一覧に、基本の形状（BASIC_GEOMETRIES）に加えて出す形状。 */
  geometries?(canvas: SlideCanvas): readonly PresetGeometry[];
  /** ツールバーに足すメニュー。 */
  toolbarMenus?: readonly EditorUiToolbarMenu[];
}
