import assert from "node:assert/strict";
import { build } from "esbuild";
import { serverURL, test } from "../../playwright/fixtures.ts";

test("table-measure-check", async ({ context }) => {
  const url = serverURL("playground");

  const page = await context.newPage();
  const errors: string[] = [];
  page.on("pageerror", (error) => errors.push(error.message));
  await page.goto(url);
  await page.evaluate(() => document.fonts.ready);
  const bundle = await build({
    stdin: {
      resolveDir: process.cwd(),
      contents: `
    import { createDeck, createSlide, createTextRun, createTable, createFrame, Editor, setPlainText, mergeTableCells } from './packages/extension-office/src/model.ts';
    import { loadDocument, saveDocument } from './packages/document/src/index.ts';
    import { exportPptx, importPptx } from './tests/fixtures/office-sdk.ts';
    import { prepareImportedTables } from './packages/renderer/src/adapter.ts';
    import { measureTableCellHeights } from './packages/renderer/src/engine.ts';
    globalThis.tableMeasurementDone=(async()=>{
    const results=[]; const equal=(a,b)=>Object.keys(a).length===Object.keys(b).length && Object.keys(a).every(k=>a[k]===b[k]);
    for (const [rows, columns] of [[4,5],[20,20],[30,40]]) {
      const deck=createDeck();
      // 折り返しの量はフォントで変わる。CIのフォントでは1行が最大約146万EMUになった。どのフォントでも
      // 行高の合計が表の上限（51206400EMU）に収まるよう、行を30までにして列を広げる。
      const table=createTable('t',createFrame(0,0,columns*1250000,rows*200000),rows,columns);
      table.cells.forEach((c,i)=>{ c.text.paragraphs[0].inlines=[createTextRun('日本語の折り返し。 ABC '+i,c.text.paragraphs[0].endStyle)]; });
      deck.slides.push(createSlide('s',[table]));
      const e=new Editor(deck);
      e.transact({operations:mergeTableCells(e.deck,'t',{row:0,column:0,rowSpan:2,columnSpan:2})});
      const before=e.deck;
      const imported=await prepareImportedTables(before);
      if(!imported.length) throw new Error('取り込みの低い行高が補われません');
      const applied=e.transact({operations:imported});
      if(!applied.ok) throw new Error('行高を適用できません: '+JSON.stringify({errors:applied.errors,operations:imported}).slice(0,2000));
      const fitted=e.deck.slides[0].elements[0];
      if(fitted.rows.some((r,i)=>r.id!==before.slides[0].elements[0].rows[i].id)) throw new Error('行IDが変わりました');
      if(fitted.cells!==before.slides[0].elements[0].cells) throw new Error('結合や本文が変わりました');
      if((await prepareImportedTables(e.deck)).length) throw new Error('最小行高の確定が冪等ではありません');
      if(!e.undo()?.ok || JSON.stringify(e.deck)!==JSON.stringify(before)) throw new Error('取り込み時の行高をUndoできません');
      if(!e.redo()?.ok) throw new Error('取り込み時の行高をRedoできません');
      const t=e.deck.slides[0].elements[0];
      if(rows===4) {
        if(JSON.stringify(loadDocument(saveDocument(e.deck,{})).deck)!==JSON.stringify(e.deck)) throw new Error('表の行高が保存されません');
        const roundtrip=importPptx((await exportPptx(e.deck)).data).deck.slides[0].elements[0];
        if(roundtrip.frame.cy!==t.frame.cy || roundtrip.rows.some((r,i)=>r.height!==t.rows[i].height)) throw new Error('PPTX出力で行高が変わりました');
      }
      const start=performance.now();
      const single=measureTableCellHeights(e.deck,t,{batchSize:1,cache:false});
      const middle=performance.now();
      const batch=measureTableCellHeights(e.deck,t,{cache:false});
      const end=performance.now();
      if(!equal(single,batch)) throw new Error('一括計測で高さが変わりました');
      measureTableCellHeights(e.deck,t);
      let reads=0;
      const original=Element.prototype.getBoundingClientRect;
      Element.prototype.getBoundingClientRect=function(){ reads++;return original.call(this); };
      try {
        const cached=measureTableCellHeights(e.deck,t);
        if(reads!==0 || !equal(cached,single)) throw new Error('キャッシュの結果が異なります');
        e.transact({operations:setPlainText(e.deck, { elementId: 't', cellId: t.cells[0].id }, '変更した本文。')});
        const changed=measureTableCellHeights(e.deck,e.deck.slides[0].elements[0]);
        const incrementalReads=reads;
        const fresh=measureTableCellHeights(e.deck,e.deck.slides[0].elements[0],{cache:false});
        if(!equal(changed,fresh)) throw new Error('差分計測が一致しません');
        if(incrementalReads>=t.cells.length) throw new Error('変更していないセルまで再計測しています');
        document.fonts.dispatchEvent(new Event('loadingdone'));
        reads=0; measureTableCellHeights(e.deck,e.deck.slides[0].elements[0]);
        if(reads<t.cells.length) throw new Error('フォント読込でキャッシュが無効化されません');
        results.push({cells:t.cells.length,singleMs:middle-start,batchMs:end-middle,incrementalReads});
      } finally { Element.prototype.getBoundingClientRect=original; }
    }
    const mutable=createDeck();
    const shallowTable=createTable('shallow',createFrame(0,0,1000000,200000),1,1);
    mutable.slides.push(createSlide('shallow-slide',[shallowTable]));
    const frozen=new Editor(mutable).deck;
    mutable.theme=frozen.theme; mutable.assets=frozen.assets;
    Object.freeze(shallowTable.cells[0].text);
    measureTableCellHeights(mutable,shallowTable);
    shallowTable.cells[0].text.paragraphs[0].inlines=[createTextRun('長い文章を繰り返して高さを変える。'.repeat(20),shallowTable.cells[0].text.paragraphs[0].endStyle)];
    if(!equal(measureTableCellHeights(mutable,shallowTable),measureTableCellHeights(mutable,shallowTable,{cache:false})))
      throw new Error('浅い凍結を不変な本文としてキャッシュしています');
    globalThis.tableMeasurementResults=results;
    })();
  `,
    },
    bundle: true,
    format: "iife",
    write: false,
  });
  await page.addScriptTag({ content: bundle.outputFiles[0]!.text });
  await page.evaluate(() => (globalThis as unknown as { tableMeasurementDone: Promise<void> }).tableMeasurementDone);
  const result = await page.evaluate(() => (globalThis as unknown as { tableMeasurementResults: unknown[] }).tableMeasurementResults);
  assert.deepEqual(errors, []);
  assert.equal(result?.length, 3);
  console.log(JSON.stringify(result, null, 2));
});
