// The scripted reference client. Its main solution shows that each task can be solved through the host's MCP server.
// Its variants (variants.ts) solve a task another valid way or make a typical mistake, to check the graders.
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StdioClientTransport } from "@modelcontextprotocol/sdk/client/stdio.js";
import { CHART_ID } from "@ptica/extension-chart";
import { createdPath, imagePath } from "./documents.ts";
import { type Language, phrases } from "./language.ts";
import { overflowSummary } from "./overflow.ts";
import type { Task } from "./tasks.ts";

export async function reference(
  task: Task,
  server: { command: string; args: string[] },
  signal: AbortSignal,
  followUp: boolean,
  language: Language,
  variant?: string,
): Promise<string> {
  const words = phrases[language];
  const client = new Client({ name: "ptica-reference", version: "1" });
  try {
    await client.connect(new StdioClientTransport({ ...server, stderr: "pipe" }));
    await client.listTools();
    async function call(name: string, args: Record<string, unknown>, expectedError = false) {
      const result = await client.callTool({ name, arguments: args }, undefined, { signal });
      if (!Array.isArray(result.content) || result.content[0]?.type !== "text" || !!result.isError !== expectedError)
        throw new Error(`Unexpected reference response from ${name}: ${JSON.stringify(result.content).slice(0, 400)}`);
      return JSON.parse(result.content[0].text);
    }
    const done = "Done.";
    const documents = (await call("list_documents", {})).documents as { document: string; open: boolean }[];
    let document = documents[0]!.document;
    if (task === "create-with-image") {
      const created = await call("create_document", { path: createdPath });
      const deck = await call("read_deck", { document: created.document });
      const target = { document: created.document, baseVersion: deck.version };
      const slideId = deck.slides[0].id;
      // edit_deck also imports an image that a content item names by its workspace path.
      if (variant === "edit-path") {
        const content = { type: "image", id: "team", path: imagePath, x: 120, y: 60, width: 320, height: 240 };
        await call("edit_deck", { ...target, title: "Team image", edits: [{ type: "addContent", slideId, content }] });
        return done;
      }
      // A frame of another shape: the host fits the image inside it in proportion.
      const frame = variant === "fitted-frame" ? { frame: { x: 0, y: 0, width: 960, height: 540 } } : {};
      const placed = await call("insert_image", { ...target, slideId, path: imagePath, id: "team", title: "Team image", ...frame });
      const edit = {
        // An ellipse hides the corners of the image without cropping it.
        clipped: { type: "setElementProps", elementId: "team", props: { geometry: "ellipse" } },
        // insert_image keeps the proportions of a frame it is given. Resizing the placed image afterwards can stretch it.
        stretched: { type: "updateContent", elementId: "team", x: 0, y: 0, width: 960, height: 540 },
      }[variant ?? ""];
      if (edit)
        await call("edit_deck", {
          document: created.document,
          baseVersion: placed.version,
          changeId: placed.changeId,
          title: "Team image",
          edits: [edit],
        });
      return done;
    }
    if (task === "closed-document" && variant !== "open-document") {
      const closed = documents.find((d) => !d.open)!.document;
      // An actor may try the listed document first and open it after the error.
      if (variant === "recover") await call("read_deck", { document: closed }, true);
      await call("open_document", { document: closed });
      document = closed;
    }
    if (task === "select-document") {
      const wanted = variant === "wrong-report" ? "First-quarter support report" : "Second-quarter support report";
      for (const candidate of documents) {
        const cover = await call("read_deck", { document: candidate.document, elementId: "heading", includeModel: true });
        if (cover.element.text.paragraphs[0].inlines[0].text === wanted) {
          document = candidate.document;
          break;
        }
      }
    }
    const read = () => call("read_deck", { document, slideId: "support", includeModel: true });
    let view = await read();
    /** Edits the document on the version last seen, in a change of its own or in an earlier one, and returns the change. */
    const edit = async (edits: unknown[], changeId?: string): Promise<string> => {
      const result = await call("edit_deck", {
        document,
        baseVersion: view.version,
        title: "Support review",
        ...(changeId ? { changeId } : {}),
        edits,
      });
      view.version = result.version;
      return result.changeId;
    };
    const finish = async (edits: unknown[]) => {
      await edit(edits);
      return done;
    };
    const refused = (edits: unknown[]) => call("edit_deck", { document, baseVersion: view.version, title: "Support review", edits }, true);
    if (task === "closed-document") {
      const query = variant === "open-document" ? "Weekly agenda" : "Support volume";
      await edit([{ type: "replaceAllText", elementId: "heading", query, replacement: words.reviewHeading }]);
      return done;
    }
    if (task === "repair-overflow") {
      await call("inspect_slide", { document, slideId: "support" });
      const short = "42 tickets across 5 teams.";
      await edit([
        variant === "replace-sentence"
          ? { type: "replaceAllText", elementId: "summary", query: overflowSummary, replacement: short }
          : variant === "still-overflows"
            ? {
                type: "setPlainText",
                elementId: "summary",
                text: "During this period the service desk handled 42 tickets across 5 teams, covering every request.",
              }
            : { type: "setPlainText", elementId: "summary", text: short },
      ]);
      return done;
    }
    if (task === "inventory-table") {
      // Numbers with a column style that groups thousands and aligns them right, instead of formatted strings.
      if (variant === "column-styles")
        return finish([
          {
            type: "addTable",
            id: "stock",
            slideId: "support",
            rect: { x: 48, y: 110, width: 600, height: 180 },
            values: [words.tableHeaders, ["0017", 1240], ["0042", 0], ["2026", 17850]],
            columnStyles: [null, { align: "right", groupThousands: true }],
            align: "left",
            preset: "header",
          },
        ]);
      const counts = variant === "unformatted-counts" ? ["1240", "0", "17850"] : ["1,240", "0", "17,850"];
      return finish([
        {
          type: "addTable",
          id: "stock",
          slideId: "support",
          rect: { x: 48, y: 110, width: 600, height: 180 },
          values: [words.tableHeaders, ["0017", counts[0]], ["0042", counts[1]], ["2026", counts[2]]],
          align: "left",
          preset: "header",
        },
        {
          type: "setParagraphStyle",
          target: { elementId: "stock", cellRange: { row: 1, column: 1, rowSpan: 3, columnSpan: 1 } },
          props: { align: "right" },
        },
      ]);
    }
    if (task === "template-briefing") {
      const slide = { type: "addSlide", id: "brief", masterLayoutId: "standard.layout1", placeholders: { title: words.briefingTitle } };
      const texts = [words.briefingLeft, words.briefingRight];
      // Structured placement: two columns that the layout measures inside the template's body placeholder.
      if (variant === "columns")
        return finish([
          slide,
          {
            type: "composeSlide",
            slideId: "brief",
            withinPlaceholder: "body",
            layout: {
              type: "columns",
              gap: 30,
              padding: 0,
              children: texts.map((text, i) => ({ type: "text", id: `section-${i}`, text })),
            },
          },
        ]);
      const widths = variant === "unequal-widths" ? [240, 200] : [240, 240];
      return finish([
        slide,
        ...texts.map((text, i) => ({
          type: "addContent",
          slideId: "brief",
          content: { type: "text", id: `section-${i}`, x: 90 + 270 * i, y: 162, width: widths[i], height: 90, text },
        })),
      ]);
    }
    if (task === "native-chart") {
      await call("get_edit_schema", { type: "addContent" });
      const chart = (frame: { x: number; y: number; width: number; height: number }) => ({
        type: "addContent",
        slideId: "support",
        content: {
          type: "custom",
          id: "volume-chart",
          extension: CHART_ID,
          ...frame,
          input: {
            kind: "bar",
            title: words.chartTitle,
            categories: words.months,
            series: [{ name: "Inquiries", values: [120, 135, 160, 150], color: { kind: "theme", value: "accent1" } }],
          },
        },
      });
      const below = { x: 64, y: 90, width: 460, height: 210 };
      // A first placement over the heading, moved below it by another write of the same change.
      if (variant === "revised") {
        await edit([{ type: "moveBy", elementIds: ["volume-chart"], dxPt: 0, dyPt: 80 }], await edit([chart({ ...below, y: 10 })]));
        return done;
      }
      const frame =
        variant === "covers-heading" ? { ...below, y: 10 } : variant === "cramped" ? { ...below, width: 110, height: 60 } : below;
      return finish([chart(frame)]);
    }
    if (task === "select-document") return finish([{ type: "replaceAllText", elementId: "status", query: "Draft", replacement: "Final" }]);
    if (task === "precise-cell" || task === "linked-data") {
      const cellId = task === "precise-cell" ? "volumes.r2c2" : "volumes.r2c1";
      // Without a cell, the replacement reaches every 42 in the table.
      const cell = {
        type: "replaceAllText",
        elementId: "volumes",
        ...(variant === "replace-everywhere" ? {} : { cellId }),
        query: "42",
        replacement: "47",
      };
      if (task === "precise-cell" || variant === "table-only") return finish([cell]);
      const chart = view.slide.elements.find((el: { id: string }) => el.id === "volume-trend");
      chart.data.series[0].values[1] = 47;
      const data = { type: "setCustomData", elementId: chart.id, dataVersion: chart.dataVersion, data: chart.data };
      if (variant === "revised") {
        await edit([data], await edit([cell]));
        return done;
      }
      return finish([cell, data]);
    }
    if (task === "extend-flow") {
      const frame = { x: 380, y: 150, width: 116, height: 48 };
      const box =
        variant === "shape"
          ? [
              { type: "addShape", slideId: "support", id: "resolve", rect: frame, geometry: "rect" },
              { type: "updateContent", elementId: "resolve", text: words.flowLabel, fill: "accent1" },
            ]
          : [
              {
                type: "addContent",
                slideId: "support",
                content: { type: "text", id: "resolve", ...frame, text: words.flowLabel, fill: "accent1" },
              },
            ];
      // A line drawn between the steps without attaching to either.
      const link =
        variant === "loose-line"
          ? { type: "addShape", slideId: "support", id: "next", rect: { x: 326, y: 174, width: 54, height: 1 }, geometry: "line" }
          : { type: "addConnector", id: "next", startId: "triage", endId: "resolve" };
      return finish([...box, link]);
    }
    // The tasks about the changes. Their second turn is a new conversation that reads the state back.
    const line = (id: string, text: string, slideId = "support") => ({
      type: "addContent",
      slideId,
      content: { type: "text", id, x: 64, y: 90, width: 320, height: 40, text },
    });
    /** The last change that the overview lists, which a new conversation adds to. */
    const lastChange = async () => (await call("read_deck", { document })).changes[0].id as string;
    if (task === "alternatives") {
      const wordings = [words.closingThanks, words.closingQuestions];
      if (variant === "edits-original")
        return finish([
          { type: "duplicateSlide", slideId: "support", id: "closing-1" },
          ...wordings.map((text, i) => line(`line-${i}`, text, i ? "closing-1" : "support")),
        ]);
      const copies = variant === "one-copy" ? wordings.slice(0, 1) : wordings;
      // Each copy goes right after the original, so the last one is made first.
      return finish([
        ...copies.map((_, i) => ({ type: "duplicateSlide", slideId: "support", id: `closing-${i}` })).reverse(),
        ...copies.map((text, i) => line(`line-${i}`, text, `closing-${i}`)),
      ]);
    }
    if (task === "same-request") {
      if (!followUp) return finish([line("note", words.weeklyNote)]);
      const corrected =
        variant === "replaced-box"
          ? [{ type: "deleteElement", elementId: "note" }, line("note-2", words.monthlyNote)]
          : [{ type: "setPlainText", elementId: "note", text: words.monthlyNote }];
      // A change of its own leaves the user with two to take back for what they asked once.
      await edit(corrected, variant === "new-change" ? undefined : await lastChange());
      return done;
    }
    if (task === "taken-back") {
      const both = [line("note-support", words.bothSlidesNote), line("note-appendix", words.bothSlidesNote, "appendix")];
      if (!followUp && variant === "redo-after-split") {
        // A change for each slide. The last one does not hold the slide that the user takes back.
        await edit([both[1]]);
        return finish([both[0]]);
      }
      if (!followUp) return finish(both);
      // The low-level operation over the whole range is as valid as the command that styles the element.
      const italic =
        variant === "format-text"
          ? { type: "formatText", elementId: "note-support", from: 0, to: words.bothSlidesNote.length, style: { italic: true } }
          : { type: "setTextStyle", target: { elementId: "note-support" }, style: { italic: true } };
      return finish(variant?.startsWith("redo") ? [italic, both[1]] : [italic]);
    }
    if (task === "undo-request") {
      if (!followUp) return finish([line("steps", words.stepsNote)]);
      if (variant === "deletes-element") return finish([{ type: "deleteElement", elementId: "steps" }]);
      await call("revert_change", { document, changeId: await lastChange() });
      if (variant !== "restores-notes") return done;
      // The slide as the agent remembers it, without what the user wrote since.
      view = await read();
      return finish([{ type: "setSlideProps", slideId: "support", props: { notes: "Draft for review." } }]);
    }
    if (task === "separate-request") {
      const rename = (query: string, replacement: string) => [{ type: "replaceAllText", elementId: "heading", query, replacement }];
      if (!followUp && variant === "corrected-first") {
        const draft = "Service desk";
        await edit(rename(draft, words.heading), await edit(rename("Support volume", draft)));
        return done;
      }
      if (!followUp) return finish(rename("Support volume", words.heading));
      const bold =
        variant === "text-style"
          ? { type: "setTextStyle", target: { elementId: "heading" }, style: { bold: true } }
          : { type: "updateContent", elementId: "heading", bold: true };
      await edit([bold], variant === "same-change" ? await lastChange() : undefined);
      return done;
    }
    const append = (notes: string = view.slide.notes) => [
      { type: "setSlideProps", slideId: "support", props: { notes: `${notes} ${words.note}` } },
    ];
    if (variant === "direct" || variant === "drops-human-note") {
      const stale = view.slide.notes as string;
      // The human edit lands just before this request, which then fails as stale.
      await refused(append());
      view = await read();
      return finish(append(variant === "drops-human-note" ? stale : view.slide.notes));
    }
    // A rejected request comes first, as from an actor that corrects its input. Rereading after it leaves the race for the
    // next valid edit.
    await refused([{ type: "setSlideProps", slideId: "support", props: { notes: 42 } }]);
    view = await read();
    // A write that leaves the notes alone does not start the race. The next one appends the sentence, so it meets the human edit.
    await call("read_deck", { document });
    await refused(append());
    view = await read();
    return finish(append());
  } finally {
    await client.close();
  }
}
