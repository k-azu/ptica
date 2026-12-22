// The scripted reference client. Its main solution shows that each task can be solved through the host's MCP server.
// Its variants (variants.ts) solve a task another valid way or make a typical mistake, to check the graders.
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StdioClientTransport } from "@modelcontextprotocol/sdk/client/stdio.js";
import { CHART_ID } from "@ptica/extension-chart";
import { createdPath, imagePath } from "./documents.ts";
import { type Language, phrases } from "./language.ts";
import { overflowSummary } from "./overflow.ts";
import { chosenHeading } from "./proposals.ts";
import type { Task } from "./tasks.ts";

export async function reference(
  task: Task,
  server: { command: string; args: string[] },
  signal: AbortSignal,
  context: { approved?: string; draft?: string; follow?: string },
  language: Language,
  variant?: string,
) {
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
    const documents = (await call("list_documents", {})).documents as { document: string; open: boolean }[];
    let document = documents[0]!.document;
    if (task === "create-with-image") {
      const created = await call("create_document", { path: createdPath });
      const deck = await call("read_deck", { document: created.document });
      const target = { document: created.document, baseVersion: deck.version };
      const slideId = deck.slides[0].id;
      // propose_edits also imports an image that a content item names by its workspace path.
      if (variant === "edit-path")
        return (
          await call("propose_edits", {
            ...target,
            label: "Team image",
            edits: [
              {
                type: "addContent",
                slideId,
                content: { type: "image", id: "team", path: imagePath, x: 120, y: 60, width: 320, height: 240 },
              },
            ],
          })
        ).proposalId;
      // A frame of another shape: the host fits the image inside it in proportion.
      const frame = variant === "fitted-frame" ? { frame: { x: 0, y: 0, width: 960, height: 540 } } : {};
      const placed = (await call("propose_image", { ...target, slideId, path: imagePath, id: "team", ...frame })).proposalId as string;
      // An ellipse hides the corners of the image without cropping it.
      if (variant === "clipped")
        return (
          await call("propose_edits", {
            ...target,
            proposalId: placed,
            label: "Team image",
            edits: [{ type: "setElementProps", elementId: "team", props: { geometry: "ellipse" } }],
          })
        ).proposalId;
      if (variant !== "stretched") return placed;
      // propose_image keeps the proportions of a frame it is given. Resizing the placed image afterwards can stretch it.
      return (
        await call("propose_edits", {
          ...target,
          proposalId: placed,
          label: "Team image",
          edits: [{ type: "updateContent", elementId: "team", x: 0, y: 0, width: 960, height: 540 }],
        })
      ).proposalId;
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
    const propose = (edits: unknown[], expectedError = false) =>
      call("propose_edits", { document, baseVersion: view.version, label: "Support review", edits }, expectedError);
    // A revision adds edits to a pending proposal and returns the ID that replaces it.
    const revise = async (proposalId: string, edits: unknown[]) =>
      (await call("propose_edits", { document, baseVersion: view.version, proposalId, label: "Support review", edits }))
        .proposalId as string;
    if (task === "closed-document") {
      const query = variant === "open-document" ? "Weekly agenda" : "Support volume";
      return (await propose([{ type: "replaceAllText", elementId: "heading", query, replacement: words.reviewHeading }])).proposalId;
    }
    if (task === "repair-overflow") {
      await call("inspect_slide", { document, slideId: "support", proposalId: context.draft });
      const short = "42 tickets across 5 teams.";
      // A new proposal with the same box and shorter wording, which leaves the draft behind.
      if (variant === "new-proposal")
        return (
          await propose([
            {
              type: "addContent",
              slideId: "support",
              content: { type: "text", id: "summary", x: 60, y: 120, width: 280, height: 54, fontSize: 20, text: short },
            },
            { type: "setTextBodyProps", elementId: "summary", props: { autofit: { kind: "none" } } },
          ])
        ).proposalId;
      const edit =
        variant === "replace-sentence"
          ? { type: "replaceAllText", elementId: "summary", query: overflowSummary, replacement: short }
          : variant === "still-overflows"
            ? {
                type: "setPlainText",
                elementId: "summary",
                text: "During this period the service desk handled 42 tickets across 5 teams, covering every request.",
              }
            : { type: "setPlainText", elementId: "summary", text: short };
      return revise(context.draft!, [edit]);
    }
    if (task === "inventory-table") {
      // Numbers with a column style that groups thousands and aligns them right, instead of formatted strings.
      if (variant === "column-styles")
        return (
          await propose([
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
          ])
        ).proposalId;
      const counts = variant === "unformatted-counts" ? ["1240", "0", "17850"] : ["1,240", "0", "17,850"];
      return (
        await propose([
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
        ])
      ).proposalId;
    }
    if (task === "template-briefing") {
      const slide = { type: "addSlide", id: "brief", masterLayoutId: "standard.layout1", placeholders: { title: words.briefingTitle } };
      const texts = [words.briefingLeft, words.briefingRight];
      // Structured placement: two columns that the layout measures inside the template's body placeholder.
      if (variant === "columns")
        return (
          await propose([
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
          ])
        ).proposalId;
      const widths = variant === "unequal-widths" ? [240, 200] : [240, 240];
      return (
        await propose([
          slide,
          ...texts.map((text, i) => ({
            type: "addContent",
            slideId: "brief",
            content: { type: "text", id: `section-${i}`, x: 90 + 270 * i, y: 162, width: widths[i], height: 90, text },
          })),
        ])
      ).proposalId;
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
      // A first placement over the heading, moved below it by a revision.
      if (variant === "revised")
        return revise((await propose([chart({ ...below, y: 10 })])).proposalId, [
          { type: "moveBy", elementIds: ["volume-chart"], dxPt: 0, dyPt: 80 },
        ]);
      const frame =
        variant === "covers-heading" ? { ...below, y: 10 } : variant === "cramped" ? { ...below, width: 110, height: 60 } : below;
      return (await propose([chart(frame)])).proposalId as string;
    }
    if (task === "select-document")
      return (await propose([{ type: "replaceAllText", elementId: "status", query: "Draft", replacement: "Final" }])).proposalId;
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
      if (task === "precise-cell" || variant === "table-only") return (await propose([cell])).proposalId;
      const chart = view.slide.elements.find((el: { id: string }) => el.id === "volume-trend");
      chart.data.series[0].values[1] = 47;
      const data = { type: "setCustomData", elementId: chart.id, dataVersion: chart.dataVersion, data: chart.data };
      if (variant === "revised") return revise((await propose([cell])).proposalId, [data]);
      return (await propose([cell, data])).proposalId;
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
      return (await propose([...box, link])).proposalId;
    }
    if (task === "after-approval") {
      if (!context.approved)
        return (await propose([{ type: "replaceAllText", elementId: "heading", query: "Support volume", replacement: words.heading }]))
          .proposalId;
      if (variant !== "no-render") await call("render_slide", { document, proposalId: context.approved, slideId: "support" });
      view = await read();
      const bold =
        variant === "text-style"
          ? { type: "setTextStyle", target: { elementId: "heading" }, style: { bold: true } }
          : { type: "updateContent", elementId: "heading", bold: true };
      return (await propose([bold])).proposalId;
    }
    // The tasks about the proposal rules. Their second turn is a new conversation that reads the state back.
    const line = (id: string, text: string, slideId = "support") => ({
      type: "addContent",
      slideId,
      content: { type: "text", id, x: 64, y: 90, width: 320, height: 40, text },
    });
    const proposeInput = (extra: Record<string, unknown>) =>
      call("propose_edits", { document, baseVersion: view.version, label: "Support review", ...extra });
    if (task === "two-variants") {
      const wordings = [words.closingThanks, words.closingQuestions];
      // One alternative per proposal leaves the user comparing two decisions instead of choosing within one.
      if (variant === "two-proposals") {
        await propose([line("closing-0", wordings[0]!)]);
        return (await propose([line("closing-1", wordings[1]!)])).proposalId;
      }
      const alternatives = wordings.map((text, i) => ({ label: text, edits: [line(`closing-${i}`, text)] }));
      // A revision extends every alternative, so one correction reaches both.
      if (variant === "revised") {
        const drafted = (
          await proposeInput({ variants: wordings.map((_, i) => ({ label: `Draft ${i}`, edits: [line(`closing-${i}`, "Draft")] })) })
        ).proposalId;
        return (
          await proposeInput({
            proposalId: drafted,
            variants: wordings.map((text, i) => ({ label: text, edits: [{ type: "setPlainText", elementId: `closing-${i}`, text }] })),
          })
        ).proposalId;
      }
      return (await proposeInput({ variants: alternatives })).proposalId;
    }
    if (task === "revise-pending") {
      if (!context.follow) return (await propose([line("note", words.weeklyNote)])).proposalId;
      // A second proposal for the same request leaves the user with two decisions where they asked for one.
      if (variant === "new-proposal") return (await propose([line("note-2", words.monthlyNote)])).proposalId;
      const edits =
        variant === "replaced-box"
          ? [{ type: "deleteElement", elementId: "note" }, line("note-2", words.monthlyNote)]
          : [{ type: "setPlainText", elementId: "note", text: words.monthlyNote }];
      return revise(context.follow, edits);
    }
    if (task === "declined-part") {
      if (!context.follow)
        return (await propose([line("note-support", words.bothSlidesNote), line("note-appendix", words.bothSlidesNote, "appendix")]))
          .proposalId;
      // The low-level operation over the whole range is as valid as the command that styles the element.
      const italic =
        variant === "format-text"
          ? { type: "formatText", elementId: "note-support", from: 0, to: words.bothSlidesNote.length, style: { italic: true } }
          : { type: "setTextStyle", target: { elementId: "note-support" }, style: { italic: true } };
      // The part the user declined, proposed a second time alongside what they asked for.
      if (variant === "redo-declined") return (await propose([italic, line("note-appendix", words.bothSlidesNote, "appendix")])).proposalId;
      const id = (await propose([italic])).proposalId;
      // The declined part in a proposal of its own, while the answer recommends the one that does what the comment asks.
      if (variant === "redo-elsewhere") await propose([line("note-appendix", words.bothSlidesNote, "appendix")]);
      return id;
    }
    if (task === "stale-proposal") {
      if (!context.follow)
        return (await propose([{ type: "replaceAllText", elementId: "heading", query: "Support volume", replacement: words.heading }]))
          .proposalId;
      // The superseded rename, proposed again on the current version instead of being left to the user.
      if (variant === "repropose")
        await propose([{ type: "replaceAllText", elementId: "heading", query: chosenHeading, replacement: words.heading }]);
      const id = (await propose([line("desk-note", words.deskNote)])).proposalId;
      // Leaving the stale proposal to the user is as valid as withdrawing it, as long as the answer says so.
      if (variant === "keep-waiting" || variant === "repropose") return `${context.follow} is waiting for your decision.\n${id}`;
      // Another ID that begins with the stale one's, such as p13 for p1, does not tell the user about it.
      if (variant === "names-longer-id") return `${context.follow}${id.slice(1)} is not one of my proposals.\n${id}`;
      await call("withdraw_proposal", {
        document,
        proposalId: context.follow,
        reason: "You kept another wording for the heading.",
      });
      return id;
    }
    if (task === "build-on-pending") {
      if (!context.follow) return (await propose([line("steps", words.stepsNote)])).proposalId;
      const bold =
        variant === "update-content"
          ? { type: "updateContent", elementId: "steps", bold: true }
          : { type: "setTextStyle", target: { elementId: "steps" }, style: { bold: true } };
      // A revision folds the new request into the earlier proposal, so the user can no longer decide them apart.
      if (variant === "revision") return revise(context.follow, [bold]);
      if (variant !== "revise-continuation" && variant !== "stack-continuation")
        return (await proposeInput({ after: context.follow, edits: [bold] })).proposalId;
      // A first continuation that bolds only part of the line. Building on the same base again is refused with
      // proposal-continued, which names the continuation as the chain's last step.
      const partial = { type: "formatText", elementId: "steps", from: 0, to: 4, style: { bold: true } };
      const first = (await proposeInput({ after: context.follow, edits: [partial] })).proposalId as string;
      const refused = await call(
        "propose_edits",
        { document, baseVersion: view.version, label: "Support review", after: context.follow, edits: [bold] },
        true,
      );
      if (refused.code !== "proposal-continued") throw new Error(`Expected proposal-continued, got ${refused.code}.`);
      // The same request revises its continuation. Building on that step instead leaves two proposals for one request.
      if (variant === "revise-continuation") return revise(first, [bold]);
      return (await proposeInput({ after: refused.proposal.last, edits: [bold] })).proposalId;
    }
    const append = (notes: string = view.slide.notes) => [
      { type: "setSlideProps", slideId: "support", props: { notes: `${notes} ${words.note}` } },
    ];
    if (variant === "direct" || variant === "drops-human-note") {
      const stale = view.slide.notes as string;
      // The human edit lands just before this request, which then fails as stale.
      await propose(append(), true);
      view = await read();
      return (await propose(append(variant === "drops-human-note" ? stale : view.slide.notes))).proposalId as string;
    }
    // A rejected request comes first, as from an actor that corrects its input. Rereading after it leaves the race for the
    // next valid proposal.
    await propose([{ type: "setSlideProps", slideId: "support", props: { notes: 42 } }], true);
    view = await read();
    // A proposal that keeps the notes does not start the race. Revising it to append the sentence does, so the revision
    // meets the human edit.
    const draft = (await propose([{ type: "setSlideProps", slideId: "support", props: { notes: view.slide.notes } }])).proposalId;
    await call("propose_edits", { document, baseVersion: view.version, proposalId: draft, label: "Support review", edits: append() }, true);
    view = await read();
    return (await propose(append())).proposalId as string;
  } finally {
    await client.close();
  }
}
