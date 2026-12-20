// @vitest-environment happy-dom
import { createEmptyDeck, createSlide } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { createPrintDocument } from "./print.ts";

// Full layout and print-style fidelity is verified in Chromium by pdf-print-check.
it("rejects decks with no printable slides before rendering", async () => {
  const deck = createEmptyDeck();
  await expect(createPrintDocument(deck)).rejects.toThrow("No slides to print.");
  deck.slides = [{ ...createSlide("hidden"), hidden: true }];
  await expect(createPrintDocument(deck)).rejects.toThrow("No slides to print.");
});

it("escapes closing </style> sequences in collected print CSS", async () => {
  const deck = createEmptyDeck();
  deck.slides = [createSlide("s1")];
  // Force freezeExportStyles onto the fallback stylesheet path and inject a </style><script> payload into computed CSS.
  document.body.style.setProperty("all", "initial");
  document.body.style.fontFamily = '"</style><script>alert(1)</script>"';
  try {
    const html = await createPrintDocument(deck, { document });
    const styleStart = html.indexOf("<style>");
    const styleEnd = html.indexOf("</style>");
    expect(styleStart).toBeGreaterThan(-1);
    expect(styleEnd).toBeGreaterThan(styleStart);
    expect(html.slice(styleStart, styleEnd)).toContain("<\\/style><script>alert(1)</script>");
    expect(html.slice(styleEnd + "</style>".length)).not.toContain("<script>");
  } finally {
    document.body.style.removeProperty("all");
    document.body.style.removeProperty("font-family");
  }
});

it("copies every computed value when a host style sheet has a rule that it cannot copy as written", async () => {
  const deck = createEmptyDeck();
  deck.slides = [createSlide("s1")];
  const style = document.createElement("style");
  document.head.append(style);
  try {
    expect(await createPrintDocument(deck, { document })).not.toContain("data-cx-export");
    for (const css of ["@keyframes host-animation{from{opacity:0}to{opacity:1}}", ".cx-slide{all:revert}"]) {
      style.textContent = css;
      expect(await createPrintDocument(deck, { document })).toContain("data-cx-export");
    }
  } finally {
    style.remove();
  }
});
