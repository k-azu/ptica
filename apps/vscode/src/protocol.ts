// The messages between the extension host and its webview. One definition gives the types that both sides use and the
// check of each message that a side receives. The webview is code of this extension, so the check finds a mismatch
// between the two bundles, such as a renamed method, rather than hostile input. Documents and operations pass the check
// as objects: the Editor that takes them checks them in full.
import type { FontChoice } from "@ptica/canvas";
import type { Deck as StoredDeck } from "@ptica/core";
import type { Deck, Diagnostic, ImageAsset, Operation } from "@ptica/extension-office/model";
import { type HostDocument, type ProposalPreview, ToolError } from "@ptica/host-tools";
import type { LayoutCommand, ProposalListInput, ReviewInput } from "@ptica/llm-tools";
import Type, { type Static, type TSchema } from "typebox";
import Value from "typebox/value";

/** Bytes as they are. As arrays of numbers, 30 MB of images took 11 seconds to reach the view. */
const Bytes = Type.Refine(
  Type.Unsafe<Uint8Array>({}),
  (value) => value instanceof Uint8Array,
  () => "must be a Uint8Array",
);
/** Images by asset ID. */
const Images = Type.Record(Type.String(), Bytes);
/** An object that the receiver checks in full itself, such as a document that goes into an Editor. */
const Opaque = <T>() => Type.Unsafe<T>(Type.Object({}));
const Operations = Type.Array(Opaque<Operation>());
const Capabilities = Type.Array(Type.Object({ id: Type.String(), version: Type.Number() }));
const None = Type.Undefined();
const Done = Type.Literal(true);
const method = <A extends TSchema, R extends TSchema>(args: A, result: R) => ({ args, result });

/** The proposals as the AI tab's list shows them, built by `proposalListInput`. */
const Proposals = Opaque<ProposalListInput>();
/** A version of the document, in the stored form, with the images that the receiver does not have yet. */
const DocumentState = { deck: Opaque<StoredDeck>(), version: Type.Number(), images: Images };
const Snapshot = Type.Object({
  ...DocumentState,
  /** The proposal that the extension is accepting, if any. */
  accepting: Type.Union([Type.String(), Type.Null()]),
  extensions: Capabilities,
  title: Type.String(),
  dirty: Type.Boolean(),
  /** The proposals, so that a view that opens again lists them and can review, accept and send them back. */
  proposals: Proposals,
});
export type Snapshot = Static<typeof Snapshot>;
const DocumentPatch = Type.Object({
  baseVersion: Type.Number(),
  version: Type.Number(),
  operations: Type.Immutable(Operations),
  images: Images,
});
export type DocumentPatch = Static<typeof DocumentPatch>;
/**
 * What the user applies: the proposal, the version they reviewed (the host refuses another one, D10), and their choice
 * of alternative, of the parts to apply and of what to tell the agent.
 */
const Accept = Type.Object({
  id: Type.String(),
  reviewedVersion: Type.Optional(Type.Number()),
  variant: Type.Optional(Type.Number()),
  units: Type.Optional(Type.Array(Type.String())),
  comment: Type.Optional(Type.String()),
});
/** The proposals the user sends back. A group of overlapping proposals goes back together. */
const Reject = Type.Object({ ids: Type.Array(Type.String()), comment: Type.Optional(Type.String()) });
/**
 * How a decision ended. A refusal the user can act on is not an error: the view says why in its own words, and the
 * message is for developers.
 */
const DecisionResult = Type.Object({
  ok: Type.Boolean(),
  /** The accept named a proposal that a revision had already replaced (D10, notice B2). */
  revised: Type.Optional(Type.Boolean()),
  /** The document changed after the user looked at the proposal (D10). */
  changed: Type.Optional(Type.Boolean()),
  message: Type.Optional(Type.String()),
});

/** The requests that the view sends and the extension host handles. */
export const hostMethods = {
  state: method(None, Snapshot),
  ready: method(None, Done),
  showProposal: method(Type.Object({ id: Type.String() }), Done),
  transact: method(
    Type.Object({ baseVersion: Type.Number(), operations: Operations, images: Images, mergeKey: Type.Optional(Type.String()) }),
    /** The operations that the host committed, when its rules made something else of the edit. */
    Type.Object({ version: Type.Number(), operations: Type.Optional(Type.Immutable(Operations)) }),
  ),
  undo: method(None, Done),
  redo: method(None, Done),
  download: method(Type.Object({ data: Bytes, name: Type.String() }), Type.Boolean()),
  rename: method(Type.Object({ name: Type.String() }), Type.String()),
  save: method(None, Type.Boolean()),
  loadDocumentSource: method(None, Type.Union([Type.Object({ deck: Opaque<StoredDeck>(), images: Images }), Type.Null()])),
  newDocument: method(None, Done),
  importPptx: method(None, Done),
  open: method(None, Done),
  exportPptx: method(None, Done),
  accept: method(Accept, DecisionResult),
  reject: method(Reject, DecisionResult),
};

const ImageInfo = { mimeType: Type.Unsafe<ImageAsset["mimeType"]>(Type.String()), pixelWidth: Type.Number(), pixelHeight: Type.Number() };
/** A slide of a version of the document, inspected or drawn at a width in pixels. */
const SlideRequest = Type.Object({ state: Type.Object(DocumentState), slideId: Type.String(), width: Type.Number() });

/** The requests that the extension host sends and the view handles. */
export const viewMethods = {
  /** Draws custom elements of a version in the drawing form as static images, for the PPTX export of the SDK. */
  prepare_custom: method(
    Type.Object({ deck: Opaque<Deck>(), version: Type.Number(), images: Images, ids: Type.Array(Type.String()) }),
    Type.Object({ version: Type.Number(), deck: Opaque<Deck>(), diagnostics: Type.Array(Opaque<Diagnostic>()), images: Images }),
  ),
  decode_image: method(
    Type.Object({ assetId: Type.String(), images: Images }),
    Type.Object({ ...ImageInfo, vector: Type.Optional(Type.Object(ImageInfo)), png: Type.Optional(Bytes) }),
  ),
  list_fonts: method(
    Type.Object({ families: Type.Optional(Type.Array(Type.String())) }),
    Type.Object({ fonts: Type.Array(Opaque<FontChoice>()) }),
  ),
  flush: method(None, Done),
  auto_save_ready: method(None, Type.Boolean()),
  inspect_slide: method(SlideRequest, Opaque<Awaited<ReturnType<HostDocument["inspect"]>> & { version: number }>()),
  render_slide: method(SlideRequest, Type.Object({ version: Type.Number(), mimeType: Type.Literal("image/png"), data: Type.String() })),
  layout: method(
    Type.Object({ deck: Opaque<StoredDeck>(), command: Opaque<LayoutCommand>() }),
    Type.Object({ images: Images, operations: Operations }),
  ),
  measure: method(Opaque<ProposalPreview>(), Operations),
  prepare_imported_tables: method(Opaque<StoredDeck>(), Operations),
};

/** The messages that the extension host sends to the view on its own. */
const HostEvent = Type.Union([
  Type.Object({ kind: Type.Literal("state"), state: Snapshot }),
  Type.Object({ kind: Type.Literal("accepting"), id: Type.Union([Type.String(), Type.Null()]) }),
  Type.Object({ kind: Type.Literal("patch"), patch: DocumentPatch }),
  Type.Object({ kind: Type.Literal("file_state"), title: Type.String(), dirty: Type.Boolean() }),
  Type.Object({ kind: Type.Literal("focus_canvas") }),
  Type.Object({ kind: Type.Literal("release_image"), id: Type.String() }),
  Type.Object({
    kind: Type.Literal("proposal"),
    id: Type.String(),
    /** The proposal that this one revises, which the view replaces in its review and list. */
    replaces: Type.Optional(Type.String()),
    label: Type.String(),
    version: Type.Number(),
    /** The proposal as the review screen shows it, built by `reviewInput`, or null when the store lost it. */
    review: Type.Union([Opaque<ReviewInput>(), Type.Null()]),
    images: Images,
  }),
  /** The pending proposals changed: one arrived, one closed, or the agent took one back. */
  Type.Object({ kind: Type.Literal("proposals"), proposals: Proposals }),
]);
export type HostEvent = Static<typeof HostEvent>;
const events = new Map<unknown, TSchema>(HostEvent.anyOf.map((schema) => [schema.properties.kind.const, schema]));

type Methods = Record<string, { args: TSchema; result: TSchema }>;
type Call<T extends Methods> = { [M in keyof T & string]: { method: M; args: Static<T[M]["args"]> } }[keyof T & string];
export type HostMethods = typeof hostMethods;
export type ViewMethods = typeof viewMethods;
export type HostMethod = keyof HostMethods;
export type ViewMethod = keyof ViewMethods;
export type HostArgs<M extends HostMethod> = Static<HostMethods[M]["args"]>;
export type HostResult<M extends HostMethod> = Static<HostMethods[M]["result"]>;
export type ViewArgs<M extends ViewMethod> = Static<ViewMethods[M]["args"]>;
export type ViewResult<M extends ViewMethod> = Static<ViewMethods[M]["result"]>;
/** A request of the view with its method and arguments checked. */
export type HostCall = Call<HostMethods>;
/** A request of the extension host with its method and arguments checked. */
export type ViewCall = Call<ViewMethods>;

const Request = Type.Object({
  kind: Type.Literal("request"),
  id: Type.Number(),
  method: Type.String(),
  args: Type.Optional(Type.Unknown()),
  /** The versions of the extensions of the view, which the extension host compares with its own. */
  extensions: Type.Optional(Capabilities),
});
/** A request as it arrives. `hostCall` and `viewCall` check its method and arguments, and throw errors to reply with. */
export type Request = Static<typeof Request>;
const Reply = Type.Object({
  kind: Type.Literal("reply"),
  id: Type.Number(),
  value: Type.Optional(Type.Unknown()),
  error: Type.Optional(Type.String()),
  /** A code that the caller can act on, which the extension passes on as a tool error. */
  code: Type.Optional(Type.String()),
});
/** The answer to a request. `hostResult` and `viewResult` check its value, on the side that knows the method. */
export type Reply = Static<typeof Reply>;
/** What the view sends. */
export type ToHost = (HostCall & Omit<Request, "method" | "args">) | Reply;
/** What the extension host sends. */
export type ToView = (ViewCall & Omit<Request, "method" | "args" | "extensions">) | Reply | HostEvent;

function check<T extends TSchema>(schema: T, value: unknown, what: string): Static<T> {
  if (Value.Check(schema, value)) return value;
  const [error] = Value.Errors(schema, value);
  throw new Error(`Invalid ${what}${error ? `: ${error.instancePath || "the value"} ${error.message}` : ""}.`);
}
function call<T extends Methods>(methods: T, { method, args }: { method: string; args?: unknown }, sender: string): Call<T> {
  if (!Object.hasOwn(methods, method)) throw new Error(`Unknown request from the ${sender}: ${method}.`);
  check(methods[method]!.args, args, `arguments of ${method}`);
  return { method, args } as Call<T>;
}

/** Checks a message that the extension host receives from the view. `hostCall` checks a request further. */
export function hostReceives(message: unknown): Request | Reply {
  return (message as { kind?: unknown } | null)?.kind === "reply" ? check(Reply, message, "reply") : check(Request, message, "request");
}
/**
 * Checks a message that the view receives from the extension host. `viewCall` checks a request further. A message of no
 * kind of the extension comes from elsewhere, such as a library that posts to the window, and gives undefined.
 */
export function viewReceives(message: unknown): Request | Reply | HostEvent | undefined {
  const kind = (message as { kind?: unknown } | null)?.kind;
  if (kind === "reply") return check(Reply, message, "reply");
  if (kind === "request") return check(Request, message, "request");
  const event = events.get(kind);
  return event && (check(event, message, `${String(kind)} message`) as HostEvent);
}
/** The method and arguments of a request of the view. Throws when they do not match the definition. */
export const hostCall = (request: { method: string; args?: unknown }): HostCall => call(hostMethods, request, "view");
/** The method and arguments of a request of the extension host. Throws when they do not match the definition. */
export const viewCall = (request: { method: string; args?: unknown }): ViewCall => call(viewMethods, request, "extension");
/** The result of a request of the view, which its reply carries. Throws when it does not match the definition. */
export function hostResult<M extends HostMethod>(method: M, value: unknown): HostResult<M> {
  // TypeScript widens the schema of a generic method to all of them, so the result takes its type from the method.
  return check(hostMethods[method].result, value, `result of ${method}`) as HostResult<M>;
}
/** The result of a request of the extension host, which its reply carries. Throws when it does not match the definition. */
export function viewResult<M extends ViewMethod>(method: M, value: unknown): ViewResult<M> {
  return check(viewMethods[method].result, value, `result of ${method}`) as ViewResult<M>;
}

/** An error from the editor view that the extension passes on to tools with its code. */
export function viewError(code: string, message: string): Error & { code: string } {
  return Object.assign(new Error(message), { code });
}

/** The error part of a reply: the message without the error type, such as "Error:", and the code if the error has one. */
export function replyError(error: unknown): Pick<Reply, "error" | "code"> {
  if (!(error instanceof Error)) return { error: String(error) };
  const { code } = error instanceof ToolError ? error.body : (error as Error & { code?: unknown });
  return { error: error.message, ...(typeof code === "string" ? { code } : {}) };
}
