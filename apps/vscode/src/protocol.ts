// The messages between the extension host and its webview. One definition gives the types that both sides use and the
// check of each message that a side receives. The webview is code of this extension, so the check finds a mismatch
// between the two bundles, such as a renamed method, rather than hostile input. Documents and operations pass the check
// as objects: the Editor that takes them checks them in full.
import type { FontChoice } from "@ptica/canvas";
import type { Deck as StoredDeck } from "@ptica/core";
import type { Deck, Diagnostic, ImageAsset, Operation } from "@ptica/extension-office/model";
import { type HostDocument, type TextMeasurement, ToolError } from "@ptica/host-tools";
import type { ChangeComparison, ChangeEntry, LayoutCommand } from "@ptica/llm-tools";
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

/** A version of the document, in the stored form, with the images that the receiver does not have yet. */
const DocumentState = { deck: Opaque<StoredDeck>(), version: Type.Number(), images: Images };
/** What the tab and the view show of the file. */
const FileState = {
  title: Type.String(),
  dirty: Type.Boolean(),
  /** The file has content that the unsaved edits do not know of. Null when it has none. */
  conflict: Type.Union([
    Type.Object({
      id: Type.Number(),
      readable: Type.Boolean(),
      changes: Type.Optional(Type.Object({ slides: Type.Array(Type.Number()), removed: Type.Number(), rest: Type.Boolean() })),
    }),
    Type.Null(),
  ]),
};
export type FileState = Static<ReturnType<typeof Type.Object<typeof FileState>>>;
const Snapshot = Type.Object({ ...DocumentState, ...FileState, extensions: Capabilities });
export type Snapshot = Static<typeof Snapshot>;
/** The document that went into a PPTX, without its images, and what the file does not reproduce, by position in it. */
const PptxExport = Type.Object({ deck: Opaque<StoredDeck>(), diagnostics: Type.Array(Opaque<Diagnostic>()) });
export type PptxExport = Static<typeof PptxExport>;
/** What an export wrote: a PPTX, or another format by its label. */
const ExportedFile = Type.Union([PptxExport, Type.Object({ format: Type.String() })]);
export type ExportedFile = Static<typeof ExportedFile>;
const DocumentPatch = Type.Object({
  baseVersion: Type.Number(),
  version: Type.Number(),
  operations: Type.Immutable(Operations),
  images: Images,
  /** An undo or a redo brought an earlier version back, so the view shows the person what changed. */
  restores: Type.Optional(Type.Boolean()),
});
export type DocumentPatch = Static<typeof DocumentPatch>;
const Conflict = Type.Object({ id: Type.Number() });
/** What the extension host could not do. The view and VS Code's messages have a sentence for each. */
const FailedOperation = Type.Union([
  Type.Literal("save"),
  Type.Literal("save-as"),
  Type.Literal("save-before-rename"),
  Type.Literal("revert"),
  Type.Literal("read-file"),
  Type.Literal("restore-edits"),
  Type.Literal("export-pptx"),
  Type.Literal("export"),
  Type.Literal("open"),
  Type.Literal("create"),
  Type.Literal("create-project"),
  Type.Literal("import-pptx"),
  Type.Literal("set-up-ai"),
  Type.Literal("connect-ai"),
  Type.Literal("message"),
]);
export type FailedOperation = Static<typeof FailedOperation>;
/** The requests that the view sends and the extension host handles. */
export const hostMethods = {
  /** The document. Fails with the reason while it does not open. */
  state: method(None, Snapshot),
  /** Opens a document again that did not open. The answer comes as `reopened`, to all views of the file. */
  reopen: method(None, Done),
  /** Whether the last commit has a document that opens in the file. */
  hasGitVersion: method(None, Type.Boolean()),
  /** Opens the document of the last commit in place of one that does not open. The answer comes as for `reopen`. */
  openGitVersion: method(None, Done),
  /** The view shows the document. Answers whether its tab is the chosen one. */
  ready: method(None, Type.Boolean()),
  /** The view got the keyboard of VS Code or lost it. */
  focus: method(Type.Object({ focused: Type.Boolean() }), Done),
  transact: method(
    Type.Object({ baseVersion: Type.Number(), operations: Operations, images: Images, mergeKey: Type.Optional(Type.String()) }),
    /** The operations that the host committed, when its rules made something else of the edit. */
    Type.Object({ version: Type.Number(), operations: Type.Optional(Type.Immutable(Operations)) }),
  ),
  undo: method(None, Done),
  redo: method(None, Done),
  /** Saves the document. False when nothing was saved, which the host tells of itself. */
  save: method(None, Type.Boolean()),
  /** Writes what a person does not read about a failure to the log of the extension. */
  log: method(Type.Object({ what: Type.String(), message: Type.String(), code: Type.Optional(Type.String()) }), Done),
  showLog: method(None, Done),
  /** Saves a file that the view made. False when the person canceled. */
  download: method(Type.Object({ data: Bytes, name: Type.String() }), Type.Boolean()),
  loadDocumentSource: method(None, Type.Union([Type.Object({ deck: Opaque<StoredDeck>(), images: Images }), Type.Null()])),
  /** What the PPTX could not reproduce. Null when the person canceled. */
  exportPptx: method(None, Type.Union([PptxExport, Type.Null()])),
  /** Asks for a format and exports to it. Null when the person canceled. */
  exportOther: method(None, Type.Union([ExportedFile, Type.Null()])),
  /** Keeps what the person chose for the view, such as the panels that are open, for the views that open later. */
  keepChoice: method(Type.Object({ key: Type.String(), value: Type.String() }), Done),
  /** Keeps where the person is in the document, such as the slide, for when it opens again. */
  keepPlace: method(Type.Object({ key: Type.String(), value: Type.String() }), Done),
  /** What agents changed, the change written last first, with what the document says about each part. */
  changes: method(None, Type.Array(Opaque<ChangeEntry>())),
  /** Historical snapshots of one change. Null when there is none. */
  compareChange: method(Type.Object({ id: Type.String() }), Type.Union([Opaque<ChangeComparison>(), Type.Null()])),
  undoLatest: method(Type.Object({ version: Type.Integer() }), Type.Boolean()),
  /** Whether an agent can reach the documents of the project. */
  agentConnected: method(None, Type.Boolean()),
  /** What `connectAgent` would write now. */
  connectionFiles: method(None, Type.Array(Type.Object({ path: Type.String(), exists: Type.Boolean() }))),
  /** Writes the settings of the AI clients in the project. Answers which files it left as they are, since others changed them. */
  connectAgent: method(None, Type.Object({ preserved: Type.Array(Type.String()) })),
  /** The document in the file, for the conflict with an ID. Null when the file has other content by now. */
  fileContent: method(Conflict, Type.Union([Type.Object({ deck: Opaque<StoredDeck>(), images: Images }), Type.Null()])),
  /** Takes the content of the file as an edit. False when the file has other content by now. */
  takeFile: method(Conflict, Type.Boolean()),
  /** Saves over the content of the file. False when nothing was saved. */
  overwriteFile: method(Conflict, Type.Boolean()),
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
  /** Waits until the person has finished what they enter, and it reached the host. The view says when an agent waits for that. */
  flush: method(Type.Object({ agent: Type.Boolean() }), Done),
  settle: method(None, Done),
  idle: method(None, Type.Boolean()),
  inspect_slide: method(SlideRequest, Opaque<Awaited<ReturnType<HostDocument["inspect"]>> & { version: number }>()),
  render_slide: method(SlideRequest, Type.Object({ version: Type.Number(), mimeType: Type.Literal("image/png"), data: Type.String() })),
  layout: method(
    Type.Object({ deck: Opaque<StoredDeck>(), command: Opaque<LayoutCommand>() }),
    Type.Object({ images: Images, operations: Operations }),
  ),
  measure: method(Opaque<TextMeasurement>(), Operations),
  prepare_imported_tables: method(Opaque<StoredDeck>(), Operations),
};

/** The messages that the extension host sends to the view on its own. */
const HostEvent = Type.Union([
  Type.Object({ kind: Type.Literal("state"), state: Snapshot }),
  Type.Object({ kind: Type.Literal("patch"), patch: DocumentPatch }),
  Type.Object({ kind: Type.Literal("file_state"), ...FileState }),
  /** A save wrote nothing, since the file has content that the edits do not know of. */
  Type.Object({ kind: Type.Literal("save_refused") }),
  /** The host tried to open the document again, so the view asks for it. */
  Type.Object({ kind: Type.Literal("reopened") }),
  /** The document took the content that another program wrote to the file. */
  Type.Object({ kind: Type.Literal("file_read") }),
  /** An operation failed that the view did not ask for, or whose answer does not tell of it. */
  Type.Object({ kind: Type.Literal("failure"), operation: FailedOperation, message: Type.String(), code: Type.Optional(Type.String()) }),
  /** A command of VS Code wrote a file. */
  Type.Object({ kind: Type.Literal("exported"), made: ExportedFile }),
  /** The command that shows the keys, whose own key the person can change. */
  Type.Object({ kind: Type.Literal("toggle_key_list") }),
  Type.Object({ kind: Type.Literal("release_image"), id: Type.String() }),
  /** The answer to `agentConnected` can have changed. */
  Type.Object({ kind: Type.Literal("agent_connection") }),
  /**
   * An agent wrote to `slides` for the change `arrived`, or the document changed in a way that can move what is left of
   * the changes. The view asks for `changes`, once for the messages that come while it waits for the answer.
   */
  Type.Object({
    kind: Type.Literal("changes"),
    arrived: Type.Optional(Type.Object({ id: Type.String(), slides: Type.Array(Type.String()), elsewhere: Type.Boolean() })),
  }),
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

/** VS Code gives an error of a file that it has no code for as Unknown, with the code of the system in the message. */
const SYSTEM_CODE = /\b(?:EACCES|EBUSY|ENOSPC|EROFS)\b/;
/** The error part of a reply: the message without the error type, such as "Error:", and the code if the error has one. */
export function replyError(error: unknown): Pick<Reply, "error" | "code"> {
  if (!(error instanceof Error)) return { error: String(error) };
  const { code } = error instanceof ToolError ? error.body : (error as Error & { code?: unknown });
  const known = code === "Unknown" ? (SYSTEM_CODE.exec(error.message)?.[0] ?? code) : code;
  return { error: error.message, ...(typeof known === "string" ? { code: known } : {}) };
}
