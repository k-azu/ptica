import type { Static, TSchema } from "typebox";
import { applyOperation, type Changes, locateElement, OperationError } from "./apply.ts";
import { checkValue, coreValidation, type ModelValidation } from "./check-schemas.ts";
import type { Operation } from "./drawing-operations.ts";
import type { CustomElement, Deck, Frame, GroupElement, JsonValue, SlideElement } from "./drawing-view.ts";
import type { EditorOptions, TransactionCheck } from "./editor.ts";
import {
  boundGroups,
  customElements,
  type DetachableKind,
  documentElementIds,
  documentIds,
  isDetachable,
  mapElementReferences,
  mapElements,
  referenceResolves,
  uniqueId,
  walkElements,
} from "./element-traits.ts";
import { jsonSchemaOf } from "./json-schema.ts";
import { metadataErrors } from "./metadata-validation.ts";
import { CustomElement as CustomElementSchema } from "./schema.ts";
import { copyJson, freezeSnapshot, isSnapshot, sameJson } from "./snapshot.ts";
import { type Diagnostic, schemaErrors, validateDeck, validateOperations } from "./validate.ts";

// JSON Schema への変換は大きなスキーマで数十ms以上かかる。文書を開き直すたびに tool の定義を作るので、登録したスキーマごとに使い回す。
const commandSchemas = new WeakMap<TSchema, ReturnType<typeof jsonSchemaOf>>();
function commandSchema(schema: TSchema): ReturnType<typeof jsonSchemaOf> {
  let json = commandSchemas.get(schema);
  if (!json) {
    json = freezeSnapshot(jsonSchemaOf(schema));
    commandSchemas.set(schema, json);
  }
  return json;
}

/** 引数の誤りを、直す位置と、その位置に書ける形（短い場合）とともに示す。 */
function describeInputErrors(schema: TSchema, input: unknown): string {
  const byPath = new Map<string, { path: (string | number)[]; messages: string[] }>();
  for (const { path, message } of schemaErrors(schema, input, "extension-input", [])) {
    const key = JSON.stringify(path);
    const entry = byPath.get(key) ?? { path, messages: [] };
    entry.messages.push(message);
    byPath.set(key, entry);
  }
  return [...byPath.values()]
    .slice(0, 5)
    .map(({ path, messages }) => {
      const shape = path.length ? describeShape(schemaAt(schema, path)) : "";
      const hint = shape && shape.length <= 600 ? ` (accepted shape: ${shape})` : "";
      return `${["input", ...path].join(".")}: ${messages.slice(0, 4).join(" / ")}${hint}`;
    })
    .join("; ");
}

/** 必須の項目だけの短い形。省略できる項目はスキーマ（get_extensions）で確認する。 */
function describeShape(schema: unknown): string {
  if (!schema || typeof schema !== "object") return "";
  const node = schema as {
    const?: unknown;
    enum?: unknown[];
    anyOf?: unknown[];
    type?: unknown;
    properties?: Record<string, unknown>;
    required?: string[];
    items?: unknown;
    pattern?: string;
  };
  if (node.const !== undefined) return JSON.stringify(node.const);
  if (node.enum) return node.enum.map((value) => JSON.stringify(value)).join(" | ");
  if (node.anyOf) return node.anyOf.map(describeShape).filter(Boolean).join(" | ");
  if (node.properties)
    return `{${(node.required ?? []).map((key) => `${JSON.stringify(key)}: ${describeShape(node.properties![key])}`).join(", ")}}`;
  if (node.items) return `[${describeShape(node.items)}]`;
  return node.pattern ? `${String(node.type)} (${node.pattern})` : String(node.type ?? "");
}

function schemaAt(schema: TSchema, path: readonly (string | number)[]): unknown {
  let current: unknown = schema;
  for (const key of path) {
    if (!current || typeof current !== "object") return undefined;
    const node = current as { properties?: Record<string, unknown>; items?: unknown };
    if (typeof key === "number") current = node.items;
    else current = node.properties && Object.hasOwn(node.properties, key) ? node.properties[key] : undefined;
  }
  return current;
}

/**
 * A custom element type. The registry checks the data against `schema` before it calls a callback, so the callbacks
 * receive `Static<S>`. Write a definition with defineCustomElement to infer S and I from the schemas. The callbacks use
 * method syntax so that a typed definition fits the untyped list in ExtensionOptions.
 */
export interface CustomElementDefinition<S extends TSchema = TSchema, I extends TSchema = TSchema> {
  id: string;
  version: number;
  schema: S;
  frameConstraint?: CustomElement["frameConstraint"];
  /** A short summary shown in lists, kept apart from the stored data. Called only for the version that the extension reads. */
  summarize?(data: Static<S>): JsonValue;
  /**
   * Returns the data with each text that the element shows, such as a title or a label, replaced by what `map` returns for
   * it. Find and replace reads and changes the texts of the element through it. Call `map` for the same texts in the same
   * order each time, first for what is read first, and without the text slots, which are searched anyway.
   */
  mapText?(data: Static<S>, map: (text: string) => string): Static<S>;
  /**
   * Make it a pure function that returns the same result for the same data. The registry remembers the result for frozen
   * data, and does not call it again when an element is moved or the data is otherwise kept.
   */
  validate?(data: Static<S>): readonly string[];
  /**
   * Migrates data from an older version to the current one. The data of an older version has no known type. The value
   * is frozen, and the registry checks the result against the schema.
   */
  migrate?(data: JsonValue, from: number): Static<S>;
  /**
   * Carry the common reference fields over to the built-in elements explicitly. To keep the connections of connectors,
   * give the ID of the original element to the one element (a shape or image) that can be connected after the
   * conversion. Without it, or when a group takes the ID, the export detaches the connections.
   */
  toNative?(element: CustomElement<Static<S>>, context: { deck: Deck; allocateId: (hint: string) => string }): SlideElement[];
  /**
   * Creates a new custom element from input and a frame, apart from any document or slide. LLM placement (composeSlide,
   * addContent) uses it.
   */
  create?: CustomElementCreation<I, Static<S>>;
}
/**
 * Creating a custom element. The registry sets the common fields (type, ID, frame, extension, version), and the extension
 * returns only the content.
 */
export type CustomElementCreation<I extends TSchema = TSchema, D = JsonValue> = CreationSize & {
  /** The description shown to the LLM. */
  description: string;
  /** The shape of the input. The registry checks the input against it before calling build. */
  schema: I;
  /**
   * Builds the content from the input and the frame. The values are frozen. Make it a pure function that returns the
   * same result for the same input.
   */
  build(input: Static<I>, context: { frame: Frame }): CustomElementContent<D>;
};
/**
 * The size of a new custom element. A default width needs an aspect ratio, which gives the height. insertionFrame uses
 * both for an element inserted without a frame.
 */
export type CreationSize =
  | { aspectRatio?: never; defaultWidth?: never }
  | {
      /** The aspect ratio (width ÷ height) used when a placement leaves out the height. Without it, the height is required. */
      aspectRatio: number;
      /**
       * The width in EMU of an element inserted without a frame, such as from a toolbar. Without it, the element takes
       * the largest frame of its aspect ratio that fits the slide inset by a tenth on each side.
       */
      defaultWidth?: number;
    };
export interface CustomElementContent<D = JsonValue> {
  data: D;
  name?: string;
  description?: string;
  textSlots?: CustomElement["textSlots"];
  references?: CustomElement["references"];
}
/** A command of an extension. The registry checks the input against `schema` before it calls execute. */
export interface ExtensionCommand<S extends TSchema = TSchema> {
  name: string;
  description: string;
  schema: S;
  execute(deck: Deck, input: Static<S>): Operation[];
}
/** Returns the definition unchanged. It only lets TypeScript infer the types of the data and the input from the schemas. */
export function defineCustomElement<S extends TSchema, I extends TSchema = TSchema>(
  definition: CustomElementDefinition<S, I>,
): CustomElementDefinition<S, I> {
  return definition;
}
/** Returns the command unchanged. It only lets TypeScript infer the type of the input from the schema. */
export function defineCommand<S extends TSchema>(command: ExtensionCommand<S>): ExtensionCommand<S> {
  return command;
}
/**
 * The custom element with the ID when it belongs to the definition's extension at the definition's version, typed by the
 * definition's schema, or undefined. Commands use it to find the element that they edit. The registry checks the data of
 * such elements in the documents of an editor, so the data has the type of the schema.
 */
export function findCustomElement<S extends TSchema>(
  deck: Deck,
  id: string,
  definition: Pick<CustomElementDefinition<S>, "id" | "version" | "schema">,
): CustomElement<Static<S>> | undefined {
  const element = locateElement(deck, id)?.element;
  return element?.type === "custom" && element.extension === definition.id && element.dataVersion === definition.version
    ? (element as CustomElement<Static<S>>)
    : undefined;
}
export interface ExtensionHook {
  id: string;
  deriveOperations?: EditorOptions["deriveOperations"];
  checkTransaction?: EditorOptions["checkTransaction"];
}
export interface GroupExtensionDefinition {
  id: string;
  version: number;
  validate(group: GroupElement): readonly string[];
}
export interface ExtensionOptions {
  groups?: readonly GroupExtensionDefinition[];
  elements?: readonly CustomElementDefinition[];
  commands?: readonly ExtensionCommand[];
  hooks?: readonly ExtensionHook[];
}
/** The code and message of the warning when an export detaches a reference whose element the conversion took away. */
const DETACHED: Record<DetachableKind, (id: string) => [string, string]> = {
  connection: (id) => [
    "custom-connection-detached",
    `Exported the connector without its connection because the converted custom element ${id} has no element with the connected ID.`,
  ],
  attachment: (id) => ["invalid-attachment", `Exported the shape without its attachment to an image not found at the same level: ${id}`],
};
const problem = (code: string, message: string, id: string, severity: "warning" | "error" = "error"): Diagnostic => ({
  severity,
  code,
  message,
  path: ["elements", id],
});

/** 明示的なホスト単位の登録。登録後の追加・差替えは行わず、別Editorへ状態を漏らさない。 */
export class ExtensionRegistry {
  readonly #elements = new Map<string, CustomElementDefinition>();
  readonly #groups = new Map<string, GroupExtensionDefinition>();
  readonly #commands = new Map<string, ExtensionCommand>();
  readonly #hooks: readonly ExtensionHook[];
  /** 凍結済みの独自要素ごとの検証結果。登録は変わらず、データも変わらないので、編集のたびに検証し直さない。 */
  readonly #elementDiagnostics = new WeakMap<CustomElement, readonly Diagnostic[]>();
  /**
   * The result of checking frozen data against a definition: the messages of validate, or undefined when the data does
   * not fit the schema. Moving an element keeps its data object, and checking a large data set took tens of milliseconds.
   * Only the data of snapshot elements is recorded, because it cannot change.
   */
  readonly #dataChecks = new WeakMap<object, { definition: CustomElementDefinition; messages: readonly string[] | undefined }>();
  constructor(options: ExtensionOptions = {}) {
    const add = <T>(map: Map<string, T>, name: string, value: T) => {
      const valid = /^[A-Za-z][A-Za-z0-9._:-]{0,127}$/.test(name);
      if (!valid || map.has(name))
        throw new OperationError(valid ? "duplicate-id" : "invalid-id", `Invalid or duplicate extension name: ${name}`);
      map.set(name, value);
    };
    for (const definition of options.elements ?? []) {
      if (!Number.isSafeInteger(definition.version) || definition.version < 0)
        throw new OperationError("extension-definition", "The extension version must be a nonnegative integer.");
      const create = definition.create;
      if (create && create.aspectRatio !== undefined && !(Number.isFinite(create.aspectRatio) && create.aspectRatio > 0))
        throw new OperationError("extension-definition", `The creation aspect ratio must be positive: ${definition.id}`);
      if (
        create?.defaultWidth !== undefined &&
        (create.aspectRatio === undefined || !Number.isSafeInteger(create.defaultWidth) || create.defaultWidth <= 0)
      )
        throw new OperationError(
          "extension-definition",
          `The creation default width must be a positive integer EMU with an aspect ratio: ${definition.id}`,
        );
      add(
        this.#elements,
        definition.id,
        Object.freeze({
          ...definition,
          schema: freezeSnapshot(copyJson(definition.schema)),
          ...(create ? { create: Object.freeze({ ...create, schema: freezeSnapshot(copyJson(create.schema)) }) } : {}),
        }),
      );
    }
    for (const group of options.groups ?? []) {
      if (this.#elements.has(group.id) || !Number.isSafeInteger(group.version) || group.version < 0)
        throw new OperationError(
          this.#elements.has(group.id) ? "duplicate-id" : "extension-definition",
          "Invalid group extension ID or version.",
        );
      add(this.#groups, group.id, Object.freeze({ ...group }));
    }
    for (const command of options.commands ?? [])
      add(this.#commands, command.name, Object.freeze({ ...command, schema: freezeSnapshot(copyJson(command.schema)) }));
    const hooks = new Map<string, ExtensionHook>();
    for (const hook of options.hooks ?? []) add(hooks, hook.id, Object.freeze({ ...hook }));
    this.#hooks = [...hooks.values()];
  }
  static combine(...registries: ExtensionRegistry[]): ExtensionRegistry {
    return new ExtensionRegistry({
      groups: registries.flatMap((registry) => [...registry.#groups.values()]),
      elements: registries.flatMap((registry) => [...registry.#elements.values()]),
      commands: registries.flatMap((registry) => [...registry.#commands.values()]),
      hooks: registries.flatMap((registry) => registry.#hooks),
    });
  }
  summarize(element: CustomElement): JsonValue | undefined {
    return this.#read(element, "summarize", (definition, data) => definition.summarize!(data));
  }
  /**
   * The data of the element with each of its texts replaced by what `map` returns for it and its place, or undefined when
   * the extension names no texts or cannot read the data.
   */
  mapText(element: CustomElement, map: (text: string, index: number) => string): JsonValue | undefined {
    let index = 0;
    return this.#read(element, "mapText", (definition, data) => definition.mapText!(data, (text) => map(text, index++)));
  }
  /**
   * Calls an optional callback of the extension with checked data. One that fails counts as missing: a summary only
   * shortens how read_deck describes the element, and a search goes on in the rest of the document.
   */
  #read(
    element: CustomElement,
    callback: "summarize" | "mapText",
    call: (definition: CustomElementDefinition, data: JsonValue) => unknown,
  ): JsonValue | undefined {
    const definition = this.definition(element.extension);
    if (!definition?.[callback] || definition.version !== element.dataVersion) return undefined;
    const diagnostics = this.#elementDiagnostics.get(element) ?? this.#diagnose(element);
    if (diagnostics.some((d) => d.severity === "error")) return undefined;
    const data = isSnapshot(element) ? element.data : freezeSnapshot(copyJson(element.data));
    try {
      return copyJson(call(definition, data) as JsonValue);
    } catch {
      return undefined;
    }
  }
  groupDefinition(id: string): GroupExtensionDefinition | undefined {
    return this.#groups.get(id);
  }
  definition(id: string): CustomElementDefinition | undefined {
    return this.#elements.get(id);
  }
  capabilities() {
    return [...this.#elements.values(), ...this.#groups.values()]
      .map(({ id, version }) => ({ id, version }))
      .sort((a, b) => a.id.localeCompare(b.id));
  }
  assertCapabilities(actual: unknown): void {
    if (
      !Array.isArray(actual) ||
      actual.some((entry) => !entry || typeof entry.id !== "string" || !Number.isSafeInteger(entry.version)) ||
      JSON.stringify(actual.map(({ id, version }) => ({ id, version })).sort((a, b) => a.id.localeCompare(b.id))) !==
        JSON.stringify(this.capabilities())
    )
      throw new OperationError("extension-capabilities", "The host and view have different extension IDs or versions.");
  }
  /** 作成できる独自要素。LLMへ引数の形と高さの決め方を示す。 */
  creatable() {
    return [...this.#elements.values()]
      .filter((definition) => definition.create)
      .map(({ id, create }) => ({
        extension: id,
        description: create!.description,
        inputSchema: commandSchema(create!.schema),
        ...(create!.aspectRatio !== undefined ? { aspectRatio: create!.aspectRatio } : {}),
      }))
      .sort((a, b) => a.extension.localeCompare(b.extension));
  }
  /** 独自要素を作成できる拡張か。 */
  canCreate(extension: string): boolean {
    return !!this.#elements.get(extension)?.create;
  }
  /** 作成の縦横比（幅 ÷ 高さ）。作成できない拡張や、縦横比を決めていない拡張は undefined。 */
  creationAspectRatio(extension: string): number | undefined {
    return this.#elements.get(extension)?.create?.aspectRatio;
  }
  /**
   * Create a custom element. Checks the input, adds the common fields to the content the extension returns, and checks
   * its data. An unknown extension, one that cannot create, invalid input, an extension that throws and invalid content
   * are OperationErrors, so that callers report them like other invalid edits.
   */
  createElement(extension: string, id: string, input: unknown, frame: Frame): CustomElement {
    const definition = this.#elements.get(extension);
    if (!definition?.create) throw new OperationError("unknown-extension", `No creatable custom element: ${extension}`);
    if (!checkValue(definition.create.schema, input))
      throw new OperationError("extension-input", describeInputErrors(definition.create.schema, input));
    let content: CustomElementContent<unknown>;
    try {
      content = definition.create.build(freezeSnapshot(copyJson(input)), {
        frame: freezeSnapshot(copyJson(frame)),
      });
    } catch (error) {
      if (error instanceof OperationError) throw error;
      throw new OperationError(
        "extension-create",
        `Cannot create custom element ${extension}: ${error instanceof Error ? error.message : String(error)}`,
        { cause: error },
      );
    }
    if (!content || typeof content !== "object" || Array.isArray(content))
      throw new OperationError("extension-data", `Extension ${extension} returned no element content.`);
    const cycles = metadataErrors({ type: "custom", data: content.data });
    if (cycles.length) throw new OperationError("extension-data", `Extension ${extension} returned data that refers to itself.`);
    const element: CustomElement = copyJson({
      type: "custom",
      id,
      name: content.name ?? definition.id,
      role: "none",
      description: content.description ?? "",
      frame,
      ...(definition.frameConstraint ? { frameConstraint: definition.frameConstraint } : {}),
      extension: definition.id,
      dataVersion: definition.version,
      data: content.data as JsonValue,
      ...(content.textSlots ? { textSlots: content.textSlots } : {}),
      references: content.references ?? { assets: {}, elements: {} },
    });
    // The extension also returns the name, description, text slots and references that the element keeps.
    if (!checkValue(CustomElementSchema, element)) {
      const details = schemaErrors(CustomElementSchema, element, "extension-data", []).map(
        (d) => `${d.path.join(".") || "element"}: ${d.message}`,
      );
      throw new OperationError("extension-data", `Extension ${extension} returned an invalid element. ${details.join(" / ")}`);
    }
    const errors = this.#diagnose(element).filter((d) => d.severity === "error");
    if (errors.length) throw new OperationError("extension-data", errors.map((d) => d.message).join(" / "));
    return element;
  }
  commands() {
    return [...this.#commands.values()].map(({ name, description, schema }) => ({ name, description, inputSchema: commandSchema(schema) }));
  }
  command(name: string, deck: Deck, input: unknown, model: ModelValidation = coreValidation): Operation[] {
    const command = this.#commands.get(name);
    if (!command) throw new OperationError("unknown-command", `Extension command not found: ${name}`);
    if (!checkValue(command.schema, input))
      throw new OperationError(
        "extension-input",
        schemaErrors(command.schema, input, "extension-input", [])
          .map((d) => d.message)
          .join(" / "),
      );
    let operations: Operation[];
    try {
      operations = command.execute(freezeSnapshot(copyJson(deck)), freezeSnapshot(copyJson(input)));
    } catch (error) {
      // An error that names no code, such as one from a library the command uses, gets one, as in createElement.
      if (error instanceof OperationError) throw error;
      throw new OperationError("extension-command", error instanceof Error ? error.message : String(error), { cause: error });
    }
    const invalid = validateOperations(operations, model);
    if (invalid.length) throw new OperationError("extension-operation", invalid.map((d) => d.message).join(" / "));
    return copyJson(operations);
  }
  prepare(deck: Deck): Deck {
    const outdated = (element: CustomElement) => {
      const definition = this.definition(element.extension);
      return !!definition && element.dataVersion < definition.version;
    };
    if (!customElements(deck).some(outdated)) return deck;
    const next = copyJson(deck);
    for (const element of customElements(next)) {
      if (!outdated(element)) continue;
      const definition = this.definition(element.extension)!;
      if (!definition.migrate) throw new OperationError("extension-migration", `Extension data migration missing: ${element.extension}`);
      let data: unknown;
      try {
        data = definition.migrate(freezeSnapshot(copyJson(element.data)), element.dataVersion);
      } catch (error) {
        // Name the element, which a host cannot find out otherwise, and keep the code of a coded error.
        const message = error instanceof Error ? error.message : String(error);
        throw new OperationError(
          error instanceof OperationError ? error.code : "extension-migration",
          `Cannot migrate the data of ${element.id} (${element.extension}): ${message}`,
          { cause: error },
        );
      }
      if (metadataErrors({ type: "custom", data }).length || !checkValue(definition.schema, data))
        throw new OperationError("extension-migration", `Invalid migrated extension data: ${element.id}`);
      element.data = copyJson(data as JsonValue);
      element.dataVersion = definition.version;
    }
    return next;
  }
  readonly #groupDiagnostics = new WeakMap<GroupElement, readonly Diagnostic[]>();
  diagnostics(deck: Deck): Diagnostic[] {
    const groups = boundGroups(deck).flatMap((group) => {
      const cached = this.#groupDiagnostics.get(group);
      if (cached) return copyJson([...cached]);
      const binding = group.binding!;
      const definition = this.#groups.get(binding.extension);
      const result =
        definition?.version === binding.dataVersion
          ? definition
              .validate(isSnapshot(group) ? group : freezeSnapshot(copyJson(group)))
              .map((message) => problem("extension-data", message, group.id))
          : [problem("missing-group-extension", "The group extension or its version is not registered.", group.id, "warning")];
      if (isSnapshot(group)) this.#groupDiagnostics.set(group, freezeSnapshot(copyJson(result)));
      return result;
    });
    return groups.concat(
      customElements(deck).flatMap((element) => {
        const cached = this.#elementDiagnostics.get(element);
        if (cached) return cached.map((d) => ({ ...d, path: [...d.path] }));
        const result = this.#diagnose(element);
        if (isSnapshot(element)) this.#elementDiagnostics.set(element, freezeSnapshot(copyJson(result)));
        return result;
      }),
    );
  }
  #diagnose(element: CustomElement): Diagnostic[] {
    const definition = this.definition(element.extension);
    if (!definition) return [problem("missing-extension", `Extension not registered: ${element.extension}`, element.id, "warning")];
    if (element.dataVersion !== definition.version)
      return [
        problem(
          "extension-version",
          `Unsupported extension data version: ${element.extension}@${element.dataVersion}`,
          element.id,
          "warning",
        ),
      ];
    if (definition.frameConstraint && definition.frameConstraint !== element.frameConstraint)
      return [problem("extension-frame", "The frame constraint does not match the extension.", element.id)];
    const messages = this.#checkData(definition, element);
    return messages
      ? messages.map((message) => problem("extension-data", message, element.id))
      : schemaErrors(definition.schema, element.data, "extension-data", ["elements", element.id, "data"]);
  }
  #checkData(definition: CustomElementDefinition, element: CustomElement): readonly string[] | undefined {
    const data = element.data;
    const frozen = data !== null && typeof data === "object" && (isSnapshot(element) || this.#dataChecks.has(data)) ? data : undefined;
    const cached = frozen && this.#dataChecks.get(frozen);
    if (cached && cached.definition === definition) return cached.messages;
    const messages = checkValue(definition.schema, data) ? [...(definition.validate?.(freezeSnapshot(copyJson(data))) ?? [])] : undefined;
    if (frozen) this.#dataChecks.set(frozen, { definition, messages: messages && Object.freeze(messages) });
    return messages;
  }
  check(before: Deck, after: Deck, operations: readonly Operation[]): Diagnostic[] {
    const out = this.diagnostics(after);
    // A group that stays in the document may change its binding only within one registered extension and version:
    // attaching, removing or editing the binding of an unregistered or unsupported extension would change data that
    // nothing can check. Inserting and deleting whole groups stays possible.
    if (boundGroups(before).length || boundGroups(after).length) {
      const groupsById = (deck: Deck) => {
        const groups = new Map<string, GroupElement>();
        for (const surface of [...deck.slides, ...(deck.masters ?? []), ...(deck.masterLayouts ?? [])])
          walkElements(surface.elements, (el) => {
            if (el.type === "group") groups.set(el.id, el);
          });
        return groups;
      };
      const oldGroups = groupsById(before);
      for (const group of groupsById(after).values()) {
        const prior = oldGroups.get(group.id);
        if (!prior || sameJson(prior.binding, group.binding)) continue;
        const binding = group.binding ?? prior.binding!;
        if (
          this.#groups.get(binding.extension)?.version !== binding.dataVersion ||
          (prior.binding &&
            group.binding &&
            (prior.binding.extension !== group.binding.extension || prior.binding.dataVersion !== group.binding.dataVersion))
        )
          out.push(problem("extension-readonly", "Cannot edit this group binding or change its extension or version.", group.id));
      }
    }
    const old = new Map(customElements(before).map((el) => [el.id, el]));
    for (const element of customElements(after)) {
      const previous = old.get(element.id);
      // 変わっていない要素は、データを書き換える操作の対象でなければ調べなくてよい。
      if (previous === element && !operations.some((op) => op.type === "setCustomData" && op.elementId === element.id)) continue;
      const definition = this.definition(element.extension);
      const supported =
        definition &&
        element.dataVersion === definition.version &&
        (!previous || (previous.extension === element.extension && previous.dataVersion === definition.version));
      if (
        !supported &&
        (operations.some((op) => op.type === "setCustomData" && op.elementId === element.id) ||
          (previous &&
            (previous.extension !== element.extension ||
              previous.dataVersion !== element.dataVersion ||
              !sameJson(previous.data, element.data))))
      )
        out.push(
          problem("extension-readonly", "Data of an unregistered or unsupported custom element version cannot be changed.", element.id),
        );
    }
    return out;
  }
  /**
   * Runs the derive hooks in the order they were registered. Each hook sees the document after the operations of the
   * hooks before it. Returns the checked operations and the document after all of them, from which the editor's own
   * deriveOperations continues.
   */
  derive(deck: Deck, changes: Changes, previous: Deck, model: ModelValidation = coreValidation): { operations: Operation[]; deck: Deck } {
    const operations: Operation[] = [];
    let current = deck;
    for (const hook of this.#hooks) {
      const extra = hook.deriveOperations?.(freezeSnapshot(current), changes, previous) ?? [];
      const errors = validateOperations(extra, model);
      if (errors.length) throw new OperationError("extension-hook", "The extension hook returned an invalid operation.");
      const owned = copyJson(extra);
      for (const op of owned) current = applyOperation(current, op).deck;
      operations.push(...owned);
    }
    return { operations, deck: current };
  }
  checkHooks(check: TransactionCheck): Diagnostic[] {
    return this.#hooks.flatMap((hook) => hook.checkTransaction?.(check) ?? []);
  }
  /**
   * 独自要素をネイティブ要素へ変換する。未登録・未来版・変換器なしは明示的に失敗する。
   * 変換で接続先のIDが無くなったコネクタは、線の位置を保ったまま接続だけを外し、診断で知らせる。
   */
  toNative(deck: Deck): { deck: Deck; diagnostics: Diagnostic[] } {
    return this.prepareForExport(deck, () => false);
  }

  /**
   * Keep the custom elements that the target writes itself, and convert the others to built-in elements or their
   * fallback images. `convertElement` runs each extension's converter, so an exporter can report which element failed.
   */
  prepareForExport(
    deck: Deck,
    keepCustom: (element: Readonly<CustomElement>) => boolean,
    validate: (deck: Deck) => Diagnostic[] = validateDeck,
    convertElement: (element: Readonly<CustomElement>, run: () => SlideElement[]) => SlideElement[] = (_, run) => run(),
  ): { deck: Deck; diagnostics: Diagnostic[] } {
    const source = freezeSnapshot(copyJson(deck));
    const used = documentIds(source);
    const allocateId = (hint: string) => {
      const prefix = hint.replace(/[^A-Za-z0-9._:-]/g, "-").slice(0, 100) || "native";
      return uniqueId(used, (n) => `${prefix}-${n + 1}`);
    };
    const convert = (elements: SlideElement[]): SlideElement[] =>
      elements.flatMap((el) => {
        if (el.type === "group") return [{ ...el, children: convert(el.children) }];
        if (el.type !== "custom") return [el];
        const definition = this.definition(el.extension);
        if (definition?.version === el.dataVersion && (!checkValue(definition.schema, el.data) || definition.validate?.(el.data).length))
          throw new OperationError("invalid-custom-export", `Invalid custom element data: ${el.id}`);
        if (keepCustom(el)) return [el];
        if (!definition?.toNative || el.dataVersion !== definition.version || !checkValue(definition.schema, el.data))
          throw new OperationError(
            "unsupported-custom-export",
            `Cannot convert custom element ${el.id} (${el.extension}@${el.dataVersion}).`,
          );
        const toNative = definition.toNative;
        const converted = convertElement(el, () => toNative(el, { deck: source, allocateId }));
        if (
          !converted.length ||
          customElements({ ...source, slides: [{ ...source.slides[0]!, elements: converted }], masters: [], masterLayouts: [] }).length
        )
          throw new OperationError("invalid-custom-export", "Conversion must return at least one built-in element.");
        return converted;
      });
    const surfaces = (deck: Deck, map: (elements: SlideElement[]) => SlideElement[]): Deck => {
      const surface = <T extends { elements: SlideElement[] }>(s: T): T => ({ ...s, elements: map(s.elements) });
      return {
        ...deck,
        slides: deck.slides.map(surface),
        ...(deck.masters ? { masters: deck.masters.map(surface) } : {}),
        ...(deck.masterLayouts ? { masterLayouts: deck.masterLayouts.map(surface) } : {}),
      };
    };
    const converted = surfaces(source, convert);
    let convertedElements: ReadonlySet<string> | undefined;
    const elementsAfter = () => (convertedElements ??= documentElementIds(converted));
    const diagnostics: Diagnostic[] = [];
    // A reference whose element the conversion took away is detached when its kind allows it, and validation refuses the
    // others. A connector or an attached shape stays where it was.
    const next = surfaces(converted, (elements) =>
      mapElements(elements, (el, siblings) =>
        mapElementReferences(el, (reference) => {
          if (!isDetachable(reference) || referenceResolves(reference, el, siblings, elementsAfter)) return reference.id;
          diagnostics.push(problem(...DETACHED[reference.kind](reference.id), el.id, "warning"));
          return undefined;
        }),
      ),
    );
    const errors = validate(next).filter((d) => d.severity === "error");
    if (errors.length) throw new OperationError("invalid-custom-export", errors.map((d) => d.message).join(" / "));
    return { deck: next, diagnostics };
  }
}
