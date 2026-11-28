import { ExtensionRegistry } from "@ptica/core";
import { SMART_ART_ID, smartArtExtension, smartArtTextIds } from "./binding.ts";
import { diagramBindingReader } from "./read-smartart.ts";
import { groupWriter } from "./write-smartart.ts";

export const smartArtPlugin = {
  id: SMART_ART_ID,
  model: new ExtensionRegistry(smartArtExtension),
  diagramTextIds: smartArtTextIds,
  import: { diagramBindingReader },
  export: { groupWriter },
};
