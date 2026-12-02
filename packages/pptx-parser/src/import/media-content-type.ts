import { attribute } from "../presentation/structure-xml.js";
import type { ImportedAudioSource, ImportedVideoSource } from "../types/import.js";
import type { XmlElement } from "../xml/read-xml.js";

export type MediaSource = ImportedAudioSource | ImportedVideoSource;

/** Bind a direct hint to an inspected internal payload before treating it as redundant. */
export function redundantMediaContentType(node: XmlElement, r: string, source: MediaSource | undefined) {
  if (!source?.mediaPart || source.relationshipAttribute !== "link" || !source.relationshipId ||
    source.relationshipId !== attribute(node, "link", r) || source.declaration !== node.local ||
    !(source.declaration === "audioFile" && source.status === "wave-pcm" ||
      source.declaration === "videoFile" && source.status === "iso-bmff-framing")) return undefined;
  const hint = node.attributes.find(attr => attr.local === "contentType" && attr.namespaceUri === "");
  return hint && source.contentType === hint.value.toLowerCase() ? hint : undefined;
}
