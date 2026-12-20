import type { PresentationMetadataInput } from "../types/presentation.js";
import { isCanonicalUtcDate } from "./custom-document-properties.js";

const additionalStrings = ["category", "contentStatus", "identifier", "lastModifiedBy", "version", "manager", "templateName"] as const;

const dateFields = ["createdAt", "modifiedAt", "lastPrintedAt"] as const;
const stringFields = ["title", "author", "company", "subject", "description", "language", ...additionalStrings] as const;
const fields = new Set<string>([...stringFields, ...dateFields, "keywords", "revision", "customProperties"]);

export function assertMetadataDates(metadata: PresentationMetadataInput | undefined) {
  for (const key of dateFields) {
    const date = metadata?.[key];
    if (date !== undefined && !isCanonicalUtcDate(date)) throw new TypeError("Metadata dates must be canonical UTC timestamps.");
  }
}

export function assertMetadataReplacement(value: PresentationMetadataInput) {
  assertMetadataDates(value);
  if (Object.keys(value).some(key => !fields.has(key)) ||
      stringFields.some(key => value[key] !== undefined && typeof value[key] !== "string") ||
      value.keywords !== undefined && (!Array.isArray(value.keywords) || Array.from(value.keywords).some(item => typeof item !== "string")) ||
      value.revision !== undefined && (!Number.isSafeInteger(value.revision) || value.revision < 0)) {
    throw new TypeError("metadata contains unsupported fields or values.");
  }
}

export function additionalDocumentStrings(metadata: PresentationMetadataInput) {
  const result: Pick<PresentationMetadataInput, typeof additionalStrings[number]> = {};
  for (const key of additionalStrings) {
    const value = metadata[key];
    if (value === undefined) continue;
    if (typeof value !== "string") throw new TypeError(`Metadata ${key} must be a string.`);
    result[key] = value;
  }
  return result;
}
