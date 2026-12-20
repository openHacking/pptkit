import type { KeywordContent, PresentationMetadataInput } from "../types/presentation.js";
import { isCanonicalUtcDate } from "./custom-document-properties.js";

const additionalStrings = ["category", "contentStatus", "identifier", "lastModifiedBy", "version", "manager", "templateName"] as const;

const dateFields = ["createdAt", "modifiedAt", "lastPrintedAt"] as const;
const stringFields = ["title", "author", "company", "subject", "description", "language", ...additionalStrings] as const;
const fields = new Set<string>([...stringFields, ...dateFields, "keywords", "keywordContent", "revision", "customProperties"]);

/** Validate both views together so an aggregate update cannot discard annotations. */
export function withCanonicalKeywords(metadata: PresentationMetadataInput): PresentationMetadataInput {
  if (metadata.keywordContent === undefined) return metadata;
  const { keywordContent: content, keywords, ...rest } = metadata;
  const invalid = () => new TypeError("Invalid keyword content or mismatched aggregate keywords.");
  if (!content || typeof content !== "object" || Array.isArray(content) || !Array.isArray(content.segments) ||
      Object.keys(content).some(key => key !== "language" && key !== "segments") ||
      (content.language !== undefined && typeof content.language !== "string")) throw invalid();
  const segments: KeywordContent["segments"][number][] = [];
  const text: string[] = [];
  const flush = () => {
    if (text.length) segments.push({ kind: "text", value: text.join("") });
    text.length = 0;
  };
  for (const segment of content.segments) {
    if (!segment || typeof segment !== "object" || Array.isArray(segment) || typeof segment.value !== "string" ||
        Object.keys(segment).some(key => key !== "kind" && key !== "value" && !(segment.kind === "value" && key === "language"))) throw invalid();
    if (segment.kind === "text") {
      if (segment.value) text.push(segment.value);
    } else {
      if (segment.kind !== "value" || (segment.language !== undefined && typeof segment.language !== "string")) throw invalid();
      flush();
      const language = segment.language;
      segments.push({ kind: "value", value: segment.value, ...(language === undefined || language === content.language ? {} : { language }) });
    }
  }
  flush();
  const aggregate = segments.map(segment => segment.value).join("");
  if (keywords !== undefined && (!Array.isArray(keywords) || keywords.length !== 1 || keywords[0] !== aggregate)) throw invalid();
  if (content.language === undefined && !segments.some(segment => segment.kind === "value")) return { ...rest, keywords: [aggregate] };
  const keywordContent: KeywordContent = { ...(content.language === undefined ? {} : { language: content.language }), segments };
  return { ...rest, keywords: [aggregate], keywordContent };
}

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
