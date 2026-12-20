import type { PptxImportOptions } from "@pptkit/pptx-parser";

// Versions are cumulative. Inspect and save must select the same Parser contract.
const profiles = [
  ["--metadata-values", "core-strings-v1"],
  ["--metadata-revision", "core-values-v2"],
  ["--metadata-keywords", "core-keywords-v3"],
  ["--metadata-company", "extended-company-v4"],
  ["--metadata-insert", "core-insert-v5"],
  ["--metadata-dates", "core-date-values-v6"],
  ["--metadata-date-insert", "core-date-insert-v7"],
  ["--metadata-create", "core-create-v8"],
  ["--metadata-revision-insert", "core-revision-insert-v9"],
  ["--metadata-keywords-insert", "core-keywords-insert-v10"],
  ["--metadata-company-insert", "extended-company-insert-v11"],
  ["--metadata-extended-create", "extended-create-v12"],
  ["--metadata-remove", "metadata-remove-v13"],
  ["--metadata-date-remove", "metadata-date-remove-v14"],
  ["--metadata-keywords-remove", "metadata-keywords-remove-v15"],
  ["--metadata-revision-remove", "metadata-revision-remove-v16"],
  ["--metadata-default-remove", "metadata-default-remove-v17"],
  ["--metadata-additional", "core-properties-v18"],
  ["--metadata-descriptive", "extended-descriptive-v19"],
  ["--metadata-keyword-values", "keyword-values-v20"],
] as const satisfies readonly (readonly [string, NonNullable<PptxImportOptions["metadataSaveProfile"]>])[];

export const metadataProfiles = profiles.map(([flag, saveProfile], index) => ({
  flag, saveProfile, level: index + 1, version: `pptkit-metadata-edits-v${index + 1}`,
}));

export type MetadataProfile = typeof metadataProfiles[number];
