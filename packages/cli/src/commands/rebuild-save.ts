import { createHash } from "node:crypto";
import { importPptx } from "@pptkit/pptx-parser";
import { writePptxFile } from "@pptkit/pptx-parser/node";
import { CliError, type Command } from "./arguments.js";
import { boundedJson, boundedText, CLI_REPORT_SCHEMA_VERSION } from "./format.js";
import { checkAbort, type readInput } from "./read-file.js";
import type { CliRunResult } from "../index.js";

export async function rebuildSave(
  command: Command,
  { bytes, input }: Awaited<ReturnType<typeof readInput>>,
  destination: string,
  displayPath: string,
  signal?: AbortSignal,
): Promise<CliRunResult> {
  const { json, maxOutputBytes: limit } = command;
  const base = { schemaVersion: CLI_REPORT_SCHEMA_VERSION, command: "save", inputs: [input], nativeVerification: "not-performed", destination: displayPath };
  const session = await importPptx(bytes, {
    ...(signal ? { signal } : {}), zipLimits: { maxInputBytes: command.maxInputBytes },
    projection: "content", sectionProjection: "collection-v2", audioProjection: "wave-pcm-v1", videoProjection: "iso-bmff-v1",
    corePropertyProjection: "additional-v1", extendedPropertyProjection: "descriptive-v1", customDecimalProjection: "exact-v1", fieldTextProfile: "date-time-and-number-v1",
  });
  try {
    const prepared = await session.prepareSave({ mode: "rebuild", ...(signal ? { signal } : {}) });
    const planned = prepared.status === "ready" ? prepared.plan.report : prepared.report;
    const acceptLossIds = planned.losses.map(loss => loss.id);
    let approvalSha256: string | undefined;
    if (prepared.status === "ready" && acceptLossIds.length && (command.dryRun || command.acceptRebuild !== undefined)) {
      // Read the authenticated candidate in memory. Publication still requires the current plan in the file adapter.
      const { bytes } = await session.save(prepared.plan, { acceptLossIds });
      const candidateSha256 = createHash("sha256").update(bytes).digest("hex");
      const reviewedLosses = planned.losses.map(({ id: _id, ...loss }) => loss);
      approvalSha256 = createHash("sha256").update(JSON.stringify(["pptkit-rebuild-approval-v1", input.sha256, candidateSha256, reviewedLosses])).digest("hex");
    }
    checkAbort(signal);
    const approval = approvalSha256 === undefined ? {} : { approvalSha256 };
    const lossLines = planned.losses.map(loss => `Loss: ${JSON.stringify(loss)}`);
    if (command.dryRun) {
      const result = { ...base, status: prepared.status, dryRun: true, ...approval, report: planned };
      const lines = [
        `PPTKit rebuild dry run: ${displayPath}`, `Plan: ${prepared.status}`, `Assurance: ${planned.assurance}`,
        ...lossLines, ...planned.diagnostics.map(diagnostic => `Diagnostic: ${JSON.stringify(diagnostic)}`),
        ...(approvalSha256 === undefined ? [] : [`Approve this candidate with --accept-rebuild ${approvalSha256}`]),
        "No destination was published.",
      ];
      return { exitCode: prepared.status === "ready" ? 0 : 1, output: json ? boundedJson(result, limit) : boundedText(lines, limit) };
    }
    if (prepared.status !== "ready") {
      const diagnostic = planned.diagnostics[0];
      const code = diagnostic?.code ?? "save-blocked";
      throw new CliError(code, diagnostic?.message ?? "Rebuild plan was blocked.", code.endsWith("limit-exceeded") ? 4 : 3, diagnostic?.source);
    }
    if (acceptLossIds.length && command.acceptRebuild === undefined) throw new CliError("rebuild-approval-required", "Review the losses with --dry-run and supply its digest with --accept-rebuild.", 3);
    if (command.acceptRebuild !== approvalSha256) throw new CliError("rebuild-approval-mismatch", "The supplied approval does not match the current candidate and losses.", 3);
    const fallback = { ...base, status: "ok", report: { status: "committed", mode: "rebuild", assurance: "semantic-rebuild", lossCount: acceptLossIds.length, directorySynced: false, detailsTruncated: true } };
    const fallbackLines = [`PPTKit rebuild committed: ${displayPath}`, `Approved losses: ${acceptLossIds.length}`, "Directory sync or report details may be omitted. Inspect the output for details."];
    const fallbackOutput = json ? boundedJson(fallback, limit) : boundedText(fallbackLines, limit);
    const result = await writePptxFile(session, prepared.plan, destination, { mode: "create", acceptLossIds, ...(signal ? { signal } : {}) });
    const report = { ...result.report, status: result.status, directorySynced: result.directorySynced, warnings: result.warnings };
    try {
      return { exitCode: 0, output: json ? boundedJson({ ...base, status: "ok", ...approval, report }, limit) : boundedText([
        `PPTKit rebuild committed: ${displayPath}`, `Assurance: ${report.assurance}`,
        ...lossLines, `Directory synced: ${result.directorySynced}`, ...result.warnings.map(warning => `Warning: ${JSON.stringify(warning)}`),
      ], limit) };
    } catch { return { exitCode: 0, output: fallbackOutput }; }
  } finally { session.dispose(); }
}
