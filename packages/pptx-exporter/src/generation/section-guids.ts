import type { PresentationSection } from "@pptkit/core";
import type { GeneratePptxOptions } from "../types/export.js";

const guidPattern = /^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/u;

/** Stable native identity for a Core section without a source override. */
export function deriveSectionGuid(sectionId: string): string {
  if (typeof sectionId !== "string" || !sectionId || sectionId.length > 1024) throw new TypeError("Invalid section ID.");
  let first = 0xcbf29ce484222325n;
  let second = 0x84222325cbf29ce4n;
  const mask = 0xffffffffffffffffn;
  for (const byte of new TextEncoder().encode(sectionId)) {
    first = ((first ^ BigInt(byte)) * 0x100000001b3n) & mask;
    second = ((second ^ BigInt(byte)) * 0x100000001b3n) & mask;
  }
  const digits = (first.toString(16).padStart(16, "0") + second.toString(16).padStart(16, "0")).toUpperCase().split("");
  digits[12] = "8";
  digits[16] = ((parseInt(digits[16]!, 16) & 3) | 8).toString(16).toUpperCase();
  const value = digits.join("");
  return `{${value.slice(0, 8)}-${value.slice(8, 12)}-${value.slice(12, 16)}-${value.slice(16, 20)}-${value.slice(20)}}`;
}

/** Capture caller-owned overrides and check the complete native identity set before asset I/O. */
export function planSectionGuids(sections: readonly PresentationSection[] = [], overrides?: GeneratePptxOptions["sectionGuidOverrides"]): ReadonlyMap<string, string> {
  const captured = new Map<string, string>();
  if (overrides !== undefined) {
    if (!Array.isArray(overrides)) throw new TypeError("Section GUID overrides must be a bounded array.");
    const length = overrides.length;
    if (!Number.isSafeInteger(length) || length < 0 || length > sections.length) throw new TypeError("Section GUID overrides must be a bounded array.");
    const sectionIds = new Set(sections.map(section => section.id));
    for (let index = 0; index < length; index++) {
      const entry = overrides[index];
      if (!Object.hasOwn(overrides, index) || !entry || typeof entry !== "object" || Array.isArray(entry)) throw new TypeError("Invalid section GUID override.");
      const { sectionId, guid } = entry;
      if (typeof sectionId !== "string" || !sectionIds.has(sectionId) || captured.has(sectionId) || typeof guid !== "string" || !guidPattern.test(guid)) {
        throw new TypeError("A section GUID override must identify one authored section and provide one canonical GUID.");
      }
      captured.set(sectionId, guid);
    }
  }
  const guids = new Map<string, string>(), used = new Set<string>();
  for (const { id } of sections) {
    const guid = captured.get(id) ?? deriveSectionGuid(id);
    if (used.has(guid)) throw new Error("Native section GUID collision");
    used.add(guid);
    guids.set(id, guid);
  }
  return guids;
}
