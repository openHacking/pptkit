import { isDynamicDateUpdateFormat } from "./date-format.js";

/** Validate a native field descriptor carried by an authored text run. */
export function isNativeRunField(value: unknown): boolean {
  if (!value || typeof value !== "object") return false;
  const field = value as Record<string, unknown>;
  if (typeof field.id !== "string" || !/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(field.id)) return false;
  if (field.kind === "slide-number") return Object.keys(field).every(key => key === "id" || key === "kind");
  return field.kind === "dynamic-date" && isDynamicDateUpdateFormat(field.updateFormat) &&
    Object.keys(field).every(key => key === "id" || key === "kind" || key === "updateFormat");
}
