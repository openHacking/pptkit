import { snapshotOptions } from "../opc/read-package.js";
import { structureContext } from "../presentation/structure-context.js";
import type { OpcInspectionOptions } from "../types/opc.js";
import { byteViewInfo } from "../utils/byte-view.js";

export function inventoryContext(bytes: Uint8Array, options: OpcInspectionOptions) {
  if (!(bytes instanceof Uint8Array)) throw new TypeError("PPTX input must be Uint8Array.");
  if (byteViewInfo(bytes).shared) throw new TypeError("SharedArrayBuffer input is not supported.");
  const captured = snapshotOptions(options);
  return structureContext(bytes, { limits: captured.limits, xmlLimits: captured.xmlLimits, zipLimits: captured.zipLimits, ...(captured.signal ? { signal: captured.signal } : {}) });
}
