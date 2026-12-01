/** Capture one layer's numeric budgets before reading input or yielding. */
export function captureInspectionLimits<LimitName extends string>(
  defaults: Readonly<Record<LimitName, number>>,
  overrides: Partial<Record<NoInfer<LimitName>, number>> | undefined,
  layer: "ZIP" | "XML" | "OPC",
  fractionalLimit?: NoInfer<LimitName>,
): Record<LimitName, number> {
  const limits: Record<LimitName, number> = { ...defaults };
  if (overrides === undefined) return limits;
  if (!overrides || typeof overrides !== "object" || Array.isArray(overrides)) {
    throw new TypeError(`Invalid ${layer} limit options`);
  }
  const keys = Reflect.ownKeys(overrides).filter(key => Object.prototype.propertyIsEnumerable.call(overrides, key));
  for (const key of keys) {
    if (!Object.hasOwn(defaults, key)) throw new RangeError(`Unknown ${layer} limit ${String(key)}`);
  }
  for (const key of keys) {
    const name = key as LimitName;
    const value = overrides[name];
    if (typeof value !== "number" || !Number.isFinite(value) || value <= 0 || (name !== fractionalLimit && !Number.isSafeInteger(value))) {
      throw new RangeError(`Invalid ${layer} limit ${String(name)}`);
    }
    limits[name] = value;
  }
  return limits;
}
