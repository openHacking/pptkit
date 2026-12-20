import { XMLNS } from "../compatibility/configuration.js";
import { attribute, children } from "../presentation/structure-xml.js";
import { PackageInspectionError } from "../types/archive.js";
import type { OpcInspectionOptions } from "../types/opc.js";
import type { XmlElement } from "../xml/read-xml.js";
import { inventoryContext } from "./inventory-context.js";

export type PartTitleVector<T> =
  | { readonly status: "absent" }
  | { readonly status: "unsupported"; readonly reason: "shape" | "size" | "item" | "count"; readonly index?: number }
  | { readonly status: "read"; readonly items: readonly T[] };

type Heading = { readonly label: string; readonly count: number };
export interface PartTitleInventory {
  readonly part?: string;
  readonly headings: PartTitleVector<Heading>;
  readonly titles: PartTitleVector<string>;
  /** Only matched vectors can be partitioned in heading order. */
  readonly pairing: "unavailable" | "count-mismatch" | "matched";
}

function plain(node: XmlElement, vector = false) {
  return node.attributes.every(a => a.namespaceUri === XMLNS ||
    (vector && a.namespaceUri === "" && (a.local === "size" || a.local === "baseType")));
}

function container(node: XmlElement) {
  return node.children.every(n => n.kind === "element" ||
    ((n.kind === "text" || n.kind === "cdata") && /^[\t\r\n ]*$/.test(n.value)));
}

function unsigned(value: string, max: number) {
  if (!/^[\t\r\n ]*\+?[0-9]+[\t\r\n ]*$/.test(value)) return undefined;
  const n = Number(value);
  return n <= max ? n : undefined;
}

/** Read effective extended metadata without assigning titles to slides or granting edit access. */
export async function inspectPptxPartTitles(bytes: Uint8Array, options: OpcInspectionOptions = {}): Promise<PartTitleInventory> {
  const { metadata, extendedMetadataRoot, checkpoint } = await inventoryContext(bytes, options);
  const part = metadata.extended?.part;
  const properties = extendedMetadataRoot ? children(extendedMetadataRoot) : [];
  let characters = 0, entries = 0;
  function read(name: "HeadingPairs"): Promise<PartTitleVector<Heading>>;
  function read(name: "TitlesOfParts"): Promise<PartTitleVector<string>>;
  async function read(name: "HeadingPairs" | "TitlesOfParts"): Promise<PartTitleVector<Heading | string>> {
    const property = properties.find(node => node.local === name);
    if (!property) return { status: "absent" };
    // extendedProperties already checked the single vector and its dialect.
    const vector = children(property)[0]!, base = attribute(vector, "baseType");
    const pairs = name === "HeadingPairs";
    if (!plain(vector, true) || !container(vector) || (pairs ? base !== "variant" : base !== "lpstr" && base !== "lpwstr"))
      return { status: "unsupported", reason: "shape" };
    const nodes = children(vector);
    entries += nodes.length;
    if (entries > 100000) throw new PackageInspectionError("package-limit-exceeded", "Part title vector entry limit exceeded.", part);
    if (unsigned(attribute(vector, "size") ?? "", 4294967295) !== nodes.length || (pairs && nodes.length % 2))
      return { status: "unsupported", reason: "size" };
    const items: (Heading | string)[] = [];
    let label = "";
    for (let index = 0; index < nodes.length; index++) {
      await checkpoint();
      let leaf = nodes[index]!;
      const invalid = { status: "unsupported", reason: "item", index } as const;
      if (leaf.namespaceUri !== vector.namespaceUri || leaf.local !== base || !plain(leaf)) return invalid;
      const count = pairs && index % 2 === 1;
      if (pairs) {
        const values = children(leaf);
        if (values.length !== 1 || !container(leaf)) return invalid;
        leaf = values[0]!;
        if (leaf.namespaceUri !== vector.namespaceUri || !plain(leaf) ||
          (count ? leaf.local !== "i4" : leaf.local !== "lpstr" && leaf.local !== "lpwstr")) return invalid;
      }
      const segments: string[] = [];
      for (const child of leaf.children) {
        await checkpoint();
        if (child.kind !== "text" && child.kind !== "cdata") return invalid;
        characters += child.value.length;
        if (characters > 1000000) throw new PackageInspectionError("package-limit-exceeded", "Part title text limit exceeded.", part);
        segments.push(child.value);
      }
      const value = segments.join("");
      if (!pairs) items.push(value);
      else if (!count) label = value;
      else {
        const n = unsigned(value, 2147483647);
        if (n === undefined) return { status: "unsupported", reason: "count", index };
        items.push(Object.freeze({ label, count: n }));
      }
    }
    return { status: "read", items: Object.freeze(items) };
  }
  const headings = Object.freeze(await read("HeadingPairs"));
  const titles = Object.freeze(await read("TitlesOfParts"));
  const pairing = headings.status !== "read" || titles.status !== "read" ? "unavailable"
    : headings.items.reduce((sum, group) => sum + group.count, 0) === titles.items.length ? "matched" : "count-mismatch";
  return Object.freeze({ ...(part ? { part } : {}), headings, titles, pairing });
}
