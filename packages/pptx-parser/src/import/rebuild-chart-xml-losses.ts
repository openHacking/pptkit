import type { SourceXmlOmissionPolicy } from "../comparison/compare-packages.js";
import { MCE } from "../compatibility/configuration.js";
import { OFFICE_RELATIONSHIP_NAMESPACES } from "../presentation/inspect.js";
import { attribute, children } from "../presentation/structure-xml.js";
import type { SaveLoss } from "../types/import.js";
import type { PptxInspection } from "../types/structure.js";
import type { XmlElement } from "../xml/read-xml.js";

const chartContentType = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
const seriesFamilies = new Set(["areaChart", "barChart", "bubbleChart", "lineChart", "scatterChart"]);
const fitNames = {
  exp: "exponential", linear: "linear", log: "logarithmic",
  movingAvg: "moving-average", poly: "polynomial", power: "power",
};
const fieldOrder = ["name", "trendlineType", "order", "period", "forward", "backward", "intercept", "dispRSqr", "dispEq"];
type Fit = keyof typeof fitNames;
type Work = (units: number) => Promise<void>;

const hasCompatibilityRule = (node: XmlElement) => node.attributes.some(attr => attr.namespaceUri === MCE);
const unsigned = (value: string, min: number, max: number) => /^\d{1,10}$/.test(value) && Number(value) >= min && Number(value) <= max;

/** Admit local trendlines only in classic chart parts linked from source slides. */
export function chartXmlOmissions(inspection: PptxInspection, record: (loss: Omit<SaveLoss, "id">) => void): SourceXmlOmissionPolicy {
  const slideParts = new Set(inspection.slides.map(slide => slide.part));
  const relationshipType = `${OFFICE_RELATIONSHIP_NAMESPACES[inspection.dialect]}/chart`;
  const chartTargets = new Set(inspection.package.relationships
    .filter(rel => rel.type === relationshipType && rel.targetMode === "Internal" && rel.fragment === undefined && slideParts.has(rel.source))
    .map(rel => rel.targetPart));
  const chartParts = new Set(inspection.package.parts
    .filter(part => part.contentType === chartContentType && chartTargets.has(part.name))
    .map(part => part.name));
  const c = inspection.dialect === "strict" ? "http://purl.oclc.org/ooxml/drawingml/chart" : "http://schemas.openxmlformats.org/drawingml/2006/chart";

  return async (part, document, work) => {
    if (!chartParts.has(part)) return undefined;
    const root = document.children.find((node): node is XmlElement => node.kind === "element");
    if (!root || root.namespaceUri !== c || root.local !== "chartSpace" || hasCompatibilityRule(root)) return undefined;
    const sole = async (owner: XmlElement, local: string) => {
      await work(owner.children.length + owner.attributes.length);
      const matches = children(owner).filter(node => node.namespaceUri === c && node.local === local);
      return matches.length === 1 && !hasCompatibilityRule(matches[0]!) ? matches[0] : undefined;
    };
    const chart = await sole(root, "chart");
    const plot = chart && await sole(chart, "plotArea");
    if (!chart || !plot) return undefined;

    const elements = new Map<XmlElement, number>();
    const losses: Omit<SaveLoss, "id">[] = [];
    const families = new Map<string, number>();
    const plotPath = `/${root.name}[1]/${chart.name}[1]/${plot.name}[1]`;
    await work(plot.children.length + plot.attributes.length);
    for (const family of children(plot)) {
      if (family.namespaceUri !== c || !seriesFamilies.has(family.local)) continue;
      const familyIndex = (families.get(family.local) ?? 0) + 1;
      families.set(family.local, familyIndex);
      if (hasCompatibilityRule(family)) continue;
      await work(family.children.length + family.attributes.length);
      let seriesIndex = 0;
      for (const series of children(family)) {
        if (series.namespaceUri !== c || series.local !== "ser") continue;
        seriesIndex++;
        if (hasCompatibilityRule(series)) continue;
        const idx = await sole(series, "idx");
        const sourceObjectId = idx && attribute(idx, "val");
        if (!sourceObjectId || !unsigned(sourceObjectId, 0, 4294967295)) continue;
        let trendlineIndex = 0;
        for (const trendline of children(series)) {
          if (trendline.namespaceUri !== c || trendline.local !== "trendline") continue;
          trendlineIndex++;
          const proven = await localTrendline(trendline, c, work);
          if (!proven) continue;
          const path = `${plotPath}/${family.name}[${familyIndex}]/${series.name}[${seriesIndex}]/${trendline.name}[${trendlineIndex}]`;
          await work(path.length);
          elements.set(trendline, proven.elementCount);
          losses.push({
            feature: "rebuild.chart-series.trendline",
            source: { part, path, sourceObjectId },
            reason: `The chart series' explicit ${fitNames[proven.fit]} trendline is omitted.`,
            impact: "The rebuilt chart loses the trendline and any equation or R-squared display attached to it.",
          });
        }
      }
    }
    return losses.length ? { omit: { elements, attributes: new Set() }, accept: () => { for (const loss of losses) record(loss); } } : undefined;
  };
}

async function localTrendline(node: XmlElement, c: string, work: Work): Promise<{ fit: Fit; elementCount: number } | undefined> {
  if (node.attributes.length) return undefined;
  let previous = -1, elementCount = 1, fit: Fit | undefined;
  for (const child of node.children) {
    await work(1 + ("value" in child ? child.value.length : 0));
    if (child.kind === "text" && /^[\t\r\n ]*$/.test(child.value)) continue;
    if (child.kind !== "element" || child.namespaceUri !== c) return undefined;
    const position = fieldOrder.indexOf(child.local);
    if (position <= previous) return undefined;
    previous = position;
    elementCount++;
    if (child.local === "name") {
      if (child.attributes.length) return undefined;
      for (const text of child.children) {
        if (text.kind !== "text" && text.kind !== "cdata") return undefined;
        await work(1 + text.value.length);
      }
      continue;
    }
    const value = attribute(child, "val");
    if (value === undefined || child.attributes.length !== 1 || child.children.length) return undefined;
    await work(value.length + 1);
    switch (child.local) {
      case "trendlineType":
        if (!Object.hasOwn(fitNames, value)) return undefined;
        fit = value as Fit;
        break;
      case "order":
        if (fit !== "poly" || !unsigned(value, 2, 6)) return undefined;
        break;
      case "period":
        if (fit !== "movingAvg" || !unsigned(value, 2, 4294967295)) return undefined;
        break;
      case "forward": case "backward": case "intercept":
        if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(value) ||
          !Number.isFinite(Number(value)) || child.local !== "intercept" && Number(value) < 0) return undefined;
        break;
      case "dispRSqr": case "dispEq":
        if (!["0", "1", "false", "true"].includes(value)) return undefined;
    }
  }
  return fit && { fit, elementCount };
}
