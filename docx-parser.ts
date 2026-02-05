import JSZip from "jszip";
import { DOMParser } from "@xmldom/xmldom";

export type DocxBlock =
  | { type: "paragraph"; text: string }
  | { type: "math"; latex: string }
  | { type: "image"; src: string; alt?: string }
  | { type: "table-image"; src: string; alt?: string };

export interface DocxParserOptions {
  /** Convert OMML/MathType XML into LaTeX. */
  ommlToLatex?: (ommlXml: string) => Promise<string> | string;
  /** Persist an image (embedded or rendered) and return a URL. */
  saveImage?: (payload: Uint8Array, suggestedName: string) => Promise<string> | string;
  /** Render a table node into an image. */
  renderTableToImage?: (tableXml: string) => Promise<Uint8Array> | Uint8Array;
}

export async function parseDocx(
  buffer: ArrayBuffer,
  options: DocxParserOptions = {}
): Promise<DocxBlock[]> {
  const zip = await JSZip.loadAsync(buffer);
  cacheZip(zip);
  const documentXml = await readXml(zip, "word/document.xml");
  const relsXml = await readXml(zip, "word/_rels/document.xml.rels");
  const relationships = parseRelationships(relsXml);

  const parser = new DOMParser();
  const doc = parser.parseFromString(documentXml, "application/xml");
  const body = doc.getElementsByTagName("w:body")[0];

  if (!body) {
    return [];
  }

  const blocks: DocxBlock[] = [];
  const children = Array.from(body.childNodes).filter((node) => node.nodeType === 1);

  for (const node of children) {
    if (node.nodeName === "w:p") {
      blocks.push(...(await parseParagraph(node, options)));
    }

    if (node.nodeName === "w:tbl") {
      const tableXml = node.toString();
      const tableImage = await renderTableImage(tableXml, options);
      if (tableImage) {
        blocks.push({ type: "table-image", src: tableImage, alt: "Table" });
      }
    }
  }

  return blocks;
}

async function parseParagraph(
  paragraphNode: Node,
  options: DocxParserOptions
): Promise<DocxBlock[]> {
  const blocks: DocxBlock[] = [];
  const runs = Array.from(paragraphNode.childNodes).filter((node) => node.nodeType === 1);

  for (const run of runs) {
    if (run.nodeName === "w:r") {
      const text = extractText(run);
      if (text) {
        blocks.push({ type: "paragraph", text });
      }
      const image = await extractImage(run, options);
      if (image) {
        blocks.push({ type: "image", src: image, alt: "Image" });
      }
    }

    if (run.nodeName === "m:oMath" || run.nodeName === "m:oMathPara") {
      const ommlXml = run.toString();
      const latex = await convertOmmlToLatex(ommlXml, options);
      blocks.push({ type: "math", latex });
    }
  }

  return blocks;
}

function extractText(runNode: Node): string {
  const texts = Array.from(runNode.childNodes)
    .filter((node) => node.nodeType === 1 && node.nodeName === "w:t")
    .map((node) => node.textContent ?? "");
  return texts.join("").trim();
}

async function extractImage(
  runNode: Node,
  options: DocxParserOptions
): Promise<string | null> {
  const drawings = Array.from(runNode.childNodes).filter(
    (node) => node.nodeType === 1 && node.nodeName === "w:drawing"
  );

  for (const drawing of drawings) {
    const blip = findNodeByName(drawing, "a:blip");
    const embed = blip?.attributes?.getNamedItem("r:embed")?.value;
    if (!embed) {
      continue;
    }
    const rels = getCachedRels();
    const target = rels[embed];
    if (!target) {
      continue;
    }

    const imageData = await loadBinary(target);
    if (!imageData) {
      continue;
    }

    if (!options.saveImage) {
      return `data:image/${getImageExtension(target)};base64,${
        Buffer.from(imageData).toString("base64")
      }`;
    }

    return await options.saveImage(imageData, target.split("/").pop() ?? "image");
  }

  return null;
}

async function convertOmmlToLatex(
  ommlXml: string,
  options: DocxParserOptions
): Promise<string> {
  if (options.ommlToLatex) {
    return await options.ommlToLatex(ommlXml);
  }

  return "\\text{[MathType equation]}";
}

async function renderTableImage(
  tableXml: string,
  options: DocxParserOptions
): Promise<string | null> {
  if (!options.renderTableToImage) {
    return null;
  }

  const imageData = await options.renderTableToImage(tableXml);
  if (!imageData) {
    return null;
  }

  if (!options.saveImage) {
    return `data:image/png;base64,${Buffer.from(imageData).toString("base64")}`;
  }

  return await options.saveImage(imageData, "table.png");
}

async function readXml(zip: JSZip, path: string): Promise<string> {
  const file = zip.file(path);
  if (!file) {
    throw new Error(`Missing ${path}`);
  }
  return await file.async("string");
}

function parseRelationships(relsXml: string): Record<string, string> {
  const parser = new DOMParser();
  const doc = parser.parseFromString(relsXml, "application/xml");
  const rels = Array.from(doc.getElementsByTagName("Relationship"));
  const map: Record<string, string> = {};

  for (const rel of rels) {
    const id = rel.getAttribute("Id");
    const target = rel.getAttribute("Target");
    if (id && target) {
      map[id] = `word/${target}`.replace(/\\\\/g, "/");
    }
  }

  cacheRels(map);
  return map;
}

let cachedRels: Record<string, string> | null = null;

function cacheRels(rels: Record<string, string>): void {
  cachedRels = rels;
}

function getCachedRels(): Record<string, string> {
  return cachedRels ?? {};
}

function findNodeByName(node: Node, name: string): Node | null {
  const children = Array.from(node.childNodes).filter((child) => child.nodeType === 1);
  for (const child of children) {
    if (child.nodeName === name) {
      return child;
    }
    const found = findNodeByName(child, name);
    if (found) {
      return found;
    }
  }
  return null;
}

async function loadBinary(path: string): Promise<Uint8Array | null> {
  const zip = getCachedZip();
  if (!zip) {
    return null;
  }
  const file = zip.file(path);
  if (!file) {
    return null;
  }
  return await file.async("uint8array");
}

let cachedZip: JSZip | null = null;

function cacheZip(zip: JSZip): void {
  cachedZip = zip;
}

function getCachedZip(): JSZip | null {
  return cachedZip;
}

function getImageExtension(path: string): string {
  const ext = path.split(".").pop()?.toLowerCase();
  return ext ?? "png";
}

export async function parseDocxWithCache(
  buffer: ArrayBuffer,
  options: DocxParserOptions = {}
): Promise<DocxBlock[]> {
  const zip = await JSZip.loadAsync(buffer);
  cacheZip(zip);
  return parseDocx(buffer, options);
}
