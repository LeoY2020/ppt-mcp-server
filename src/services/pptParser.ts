/**
 * PPTX Parser Service
 * Parses PowerPoint (PPTX) files to extract text, styles, tables, notes and structure.
 *
 * PPTX is a ZIP archive containing XML files:
 * - ppt/presentation.xml - Presentation metadata and slide order
 * - ppt/_rels/presentation.xml.rels - Relationship mapping (slide order -> slide files)
 * - ppt/slides/slideN.xml - Individual slides
 * - ppt/notesSlides/notesSlideN.xml - Speaker notes
 * - docProps/core.xml - Document properties
 */

import fs from 'fs';
import path from 'path';
import unzipper from 'unzipper';
import { parseString } from 'xml2js';

export interface TextRun {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  fontSize?: number;
  fontName?: string;
  color?: string;
}

export interface Paragraph {
  text: string;
  runs: TextRun[];
  alignment?: 'left' | 'center' | 'right' | 'justify';
  bullet?: boolean;
  level?: number;
}

export interface Shape {
  id: string;
  name?: string;
  type: 'text' | 'image' | 'chart' | 'table' | 'unknown';
  position: {
    x: number;
    y: number;
    width: number;
    height: number;
  };
  paragraphs?: Paragraph[];
  imageRef?: string;
  table?: string[][];
}

export interface Slide {
  index: number;
  id: string;
  shapes: Shape[];
  layout?: string;
  notes?: string;
}

export interface PresentationInfo {
  title?: string;
  author?: string;
  subject?: string;
  creator?: string;
  created?: Date;
  modified?: Date;
  slideCount: number;
}

export interface PPTXContent {
  info: PresentationInfo;
  slides: Slide[];
}

interface ZipEntry {
  path: string;
  type: 'File' | 'Directory';
  buffer(): Promise<Buffer>;
}

interface Relationship {
  target: string;
  type: string;
}

// Small cache so repeated tool calls on the same file avoid re-parsing the archive
const CACHE_LIMIT = 8;
const parseCache = new Map<string, PPTXContent>();

function asArray<T>(value: T | T[] | undefined | null): T[] {
  if (value === undefined || value === null) return [];
  return Array.isArray(value) ? value : [value];
}

// Parse XML to JS object
function parseXml(xml: string): Promise<any> {
  return new Promise((resolve, reject) => {
    parseString(xml, { explicitArray: false, mergeAttrs: false }, (err, result) => {
      if (err) reject(err);
      else resolve(result);
    });
  });
}

// Convert EMUs (English Metric Units) to points (1 inch = 914400 EMUs, 1 inch = 72 points)
function emuToPoints(emu: unknown): number {
  const value = typeof emu === 'number' ? emu : parseInt(String(emu ?? ''), 10);
  if (!Number.isFinite(value)) return 0;
  return Math.round((value / 914400) * 72);
}

function extractPosition(xfrm: any): Shape['position'] {
  const off = xfrm?.['a:off']?.$;
  const ext = xfrm?.['a:ext']?.$;
  return {
    x: emuToPoints(off?.x),
    y: emuToPoints(off?.y),
    width: emuToPoints(ext?.cx),
    height: emuToPoints(ext?.cy)
  };
}

function extractRunStyle(rPr: any): Omit<TextRun, 'text'> {
  const attrs = rPr?.$ ?? {};
  const fontName =
    rPr?.['a:latin']?.$?.typeface ??
    rPr?.['a:ea']?.$?.typeface ??
    rPr?.['a:cs']?.$?.typeface;
  const color =
    rPr?.['a:solidFill']?.['a:srgbClr']?.$?.val ??
    rPr?.['a:solidFill']?.['a:schemeClr']?.$?.val;
  const fontSize = attrs.sz ? parseInt(attrs.sz, 10) / 100 : undefined;

  return {
    bold: attrs.b === '1' || attrs.b === 'true',
    italic: attrs.i === '1' || attrs.i === 'true',
    underline: attrs.u === 'sng' || attrs.u === '1',
    fontSize: Number.isFinite(fontSize) ? fontSize : undefined,
    fontName,
    color
  };
}

// Extract paragraphs from a text body
function extractParagraphs(textBody: any): Paragraph[] {
  if (!textBody) return [];

  const paragraphs: Paragraph[] = [];

  for (const para of asArray(textBody['a:p'])) {
    if (!para) continue;

    const runs: TextRun[] = [];
    let fullText = '';

    // a:r holds normal runs, a:fld holds fields such as slide numbers / dates
    for (const run of [...asArray(para['a:r']), ...asArray(para['a:fld'])]) {
      if (!run) continue;

      const text = typeof run['a:t'] === 'string' ? run['a:t'] : run['a:t']?._ ?? '';
      if (!text) continue;

      fullText += text;
      runs.push({ text, ...extractRunStyle(run['a:rPr']) });
    }

    const pPr = para['a:pPr'];
    const paraProps = pPr?.$ ?? {};
    const alignment = paraProps.algn as 'l' | 'ctr' | 'r' | 'just' | undefined;
    const hasBullet = !!(pPr?.['a:buFont'] || pPr?.['a:buChar'] || pPr?.['a:buAutoNum']) && !pPr?.['a:buNone'];
    const level = paraProps.lvl ? parseInt(paraProps.lvl, 10) : undefined;

    paragraphs.push({
      text: fullText,
      runs,
      alignment:
        alignment === 'l' ? 'left' :
        alignment === 'ctr' ? 'center' :
        alignment === 'r' ? 'right' :
        alignment === 'just' ? 'justify' : undefined,
      bullet: hasBullet,
      level: Number.isFinite(level) ? level : undefined
    });
  }

  return paragraphs;
}

// Extract table cells from a DrawingML table (a:tbl)
function extractTable(tbl: any): string[][] {
  return asArray(tbl?.['a:tr']).map(row =>
    asArray(row?.['a:tc']).map(cell => {
      if (!cell) return '';
      const txBody = cell['a:txBody'];
      if (!txBody) return '';
      return extractParagraphs(txBody)
        .map(p => p.text)
        .filter(text => text.trim().length > 0)
        .join('\n');
    })
  );
}

function getShapeIdentity(nvProps: any, index: number): { id: string; name?: string } {
  const cNvPr = nvProps?.['p:cNvPr']?.$ ?? {};
  return {
    id: cNvPr.id || String(index),
    name: cNvPr.name
  };
}

function extractTextShape(sp: any, index: number): Shape | null {
  const spPr = sp['p:spPr'] ?? {};
  const { id, name } = getShapeIdentity(sp['p:nvSpPr'], index);
  const txBody = sp['p:txBody'] ?? spPr['a:txBody'];

  if (!txBody) return null;

  return {
    id,
    name,
    type: 'text',
    position: extractPosition(spPr['a:xfrm']),
    paragraphs: extractParagraphs(txBody)
  };
}

function extractPictureShape(pic: any, index: number): Shape {
  const spPr = pic['p:spPr'] ?? {};
  const { id, name } = getShapeIdentity(pic['p:nvPicPr'], index);
  const blip = pic['p:blipFill']?.['a:blip'];

  return {
    id,
    name,
    type: 'image',
    position: extractPosition(spPr['a:xfrm']),
    imageRef: blip?.$?.['r:embed'] ?? blip?.$?.embed
  };
}

function extractGraphicFrame(shape: any, index: number): Shape {
  const { id, name } = getShapeIdentity(shape['p:nvGraphicFramePr'], index);
  const position = extractPosition(shape['p:xfrm']);
  const graphicData = shape['a:graphic']?.['a:graphicData'];
  const tbl = graphicData?.['a:tbl'];

  if (tbl) {
    return { id, name, type: 'table', position, table: extractTable(tbl) };
  }

  const isChart = !!graphicData && Object.keys(graphicData).some(key => key.endsWith(':chart') || key.endsWith(':chartEx'));

  return {
    id,
    name,
    type: isChart ? 'chart' : 'unknown',
    position
  };
}

// Recursively collect shapes, flattening group shapes (p:grpSp)
function collectShapes(container: any, out: Shape[]): void {
  if (!container) return;

  for (const sp of asArray(container['p:sp'])) {
    try {
      const shape = extractTextShape(sp, out.length);
      if (shape) out.push(shape);
    } catch {
      // Skip malformed shapes
    }
  }

  for (const pic of asArray(container['p:pic'])) {
    try {
      out.push(extractPictureShape(pic, out.length));
    } catch {
      // Skip malformed pictures
    }
  }

  for (const frame of asArray(container['p:graphicFrame'])) {
    try {
      out.push(extractGraphicFrame(frame, out.length));
    } catch {
      // Skip malformed graphic frames
    }
  }

  for (const group of asArray(container['p:grpSp'])) {
    try {
      collectShapes(group, out);
    } catch {
      // Skip malformed groups
    }
  }
}

// Parse a single slide XML document
async function parseSlide(slideXml: string, slideIndex: number, layout?: string): Promise<Slide> {
  const parsed = await parseXml(slideXml);
  const slideData = parsed['p:sld'];
  if (!slideData) {
    throw new Error('Invalid slide XML');
  }

  const spTree = slideData['p:cSld']?.['p:spTree'];
  const shapes: Shape[] = [];
  collectShapes(spTree, shapes);

  return {
    index: slideIndex,
    id: `slide${slideIndex}`,
    shapes,
    layout
  };
}

// Parse relationships file (.rels) into a map keyed by relationship id
async function parseRelationships(relsXml: string, relsPath: string): Promise<Map<string, Relationship>> {
  const parsed = await parseXml(relsXml);
  const rels = new Map<string, Relationship>();
  const ownerDir = path.posix.dirname(path.posix.dirname(relsPath));

  for (const rel of asArray(parsed?.Relationships?.Relationship)) {
    const attrs = rel?.$;
    if (!attrs?.Id || !attrs?.Target) continue;

    const target = attrs.TargetMode === 'External'
      ? attrs.Target
      : attrs.Target.startsWith('/')
        ? attrs.Target.slice(1)
        : path.posix.normalize(path.posix.join(ownerDir, attrs.Target));

    rels.set(attrs.Id, { target, type: attrs.Type ?? '' });
  }

  return rels;
}

// Parse presentation.xml to get slide order
async function parsePresentationInfo(
  xml: string,
  rels: Map<string, Relationship>
): Promise<{ slideCount: number; slidePaths: string[] }> {
  const parsed = await parseXml(xml);
  const presData = parsed['p:presentation'];
  const slidePaths: string[] = [];

  for (const sldId of asArray(presData?.['p:sldIdLst']?.['p:sldId'])) {
    const relId = sldId?.$?.['r:id'];
    if (typeof relId !== 'string') continue;
    const rel = rels.get(relId);
    if (rel?.target) slidePaths.push(rel.target);
  }

  return { slideCount: slidePaths.length, slidePaths };
}

function readText(value: any): string | undefined {
  if (typeof value === 'string') return value;
  if (value && typeof value === 'object' && typeof value._ === 'string') return value._;
  return undefined;
}

function readDate(value: any): Date | undefined {
  const raw = readText(value);
  if (!raw) return undefined;
  const date = new Date(raw);
  return Number.isNaN(date.getTime()) ? undefined : date;
}

// Parse core.xml for document properties
async function parseCoreProperties(xml: string): Promise<Partial<PresentationInfo>> {
  const parsed = await parseXml(xml);
  const props = parsed['cp:coreProperties'] ?? parsed;

  return {
    title: readText(props['dc:title']),
    author: readText(props['dc:creator']) ?? readText(props['cp:lastModifiedBy']),
    subject: readText(props['dc:subject']),
    creator: readText(props['dc:creator']),
    created: readDate(props['dcterms:created']),
    modified: readDate(props['dcterms:modified'])
  };
}

// Extract speaker notes from a notesSlide XML document
async function parseNotes(notesXml: string): Promise<string | undefined> {
  const parsed = await parseXml(notesXml);
  const spTree = parsed['p:notes']?.['p:cSld']?.['p:spTree'];
  if (!spTree) return undefined;

  const lines: string[] = [];
  for (const sp of asArray(spTree['p:sp'])) {
    const phType = sp?.['p:nvSpPr']?.['p:nvPr']?.['p:ph']?.$?.type;
    if (phType === 'sldImg' || phType === 'sldNum') continue;

    const txBody = sp?.['p:txBody'];
    if (!txBody) continue;
    for (const para of extractParagraphs(txBody)) {
      const text = para.text.trim();
      if (text) lines.push(text);
    }
  }

  return lines.length > 0 ? lines.join('\n') : undefined;
}

async function getLayoutName(
  layoutPath: string,
  files: Map<string, ZipEntry>,
  layoutNameCache: Map<string, string | undefined>
): Promise<string | undefined> {
  if (layoutNameCache.has(layoutPath)) return layoutNameCache.get(layoutPath);

  let name: string | undefined;
  const entry = files.get(layoutPath);
  if (entry) {
    try {
      const parsed = await parseXml((await entry.buffer()).toString('utf8'));
      name = parsed['p:sldLayout']?.['p:cSld']?.$?.name;
    } catch {
      name = undefined;
    }
  }

  layoutNameCache.set(layoutPath, name);
  return name;
}

async function parseArchive(filePath: string): Promise<PPTXContent> {
  const directory = await unzipper.Open.file(filePath);
  const files = new Map<string, ZipEntry>();
  for (const entry of directory.files) {
    files.set(entry.path.replace(/\\/g, '/'), entry as ZipEntry);
  }

  const readEntry = async (entryPath: string): Promise<string | undefined> => {
    const entry = files.get(entryPath);
    if (!entry) return undefined;
    return (await entry.buffer()).toString('utf8');
  };

  let presentationInfo: PresentationInfo = { slideCount: 0 };
  let coreProps: Partial<PresentationInfo> = {};
  let orderedSlidePaths: string[] = [];

  // Presentation metadata, slide order and relationships
  const [presXml, presRelsXml] = await Promise.all([
    readEntry('ppt/presentation.xml'),
    readEntry('ppt/_rels/presentation.xml.rels')
  ]);

  if (presXml) {
    try {
      const rels = presRelsXml
        ? await parseRelationships(presRelsXml, 'ppt/_rels/presentation.xml.rels')
        : new Map<string, Relationship>();
      const parsedPres = await parsePresentationInfo(presXml, rels);
      presentationInfo = { slideCount: parsedPres.slideCount };
      orderedSlidePaths = parsedPres.slidePaths.filter(p => files.has(p));
    } catch {
      presentationInfo = { slideCount: 0 };
    }
  }

  // Fall back to numeric ordering for any slide files not listed in presentation.xml
  const slideFilePaths = [...files.keys()]
    .filter(p => /^ppt\/slides\/slide\d+\.xml$/.test(p))
    .sort((a, b) => {
      const numA = parseInt(a.match(/slide(\d+)\.xml$/)?.[1] ?? '0', 10);
      const numB = parseInt(b.match(/slide(\d+)\.xml$/)?.[1] ?? '0', 10);
      return numA - numB;
    });

  for (const slidePath of slideFilePaths) {
    if (!orderedSlidePaths.includes(slidePath)) orderedSlidePaths.push(slidePath);
  }

  const coreXml = await readEntry('docProps/core.xml');
  if (coreXml) {
    try {
      coreProps = await parseCoreProperties(coreXml);
    } catch {
      coreProps = {};
    }
  }

  const layoutNameCache = new Map<string, string | undefined>();

  const slides = await Promise.all(
    orderedSlidePaths.map(async (slidePath, i) => {
      const slideIndex = i + 1;
      try {
        const slideXml = await readEntry(slidePath);
        if (!slideXml) throw new Error('Missing slide XML');

        let layout: string | undefined;
        let notes: string | undefined;

        const relsPath = path.posix.join(
          path.posix.dirname(slidePath),
          '_rels',
          `${path.posix.basename(slidePath)}.rels`
        );
        const relsXml = await readEntry(relsPath);
        if (relsXml) {
          const rels = await parseRelationships(relsXml, relsPath);

          for (const rel of rels.values()) {
            if (rel.type.endsWith('/notesSlide') && files.has(rel.target)) {
              try {
                const notesXml = await readEntry(rel.target);
                if (notesXml) notes = await parseNotes(notesXml);
              } catch {
                notes = undefined;
              }
            } else if (rel.type.endsWith('/slideLayout') && files.has(rel.target)) {
              layout = await getLayoutName(rel.target, files, layoutNameCache);
            }
          }
        }

        const slide = await parseSlide(slideXml, slideIndex, layout);
        slide.notes = notes;
        return slide;
      } catch {
        // Keep slide numbering stable even if one slide fails to parse
        return { index: slideIndex, id: `slide${slideIndex}`, shapes: [] };
      }
    })
  );

  return {
    info: {
      ...presentationInfo,
      ...coreProps,
      slideCount: slides.length
    },
    slides
  };
}

/**
 * Parse a PPTX file and return its content
 */
export async function parsePPTX(filePath: string): Promise<PPTXContent> {
  const resolvedPath = path.resolve(filePath);

  let stat: fs.Stats;
  try {
    stat = await fs.promises.stat(resolvedPath);
  } catch (error: any) {
    if (error?.code === 'ENOENT') {
      throw new Error(`File not found: ${filePath}`);
    }
    throw new Error(`Failed to parse PPTX: ${error?.message ?? error}`);
  }

  if (!stat.isFile()) {
    throw new Error(`File not found: ${filePath} is not a file`);
  }

  const cacheKey = `${resolvedPath}|${stat.mtimeMs}|${stat.ctimeMs}|${stat.size}`;
  const cached = parseCache.get(cacheKey);
  if (cached) {
    // Refresh LRU position
    parseCache.delete(cacheKey);
    parseCache.set(cacheKey, cached);
    return cached;
  }

  let content: PPTXContent;
  try {
    content = await parseArchive(resolvedPath);
  } catch (error: any) {
    throw new Error(`Failed to parse PPTX: ${error?.message ?? error}`);
  }

  parseCache.set(cacheKey, content);
  if (parseCache.size > CACHE_LIMIT) {
    const oldestKey = parseCache.keys().next().value;
    if (oldestKey !== undefined) parseCache.delete(oldestKey);
  }

  return content;
}

/**
 * Build a short plain-text preview of a slide (text paragraphs + table cells)
 */
export function getSlideTextPreview(slide: Slide, maxLength = 100): string {
  const parts: string[] = [];

  for (const shape of slide.shapes) {
    if (shape.type === 'text' && shape.paragraphs) {
      for (const para of shape.paragraphs) {
        const text = para.text.replace(/\s+/g, ' ').trim();
        if (text) parts.push(text);
      }
    } else if (shape.type === 'table' && shape.table) {
      for (const row of shape.table) {
        for (const cell of row) {
          const text = cell.replace(/\s+/g, ' ').trim();
          if (text) parts.push(text);
        }
      }
    }
  }

  const preview = parts.join(' ');
  return preview.length > maxLength ? `${preview.substring(0, maxLength)}...` : preview;
}

/**
 * Get a summary of the presentation
 */
export function getPresentationSummary(content: PPTXContent): string {
  const lines: string[] = [];

  lines.push(`# Presentation Summary`);
  lines.push('');

  if (content.info.title) lines.push(`**Title:** ${content.info.title}`);
  if (content.info.author) lines.push(`**Author:** ${content.info.author}`);
  if (content.info.subject) lines.push(`**Subject:** ${content.info.subject}`);
  if (content.info.created) lines.push(`**Created:** ${content.info.created.toISOString()}`);
  if (content.info.modified) lines.push(`**Modified:** ${content.info.modified.toISOString()}`);
  lines.push(`**Total Slides:** ${content.slides.length}`);

  if (content.slides.length > 0) {
    lines.push('');
    lines.push('## Slide Overview');
    for (const slide of content.slides) {
      const preview = getSlideTextPreview(slide, 100);
      lines.push(`- **Slide ${slide.index}:** ${preview}`);
    }
  }

  return lines.join('\n');
}
