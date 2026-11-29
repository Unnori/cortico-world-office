import type { Document, Element } from '@xmldom/xmldom';
import { all, appPages, attribute, child, children, mediaParts, type Package } from './ooxml.ts';
import { compactText, formatPipeRow, type Images, type Unit } from './reading.ts';

const wrappers = new Set(['sdt', 'sdtContent', 'customXml', 'ins', 'moveTo']);

export function* visibleChildren(parent: Element): Iterable<Element> {
  for (const item of children(parent)) {
    if (item.localName && wrappers.has(item.localName)) yield* visibleChildren(item);
    else yield item;
  }
}

export function wordRows(table: Element): Element[] {
  return [...visibleChildren(table)].filter((item) => item.localName === 'tr');
}

export function wordCells(row: Element): Element[] {
  return [...visibleChildren(row)].filter((item) => item.localName === 'tc');
}

export function wordText(parent: Element, image?: (node: Element) => string): string {
  const pieces: string[] = [];
  function visit(node: Element): void {
    switch (node.localName) {
      case 't': pieces.push(node.textContent ?? ''); return;
      case 'tab': pieces.push('\t'); return;
      case 'br':
      case 'cr': pieces.push('\n'); return;
      case 'del':
      case 'moveFrom': return;
      case 'tbl': if (parent.localName === 'tc') return; break;
      case 'blip':
      case 'imagedata': {
        const link = image?.(node);
        if (link) pieces.push(' ', link, ' ');
        return;
      }
      case 'AlternateContent': {
        const branch = child(node, 'Choice') ?? child(node, 'Fallback');
        if (branch) visit(branch);
        return;
      }
      case 'p': if (node !== parent && pieces.length) pieces.push('\n'); break;
    }
    for (const item of children(node)) visit(item);
  }
  visit(parent);
  return compactText(pieces.join(''));
}

export class WordDocument {
  readonly part: string;
  readonly doc: Document;
  readonly body: Element;
  readonly tables: Element[];
  private readonly styles: Map<string, Element>;

  constructor(readonly pkg: Package) {
    this.part = pkg.officePart();
    this.doc = pkg.xml(this.part);
    const body = child(this.doc.documentElement, 'body');
    if (!body) throw new Error('该文件不是 Word OpenXML 文档');
    this.body = body;
    this.tables = all(body, 'tbl').filter((item) => item.namespaceURI === body.namespaceURI);
    const stylePart = pkg.relations(this.part).find((rel) => rel.type === 'styles');
    const styles = stylePart && pkg.optionalXml(stylePart.part);
    this.styles = new Map(children(styles?.documentElement, 'style').map((style) => [attribute(style, 'styleId'), style]));
  }

  heading(paragraph: Element): number {
    function level(properties: Element | undefined): number | undefined {
      const raw = attribute(child(properties, 'outlineLvl'), 'val');
      return /^[0-9]$/.test(raw) ? (raw === '9' ? 0 : Number(raw) + 1) : undefined;
    }
    const properties = child(paragraph, 'pPr');
    const direct = level(properties);
    if (direct !== undefined) return direct;
    const visited = new Set<string>();
    let id = attribute(child(properties, 'pStyle'), 'val');
    while (id && !visited.has(id)) {
      visited.add(id);
      const style = this.styles.get(id);
      const styleLevel = level(child(style, 'pPr'));
      if (styleLevel !== undefined) return styleLevel;
      const match = /^(?:Heading|标题)[ -]?([1-9])$/i.exec(id)
        ?? /^(?:Heading|标题)[ -]?([1-9])$/i.exec(attribute(child(style, 'name'), 'val'));
      if (match) return Number(match[1]);
      id = attribute(child(style, 'basedOn'), 'val');
    }
    return 0;
  }

  inspect() {
    return {
      pages: appPages(this.pkg),
      headings: all(this.body, 'p').flatMap((paragraph) => {
        const level = this.heading(paragraph);
        const text = level ? preview(wordText(paragraph), 120) : '';
        return level && text ? [{ level, text }] : [];
      }),
      tables: this.tables.map((table, tableIndex) => {
        const rows = wordRows(table);
        const columns = rows.reduce((max, row) => Math.max(max, wordCells(row).length), 0);
        return {
          tableIndex, rows: rows.length, columns,
          headers: rows.slice(0, 2).map((row) => {
            const cells = wordCells(row).map((cell) => preview(wordText(cell), 40));
            return cells.filter((val, idx) => val && val !== cells[idx - 1]);
          }),
        };
      }),
      images: mediaParts(this.pkg, this.part).length,
    };
  }

  *units(offset: number, limit: number, images?: Images): Iterable<Unit> {
    const tableIds = new Map(this.tables.map((table, index) => [table, index]));
    const makeImage = (part: string) => {
      const relations = new Map(this.pkg.relations(part).filter((rel) => rel.type === 'image').map((rel) => [rel.id, rel.part]));
      return (node: Element) => {
        const name = relations.get(attribute(node, 'embed') || attribute(node, 'id'));
        if (!name) return '';
        return images?.part(this.pkg, name) ?? '';
      };
    };
    const mainImage = makeImage(this.part);
    const formatParagraph = (node: Element, image: ReturnType<typeof makeImage>): Unit | null => {
      const text = wordText(node, image);
      if (!text) return null;
      const level = this.heading(node);
      if (!level) return { text };
      return { text: `${'#'.repeat(Math.min(6, level))} ${level > 6 ? `[H${level}] ` : ''}${text}` };
    };
    function* blocks(parent: Element, paragraphs = true): Iterable<Unit> {
      for (const node of visibleChildren(parent)) {
        if (paragraphs && node.localName === 'p') {
          const item = formatParagraph(node, mainImage);
          if (item) yield item;
        }
        if (node.localName !== 'tbl') continue;
        const tableIndex = tableIds.get(node)!;
        const rows = wordRows(node);
        for (const [row, rowNode] of rows.entries()) {
          const cells = wordCells(rowNode).map((cell) => wordText(cell, mainImage));
          // 裁掉行尾全空单元格，同时保留空行标记（如 R3|）以便 tableEdits 准确对应行号。
          while (cells.length > 0 && !cells.at(-1)) cells.pop();
          yield {
            group: `table-${tableIndex}`,
            prefix: `[Table ${tableIndex}]\n`,
            text: cells.length ? formatPipeRow([`R${row}`, ...cells]) : `R${row}|`,
          };
        }
        for (const row of rows) {
          for (const cell of wordCells(row)) yield* blocks(cell, false);
        }
      }
    }
    let index = 0;
    for (const unit of blocks(this.body)) {
      if (index >= offset + limit) return;
      if (index++ >= offset) yield unit;
    }
    for (const { part, type } of this.pkg.relations(this.part)) {
      if (!['header', 'footer', 'footnotes', 'endnotes'].includes(type) || !this.pkg.has(part)) continue;
      const doc = this.pkg.xml(part);
      const renderImage = makeImage(part);
      for (const node of all(doc, 'p')) {
        const item = formatParagraph(node, renderImage);
        if (!item) continue;
        if (index >= offset + limit) return;
        if (index++ >= offset) yield { ...item, group: part, prefix: `[${type}]\n` };
      }
    }
  }
}

function preview(text: string, limit: number): string {
  const clean = text.replace(/\s+/g, ' ').trim();
  return clean.length > limit ? `${clean.slice(0, limit)}…` : clean;
}
