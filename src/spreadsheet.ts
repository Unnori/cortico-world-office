import { posix } from 'node:path';
import type { Element } from '@xmldom/xmldom';
import { isHtmlText, isOle2 } from './diagnostics.ts';
import { all, child, children, element, isZip, mediaParts, Package, parseXml, REL, relationshipId, setText } from './ooxml.ts';
import { formatPipeRow, tableCell, type Images, type Unit } from './reading.ts';

const sheetType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';
const bookType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml';

type Value = string | number | boolean | null;
export interface CellEdit { cell: string; value: Value }
export interface SheetEdits { name: string; rows?: Value[][]; cells?: CellEdit[] }
type Point = { r: number; c: number };
type Bounds = { s: Point; e: Point };

function sheetParts(pkg: Package, main: string, sheets: Element): Map<string, { node: Element; part: string }> {
  const relations = new Map(pkg.relations(main).filter((rel) => rel.type === 'worksheet').map((rel) => [rel.id, rel.part]));
  return new Map(children(sheets, 'sheet').flatMap((node) => {
    const part = relations.get(relationshipId(node));
    const name = node.getAttribute('name');
    return name && part ? [[name, { node, part }]] : [];
  }));
}

function decodeSpreadsheetText(data: Uint8Array): string {
  if (data.length >= 3 && data[0] === 0xef && data[1] === 0xbb && data[2] === 0xbf) {
    return new TextDecoder('utf-8').decode(data.subarray(3));
  }
  if (data.length >= 2 && data[0] === 0xff && data[1] === 0xfe) {
    return new TextDecoder('utf-16le').decode(data.subarray(2));
  }
  if (data.length >= 2 && data[0] === 0xfe && data[1] === 0xff) {
    return new TextDecoder('utf-16be').decode(data.subarray(2));
  }
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(data);
  } catch {
    try {
      return new TextDecoder('gb18030').decode(data);
    } catch {
      return new TextDecoder('utf-8').decode(data);
    }
  }
}

export async function spreadsheet(data: Uint8Array, only?: string, inspect = false, format?: string) {
  const xlsx = await import('../vendor/sheetjs/xlsx.mjs');
  const pkg = isZip(data) ? new Package(data) : undefined;
  const main = pkg?.has('_rels/.rels') ? pkg.officePart() : undefined;
  const isTextTable = format === '.csv' || format === '.tsv' || (!pkg && !isOle2(data) && isHtmlText(data));
  const workbook = isTextTable
    ? xlsx.read(decodeSpreadsheetText(data), {
      type: 'string',
      FS: format === '.tsv' ? '\t' : undefined,
      sheets: only,
      bookSheets: inspect,
      cellHTML: false,
      cellStyles: false,
    })
    : xlsx.read(data, { type: 'array', sheets: only, bookSheets: inspect, cellHTML: false, cellStyles: false });
  const sheets = workbook.SheetNames;
  if (only !== undefined && !sheets.includes(only)) throw new Error(`找不到工作表：${only}`);
  const structure = pkg && main?.endsWith('.xml') ? child(pkg.xml(main).documentElement, 'sheets') : undefined;
  const parts = pkg && main && structure ? sheetParts(pkg, main, structure) : new Map();
  return {
    inspect: () => ({ sheets, images: pkg && main ? mediaParts(pkg, main).length : null }),
    *units(offset: number, limit: number, images?: Images): Iterable<Unit> {
      for (const name of only === undefined ? sheets : [only]) {
        const sheet = workbook.Sheets?.[name];
        if (!sheet) continue;
        const coordinates = new Map<number, Map<number, string>>();
        const add = (point: Point, value: string) => {
          if (!value.trim()) return;
          const row = coordinates.get(point.r) ?? new Map<number, string>();
          const previous = row.get(point.c);
          row.set(point.c, previous ? `${previous} ${value}` : value);
          coordinates.set(point.r, row);
        };
        for (const address of Object.keys(sheet)) {
          if (!/^[A-Z]+[1-9]\d*$/.test(address)) continue;
          const cell = sheet[address] as { v?: Value; w?: string; f?: string };
          add(xlsx.utils.decode_cell(address), cell.w ?? (cell.v == null ? (cell.f ? `=${cell.f}` : '') : String(cell.v)));
        }
        const part = parts.get(name)?.part;
        if (images && pkg && part) {
          for (const drawing of pkg.relations(part).filter((rel) => rel.type === 'drawing')) {
            const relations = new Map(pkg.relations(drawing.part).filter((rel) => rel.type === 'image').map((rel) => [rel.id, rel.part]));
            for (const anchor of children(pkg.xml(drawing.part).documentElement)) {
              const from = child(anchor, 'from');
              const r = Number(child(from, 'row')?.textContent ?? 0);
              const c = Number(child(from, 'col')?.textContent ?? 0);
              if (!Number.isInteger(r) || r < 0 || r > 1_048_575 || !Number.isInteger(c) || c < 0 || c > 16_383) continue;
              for (const blip of all(anchor, 'blip')) {
                const id = Array.from(blip.attributes).find((attr) => attr.localName === 'embed')?.value;
                const name = id && relations.get(id);
                if (name) add({ r, c }, images.part(pkg, name));
              }
            }
          }
        }
        let minColumn = Number.POSITIVE_INFINITY;
        let maxColumn = -1;
        let nonEmptyCells = 0;
        for (const row of coordinates.values()) {
          nonEmptyCells += row.size;
          for (const c of row.keys()) {
            minColumn = Math.min(minColumn, c);
            maxColumn = Math.max(maxColumn, c);
          }
        }
        const activeRows = coordinates.size ? [...coordinates.keys()].sort((a, b) => a - b) : [0];
        if (offset >= activeRows.length) { offset -= activeRows.length; continue; }
        const firstColumn = Number.isFinite(minColumn) ? minColumn : 0;
        const width = maxColumn >= firstColumn ? maxColumn - firstColumn + 1 : 0;
        const density = width > 0 ? nonEmptyCells / (activeRows.length * width) : 0;
        const compact = width > 30 || width < 1 || (width > 10 && density < 0.5);
        const header = compact ? ['Row', 'Cells'] : ['Row', ...Array.from({ length: width }, (_, index) => xlsx.utils.encode_col(firstColumn + index))];
        const prefix = `## ${name.replace(/[\r\n]/g, ' ')}\n${formatPipeRow(header)}\n`;
        for (const r of activeRows.slice(offset)) {
          if (limit-- <= 0) return;
          const row = coordinates.get(r);
          if (compact) {
            const cellsText = [...(row ?? new Map<number, string>())].sort((a, b) => a[0] - b[0])
              .map(([c, value]) => `${xlsx.utils.encode_col(c)}=${tableCell(value)}`).join('; ');
            yield { group: name, prefix, text: cellsText ? `${r + 1}|${cellsText}` : `${r + 1}|` };
          } else {
            let lastCol = firstColumn - 1;
            if (row) for (const c of row.keys()) if (c > lastCol) lastCol = c;
            const rowWidth = Math.max(0, lastCol - firstColumn + 1);
            const values = Array.from({ length: rowWidth }, (_, index) => row?.get(firstColumn + index) ?? '');
            yield { group: name, prefix, text: values.length ? formatPipeRow([String(r + 1), ...values]) : `${r + 1}|` };
          }
        }
        offset = 0;
      }
    },
  };
}

export async function writeSpreadsheet(input: SheetEdits[], template?: Uint8Array): Promise<Uint8Array> {
  const { utils, write } = await import('../vendor/sheetjs/xlsx.mjs');
  const names = new Set<string>();
  for (const edit of input) {
    if (!edit.name.trim() || edit.name.length > 31 || /[\\/?*:[\]\x00-\x1f]/.test(edit.name) || /^'|'$/.test(edit.name)) {
      throw new Error(`无效的工作表名：${edit.name}`);
    }
    const key = edit.name.toLowerCase();
    if (names.has(key)) throw new Error(`工作表名重复：${edit.name}`);
    names.add(key);
  }
  if (!template) {
    const book = utils.book_new();
    for (const edit of input) {
      validateGrid(edit.rows);
      const sheet = utils.aoa_to_sheet(edit.rows ?? []);
      for (const { cell, value } of edit.cells ?? []) {
        const at = validateCell(cell);
        if (value === null) delete sheet[at];
        else utils.sheet_add_aoa(sheet, [[value]], { origin: at });
      }
      utils.book_append_sheet(book, sheet, edit.name);
    }
    return new Uint8Array(write(book, { type: 'array', bookType: 'xlsx', compression: true }));
  }
  if (!isZip(template)) throw new Error('模板须为 .xlsx 或 .xltx');
  const pkg = new Package(template);
  const main = pkg.officePart();
  const workbook = pkg.xml(main);
  const root = workbook.documentElement!;
  const sheets = child(root, 'sheets');
  if (!sheets) throw new Error('模板须为 .xlsx 或 .xltx');
  const types = pkg.xml('[Content_Types].xml');
  const type = children(types.documentElement, 'Override').find((node) => node.getAttribute('PartName') === `/${main}`)?.getAttribute('ContentType');
  if (type?.includes('macroEnabled')) throw new Error('模板须为 .xlsx 或 .xltx');
  const parts = sheetParts(pkg, main, sheets);
  const strict = root.namespaceURI?.startsWith('http://purl.oclc.org/');
  const relationship = strict ? 'http://purl.oclc.org/ooxml/officeDocument/relationships' : REL;
  let sheetId = Math.max(0, ...children(sheets, 'sheet').map((node) => Number(node.getAttribute('sheetId')) || 0));
  let changed = false;
  let bookChanged = false;
  for (const edit of input) {
    validateGrid(edit.rows);
    const existing = [...parts].find(([name]) => name.toLowerCase() === edit.name.toLowerCase())?.[1];
    let part = existing?.part;
    if (!part) {
      if (children(sheets, 'sheet').some((node) => node.getAttribute('name')?.toLowerCase() === edit.name.toLowerCase())) {
        throw new Error(`该名称用于非工作表部件：${edit.name}`);
      }
      sheetId++;
      let index = sheetId;
      do part = posix.join(posix.dirname(main), 'worksheets', `office-sheet${index++}.xml`);
      while (pkg.has(part));
      const id = pkg.addRelation(main, 'worksheet', part, relationship);
      const node = element(sheets, 'sheet', { name: edit.name, sheetId: String(sheetId) });
      node.setAttributeNS(relationship, 'r:id', id);
      sheets.appendChild(node);
      pkg.set(part, `<worksheet xmlns="${root.namespaceURI}"><sheetData/></worksheet>`);
      pkg.addContentType('Override', `/${part}`, sheetType);
      bookChanged = true;
    }
    const doc = pkg.xml(part);
    const sheet = doc.documentElement!;
    const sheetData = child(sheet, 'sheetData');
    if (!sheetData) throw new Error(`模板工作表缺少 sheetData：${edit.name}`);
    const edits = new Map<string, Value>();
    for (const [r, row] of (edit.rows ?? []).entries()) {
      for (const [c, value] of row.entries()) edits.set(utils.encode_cell({ r, c }), value);
    }
    for (const { cell, value } of edit.cells ?? []) edits.set(validateCell(cell), value);
    if (!edits.size) continue;
    applyEdits(sheet, sheetData, edits, utils);
    pkg.set(part, doc);
    changed = true;
  }
  if (changed) {
    pkg.removeRelatedPart(main, 'calcChain');
    let calc = child(root, 'calcPr');
    if (!calc) {
      calc = element(root, 'calcPr');
      const following = new Set(['oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst']);
      root.insertBefore(calc, children(root).find((node) => following.has(node.localName ?? '')) ?? null);
    }
    calc.setAttribute('fullCalcOnLoad', '1');
    bookChanged = true;
  }
  if (bookChanged) pkg.set(main, workbook);
  if (type !== bookType) pkg.addContentType('Override', `/${main}`, bookType);
  return pkg.archive();
}

function validateGrid(rows?: Value[][]): void {
  if (rows && (rows.length > 1_048_576 || rows.some((row) => row.length > 16_384))) {
    throw new Error('工作表超出 Excel 行列限制');
  }
}

function validateCell(input: string): string {
  const value = input.toUpperCase();
  const match = /^([A-Z]{1,3})([1-9]\d{0,6})$/.exec(value);
  if (!match || (match[1].length === 3 && match[1] > 'XFD') || Number(match[2]) > 1_048_576) {
    throw new Error(`无效的单元格坐标：${input}`);
  }
  return value;
}

function nextIndex(indices: number[], index: number): number | undefined {
  let first = 0;
  let last = indices.length;
  while (first < last) {
    const mid = (first + last) >>> 1;
    if (indices[mid] <= index) first = mid + 1;
    else last = mid;
  }
  return indices[first];
}

function applyEdits(sheet: Element, data: Element, edits: Map<string, Value>, utils: typeof import('xlsx')['utils']): void {
  const rows = new Map<number, { row: Element; cells: Map<number, Element>; indices: number[] }>();
  let r = -1;
  for (const row of children(data, 'row')) {
    r = row.hasAttribute('r') ? Number(row.getAttribute('r')) - 1 : r + 1;
    const cells = new Map<number, Element>();
    let c = -1;
    for (const cell of children(row, 'c')) {
      c = cell.hasAttribute('r') ? utils.decode_cell(cell.getAttribute('r')!).c : c + 1;
      cells.set(c, cell);
      if (!cell.hasAttribute('r')) cell.setAttribute('r', utils.encode_cell({ r, c }));
    }
    if (!row.hasAttribute('r')) row.setAttribute('r', String(r + 1));
    rows.set(r, { row, cells, indices: [...cells.keys()].sort((a, b) => a - b) });
  }
  const dimension = child(sheet, 'dimension');
  const ref = dimension?.getAttribute('ref');
  const range = ref ? utils.decode_range(ref) : undefined;
  const specialFormulas: Bounds[] = [];
  for (const formula of all(data, 'f')) {
    const ref = formula.getAttribute('ref');
    if (ref && ['array', 'shared', 'dataTable'].includes(formula.getAttribute('t') ?? '')) specialFormulas.push(utils.decode_range(ref));
  }
  const originalRows = [...rows.keys()].sort((a, b) => a - b);
  const ordered = [...edits].map(([at, value]) => ({ at, value, point: utils.decode_cell(at) }))
    .sort((a, b) => a.point.r - b.point.r || a.point.c - b.point.c);
  for (const { at, point, value } of ordered) {
    if (specialFormulas.some(({ s, e }) => point.r >= s.r && point.r <= e.r && point.c >= s.c && point.c <= e.c)) {
      throw new Error(`不能覆盖共享、数组或数据表公式区域：${at}`);
    }
    let entry = rows.get(point.r);
    if (!entry && value === null) continue;
    if (!entry) {
      const row = element(data, 'row', { r: String(point.r + 1) });
      const next = nextIndex(originalRows, point.r);
      const following = next === undefined ? undefined : rows.get(next)?.row;
      data.insertBefore(row, following ?? null);
      entry = { row, cells: new Map(), indices: [] };
      rows.set(point.r, entry);
    }
    let cell = entry.cells.get(point.c);
    if (!cell && value === null) continue;
    if (!cell) {
      cell = element(entry.row, 'c', { r: at });
      const next = nextIndex(entry.indices, point.c);
      const following = (next === undefined ? undefined : entry.cells.get(next)) ?? child(entry.row, 'extLst');
      entry.row.insertBefore(cell, following ?? null);
      entry.cells.set(point.c, cell);
    }
    entry.row.removeAttribute('spans');
    for (const item of children(cell)) if (['f', 'v', 'is'].includes(item.localName ?? '')) cell.removeChild(item);
    cell.removeAttribute('t');
    cell.removeAttribute('cm');
    cell.removeAttribute('vm');
    if (value !== null) {
      const node = element(cell, typeof value === 'string' ? 'is' : 'v');
      cell.insertBefore(node, child(cell, 'extLst') ?? null);
      if (typeof value === 'string') {
        cell.setAttribute('t', 'inlineStr');
        const text = element(node, 't');
        setText(text, value.replace(/_x[0-9a-f]{4}_/gi, (escaped) => `_x005f_${escaped.slice(1)}`).replace(/\r/g, '_x000d_'));
        node.appendChild(text);
      } else {
        if (typeof value === 'boolean') cell.setAttribute('t', 'b');
        node.textContent = typeof value === 'boolean' ? (value ? '1' : '0') : String(value);
      }
      if (range) {
        range.s.r = Math.min(range.s.r, point.r);
        range.s.c = Math.min(range.s.c, point.c);
        range.e.r = Math.max(range.e.r, point.r);
        range.e.c = Math.max(range.e.c, point.c);
      }
    }
  }
  if (dimension && range) dimension.setAttribute('ref', utils.encode_range(range));
}
