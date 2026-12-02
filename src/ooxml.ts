import { DOMParser, XMLSerializer, type Document, type Element, type Node } from '@xmldom/xmldom';
import { posix } from 'node:path';
import { strToU8, unzipSync, zipSync } from 'fflate';

export const WORD = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
export const SHEET = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
export const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
export const CONTENT = 'http://schemas.openxmlformats.org/package/2006/content-types';
export const XML = 'http://www.w3.org/XML/1998/namespace';
export const HEADER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

export function parseXml(source: string, part: string): Document {
  if (/<!DOCTYPE/i.test(source)) throw new Error(`不支持含 DTD 的 XML 部件：${part}`);
  return new DOMParser({
    onError(level, message) {
      throw new Error(`XML 部件 ${part} 无效：${level} ${message}`);
    },
  }).parseFromString(source, 'application/xml');
}

export function children(node: Node | null | undefined, name?: string): Element[] {
  const elements: Element[] = [];
  for (let child = node?.firstChild; child; child = child.nextSibling) {
    if (child.nodeType === 1 && (!name || (child as Element).localName === name)) elements.push(child as Element);
  }
  return elements;
}

export function child(node: Node | null | undefined, name: string): Element | undefined {
  return children(node, name)[0];
}

export function all(node: Document | Element, name: string): Element[] {
  return Array.from(node.getElementsByTagNameNS('*', name));
}

export function attribute(node: Element | undefined, name: string): string {
  if (!node) return '';
  return node.getAttribute(name) ?? Array.from(node.attributes).find((attr) => attr.localName === name)?.value ?? '';
}

export function relationshipId(node: Element): string {
  return Array.from(node.attributes).find((attr) => attr.localName === 'id'
    && attr.namespaceURI?.endsWith('/relationships'))?.value ?? '';
}

export function element(parent: Document | Element, name: string, attrs: Record<string, string> = {}): Element {
  const root = parent.nodeType === 9 ? (parent as Document).documentElement! : parent as Element;
  const doc = root.ownerDocument!;
  const qualified = root.prefix ? `${root.prefix}:${name}` : name;
  const item = doc.createElementNS(root.namespaceURI, qualified);
  for (const [key, value] of Object.entries(attrs)) item.setAttribute(key, value);
  return item;
}

export function xmlText(text: string): string {
  return text.replace(/[^\u0009\u000a\u000d\u0020-\ud7ff\ue000-\ufffd\u{10000}-\u{10ffff}]/gu, '\ufffd');
}

export function setText(node: Element, value: string): void {
  node.textContent = xmlText(value);
  node.setAttributeNS(XML, 'xml:space', 'preserve');
}

function checkPart(part: string): void {
  if (!part || /[\\:\x00]/.test(part) || part.split('/').some((segment) => !segment || segment === '.' || segment === '..')) {
    throw new Error('Office 包包含无效的部件路径');
  }
}

export function isZip(data: Uint8Array): boolean {
  return data[0] === 0x50 && data[1] === 0x4b;
}

export class Package {
  private readonly parts = new Map<string, Uint8Array>();

  constructor(data?: Uint8Array) {
    if (!data) return;
    let total = 0;
    const seen = new Set<string>();
    const entries = unzipSync(data, { filter: ({ name, size, originalSize }) => {
      if (name.endsWith('/')) return false;
      checkPart(name);
      if (seen.has(name)) throw new Error('Office 包含重复部件');
      seen.add(name);
      total += originalSize;
      if (seen.size > 20_000 || originalSize > 128 * 1024 ** 2 || total > 384 * 1024 ** 2 || (size > 0 && originalSize === 0 && size > 16)) {
        throw new Error('Office 包解压后超过大小或部件数量限制');
      }
      return true;
    } });
    for (const [name, bytes] of Object.entries(entries)) this.parts.set(name, bytes);
  }

  names(): string[] { return [...this.parts.keys()]; }
  has(name: string): boolean { return this.parts.has(name); }
  bytes(name: string): Uint8Array | undefined { return this.parts.get(name); }

  xml(name: string): Document {
    const bytes = this.parts.get(name);
    if (!bytes) throw new Error(`Office 包缺少部件：${name}`);
    const enc = bytes[0] === 0xff && bytes[1] === 0xfe ? 'utf-16le'
      : bytes[0] === 0xfe && bytes[1] === 0xff ? 'utf-16be' : 'utf-8';
    return parseXml(new TextDecoder(enc, { fatal: true }).decode(bytes), name);
  }

  optionalXml(name: string): Document | undefined { return this.has(name) ? this.xml(name) : undefined; }

  set(name: string, data: Uint8Array | string | Document): void {
    checkPart(name);
    if (typeof data === 'string') this.parts.set(name, strToU8(data));
    else if (data instanceof Uint8Array) this.parts.set(name, data);
    else {
      const body = new XMLSerializer().serializeToString(data).replace(/^<\?xml\s[^?]*\?>/, '');
      this.parts.set(name, strToU8(HEADER + body));
    }
  }

  archive(): Uint8Array { return zipSync(Object.assign(Object.create(null), Object.fromEntries(this.parts)), { level: 4 }); }

  officePart(): string {
    const main = this.relations('').find((rel) => rel.type === 'officeDocument');
    if (!main) throw new Error('Office 包缺少主文档关系');
    return main.part;
  }

  relations(part: string): Relationship[] {
    const doc = this.optionalXml(relPath(part));
    if (!doc) return [];
    return children(doc.documentElement, 'Relationship').flatMap((rel) => {
      if (rel.getAttribute('TargetMode')?.toLowerCase() === 'external') return [];
      const target = rel.getAttribute('Target')?.split('#')[0];
      if (!target) return [];
      const path = (() => {
        try { return decodeURI(target); }
        catch { return target; }
      })();
      const resolved = posix.normalize(path.startsWith('/') ? path.slice(1) : posix.join(posix.dirname(part), path));
      checkPart(resolved);
      return [{ id: rel.getAttribute('Id') ?? '', type: rel.getAttribute('Type')?.split('/').at(-1) ?? '', part: resolved }];
    });
  }

  addRelation(part: string, type: string, target: string, namespace = REL): string {
    const path = relPath(part);
    const doc = this.optionalXml(path) ?? parseXml(`<Relationships xmlns="${PKG_REL}"/>`, path);
    const root = doc.documentElement!;
    const ids = new Set(children(root).map((rel) => rel.getAttribute('Id')));
    let index = ids.size + 1;
    while (ids.has(`rId${index}`)) index++;
    const id = `rId${index}`;
    root.appendChild(element(root, 'Relationship', { Id: id, Type: `${namespace}/${type}`, Target: posix.relative(posix.dirname(part), target) }));
    this.set(path, doc);
    return id;
  }

  removeRelatedPart(source: string, type: string): void {
    const related = this.relations(source).filter((rel) => rel.type === type);
    if (!related.length) return;
    const path = relPath(source);
    const doc = this.xml(path);
    const types = this.xml('[Content_Types].xml');
    for (const { id, part } of related) {
      const rel = children(doc.documentElement).find((node) => node.getAttribute('Id') === id);
      if (rel) rel.parentNode!.removeChild(rel);
      const override = children(types.documentElement, 'Override').find((node) => node.getAttribute('PartName') === `/${part}`);
      if (override) override.parentNode!.removeChild(override);
      this.parts.delete(part);
    }
    this.set(path, doc);
    this.set('[Content_Types].xml', types);
  }

  addContentType(kind: 'Default' | 'Override', key: string, value: string): void {
    const path = '[Content_Types].xml';
    const doc = this.optionalXml(path) ?? parseXml(`<Types xmlns="${CONTENT}"/>`, path);
    const root = doc.documentElement!;
    const keyAttr = kind === 'Default' ? 'Extension' : 'PartName';
    const item = children(root, kind).find((node) => {
      const existing = node.getAttribute(keyAttr);
      return kind === 'Default' ? existing?.toLowerCase() === key.toLowerCase() : existing === key;
    });
    if (item?.getAttribute('ContentType') === value) return;
    if (item) item.setAttribute('ContentType', value);
    else root.appendChild(element(root, kind, { [keyAttr]: key, ContentType: value }));
    this.set(path, doc);
  }
}

export interface Relationship { id: string; type: string; part: string }

function relPath(part: string): string {
  return part ? posix.join(posix.dirname(part), '_rels', `${posix.basename(part)}.rels`) : '_rels/.rels';
}

export function mediaParts(pkg: Package, mainPart: string): string[] {
  const directory = `${posix.dirname(mainPart)}/media/`;
  const contentTypes = pkg.optionalXml('[Content_Types].xml');
  const defaults = new Map(children(contentTypes?.documentElement, 'Default').map((node) => [
    node.getAttribute('Extension')?.toLowerCase(), node.getAttribute('ContentType'),
  ]));
  const overrides = new Map(children(contentTypes?.documentElement, 'Override').map((node) => [
    node.getAttribute('PartName'), node.getAttribute('ContentType'),
  ]));
  return pkg.names().filter((name) => {
    if (!name.startsWith(directory)) return false;
    const ext = posix.extname(name).slice(1).toLowerCase();
    const type = overrides.get(`/${name}`) ?? defaults.get(ext);
    return !!type?.startsWith('image/') || /^(?:avif|bmp|dib|emf|eps|gif|heic|ico|jpe?g|jxr|pct|png|svg|tiff?|webp|wmf|wdp)$/.test(ext);
  });
}

export function appPages(pkg: Package): number | null {
  const doc = pkg.optionalXml('docProps/app.xml');
  const value = doc && Number(all(doc, 'Pages')[0]?.textContent);
  return value && Number.isSafeInteger(value) && value > 0 ? value : null;
}
