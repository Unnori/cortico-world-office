import { createHash } from 'node:crypto';
import { posix } from 'node:path';
import type { Element, Node } from '@xmldom/xmldom';
import { Marked, type Token, type Tokens } from 'marked';
import { all, child, children, element, mediaParts, Package, parseXml, REL, setText, WORD, xmlText } from './ooxml.ts';
import { isSvgImage, rasterizeSvg } from './svg.ts';
import { WordDocument, visibleChildren, wordCells, wordRows, wordText } from './word-read.ts';
import type { Workspace } from './workspace.ts';

const docType = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml';
const propsType = 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml';
const footerType = 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml';

export interface TableEdit { tableIndex?: number; row?: number; col?: number; appendAfterSection?: string; text: string }

export type WordStylePreset = 'academic-cn';
export type WordParagraphAlign = 'left' | 'justify' | 'center' | 'right';

export interface WordMarginsCm {
  top?: number;
  bottom?: number;
  left?: number;
  right?: number;
}

export interface WordStyleOptions {
  preset?: WordStylePreset;
  fontFamily?: string;
  latinFontFamily?: string;
  headingFontFamily?: string;
  fontSize?: number;
  lineSpacing?: number;
  firstLineIndent?: boolean | number;
  align?: WordParagraphAlign;
  marginsCm?: number | WordMarginsCm;
  pageNumbers?: boolean;
  cover?: boolean;
  coverTitle?: string;
  coverSubtitle?: string;
  coverAuthor?: string;
  coverDate?: string;
}

const ACADEMIC_CN_DEFAULTS: Readonly<WordStyleOptions> = {
  fontFamily: '宋体',
  latinFontFamily: 'Times New Roman',
  headingFontFamily: '黑体',
  fontSize: 12,
  lineSpacing: 1.5,
  firstLineIndent: 2,
  align: 'justify',
  marginsCm: { top: 2.54, bottom: 2.54, left: 3.17, right: 3.17 },
  pageNumbers: true,
};

function resolveEffectiveStyle(style?: WordStyleOptions): WordStyleOptions | undefined {
  if (!style) return undefined;
  if (style.preset !== 'academic-cn') return style;
  const mergedMargins = style.marginsCm !== undefined
    ? (typeof style.marginsCm === 'number'
      ? style.marginsCm
      : { ...(ACADEMIC_CN_DEFAULTS.marginsCm as WordMarginsCm), ...style.marginsCm })
    : ACADEMIC_CN_DEFAULTS.marginsCm;
  return {
    ...ACADEMIC_CN_DEFAULTS,
    ...style,
    marginsCm: mergedMargins,
  };
}

export interface WordEdits {
  markdown?: string;
  replacements?: Record<string, string>;
  tableEdits?: TableEdit[];
  style?: WordStyleOptions;
}

export interface WriteWordResult {
  data: Uint8Array;
  paragraphs: number;
  tables: number;
  images: number;
  svgConverted: number;
  replacementsApplied: number;
  tableEditsApplied: number;
}

function escapeXmlAttr(value: string): string {
  return xmlText(value)
    .replace(/&/g, '&amp;')
    .replace(/"/g, '&quot;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function cmToTwips(cm: number): number {
  const clamped = Math.min(6, Math.max(0.5, cm));
  return Math.round(clamped * 566.929);
}

function resolveMargins(marginsCm?: number | WordMarginsCm): { top: number; bottom: number; left: number; right: number } {
  const fallback = 1440; // 2.54cm (1 inch)
  if (typeof marginsCm === 'number' && Number.isFinite(marginsCm)) {
    const val = cmToTwips(marginsCm);
    return { top: val, bottom: val, left: val, right: val };
  }
  if (marginsCm && typeof marginsCm === 'object') {
    return {
      top: marginsCm.top !== undefined ? cmToTwips(marginsCm.top) : fallback,
      bottom: marginsCm.bottom !== undefined ? cmToTwips(marginsCm.bottom) : fallback,
      left: marginsCm.left !== undefined ? cmToTwips(marginsCm.left) : fallback,
      right: marginsCm.right !== undefined ? cmToTwips(marginsCm.right) : fallback,
    };
  }
  return { top: fallback, bottom: fallback, left: fallback, right: fallback };
}

function buildRFontsXml(eastAsia: string, latin: string): string {
  const ea = escapeXmlAttr(eastAsia);
  const lt = escapeXmlAttr(latin);
  return `<w:rFonts w:ascii="${lt}" w:hAnsi="${lt}" w:eastAsia="${ea}" w:cs="${lt}"/>`;
}

function resolveFirstLineChars(value: boolean | number | undefined): number {
  if (value === true) return 2;
  if (typeof value === 'number' && Number.isFinite(value) && value > 0) return Math.min(10, value);
  return 0;
}

function alignToOoxml(align: WordParagraphAlign | undefined): string | undefined {
  if (!align) return undefined;
  return align === 'justify' ? 'both' : align;
}

function createWord(style?: WordStyleOptions, hasCover = false): Package {
  const pkg = new Package();
  const part = 'word/document.xml';
  const margins = resolveMargins(style?.marginsCm);
  const fontSizePt = style?.fontSize !== undefined ? Math.min(72, Math.max(6, style.fontSize)) : 11;
  const baseHalfPt = Math.round(fontSizePt * 2);
  const lineSpacing = style?.lineSpacing !== undefined ? Math.min(4, Math.max(0.8, style.lineSpacing)) : 1.35;
  const lineTwips = Math.round(lineSpacing * 240);

  const eastAsiaFont = style?.fontFamily?.trim() || '微软雅黑';
  const latinFont = style?.latinFontFamily?.trim() || (style?.fontFamily?.trim() || 'Calibri');
  const rFontsXml = buildRFontsXml(eastAsiaFont, latinFont);

  const headingEastAsia = style?.headingFontFamily?.trim();
  const headingRFontsXml = headingEastAsia
    ? buildRFontsXml(headingEastAsia, style?.latinFontFamily?.trim() || headingEastAsia)
    : '';

  const indentChars = resolveFirstLineChars(style?.firstLineIndent);
  const indentXml = indentChars > 0
    ? `<w:ind w:firstLineChars="${Math.round(indentChars * 100)}" w:firstLine="${Math.round(indentChars * fontSizePt * 20)}"/>`
    : '';
  const ooxmlAlign = alignToOoxml(style?.align);
  const alignXml = ooxmlAlign ? `<w:jc w:val="${ooxmlAlign}"/>` : '';

  let footerRefXml = '';
  if (style?.pageNumbers) {
    const footerPart = 'word/footer1.xml';
    pkg.set(
      footerPart,
      `<w:ftr xmlns:w="${WORD}"><w:p><w:pPr><w:jc w:val="center"/><w:ind w:firstLineChars="0" w:firstLine="0"/></w:pPr><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:ftr>`,
    );
    pkg.addContentType('Override', `/${footerPart}`, footerType);
    const footerId = pkg.addRelation(part, 'footer', footerPart);
    footerRefXml = `<w:footerReference xmlns:r="${REL}" w:type="default" r:id="${footerId}"/>`;
  }
  const titlePgXml = style?.pageNumbers && hasCover ? '<w:titlePg/>' : '';

  pkg.set(
    part,
    `<w:document xmlns:w="${WORD}"><w:body><w:sectPr>${footerRefXml}<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="${margins.top}" w:right="${margins.right}" w:bottom="${margins.bottom}" w:left="${margins.left}" w:header="720" w:footer="720" w:gutter="0"/>${titlePgXml}</w:sectPr></w:body></w:document>`,
  );

  // 标题不继承正文首行缩进和两端对齐，保持左对齐与干净层级。
  const headingResetPPr = `${indentChars > 0 ? '<w:ind w:firstLineChars="0" w:firstLine="0"/>' : ''}${ooxmlAlign === 'both' ? '<w:jc w:val="left"/>' : ''}`;
  const headings = Array.from({ length: 6 }, (_, i) => {
    const sz = Math.max(baseHalfPt + 2, baseHalfPt + (6 - i) * 2);
    return `<w:style w:type="paragraph" w:styleId="Heading${i + 1}"><w:name w:val="heading ${i + 1}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="100"/>${headingResetPPr}<w:outlineLvl w:val="${i}"/></w:pPr><w:rPr>${headingRFontsXml}<w:b/><w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/></w:rPr></w:style>`;
  }).join('');

  pkg.set(
    'word/styles.xml',
    `<w:styles xmlns:w="${WORD}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:line="${lineTwips}" w:lineRule="auto" w:after="120"/>${indentXml}${alignXml}</w:pPr><w:rPr>${rFontsXml}<w:sz w:val="${baseHalfPt}"/><w:szCs w:val="${baseHalfPt}"/></w:rPr></w:style>${headings}</w:styles>`,
  );

  pkg.addContentType('Default', 'rels', 'application/vnd.openxmlformats-package.relationships+xml');
  pkg.addContentType('Default', 'xml', 'application/xml');
  pkg.addContentType('Override', `/${part}`, docType);
  pkg.addContentType('Override', '/word/styles.xml', propsType);
  pkg.addRelation('', 'officeDocument', part);
  pkg.addRelation(part, 'styles', 'word/styles.xml');
  return pkg;
}

function append(parent: Element, name: string, attrs?: Record<string, string>): Element {
  const node = element(parent, name);
  for (const [key, value] of Object.entries(attrs ?? {})) {
    node.setAttributeNS(parent.namespaceURI, parent.prefix ? `${parent.prefix}:${key}` : `w:${key}`, value);
  }
  parent.appendChild(node);
  return node;
}

function buildCoverParagraphs(body: Element, cover: { title?: string; subtitle?: string; author?: string; date?: string }): Element[] {
  const nodes: Element[] = [];
  const makeCentered = (text: string, opts: { halfPt: number; bold?: boolean; before?: number; after?: number }) => {
    const p = element(body, 'p');
    const pPr = append(p, 'pPr');
    append(pPr, 'jc', { val: 'center' });
    append(pPr, 'ind', { firstLineChars: '0', firstLine: '0' });
    append(pPr, 'spacing', { before: String(opts.before ?? 120), after: String(opts.after ?? 120) });
    const r = append(p, 'r');
    const rPr = append(r, 'rPr');
    if (opts.bold) append(rPr, 'b', { val: '1' });
    append(rPr, 'sz', { val: String(opts.halfPt) });
    append(rPr, 'szCs', { val: String(opts.halfPt) });
    setText(append(r, 't'), text);
    return p;
  };
  if (cover.title) nodes.push(makeCentered(cover.title, { halfPt: 48, bold: true, before: 3200, after: 280 }));
  if (cover.subtitle) nodes.push(makeCentered(cover.subtitle, { halfPt: 28, before: 120, after: 240 }));
  const metaLines = [cover.author, cover.date].filter((v): v is string => !!v?.trim());
  metaLines.forEach((line, index) => {
    nodes.push(makeCentered(line, { halfPt: 24, before: index === 0 ? 2200 : 120, after: 120 }));
  });
  if (nodes.length) {
    const pageBreak = element(body, 'p');
    append(append(pageBreak, 'pPr'), 'ind', { firstLineChars: '0', firstLine: '0' });
    append(append(pageBreak, 'r'), 'br', { type: 'page' });
    nodes.push(pageBreak);
  }
  return nodes;
}

function textRun(paragraph: Element, text: string, styles: string[], seed?: Element): void {
  if (!text) return;
  const run = append(paragraph, 'r');
  const saved = seed && child(seed, 'rPr');
  let props = saved?.cloneNode(true) as Element | undefined;
  if (props) run.appendChild(props);
  if (styles.length) {
    props ??= append(run, 'rPr');
    for (const style of styles) if (!child(props, style)) append(props, style, { val: '1' });
  }
  for (const piece of text.split(/([\n\t])/)) {
    if (piece === '\n') append(run, 'br');
    else if (piece === '\t') append(run, 'tab');
    else if (piece) setText(append(run, 't'), piece);
  }
}

const markdown = new Marked({
  // 禁用 GFM 波浪号删除线，确保单/双波浪号（语气词、数值区间等）原样保留。
  tokenizer: {
    del() {
      return undefined;
    },
  },
  extensions: [
    {
      name: 'workspace-image',
      level: 'inline',
      start: (source) => {
        const idx = source.indexOf('[image](');
        if (idx < 0) return -1;
        return idx > 0 && source[idx - 1] === '!' ? idx - 1 : idx;
      },
      tokenizer(source) {
        const match = /^!?\[image\]\((?:<([^>\r\n]+)>|([^\r\n)]+))\)/.exec(source);
        if (!match) return;
        return { type: 'image', raw: match[0], href: (match[1] ?? match[2]).trim(), text: 'image', title: null };
      },
    },
    {
      // 保留显式删除线能力：识别 <s>...</s> 与 <del>...</del> 转为 Word 原生删除线。
      name: 'html-strike',
      level: 'inline',
      start: (source) => source.search(/<(?:s|del)>/i),
      tokenizer(source) {
        const match = /^<(s|del)>((?:(?!<\/?\1>)[\s\S])+?)<\/\1>/i.exec(source);
        if (!match) return;
        return {
          type: 'del',
          raw: match[0],
          text: match[2],
          tokens: this.lexer.inlineTokens(match[2]),
        };
      },
    },
  ],
});

function inline(source: string): Token[] {
  return markdown.Lexer.lexInline(source, markdown.defaults);
}

function imageSize(data: Buffer): { ext: string; width: number; height: number } {
  if (data.length >= 24 && data.subarray(0, 8).equals(Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]))) {
    return { ext: 'png', width: data.readUInt32BE(16), height: data.readUInt32BE(20) };
  }
  if (data.length >= 10 && /^GIF8[79]a$/.test(data.toString('ascii', 0, 6))) {
    return { ext: 'gif', width: data.readUInt16LE(6), height: data.readUInt16LE(8) };
  }
  if (data[0] === 0xff && data[1] === 0xd8) {
    for (let i = 2; i + 9 < data.length && data[i] === 0xff;) {
      const marker = data[++i];
      if (marker === 0xff) continue;
      if (marker === 0xd9 || marker === 0xda) break;
      if (marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) { i++; continue; }
      const size = data.readUInt16BE(i + 1);
      if (size < 2 || i + size >= data.length) break;
      if ([0xc0, 0xc1, 0xc2, 0xc3, 0xc5, 0xc6, 0xc7, 0xc9, 0xca, 0xcb, 0xcd, 0xce, 0xcf].includes(marker) && size >= 7) {
        return { ext: 'jpeg', width: data.readUInt16BE(i + 6), height: data.readUInt16BE(i + 4) };
      }
      i += 1 + size;
    }
  }
  throw new Error('Word 本地图片须为有效的 PNG、JPEG、GIF 或 SVG');
}

class WordWriter {
  private readonly imageIds = new Map<string, string>();
  private drawingId = 1;
  svgConverted = 0;

  constructor(
    private readonly word: WordDocument,
    private readonly workspace: Workspace,
    private readonly hasBodyIndent = false,
    private readonly hasBodyJustify = false,
  ) {
    const parts = word.pkg.relations(word.part).filter((rel) => ['header', 'footer'].includes(rel.type) && word.pkg.has(rel.part));
    for (const doc of [word.doc, ...parts.map((rel) => word.pkg.xml(rel.part))]) {
      for (const item of all(doc, 'docPr')) this.drawingId = Math.max(this.drawingId, (Number(item.getAttribute('id')) || 0) + 1);
    }
  }

  private async image(paragraph: Element, token: Tokens.Image): Promise<void> {
    const path = token.href.replace(/(?:%[0-9a-f]{2})+/gi, (escape) => {
      try { return decodeURIComponent(escape); } catch { return escape; }
    });
    const raw = await this.workspace.read(path);
    let data = raw;
    let ext: string;
    let width: number;
    let height: number;
    if (isSvgImage(raw, path)) {
      const rasterized = await rasterizeSvg(raw);
      data = rasterized.png;
      ext = 'png';
      width = rasterized.width;
      height = rasterized.height;
      this.svgConverted++;
    } else {
      ({ ext, width, height } = imageSize(raw));
    }
    if (!width || !height) throw new Error('图片尺寸无效');
    const hash = createHash('sha256').update(data).digest('hex');
    const part = posix.join(posix.dirname(this.word.part), 'media', `office-${hash}.${ext}`);
    let id = this.imageIds.get(part);
    const strict = paragraph.namespaceURI?.startsWith('http://purl.oclc.org/');
    const relationship = strict ? 'http://purl.oclc.org/ooxml/officeDocument/relationships' : REL;
    if (!id) {
      this.word.pkg.set(part, data);
      this.word.pkg.addContentType('Default', ext, `image/${ext}`);
      id = this.word.pkg.addRelation(this.word.part, 'image', part, relationship);
      this.imageIds.set(part, id);
    }
    const index = this.drawingId++;
    const scale = Math.min(9525, 5310000 / width, 6800000 / height);
    const cx = Math.max(1, Math.round(width * scale));
    const cy = Math.max(1, Math.round(height * scale));
    const base = strict ? 'http://purl.oclc.org/ooxml/drawingml' : 'http://schemas.openxmlformats.org/drawingml/2006';
    const drawing = parseXml(`<w:drawing xmlns:w="${paragraph.namespaceURI}" xmlns:wp="${base}/wordprocessingDrawing" xmlns:a="${base}/main" xmlns:pic="${base}/picture" xmlns:r="${relationship}"><wp:inline><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${index}" name="Picture ${index}"/><a:graphic><a:graphicData uri="${base}/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="${index}" name="Picture ${index}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${id}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>`, 'image drawing');
    all(drawing, 'docPr')[0].setAttribute('descr', xmlText(token.text));
    append(paragraph, 'r').appendChild(this.word.doc.importNode(drawing.documentElement!, true));
  }

  async paragraph(parent: Element, tokens: Token[], depth = 0, seed?: Element): Promise<Element> {
    const paragraph = element(parent, 'p');
    const props = seed && child(seed, 'pPr')?.cloneNode(true) as Element | undefined;
    if (props) {
      for (const name of ['sectPr', 'pPrChange']) {
        const node = child(props, name);
        if (node) props.removeChild(node);
      }
      paragraph.appendChild(props);
    }
    if (depth) {
      const pPr = child(paragraph, 'pPr') ?? append(paragraph, 'pPr');
      if (this.word.pkg.relations(this.word.part).some((rel) => rel.type === 'styles')) {
        append(pPr, 'pStyle', { val: `Heading${depth}` });
      }
      append(pPr, 'outlineLvl', { val: String(depth - 1) });
    }
    await this.inlines(paragraph, tokens, [], seed && all(seed, 'r')[0]);
    return paragraph;
  }

  private async inlines(p: Element, tokens: Token[], styles: string[], seed?: Element): Promise<void> {
    for (const token of tokens) {
      if (token.type === 'image') await this.image(p, token as Tokens.Image);
      else if (token.type === 'br') textRun(p, '\n', styles, seed);
      else if ('tokens' in token && Array.isArray(token.tokens)) {
        const style = { strong: 'b', em: 'i', del: 'strike' }[token.type];
        await this.inlines(p, token.tokens, style ? [...styles, style] : styles, seed);
      } else if ('text' in token && typeof token.text === 'string') textRun(p, token.text, styles, seed);
    }
  }

  async blocks(parent: Element, tokens: Token[], listDepth = 0): Promise<Element[]> {
    const result: Element[] = [];
    for (const token of tokens) {
      switch (token.type) {
        case 'space':
        case 'def': break;
        case 'heading': result.push(await this.paragraph(parent, token.tokens ?? [], token.depth)); break;
        case 'table': result.push(await this.table(parent, token as Tokens.Table)); break;
        case 'blockquote': result.push(...await this.blocks(parent, token.tokens ?? [], listDepth)); break;
        case 'hr': {
          const p = element(parent, 'p');
          const pPr = append(p, 'pPr');
          append(pPr, 'ind', { firstLineChars: '0', firstLine: '0' });
          const pBdr = append(pPr, 'pBdr');
          append(pBdr, 'bottom', { val: 'single', sz: '6', space: '1', color: 'auto' });
          result.push(p);
          break;
        }
        case 'code': {
          const p = element(parent, 'p');
          const pPr = append(p, 'pPr');
          append(pPr, 'ind', { left: '360', firstLineChars: '0', firstLine: '0' });
          append(pPr, 'jc', { val: 'left' });
          const text = (token as Tokens.Code).text ?? '';
          if (text) {
            const run = append(p, 'r');
            const rPr = append(run, 'rPr');
            append(rPr, 'rFonts', { ascii: 'Consolas', hAnsi: 'Consolas', cs: 'Consolas' });
            for (const piece of text.split(/([\n\t])/)) {
              if (piece === '\n') append(run, 'br');
              else if (piece === '\t') append(run, 'tab');
              else if (piece) setText(append(run, 't'), piece);
            }
          }
          result.push(p);
          break;
        }
        case 'list': {
          const list = token as Tokens.List;
          const startNum = list.start === '' ? 1 : Number(list.start);
          for (const [index, item] of list.items.entries()) {
            const itemTokens = item.task
              ? item.tokens.filter((t, i) => !(i === 0 && t.type === 'checkbox'))
              : item.tokens;
            const blocks = await this.blocks(parent, itemTokens, listDepth + 1);
            const first = blocks[0];
            if (first?.localName === 'p') {
              if (this.hasBodyIndent || listDepth > 0) {
                const pPr = child(first, 'pPr') ?? append(first, 'pPr');
                if (!child(pPr, 'ind')) {
                  const attrs: Record<string, string> = { firstLineChars: '0', firstLine: '0' };
                  if (listDepth > 0) attrs.left = String(listDepth * 360);
                  append(pPr, 'ind', attrs);
                }
                if (pPr !== first.firstChild) first.insertBefore(pPr, first.firstChild);
              }
              const prefix = element(first, 'r');
              const marker = item.task
                ? (item.checked ? '☑ ' : '☐ ')
                : list.ordered
                  ? `${startNum + index}. `
                  : '• ';
              setText(append(prefix, 't'), marker);
              const props = child(first, 'pPr');
              first.insertBefore(prefix, props ? props.nextSibling : first.firstChild);
            }
            result.push(...blocks);
          }
          break;
        }
        default: {
          const inlineTokens = 'tokens' in token && Array.isArray(token.tokens) ? token.tokens : [token];
          const p = await this.paragraph(parent, inlineTokens);
          if (this.hasBodyIndent && inlineTokens.length === 1 && inlineTokens[0]?.type === 'image') {
            const pPr = child(p, 'pPr') ?? append(p, 'pPr');
            if (!child(pPr, 'ind')) append(pPr, 'ind', { firstLineChars: '0', firstLine: '0' });
            if (!child(pPr, 'jc')) append(pPr, 'jc', { val: 'center' });
            if (pPr !== p.firstChild) p.insertBefore(pPr, p.firstChild);
          }
          result.push(p);
        }
      }
    }
    return result;
  }

  private async table(parent: Element, token: Tokens.Table): Promise<Element> {
    const table = element(parent, 'tbl');
    const props = append(table, 'tblPr');
    append(props, 'tblW', { w: '0', type: 'auto' });
    const borders = append(props, 'tblBorders');
    for (const edge of ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']) append(borders, edge, { val: 'single', sz: '4', color: 'auto' });
    const grid = append(table, 'tblGrid');
    for (const _ of token.header) append(grid, 'gridCol', { w: String(Math.floor(8800 / token.header.length)) });
    for (const [index, cells] of [token.header, ...token.rows].entries()) {
      const row = append(table, 'tr');
      if (!index) append(append(row, 'trPr'), 'tblHeader', { val: '1' });
      for (const cell of cells) {
        const tc = append(row, 'tc');
        const p = await this.paragraph(tc, cell.tokens);
        if (this.hasBodyIndent || this.hasBodyJustify) {
          const pPr = child(p, 'pPr') ?? append(p, 'pPr');
          if (this.hasBodyIndent && !child(pPr, 'ind')) append(pPr, 'ind', { firstLineChars: '0', firstLine: '0' });
          if (this.hasBodyJustify && !child(pPr, 'jc')) append(pPr, 'jc', { val: 'left' });
          if (pPr !== p.firstChild) p.insertBefore(pPr, p.firstChild);
        }
        tc.appendChild(p);
      }
    }
    return table;
  }
}

function textGroups(p: Element): Element[][] {
  const groups: Element[][] = [[]];
  function visit(node: Element): void {
    if (node.namespaceURI !== p.namespaceURI || (node !== p && ['p', 'del', 'moveFrom', 'drawing', 'pict', 'object'].includes(node.localName ?? ''))) {
      if (groups.at(-1)!.length) groups.push([]);
      return;
    }
    if (node.localName === 't') { groups.at(-1)!.push(node); return; }
    if (['tab', 'br', 'cr', 'fldChar', 'instrText', 'sym', 'footnoteReference', 'endnoteReference'].includes(node.localName ?? '')) {
      if (groups.at(-1)!.length) groups.push([]);
      return;
    }
    for (const item of children(node)) visit(item);
  }
  visit(p);
  return groups;
}

function splitAt(paragraph: Element, marker: Element): Element {
  let node = marker as Node;
  let right: Element | undefined;
  while (node !== paragraph) {
    const parent = node.parentNode as Element;
    const next = parent.cloneNode(false) as Element;
    const props = child(parent, parent === paragraph ? 'pPr' : 'rPr');
    if (props) {
      next.appendChild(props.cloneNode(true));
      const section = parent === paragraph && child(props, 'sectPr');
      if (section) props.removeChild(section);
    }
    if (right) next.appendChild(right);
    while (node.nextSibling) next.appendChild(node.nextSibling);
    if (node === marker) parent.removeChild(node);
    node = parent;
    right = next;
  }
  paragraph.parentNode!.insertBefore(right!, paragraph.nextSibling);
  return right!;
}

function replaceText(p: Element, values: Record<string, string>, pattern: RegExp): number {
  let count = 0;
  const breaks: Element[] = [];
  for (const group of textGroups(p)) {
    let length = 0;
    const runs = group.map((node) => {
      const start = length;
      length += node.textContent?.length ?? 0;
      return { node, start, end: length };
    });
    const plain = group.map((node) => node.textContent).join('');
    for (const match of [...plain.matchAll(pattern)].reverse()) {
      count++;
      const start = match.index;
      const end = start + match[0].length;
      const covered = runs.filter((run) => start < run.end && end > run.start);
      const first = covered[0];
      const last = covered.at(-1)!;
      const before = first.node.textContent!.slice(0, start - first.start);
      const after = last.node.textContent!.slice(end - last.start);
      const lines = values[match[0]].replace(/\r\n?/g, '\n').split('\n');
      const suffix = first === last ? after : '';
      setText(first.node, before + lines[0] + (lines.length === 1 ? suffix : ''));
      for (const item of covered.slice(1)) setText(item.node, item === last ? after : '');
      const parent = first.node.parentNode as Element;
      const anchor = first.node.nextSibling;
      for (const [i, line] of lines.slice(1).entries()) {
        const marker = element(parent, 'br');
        const text = element(parent, 't');
        setText(text, line + (i === lines.length - 2 ? suffix : ''));
        parent.insertBefore(marker, anchor);
        parent.insertBefore(text, anchor);
        breaks.push(marker);
      }
    }
  }
  let current = p;
  for (const marker of breaks.sort((a, b) => a.compareDocumentPosition(b) & 4 ? -1 : 1)) current = splitAt(current, marker);
  return count;
}

function resolveCover(style: WordStyleOptions | undefined, tokens: Token[]): { title?: string; subtitle?: string; author?: string; date?: string } | null {
  if (!style) return null;
  const wantsCover = style.cover === true || !!(style.coverTitle || style.coverSubtitle || style.coverAuthor || style.coverDate);
  if (!wantsCover) return null;
  const firstHeading = tokens.find((t): t is Tokens.Heading => t.type === 'heading' && t.depth === 1);
  const title = style.coverTitle?.trim() || firstHeading?.text?.trim();
  const subtitle = style.coverSubtitle?.trim();
  const author = style.coverAuthor?.trim();
  const date = style.coverDate?.trim();
  if (!title && !subtitle && !author && !date) return null;
  return { title, subtitle, author, date };
}

export async function writeWord(
  workspace: Workspace,
  input: WordEdits,
  template?: Uint8Array,
  signal?: AbortSignal,
): Promise<WriteWordResult> {
  const effectiveStyle = resolveEffectiveStyle(input.style);
  const mdTokens = input.markdown !== undefined ? markdown.lexer(input.markdown) : [];
  const cover = !template ? resolveCover(effectiveStyle, mdTokens) : null;
  const pkg = template ? new Package(template) : createWord(effectiveStyle, !!cover);
  const word = new WordDocument(pkg);
  const types = pkg.xml('[Content_Types].xml');
  const originalType = children(types.documentElement, 'Override').find((node) => node.getAttribute('PartName') === `/${word.part}`)?.getAttribute('ContentType');
  if (originalType?.includes('macroEnabled')) throw new Error('请使用 .docx、.dotx 或 .doc 模板');
  const writer = new WordWriter(
    word,
    workspace,
    !template && resolveFirstLineChars(effectiveStyle?.firstLineIndent) > 0,
    !template && effectiveStyle?.align === 'justify',
  );
  const values = input.replacements ?? {};
  const keys = Object.keys(values).sort((a, b) => b.length - a.length);
  const sectionAnchors = new Map<string, Element>();
  for (const edit of input.tableEdits ?? []) {
    if (edit.appendAfterSection === undefined || sectionAnchors.has(edit.appendAfterSection)) continue;
    const matches = [...visibleChildren(word.body)].filter((node) => node.localName === 'p'
      && word.heading(node) && wordText(node).trim() === edit.appendAfterSection);
    if (matches.length !== 1) throw new Error(`章节标题须唯一：${edit.appendAfterSection}`);
    sectionAnchors.set(edit.appendAfterSection, matches[0]);
  }
  let replacementsApplied = 0;
  if (keys.length) {
    if (!template || keys.includes('')) throw new Error('占位符替换需要模板及非空键');
    const pattern = new RegExp(keys.map((key) => key.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('|'), 'g');
    const parts = pkg.relations(word.part).filter((rel) => ['header', 'footer', 'footnotes', 'endnotes'].includes(rel.type) && pkg.has(rel.part));
    for (const { part, doc } of [{ part: word.part, doc: word.doc }, ...parts.map(({ part }) => ({ part, doc: pkg.xml(part) }))]) {
      let count = 0;
      for (const p of all(doc, 'p').filter((node) => node.namespaceURI === word.body.namespaceURI)) count += replaceText(p, values, pattern);
      replacementsApplied += count;
      if (count) pkg.set(part, doc);
    }
  }
  let tableEditsApplied = 0;
  for (const edit of input.tableEdits ?? []) {
    signal?.throwIfAborted();
    const lines = edit.text.replace(/\r\n?/g, '\n').split('\n');
    if (edit.appendAfterSection !== undefined) {
      let anchor = sectionAnchors.get(edit.appendAfterSection)!;
      const parent = anchor.parentNode as Element;
      for (const line of lines) {
        const paragraph = await writer.paragraph(parent, inline(line));
        parent.insertBefore(paragraph, anchor.nextSibling);
        anchor = paragraph;
      }
      sectionAnchors.set(edit.appendAfterSection, anchor);
      tableEditsApplied++;
      continue;
    }
    const table = word.tables[edit.tableIndex!];
    const row = table && wordRows(table)[edit.row!];
    const cell = row && wordCells(row)[edit.col!];
    if (!cell) throw new Error(`单元格不存在：${edit.tableIndex}/${edit.row}/${edit.col}`);
    const paragraphs = [...visibleChildren(cell)].filter((item) => item.localName === 'p');
    const seed = paragraphs[0];
    const filled: Element[] = [];
    for (const line of lines) filled.push(await writer.paragraph(cell, inline(line), 0, seed));
    const anchor = children(cell).find((item) => item.localName !== 'tcPr');
    for (const p of filled) cell.insertBefore(p, anchor ?? null);
    for (const p of paragraphs) {
      const anchors = ['drawing', 'pict', 'object', 'bookmarkStart', 'bookmarkEnd', 'fldChar', 'footnoteReference', 'endnoteReference'];
      if (p.parentNode === cell && !anchors.some((name) => all(p, name).length)) p.parentNode.removeChild(p);
      else for (const group of textGroups(p)) for (const t of group) setText(t, '');
    }
    if (children(cell).at(-1)?.localName === 'tbl') append(cell, 'p');
    tableEditsApplied++;
  }
  if (cover) {
    for (const node of buildCoverParagraphs(word.body, cover)) {
      word.body.insertBefore(node, child(word.body, 'sectPr') ?? null);
    }
  }
  if (input.markdown !== undefined) {
    for (const node of await writer.blocks(word.body, mdTokens)) {
      word.body.insertBefore(node, child(word.body, 'sectPr') ?? null);
    }
  }
  if (!children(word.body).some((node) => node.localName !== 'sectPr')) {
    word.body.insertBefore(element(word.body, 'p'), child(word.body, 'sectPr') ?? null);
  }
  pkg.set(word.part, word.doc);
  if (originalType !== docType) pkg.addContentType('Override', `/${word.part}`, docType);
  return {
    data: pkg.archive(),
    paragraphs: children(word.body, 'p').length,
    tables: all(word.body, 'tbl').filter((item) => item.namespaceURI === word.body.namespaceURI).length,
    images: mediaParts(pkg, word.part).length,
    svgConverted: writer.svgConverted,
    replacementsApplied,
    tableEditsApplied,
  };
}
