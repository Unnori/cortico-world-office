import { isHtmlText, isRtf } from './diagnostics.ts';
import { compactText, type Images, type Unit } from './reading.ts';

function stripRtf(data: Buffer): string {
  const raw = data.toString('latin1');
  const decoded = raw
    .replace(/\\par[d]?/g, '\n')
    .replace(/\\line\b/g, '\n')
    .replace(/\\tab\b/g, '\t')
    .replace(/\\u(-?\d+)\??/g, (_, code) => {
      const n = Number(code);
      return String.fromCharCode(n < 0 ? n + 65536 : n);
    })
    .replace(/\\'([0-9a-f]{2})/gi, (_, hex) => String.fromCharCode(parseInt(hex, 16)))
    .replace(/\{\\\*\\[^{}]*\}/g, '')
    .replace(/\\[a-z]+-?\d* ?/gi, '')
    .replace(/[{}]/g, '');
  return decoded.replace(/\r\n?/g, '\n');
}

function stripHtml(data: Buffer): string {
  return data.toString('utf8')
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<(?:br|\/p|\/div|\/tr|\/li|\/h[1-6])\b[^>]*>/gi, '\n')
    .replace(/<[^>]+>/g, '')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"');
}

export async function legacyWord(data: Buffer) {
  if (isRtf(data) || isHtmlText(data)) {
    const plain = isRtf(data) ? stripRtf(data) : stripHtml(data);
    const lines = plain.split(/\r\n?|\n/).map((line) => compactText(line)).filter(Boolean);
    return {
      inspect: () => ({ pages: null, headings: [], tables: [], images: null }),
      *units(offset: number, limit: number): Iterable<Unit> {
        for (const text of lines.slice(offset, offset + limit)) yield { text };
      },
    };
  }
  const { default: WordExtractor } = await import('word-extractor');
  const doc = await new WordExtractor().extract(data);
  return {
    inspect: () => ({ pages: null, headings: [], tables: [], images: null }),
    *units(offset: number, limit: number): Iterable<Unit> {
      const parts = [
        ['body', doc.getBody()], ['header', doc.getHeaders({ includeFooters: false })],
        ['footer', doc.getFooters()], ['footnotes', doc.getFootnotes()], ['endnotes', doc.getEndnotes()],
        ['textboxes', doc.getTextboxes()],
      ];
      for (const [name, value] of parts) {
        if (!value) continue;
        const lines = value.split(/\r\n?|\n/).map((line) => compactText(line)).filter(Boolean);
        if (offset >= lines.length) { offset -= lines.length; continue; }
        for (const text of lines.slice(offset)) {
          if (limit-- <= 0) return;
          yield { text, group: name === 'body' ? undefined : name, prefix: name === 'body' ? undefined : `[${name}]\n` };
        }
        offset = 0;
      }
    },
  };
}

// MS-PPT names and record identifiers. Persist mappings are newest-first.
const ppt = {
  document: 0x03e8, slide: 0x03ee, notes: 0x03f0, notesAtom: 0x03f1, persist: 0x03f3,
  textChars: 0x0fa0, textBytes: 0x0fa8, slideList: 0x0ff0, userEdit: 0x0ff5,
  currentUser: 0x0ff6, persistDirectory: 0x1772, drawingTextBox: 0xf00d,
};

interface RecordInfo { type: number; instance: number; container: boolean; data: number; end: number }

function record(buf: Buffer, at: number, limit = buf.length): RecordInfo {
  if (at < 0 || at + 8 > limit) throw new Error('旧版 PPT 记录头无效');
  const end = at + 8 + buf.readUInt32LE(at + 4);
  if (end > limit) throw new Error('旧版 PPT 记录长度无效');
  const flags = buf.readUInt16LE(at);
  return { type: buf.readUInt16LE(at + 2), instance: flags >>> 4, container: (flags & 15) === 15, data: at + 8, end };
}

function* records(buf: Buffer, parent: RecordInfo): Iterable<RecordInfo> {
  let at = parent.data;
  while (at < parent.end) {
    const item = record(buf, at, parent.end);
    yield item;
    at = item.end;
  }
}

function u32(buf: Buffer, item: RecordInfo, relative: number): number {
  if (item.data + relative + 4 > item.end) throw new Error('旧版 PPT 记录字段无效');
  return buf.readUInt32LE(item.data + relative);
}

function parseText(buf: Buffer, item: RecordInfo): string {
  if (item.type !== ppt.textChars && item.type !== ppt.textBytes) return '';
  return compactText(
    buf.toString(item.type === ppt.textChars ? 'utf16le' : 'latin1', item.data, item.end)
      .replace(/[\r\u000b]/g, '\n').replace(/\0/g, ''),
  );
}

function* shapeText(buf: Buffer, shape: RecordInfo, depth = 0): Iterable<string> {
  if (depth > 100) throw new Error('旧版 PPT 形状嵌套过深');
  for (const item of records(buf, shape)) {
    if (item.container || item.type === ppt.drawingTextBox) yield* shapeText(buf, item, depth + 1);
    else {
      const text = parseText(buf, item);
      if (text) yield text;
    }
  }
}

function* drawingRecords(buf: Buffer, parent: RecordInfo, depth = 0): Iterable<RecordInfo> {
  if (depth > 100) throw new Error('旧版 PPT 绘图嵌套过深');
  for (const item of records(buf, parent)) {
    yield item;
    if (item.container) yield* drawingRecords(buf, item, depth + 1);
  }
}

function pictureData(buf: Buffer, blip: RecordInfo) {
  const formats: Record<number, string> = { 0xf01d: 'jpeg', 0xf01e: 'png', 0xf01f: 'dib', 0xf029: 'tiff', 0xf02a: 'jpeg' };
  const ext = formats[blip.type];
  const start = blip.data + (blip.instance & 1 ? 33 : 17);
  if (!ext || start >= blip.end) return;
  return { name: `picture.${ext}`, data: buf.subarray(start, blip.end) };
}

function pictureStore(deck: Buffer, root: RecordInfo, pictures?: Buffer) {
  // DrawingGroup (MS-PPT) contains an OfficeArtBStoreContainer (MS-ODRAW).
  const group = [...records(deck, root)].find((item) => item.type === 0x040b);
  const store = group && [...drawingRecords(deck, group)].find((item) => item.type === 0xf001);
  if (!store) return [];
  return [...records(deck, store)].map((entry) => {
    if (entry.type !== 0xf007) return { present: true, image: pictureData(deck, entry) };
    if (entry.end - entry.data < 36 || !deck[entry.data]) return { present: false };
    const embedded = entry.data + 36 + deck[entry.data + 33];
    if (embedded < entry.end) return { present: true, image: pictureData(deck, record(deck, embedded, entry.end)) };
    const at = u32(deck, entry, 28);
    if (pictures && at < pictures.length) {
      return { present: true, image: pictureData(pictures, record(pictures, at)) };
    }
    return { present: false };
  });
}

function slidePictures(deck: Buffer, slide: RecordInfo): Set<number> {
  const pictures = new Set<number>();
  for (const item of drawingRecords(deck, slide)) {
    if (item.type !== 0xf00b) continue;
    for (let i = 0; i < item.instance; i++) {
      if (item.data + (i + 1) * 6 > item.end) break;
      const flags = deck.readUInt16LE(item.data + i * 6);
      if ((flags & 0x8000) === 0 && [0x0104, 0x0186].includes(flags & 0x3fff)) {
        pictures.add(u32(deck, item, i * 6 + 2) - 1);
      }
    }
  }
  return pictures;
}

export async function legacyPresentation(data: Buffer) {
  const { CFB } = await import('xlsx');
  const file = CFB.read(data, { type: 'buffer' });
  const stream = (name: string) => {
    const content = CFB.find(file, `/${name}`)?.content;
    return content ? Buffer.from(content) : undefined;
  };
  const currentUser = stream('Current User');
  const deck = stream('PowerPoint Document');
  if (!deck || !currentUser) throw new Error('该文件不是 PowerPoint 97–2003 演示文稿');
  const current = record(currentUser, 0);
  if (current.type !== ppt.currentUser || u32(currentUser, current, 4) !== 0xe391c05f) {
    throw new Error('旧版 PPT 已加密或格式无效');
  }
  let at = u32(currentUser, current, 8);
  let docId = 0;
  const offsets = new Map<number, number>();
  while (at) {
    const edit = record(deck, at);
    if (edit.type !== ppt.userEdit) throw new Error('旧版 PPT 缺少编辑目录');
    docId ||= u32(deck, edit, 16);
    const directory = record(deck, u32(deck, edit, 12));
    if (directory.type !== ppt.persistDirectory) throw new Error('旧版 PPT 持久对象目录无效');
    for (let i = 0; directory.data + i < directory.end;) {
      const entry = u32(deck, directory, i);
      const base = entry & 0xfffff;
      const count = entry >>> 20;
      i += 4;
      for (let n = 0; n < count; n++, i += 4) {
        const offset = u32(deck, directory, i);
        if (!offsets.has(base + n)) offsets.set(base + n, offset);
      }
    }
    const previous = u32(deck, edit, 8);
    if (previous >= at) throw new Error('旧版 PPT 编辑目录循环');
    at = previous;
  }
  const object = (id: number, type: number) => {
    const offset = offsets.get(id);
    if (offset === undefined) throw new Error(`旧版 PPT 缺少对象 ${id}`);
    const item = record(deck, offset);
    if (item.type !== type) throw new Error(`旧版 PPT 对象类型无效：${id}`);
    return item;
  };
  const root = object(docId, ppt.document);
  const pictures = pictureStore(deck, root, stream('Pictures'));
  const lists = [...records(deck, root)].filter((item) => item.type === ppt.slideList);
  const slides: { id: number; slideId: number; outline: string[] }[] = [];
  const notes = new Map<number, RecordInfo>();
  const slideList = lists.find((item) => item.instance === 0);
  const notesList = lists.find((item) => item.instance === 2);
  if (slideList) for (const item of records(deck, slideList)) {
    if (item.type === ppt.persist) slides.push({ id: u32(deck, item, 0), slideId: u32(deck, item, 12), outline: [] });
    else {
      const text = parseText(deck, item);
      if (text) slides.at(-1)?.outline.push(text);
    }
  }
  if (notesList) for (const item of records(deck, notesList)) {
    if (item.type !== ppt.persist) continue;
    const note = object(u32(deck, item, 0), ppt.notes);
    const atom = [...records(deck, note)].find((entry) => entry.type === ppt.notesAtom);
    if (atom) notes.set(u32(deck, atom, 0), note);
  }
  return {
    inspect: () => ({ pages: slides.length, images: pictures.filter((item) => item.present).length }),
    *units(offset: number, limit: number, images?: Images): Iterable<Unit> {
      const extract = (shape: RecordInfo) => {
        if (!images) return [];
        return [...slidePictures(deck, shape)].flatMap((i) => {
          const image = pictures[i]?.image;
          return image ? [images.add(image.name, image.data)] : [];
        });
      };
      for (let i = offset; i < Math.min(offset + limit, slides.length); i++) {
        const { id, slideId, outline } = slides[i];
        const slide = object(id, ppt.slide);
        const body = [...new Set([...outline, ...shapeText(deck, slide), ...extract(slide)])].join('\n');
        const note = notes.get(slideId);
        const speaker = note ? [...shapeText(deck, note), ...extract(note)].join('\n') : '';
        yield { prefix: `[Slide ${i + 1}]\n`, text: body + (speaker ? `${body ? '\n\n' : ''}[Notes]\n${speaker}` : '') };
      }
    },
  };
}
