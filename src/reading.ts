import { createHash } from 'node:crypto';
import { extname, isAbsolute, join, posix } from 'node:path';
import type { Package } from './ooxml.ts';
import type { Workspace } from './workspace.ts';

export interface Unit {
  text: string;
  prefix?: string;
  group?: string;
}

export type Units = (offset: number, limit: number) => AsyncIterable<Unit> | Iterable<Unit>;

const budget = 4000;

export async function paginate(
  units: Units,
  offset: number,
  limit: number,
  charOffset: number,
  signal?: AbortSignal,
  headerNotice?: string,
): Promise<string> {
  const chunks: string[] = [];
  let position = offset;
  let characters = 0;
  let previousGroup: string | undefined;
  const notice = headerNotice ? `${headerNotice}\n` : '';
  // Reserve space for the continuation line, even with large offsets.
  const payloadBudget = Math.max(512, budget - 96 - notice.length);
  for await (const unit of units(offset, limit + 1)) {
    signal?.throwIfAborted();
    if (position - offset >= limit) {
      chunks.push(`\n\n[next offset=${position}]`);
      break;
    }
    const prefix = !unit.group || unit.group !== previousGroup || position === offset ? unit.prefix ?? '' : '';
    const separator = chunks.length ? (unit.group && unit.group === previousGroup ? '\n' : '\n\n') : '';
    let remainder = unit.text.slice(charOffset);
    if (charOffset > 0 && !remainder) {
      charOffset = 0;
      position++;
      continue;
    }
    if (characters + separator.length + prefix.length + remainder.length > payloadBudget) {
      if (characters > 0) {
        chunks.push(`\n\n[next offset=${position}]`);
        break;
      }
      const prefixLimit = Math.min(prefix.length, Math.floor(payloadBudget / 2));
      let length = payloadBudget - prefixLimit;
      if (/[\ud800-\udbff]/.test(remainder.charAt(length - 1))) length--;
      remainder = remainder.slice(0, length);
      chunks.push(prefix.slice(0, prefixLimit) + remainder);
      chunks.push(`\n\n[next offset=${position} charOffset=${charOffset + remainder.length}]`);
      break;
    }
    if (prefix || remainder) chunks.push(separator + prefix + remainder);
    characters += separator.length + prefix.length + remainder.length;
    previousGroup = unit.group;
    charOffset = 0;
    position++;
  }
  const body = chunks.join('').trimEnd().replace(/^\n\n(?=\[next offset=)/, '');
  if (!body) return '';
  return notice ? `${notice}${body}` : body;
}

export class Images {
  private readonly dir: string;
  private readonly absolute: boolean;
  private readonly pending = new Map<string, { data: Uint8Array; ref: string }>();

  constructor(private readonly workspace: Workspace, normalizedDir: string, private readonly signal?: AbortSignal) {
    this.dir = normalizedDir;
    this.absolute = isAbsolute(normalizedDir);
  }

  add(name: string, data: Uint8Array): string {
    const ext = extname(name).toLowerCase();
    const extension = /^\.[a-z0-9]{1,8}$/.test(ext) ? ext : '.bin';
    const hash = createHash('sha256').update(data).digest('hex').slice(0, 10);
    const filename = `img-${hash}${extension}`;
    const path = this.absolute ? join(this.dir, filename) : posix.join(this.dir, filename);
    const ref = /[\s()<>]/.test(path) ? `<${path}>` : path;
    this.pending.set(path, { data, ref });
    return `![image](${ref})`;
  }

  part(pkg: Package, name: string, label = 'image'): string {
    const data = pkg.bytes(name);
    if (!data) return '';
    return this.add(name, data).replace('[image]', () => `[${label.replace(/[\[\]\n\r]/g, ' ')}]`);
  }

  async commit(markdown: string): Promise<void> {
    for (const [path, { data, ref }] of this.pending) {
      if (markdown.includes(`(${ref})`)) await this.workspace.extract(path, data, this.signal);
    }
  }
}

/** 压缩文档提取结果中的多余连续空白与空行，不改动有效文本内容。 */
export function compactText(text: string): string {
  return text
    .replace(/\r\n?/g, '\n')
    .replace(/[ \t\u00a0]{2,}/g, ' ')
    .replace(/[ \t]+\n/g, '\n')
    .replace(/\n[ \t]+/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

export function tableCell(value: string): string {
  return value.replace(/\\/g, '\\\\').replace(/\|/g, '\\|').replace(/[ \t]*\r?\n[ \t]*/g, '<br>');
}

/** 面向 AI 的紧凑表格行：去掉首尾外框竖线与两侧空白；空单元格留单空格避免连续 `||` 被分词器合并。 */
export function formatPipeRow(cells: string[]): string {
  return cells.map((cell) => {
    const escaped = tableCell(cell);
    return escaped === '' ? ' ' : escaped;
  }).join('|');
}
