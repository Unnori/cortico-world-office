import { isZip } from './ooxml.ts';

export interface DocumentProblem {
  kind: 'encrypted' | 'protected' | 'corrupted' | 'unsupported';
  encrypted: boolean;
  reason: string;
}

const OLE2_MAGIC = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
const OOXML_ONLY_EXT = new Set([
  '.docx', '.docm', '.dotx', '.dotm',
  '.xlsx', '.xlsm', '.xltx', '.xltm', '.xlsb',
  '.pptx', '.pptm', '.ppsx', '.ppsm', '.potx', '.potm',
  '.ods',
]);
const WORD_LEGACY_EXT = new Set(['.doc', '.dot']);
const PPT_LEGACY_EXT = new Set(['.ppt', '.pps', '.pot']);
const SHEET_LEGACY_EXT = new Set(['.xls', '.xlt']);

export function isOle2(data: Uint8Array): boolean {
  return data.length >= 8 && Buffer.from(data.subarray(0, 8)).equals(OLE2_MAGIC);
}

export function isRtf(data: Uint8Array): boolean {
  const head = Buffer.from(data.subarray(0, 64)).toString('latin1').trimStart();
  return head.startsWith('{\\rtf');
}

export function isHtmlText(data: Uint8Array): boolean {
  const head = Buffer.from(data.subarray(0, 256)).toString('utf8').replace(/^\uFEFF/, '').trimStart().toLowerCase();
  return head.startsWith('<!doctype html') || head.startsWith('<html') || head.startsWith('mime-version:') || head.includes('<html');
}

function hasWpsPrivateHeader(data: Uint8Array): boolean {
  if (data.length < 16) return false;
  const ascii = Buffer.from(data.subarray(0, Math.min(data.length, 256))).toString('latin1');
  return ascii.startsWith('WPSC') || ascii.startsWith('KSENC') || /Kingsoft\s*DRM|WPSPrivacy/i.test(ascii);
}

function hasXlsFilePass(stream: Buffer): boolean {
  let offset = 0;
  let records = 0;
  while (offset + 4 <= stream.length && records < 40) {
    const id = stream.readUInt16LE(offset);
    const len = stream.readUInt16LE(offset + 2);
    if (id === 0x002f) return true; // BIFF FILEPASS
    if (id === 0x000a) break;       // EOF
    offset += 4 + len;
    records++;
  }
  return false;
}

/**
 * 读取前快速诊断：检测空文件、WPS 私密/DRM、密码加密（OOXML/OLE2/PDF）或明显损坏的文件。
 * 返回 null 表示通过预检，可继续后续转换或解析。
 */
export async function preflightDocument(format: string, data: Buffer): Promise<DocumentProblem | null> {
  if (data.length === 0) {
    return { kind: 'corrupted', encrypted: false, reason: '文件为空（0 字节），可能尚未下载完整或文件已损坏。' };
  }
  if (hasWpsPrivateHeader(data)) {
    return {
      kind: 'protected',
      encrypted: true,
      reason: '检测到 WPS 私密或受权限保护的文件，无法直接读取，请先在 WPS 中解除保护或另存为普通未加密文档。',
    };
  }
  if (format === '.pdf') {
    const probe = data.subarray(0, Math.min(data.length, 1024)).toString('latin1');
    if (!probe.includes('%PDF-')) {
      return { kind: 'corrupted', encrypted: false, reason: '文件缺少有效的 PDF 文件头，可能已损坏或扩展名不匹配。' };
    }
    return null;
  }

  if (isOle2(data)) {
    try {
      const { CFB } = await import('../vendor/sheetjs/xlsx.mjs');
      const cfb = CFB.read(data, { type: 'buffer' });
      const paths = ((cfb.FullPaths ?? []) as string[]).map((p: string) => p.toLowerCase());
      const hasDrm = paths.some((p: string) => p.includes('drmencrypted') || p.includes('wpsprivacy') || p.includes('kingsoftdrm'));
      if (hasDrm) {
        return {
          kind: 'protected',
          encrypted: true,
          reason: '检测到受权限保护（DRM / WPS 私密）的文档，无法直接读取，请先解除保护或另存为未加密副本。',
        };
      }
      const hasEncryptedPkg = paths.some((p: string) => p.endsWith('/encryptioninfo') || p.endsWith('/encryptedpackage'));
      if (hasEncryptedPkg) {
        return {
          kind: 'encrypted',
          encrypted: true,
          reason: '文档已加密（受打开密码保护），无法直接读取，请先解除密码后再试。',
        };
      }

      if (WORD_LEGACY_EXT.has(format) || format === '.docx' || format === '.dotx') {
        const wordContent = CFB.find(cfb, '/WordDocument')?.content;
        if (wordContent) {
          const word = Buffer.from(wordContent);
          if (word.length >= 12 && word.readUInt16LE(0) === 0xa5ec && (word.readUInt16LE(0x0a) & 0x0100) !== 0) {
            return {
              kind: 'encrypted',
              encrypted: true,
              reason: '旧版 Word（.doc）文档已加密（受密码保护），请先解除密码后再试。',
            };
          }
        }
      }

      if (PPT_LEGACY_EXT.has(format) || format === '.pptx') {
        const cuContent = CFB.find(cfb, '/Current User')?.content;
        if (cuContent) {
          const cu = Buffer.from(cuContent);
          if (cu.length >= 16 && cu.readUInt16LE(2) === 0x0ff6 && cu.readUInt32LE(12) === 0xf3d1c4df) {
            return {
              kind: 'encrypted',
              encrypted: true,
              reason: '旧版 PowerPoint（.ppt）文档已加密（受密码保护），请先解除密码后再试。',
            };
          }
        }
      }

      if (SHEET_LEGACY_EXT.has(format) || format === '.xlsx') {
        const wbContent = CFB.find(cfb, '/Workbook')?.content ?? CFB.find(cfb, '/Book')?.content;
        if (wbContent && hasXlsFilePass(Buffer.from(wbContent))) {
          return {
            kind: 'encrypted',
            encrypted: true,
            reason: '旧版 Excel（.xls）文档已加密（受密码保护），请先解除密码后再试。',
          };
        }
      }
      return null;
    } catch {
      return { kind: 'corrupted', encrypted: false, reason: '旧版复合文档（OLE2）结构损坏或不完整，无法解析。' };
    }
  }

  // 非 OLE2 且非 ZIP 的 OOXML 扩展名（允许 .doc/.rtf/.html 交给转换或降级处理）
  if (OOXML_ONLY_EXT.has(format) && !isZip(data)) {
    return {
      kind: 'corrupted',
      encrypted: false,
      reason: `文件扩展名为 ${format}，但内容不是有效的压缩包格式（可能已损坏、经过私密加密，或实际为其他格式）。`,
    };
  }

  return null;
}

/** 将解析库抛出的底层异常翻译为面向使用者的人话诊断。 */
export function classifyReadError(error: unknown, format: string): DocumentProblem {
  const name = error instanceof Error ? error.name : '';
  const message = error instanceof Error ? error.message : String(error);
  const combined = `${name} ${message}`;

  if (
    name === 'PasswordException'
    || /password[- ]?protected|need.*password|incorrect password|encrypted|已加密|受密码保护/i.test(combined)
  ) {
    return {
      kind: 'encrypted',
      encrypted: true,
      reason: format === '.pdf'
        ? 'PDF 文档已加密（需要打开密码），请先解除密码后再试。'
        : '文档已加密或受密码保护，无法直接读取，请先解除密码后再试。',
    };
  }

  if (/drm|wps\s*私密|权限受保护/i.test(combined)) {
    return {
      kind: 'protected',
      encrypted: true,
      reason: '检测到 WPS 私密或受权限保护的文件，请先解除保护后再试。',
    };
  }

  if (
    name === 'InvalidPDFException'
    || /invalid pdf|missing pdf|corrupt|invalid zip|unexpected eof|bad zip|end of central directory|invalid compressed|xml 部件.*无效|缺少主文档关系|缺少部件|记录头无效|记录长度无效|不是.*文档|不是.*演示文稿/i.test(combined)
  ) {
    return {
      kind: 'corrupted',
      encrypted: false,
      reason: `${format ? `${format} ` : ''}文件结构损坏或格式不完整，无法正常解析（${shortDetail(message)}）。`,
    };
  }

  if (/不支持的办公文档格式/.test(message)) {
    return { kind: 'unsupported', encrypted: false, reason: message };
  }

  return {
    kind: 'corrupted',
    encrypted: false,
    reason: `文档无法读取：${shortDetail(message)}`,
  };
}

function shortDetail(message: string): string {
  const firstLine = message.split(/\r?\n/, 1)[0]?.trim() || '未知解析错误';
  return firstLine.length > 120 ? `${firstLine.slice(0, 120)}…` : firstLine;
}
