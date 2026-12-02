import { constants, readFileSync, statSync } from 'node:fs';
import { link, lstat, mkdir, open, realpath, unlink, writeFile } from 'node:fs/promises';
import { randomUUID } from 'node:crypto';
import { basename, dirname, extname, isAbsolute, join, relative, resolve, sep } from 'node:path';

export const DEFAULT_INBOX_NAMES = ['wecom-inbox', 'wechat-inbox'] as const;

export interface WriteResult {
  /** 返回给模型的简洁路径：工作区内为相对 POSIX 路径，工作区外允许目录为绝对路径。 */
  path: string;
  /** 实际落盘的规范绝对路径。 */
  absolutePath: string;
  /** 是否因为目标已存在而自动追加「-副本」后缀。 */
  renamed: boolean;
  /** 调用方最初请求的目标显示路径。 */
  originalPath: string;
}

export interface ResolvedLocation {
  rootReal: string;
  parts: string[];
  inPrimary: boolean;
}

export function workspaceRoot(botDir: string): string {
  try {
    const { paths } = JSON.parse(readFileSync(join(botDir, 'config.json'), 'utf8').replace(/^\uFEFF/, ''));
    if (typeof paths?.memory === 'string' && paths.memory.trim()) {
      return resolve(botDir, paths.memory);
    }
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code !== 'ENOENT') throw error;
  }
  return ['workspace', 'memory'].map((name) => resolve(botDir, name))
    .find((path) => statSync(path, { throwIfNoEntry: false })?.isDirectory())
    ?? resolve(botDir, 'memory');
}

/** 解析配置中的多目录列表：支持换行、逗号、分号，相对路径以 baseDir 为基准。 */
export function parseDirList(raw: unknown, baseDir: string): string[] {
  if (typeof raw !== 'string' || !raw.trim()) return [];
  const seen = new Set<string>();
  const out: string[] = [];
  for (const piece of raw.split(/[\r\n;；,，]+/)) {
    const trimmed = piece.trim().replace(/^["']|["']$/g, '');
    if (!trimmed) continue;
    const full = isAbsolute(trimmed) ? resolve(trimmed) : resolve(baseDir, trimmed);
    const key = process.platform === 'win32' ? full.toLowerCase() : full;
    if (seen.has(key)) continue;
    seen.add(key);
    out.push(full);
  }
  return out;
}

function validateSegment(part: string): void {
  if (!part || part === '..' || /[<>:"|?*\x00-\x1f]/.test(part)
    || (part !== '.' && /[. ]$/.test(part))
    || /^(?:con|prn|aux|nul|com[1-9¹²³]|lpt[1-9¹²³])(?:\.|$)/i.test(part)) {
    throw new Error('workspace 路径无效或越界');
  }
}

export function pathParts(path: string): string[] {
  if (typeof path !== 'string' || !path || isAbsolute(path) || /^[\\/]/.test(path)) {
    throw new Error('请输入 workspace 相对路径');
  }
  const parts = path.split(/[\\/]/);
  for (const part of parts) validateSegment(part);
  return parts.filter((part) => part !== '.');
}

async function lookup(path: string) {
  try { return await lstat(path); }
  catch (error) {
    if ((error as NodeJS.ErrnoException).code !== 'ENOENT') throw error;
  }
}

const maxFileBytes = 128 * 1024 * 1024;

async function isRedirected(path: string): Promise<boolean> {
  const actual = await realpath(path);
  // Bun on Windows may report a junction as a directory in lstat().
  return process.platform === 'win32' ? actual.toLowerCase() !== path.toLowerCase() : actual !== path;
}

function isInsideRoot(root: string, target: string): boolean {
  const rel = relative(root, target);
  if (!rel) return true;
  return !rel.startsWith('..') && !isAbsolute(rel);
}

function splitRelativeSegments(root: string, target: string): string[] {
  const rel = relative(root, target);
  if (!rel) return [];
  const parts = rel.split(sep).filter(Boolean);
  for (const part of parts) validateSegment(part);
  return parts;
}

function samePath(a: string, b: string): boolean {
  return process.platform === 'win32' ? a.toLowerCase() === b.toLowerCase() : a === b;
}

/** 生成防覆盖候选文件名：原名 → 原名-副本 → 原名-副本 (2) → ... */
export function copyCandidateName(filename: string, attempt: number): string {
  if (attempt <= 0) return filename;
  const ext = extname(filename);
  const stem = ext ? filename.slice(0, -ext.length) : filename;
  const suffix = attempt === 1 ? '-副本' : `-副本 (${attempt})`;
  return `${stem}${suffix}${ext}`;
}

export interface WorkspaceOptions {
  /** 可选：botDir，用于在默认规则下顺带识别位于 botDir 下的 wecom-inbox / wechat-inbox 目录。 */
  botDir?: string;
  /** 热读取额外允许读写目录列表的回调。 */
  extraDirs?: () => readonly string[];
}

export class Workspace {
  private readonly botDir?: string;
  private readonly extraDirs?: () => readonly string[];

  constructor(private readonly root: string, options: WorkspaceOptions = {}) {
    this.botDir = options.botDir;
    this.extraDirs = options.extraDirs;
  }

  primaryRoot(): string {
    return this.root;
  }

  private async allowedRoots(): Promise<Array<{ real: string; isPrimary: boolean }>> {
    const results: Array<{ real: string; isPrimary: boolean }> = [];
    const seen = new Set<string>();
    let primaryReal: string | undefined;
    try {
      primaryReal = await realpath(this.root);
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code !== 'ENOENT') throw error;
    }
    if (primaryReal) {
      if (!(await lstat(primaryReal)).isDirectory()) throw new Error('workspace 根路径须为目录');
      results.push({ real: primaryReal, isPrimary: true });
      seen.add(process.platform === 'win32' ? primaryReal.toLowerCase() : primaryReal);
    }

    const candidates: string[] = [];
    // 工作区内部的 wecom-inbox / wechat-inbox 已天然属于 primaryReal；若部署把它们直接放在 botDir 下也一并放行。
    if (this.botDir) {
      for (const name of DEFAULT_INBOX_NAMES) candidates.push(join(this.botDir, name));
    }
    for (const dir of this.extraDirs?.() ?? []) candidates.push(dir);

    for (const candidate of candidates) {
      const stats = await lookup(candidate);
      if (!stats || stats.isSymbolicLink() || !stats.isDirectory()) continue;
      let real: string;
      try { real = await realpath(candidate); }
      catch { continue; }
      const key = process.platform === 'win32' ? real.toLowerCase() : real;
      if (seen.has(key)) continue;
      seen.add(key);
      results.push({ real, isPrimary: false });
    }
    // 更具体的子目录排前面，确保匹配最近根目录。
    return results.sort((a, b) => b.real.length - a.real.length);
  }

  private async resolveInput(input: string): Promise<ResolvedLocation> {
    if (typeof input !== 'string' || !input.trim() || /\x00/.test(input)) {
      throw new Error('请输入有效的文件路径');
    }
    if (!isAbsolute(input) && !/^[\\/]/.test(input)) {
      let primaryReal: string;
      try {
        primaryReal = await realpath(this.root);
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code === 'ENOENT') throw new Error('workspace 目录不存在');
        throw error;
      }
      if (!(await lstat(primaryReal)).isDirectory()) throw new Error('workspace 根路径须为目录');
      return { rootReal: primaryReal, parts: pathParts(input), inPrimary: true };
    }
    if (/^[\\/](?![\\/])/.test(input) && process.platform === 'win32') {
      throw new Error('路径不在 workspace 或允许读写的目录内');
    }
    const normalized = resolve(input);
    const roots = await this.allowedRoots();
    const matched = roots.find((entry) => isInsideRoot(entry.real, normalized));
    if (!matched) {
      throw new Error('路径不在 workspace 或允许读写的目录内');
    }
    const parts = splitRelativeSegments(matched.real, normalized);
    return { rootReal: matched.real, parts, inPrimary: matched.isPrimary };
  }

  private formatDisplay(loc: ResolvedLocation, parts = loc.parts): string {
    return loc.inPrimary ? parts.join('/') : join(loc.rootReal, ...parts);
  }

  private async locate(
    rootReal: string,
    parts: string[],
    directory: boolean,
    createDirs = false,
    allowMissingFile = false,
  ): Promise<string> {
    let path = rootReal;
    if (!(await lstat(path)).isDirectory()) throw new Error('workspace 根路径须为目录');
    for (const [index, part] of parts.entries()) {
      path = join(path, part);
      const needDirectory = directory || index < parts.length - 1;
      let stats = await lookup(path);
      if (!stats && needDirectory && createDirs) {
        try { await mkdir(path); }
        catch (error) {
          if ((error as NodeJS.ErrnoException).code !== 'EEXIST') throw error;
        }
        stats = await lstat(path);
      }
      if (!stats && !needDirectory && allowMissingFile) return path;
      if (!stats) throw new Error('在允许目录中找不到指定路径');
      if (stats.isSymbolicLink() || (needDirectory ? !stats.isDirectory() : !stats.isFile() || stats.nlink !== 1)
        || await isRedirected(path)) {
        throw new Error('workspace 路径包含链接或不是指定类型');
      }
    }
    return path;
  }

  /** 解析两个路径是否指向同一目标（用于防止输出路径覆盖模板）。 */
  async isSameTarget(a: string, b: string): Promise<boolean> {
    const locA = await this.resolveInput(a);
    const locB = await this.resolveInput(b);
    return samePath(join(locA.rootReal, ...locA.parts), join(locB.rootReal, ...locB.parts));
  }

  /** 校验目标文件路径本身有效、位于允许目录内且不经过符号链接。 */
  async validateTargetFile(path: string): Promise<void> {
    const loc = await this.resolveInput(path);
    if (!loc.parts.length) throw new Error('请输入输出文件路径');
    let parent = loc.rootReal;
    for (const part of loc.parts.slice(0, -1)) {
      parent = join(parent, part);
      const stats = await lookup(parent);
      if (!stats) return;
      if (stats.isSymbolicLink() || !stats.isDirectory() || await isRedirected(parent)) {
        throw new Error('workspace 路径包含链接或不是指定类型');
      }
    }
  }

  async read(path: string): Promise<Buffer> {
    const loc = await this.resolveInput(path);
    if (!loc.parts.length) throw new Error('请输入文件路径');
    const filename = await this.locate(loc.rootReal, loc.parts, false);
    const file = await open(filename, constants.O_RDONLY | (constants.O_NOFOLLOW ?? 0) | (constants.O_NONBLOCK ?? 0));
    try {
      const stats = await file.stat();
      if (!stats.isFile() || stats.nlink !== 1 || await isRedirected(filename)) throw new Error('workspace 路径必须是普通文件');
      if (stats.size > maxFileBytes) throw new Error('文件超过 128 MiB');
      return await file.readFile();
    } finally {
      await file.close();
    }
  }

  async validateDirectory(path: string): Promise<string> {
    const loc = await this.resolveInput(path);
    let parent = loc.rootReal;
    for (const part of loc.parts) {
      parent = join(parent, part);
      const stats = await lookup(parent);
      if (!stats) return this.formatDisplay(loc);
      if (stats.isSymbolicLink() || !stats.isDirectory() || await isRedirected(parent)) {
        throw new Error('提取目录必须位于允许目录内');
      }
    }
    return this.formatDisplay(loc);
  }

  /**
   * 原子写入文件。默认开启防覆盖保护：目标已存在时自动生成 `-副本`、`-副本 (2)` 等后缀，绝不覆写原文件。
   */
  async writeSafe(path: string, data: Uint8Array, signal?: AbortSignal, autoCopy = true): Promise<WriteResult> {
    const loc = await this.resolveInput(path);
    if (!loc.parts.length) throw new Error('请输入输出文件路径');
    signal?.throwIfAborted();
    const dirParts = loc.parts.slice(0, -1);
    const baseName = loc.parts.at(-1)!;
    const parentAbs = await this.locate(loc.rootReal, dirParts, true, true);
    const originalDisplay = this.formatDisplay(loc);
    const temporary = join(parentAbs, `.office-${randomUUID()}.tmp`);

    await writeFile(temporary, data, { flag: 'wx', signal }).catch(async (error) => {
      if (error.code !== 'EEXIST') await unlink(temporary).catch(() => {});
      throw error;
    });

    try {
      const maxAttempts = autoCopy ? 1000 : 1;
      for (let attempt = 0; attempt < maxAttempts; attempt++) {
        signal?.throwIfAborted();
        const candidateName = copyCandidateName(baseName, attempt);
        const candidateParts = [...dirParts, candidateName];
        // 重新校验父目录，防 TOCTOU 符号链接替换。
        const currentParent = await this.locate(loc.rootReal, dirParts, true, false);
        if (!samePath(currentParent, parentAbs)) throw new Error('输出路径已改变');
        const target = join(parentAbs, candidateName);
        const existing = await lookup(target);
        if (existing) {
          if (!autoCopy) {
            const err = Object.assign(new Error('目标文件已存在'), { code: 'EEXIST' });
            throw err;
          }
          continue;
        }
        try {
          await link(temporary, target);
          return {
            path: this.formatDisplay(loc, candidateParts),
            absolutePath: target,
            renamed: attempt > 0,
            originalPath: originalDisplay,
          };
        } catch (error) {
          const code = (error as NodeJS.ErrnoException).code;
          if (code === 'EEXIST') {
            if (!autoCopy) throw error;
            continue;
          }
          // 若底层文件系统不支持硬链接（如 exFAT/FAT32），退回 O_EXCL 原子独占创建。
          if (code === 'EPERM' || code === 'EXDEV' || code === 'ENOTSUP' || code === 'ENOSYS') {
            try {
              await writeFile(target, data, { flag: 'wx', signal });
              return {
                path: this.formatDisplay(loc, candidateParts),
                absolutePath: target,
                renamed: attempt > 0,
                originalPath: originalDisplay,
              };
            } catch (writeErr) {
              if ((writeErr as NodeJS.ErrnoException).code === 'EEXIST' && autoCopy) continue;
              throw writeErr;
            }
          }
          throw error;
        }
      }
      throw new Error(`同名副本数量过多，请换一个输出文件名：${baseName}`);
    } finally {
      await unlink(temporary).catch(() => {});
    }
  }

  /** 兼容旧签名的便捷写入（默认带 -副本 防覆盖，返回最终显示路径）。 */
  async write(path: string, data: Uint8Array, signal?: AbortSignal, exclusive = false): Promise<string> {
    const result = await this.writeSafe(path, data, signal, !exclusive);
    return result.path;
  }

  async extract(path: string, data: Uint8Array, signal?: AbortSignal): Promise<void> {
    try { await this.writeSafe(path, data, signal, false); }
    catch (error) {
      if ((error as NodeJS.ErrnoException).code !== 'EEXIST'
        || !(await this.read(path)).equals(data)) throw error;
    }
  }
}

export async function checkOutput(workspace: Workspace, output: string, extension: string, template?: string): Promise<void> {
  await workspace.validateTargetFile(output);
  if (extname(output).toLowerCase() !== extension) throw new Error(`输出文件须为 ${extension}`);
  if (template && await workspace.isSameTarget(output, template)) {
    throw new Error('输出路径须与模板路径不同');
  }
}

/** 构造同目录下的配套文件名（例如将 `报告-副本.docx` 映射为 `报告-副本.pdf`）。 */
export function siblingPathWithExt(filePath: string, newExt: string): string {
  const dir = dirname(filePath);
  const name = basename(filePath);
  const ext = extname(name);
  const stem = ext ? name.slice(0, -ext.length) : name;
  const nextName = `${stem}${newExt}`;
  if (dir === '.' && !isAbsolute(filePath) && !/^[\\/]/.test(filePath)) return nextName;
  return isAbsolute(filePath) ? join(dir, nextName) : `${dir.replace(/\\/g, '/')}/${nextName}`;
}
