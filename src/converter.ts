import { execFile } from 'node:child_process';
import { createHash, randomUUID } from 'node:crypto';
import { existsSync } from 'node:fs';
import { mkdir, readdir, readFile, rename, rm, stat, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { promisify } from 'node:util';
import type { ConverterPreference } from './config.ts';

const execFileAsync = promisify(execFile);

export type ConversionTarget = 'docx' | 'pptx' | 'pdf';
export type ConverterBackendName = 'libreoffice' | 'office' | 'wps' | 'custom';

export interface ConversionRequest {
  data: Uint8Array;
  sourceExt: string;
  target: ConversionTarget;
  signal?: AbortSignal;
}

export type ConversionResult =
  | { ok: true; data: Buffer; backend: ConverterBackendName; cached: boolean }
  | { ok: false; reason: string; unavailable: boolean };

export interface CustomConverterFn {
  (req: ConversionRequest): Promise<{ data: Uint8Array; backend?: ConverterBackendName } | null>;
}

export interface ConverterOptions {
  cacheDir?: string;
  getPreference?: () => ConverterPreference;
  getSofficePath?: () => string;
  /** 仅用于测试或自定义宿主注入转换器。 */
  customConverter?: CustomConverterFn;
  timeoutMs?: number;
}

const DEFAULT_TIMEOUT_MS = 45_000;
const MAX_CACHE_FILES = 64;
const KEEP_CACHE_FILES = 48;

const LIBREOFFICE_WINDOWS_PATHS = [
  'C:\\Program Files\\LibreOffice\\program\\soffice.exe',
  'C:\\Program Files (x86)\\LibreOffice\\program\\soffice.exe',
];
const LIBREOFFICE_MAC_PATHS = ['/Applications/LibreOffice.app/Contents/MacOS/soffice'];
const LIBREOFFICE_LINUX_PATHS = ['/usr/bin/soffice', '/usr/local/bin/soffice', '/snap/bin/libreoffice'];

const progIdProbeCache = new Map<string, boolean>();
let pathSofficeCache: string | null | undefined;

async function commandExists(cmd: string): Promise<string | null> {
  const tool = process.platform === 'win32' ? 'where.exe' : 'which';
  try {
    const { stdout } = await execFileAsync(tool, [cmd], { timeout: 4_000, windowsHide: true });
    const first = stdout.split(/\r?\n/).map((line) => line.trim()).find(Boolean);
    return first || null;
  } catch {
    return null;
  }
}

async function resolveSoffice(customPath: string): Promise<string | null> {
  const explicit = customPath.trim();
  if (explicit) {
    return existsSync(explicit) ? explicit : null;
  }
  if (pathSofficeCache !== undefined) return pathSofficeCache;
  const fromPath = await commandExists(process.platform === 'win32' ? 'soffice.exe' : 'soffice');
  if (fromPath) {
    pathSofficeCache = fromPath;
    return fromPath;
  }
  const candidates = process.platform === 'win32'
    ? LIBREOFFICE_WINDOWS_PATHS
    : process.platform === 'darwin'
      ? LIBREOFFICE_MAC_PATHS
      : LIBREOFFICE_LINUX_PATHS;
  const found = candidates.find((p) => existsSync(p)) ?? null;
  pathSofficeCache = found;
  return found;
}

async function hasComProgId(progId: string): Promise<boolean> {
  if (process.platform !== 'win32') return false;
  const cached = progIdProbeCache.get(progId);
  if (cached !== undefined) return cached;
  try {
    await execFileAsync('reg.exe', ['query', `HKCR\\${progId}`], { timeout: 3_000, windowsHide: true });
    progIdProbeCache.set(progId, true);
    return true;
  } catch {
    try {
      await execFileAsync('reg.exe', ['query', `HKLM\\SOFTWARE\\Classes\\${progId}`], { timeout: 3_000, windowsHide: true });
      progIdProbeCache.set(progId, true);
      return true;
    } catch {
      progIdProbeCache.set(progId, false);
      return false;
    }
  }
}

async function runProcess(
  command: string,
  args: string[],
  options: { env?: NodeJS.ProcessEnv; timeoutMs: number; signal?: AbortSignal },
): Promise<void> {
  options.signal?.throwIfAborted();
  await execFileAsync(command, args, {
    env: options.env ?? process.env,
    timeout: options.timeoutMs,
    signal: options.signal,
    windowsHide: true,
    maxBuffer: 2 * 1024 * 1024,
  });
}

async function convertViaLibreOffice(
  soffice: string,
  workDir: string,
  inputFile: string,
  target: ConversionTarget,
  timeoutMs: number,
  signal?: AbortSignal,
): Promise<Buffer> {
  const outDir = join(workDir, 'out');
  const profileDir = join(workDir, 'lo-profile');
  await mkdir(outDir, { recursive: true });
  await mkdir(profileDir, { recursive: true });
  await runProcess(soffice, [
    '--headless',
    '--nologo',
    '--nodefault',
    '--norestore',
    '--nolockcheck',
    `-env:UserInstallation=${pathToFileURL(profileDir).href}`,
    '--convert-to',
    target,
    '--outdir',
    outDir,
    inputFile,
  ], { timeoutMs, signal });

  const files = await readdir(outDir);
  const produced = files.find((name) => name.toLowerCase().endsWith(`.${target}`));
  if (!produced) throw new Error(`LibreOffice 未生成 .${target} 输出`);
  const result = await readFile(join(outDir, produced));
  if (!result.length) throw new Error(`LibreOffice 生成的 .${target} 为空`);
  return result;
}

function buildWordComScript(progIds: readonly string[], target: 'docx' | 'pdf'): string {
  const progIdList = progIds.map((id) => `'${id}'`).join(', ');
  const saveAction = target === 'pdf'
    ? `try { $doc.ExportAsFixedFormat($outPath, 17) } catch { $doc.SaveAs($outPath, 17) }`
    : `try { $doc.SaveAs2($outPath, 16) } catch { $doc.SaveAs($outPath, 16) }`;
  return `
$ErrorActionPreference = 'Stop'
$inPath = $env:OFFICE_IN
$outPath = $env:OFFICE_OUT
$app = $null
$doc = $null
foreach ($progId in @(${progIdList})) {
  try { $app = New-Object -ComObject $progId; break } catch {}
}
if ($app -eq $null) { throw 'COM_UNAVAILABLE' }
try {
  try { $app.Visible = $false } catch {}
  try { $app.DisplayAlerts = 0 } catch {}
  try { $app.AutomationSecurity = 3 } catch {}
  $doc = $app.Documents.Open($inPath, $false, $true, $false, '__cortico_no_pw__')
  ${saveAction}
} finally {
  if ($doc -ne $null) {
    try { $doc.Close($false) } catch {}
    try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($doc) } catch {}
  }
  if ($app -ne $null) {
    try { $app.Quit($false) } catch { try { $app.Quit() } catch {} }
    try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch {}
  }
}
`.trim();
}

function buildPptComScript(progIds: readonly string[]): string {
  const progIdList = progIds.map((id) => `'${id}'`).join(', ');
  return `
$ErrorActionPreference = 'Stop'
$inPath = $env:OFFICE_IN
$outPath = $env:OFFICE_OUT
$app = $null
$pres = $null
foreach ($progId in @(${progIdList})) {
  try { $app = New-Object -ComObject $progId; break } catch {}
}
if ($app -eq $null) { throw 'COM_UNAVAILABLE' }
try {
  try { $app.DisplayAlerts = 1 } catch {}
  try { $app.AutomationSecurity = 3 } catch {}
  $pres = $app.Presentations.Open($inPath, -1, 0, 0)
  $pres.SaveAs($outPath, 24)
} finally {
  if ($pres -ne $null) {
    try { $pres.Close() } catch {}
    try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($pres) } catch {}
  }
  if ($app -ne $null) {
    try { $app.Quit() } catch {}
    try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch {}
  }
}
`.trim();
}

async function convertViaWindowsCom(
  progIds: readonly string[],
  inputFile: string,
  outputFile: string,
  target: ConversionTarget,
  timeoutMs: number,
  signal?: AbortSignal,
): Promise<Buffer> {
  const script = target === 'pptx'
    ? buildPptComScript(progIds)
    : buildWordComScript(progIds, target);
  const encoded = Buffer.from(script, 'utf16le').toString('base64');
  await runProcess('powershell.exe', [
    '-NoProfile',
    '-NonInteractive',
    '-ExecutionPolicy',
    'Bypass',
    '-EncodedCommand',
    encoded,
  ], {
    env: { ...process.env, OFFICE_IN: inputFile, OFFICE_OUT: outputFile },
    timeoutMs,
    signal,
  });
  const result = await readFile(outputFile);
  if (!result.length) throw new Error(`COM 转换生成的 .${target} 为空`);
  return result;
}

export class DocumentConverter {
  private readonly cacheDir: string;
  private readonly getPreference: () => ConverterPreference;
  private readonly getSofficePath: () => string;
  private readonly customConverter?: CustomConverterFn;
  private readonly timeoutMs: number;
  private readonly cachedBackends = new Map<string, ConverterBackendName>();

  constructor(options: ConverterOptions = {}) {
    this.cacheDir = options.cacheDir ?? join(tmpdir(), 'cortico-world-office-cache');
    this.getPreference = options.getPreference ?? (() => 'auto');
    this.getSofficePath = options.getSofficePath ?? (() => '');
    this.customConverter = options.customConverter;
    this.timeoutMs = options.timeoutMs ?? DEFAULT_TIMEOUT_MS;
  }

  async convert(req: ConversionRequest): Promise<ConversionResult> {
    req.signal?.throwIfAborted();
    const preference = this.getPreference();
    if (preference === 'none') {
      return { ok: false, unavailable: true, reason: '配置已禁用本地转换器（converter=none）' };
    }

    const hash = createHash('sha256').update(req.data).update(`:${req.sourceExt}:${req.target}:${preference}`).digest('hex').slice(0, 32);
    const cacheFile = join(this.cacheDir, `${hash}.${req.target}`);

    try {
      const cached = await readFile(cacheFile);
      if (cached.length > 0) {
        return { ok: true, data: cached, backend: this.cachedBackends.get(cacheFile) ?? 'custom', cached: true };
      }
    } catch {
      // Cache miss
    }

    if (this.customConverter) {
      try {
        const result = await this.customConverter(req);
        if (!result) {
          return { ok: false, unavailable: true, reason: '未检测到可用的本地文档转换器' };
        }
        const buf = Buffer.from(result.data);
        const backend = result.backend ?? 'custom';
        await this.storeCache(cacheFile, buf, backend);
        return { ok: true, data: buf, backend, cached: false };
      } catch (error) {
        if (req.signal?.aborted) throw error;
        return { ok: false, unavailable: false, reason: error instanceof Error ? error.message : String(error) };
      }
    }

    const backends = await this.selectBackends(preference, req.target);
    if (!backends.length) {
      return {
        ok: false,
        unavailable: true,
        reason: '未检测到本机 LibreOffice、Microsoft Office 或 WPS 转换器',
      };
    }

    await mkdir(this.cacheDir, { recursive: true });
    const workDir = join(this.cacheDir, `.work-${randomUUID()}`);
    await mkdir(workDir, { recursive: true });

    const safeExt = /^\.[a-z0-9]{1,8}$/i.test(req.sourceExt) ? req.sourceExt.toLowerCase() : '.bin';
    const inputFile = join(workDir, `input${safeExt}`);
    await writeFile(inputFile, req.data);

    const errors: string[] = [];
    try {
      for (const candidate of backends) {
        req.signal?.throwIfAborted();
        const attemptDir = join(workDir, candidate.backend);
        await mkdir(attemptDir, { recursive: true });
        const outputFile = join(attemptDir, `output.${req.target}`);
        try {
          const converted = candidate.kind === 'libreoffice'
            ? await convertViaLibreOffice(candidate.soffice, attemptDir, inputFile, req.target, this.timeoutMs, req.signal)
            : await convertViaWindowsCom(candidate.progIds, inputFile, outputFile, req.target, this.timeoutMs, req.signal);

          await this.storeCache(cacheFile, converted, candidate.backend);
          return { ok: true, data: converted, backend: candidate.backend, cached: false };
        } catch (error) {
          if (req.signal?.aborted) throw error;
          const detail = error instanceof Error ? error.message.split(/\r?\n/, 1)[0] : String(error);
          errors.push(`${candidate.backend}: ${detail}`);
        }
      }
      return { ok: false, unavailable: false, reason: `本地转换失败（${errors.join('；')}）` };
    } finally {
      await rm(workDir, { recursive: true, force: true }).catch(() => {});
    }
  }

  private async storeCache(cacheFile: string, data: Buffer, backend: ConverterBackendName): Promise<void> {
    await mkdir(this.cacheDir, { recursive: true }).catch(() => {});
    const stage = join(this.cacheDir, `.cache-${randomUUID()}.tmp`);
    try {
      await writeFile(stage, data);
      await rename(stage, cacheFile).catch(async () => { await rm(stage, { force: true }); });
      this.cachedBackends.set(cacheFile, backend);
      void this.pruneCache();
    } catch {
      await rm(stage, { force: true }).catch(() => {});
    }
  }

  private async selectBackends(
    preference: ConverterPreference,
    target: ConversionTarget,
  ): Promise<Array<
    | { kind: 'libreoffice'; backend: 'libreoffice'; soffice: string }
    | { kind: 'com'; backend: 'office' | 'wps'; progIds: readonly string[] }
  >> {
    const order: Array<'libreoffice' | 'office' | 'wps'> = preference === 'auto'
      ? ['libreoffice', 'office', 'wps']
      : preference === 'libreoffice'
        ? ['libreoffice']
        : preference === 'office'
          ? ['office']
          : ['wps'];

    const result: Array<
      | { kind: 'libreoffice'; backend: 'libreoffice'; soffice: string }
      | { kind: 'com'; backend: 'office' | 'wps'; progIds: readonly string[] }
    > = [];

    for (const item of order) {
      if (item === 'libreoffice') {
        const soffice = await resolveSoffice(this.getSofficePath());
        if (soffice) result.push({ kind: 'libreoffice', backend: 'libreoffice', soffice });
      } else if (item === 'office' && process.platform === 'win32') {
        const progId = target === 'pptx' ? 'PowerPoint.Application' : 'Word.Application';
        if (await hasComProgId(progId)) result.push({ kind: 'com', backend: 'office', progIds: [progId] });
      } else if (item === 'wps' && process.platform === 'win32') {
        const progIds = target === 'pptx'
          ? ['KWPP.Application', 'WPP.Application']
          : ['KWPS.Application', 'WPS.Application'];
        const available: string[] = [];
        for (const id of progIds) if (await hasComProgId(id)) available.push(id);
        if (available.length) result.push({ kind: 'com', backend: 'wps', progIds: available });
      }
    }
    return result;
  }

  private async pruneCache(): Promise<void> {
    try {
      const names = (await readdir(this.cacheDir)).filter((name) => !name.startsWith('.'));
      if (names.length <= MAX_CACHE_FILES) return;
      const entries = await Promise.all(names.map(async (name) => {
        const full = join(this.cacheDir, name);
        const info = await stat(full).catch(() => null);
        return info ? { full, mtime: info.mtimeMs } : null;
      }));
      const sorted = entries.filter((item): item is { full: string; mtime: number } => item !== null)
        .sort((a, b) => b.mtime - a.mtime);
      for (const stale of sorted.slice(KEEP_CACHE_FILES)) {
        await rm(stale.full, { force: true }).catch(() => {});
      }
    } catch {
      // Best effort cache cleanup
    }
  }
}

export function backendLabel(backend: ConverterBackendName): string {
  switch (backend) {
    case 'libreoffice': return 'LibreOffice';
    case 'office': return 'Microsoft Office';
    case 'wps': return 'WPS';
    case 'custom': return '本地转换器';
  }
}
