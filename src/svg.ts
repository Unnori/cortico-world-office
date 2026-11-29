import { extname } from 'node:path';

export interface RasterizedSvg {
  png: Buffer;
  width: number;
  height: number;
}

const MAX_SVG_BYTES = 16 * 1024 * 1024;
const MAX_RASTER_EDGE = 2000;

export function isSvgImage(data: Buffer, path?: string): boolean {
  if (path && extname(path).toLowerCase() === '.svg') return true;
  const head = data.subarray(0, Math.min(data.length, 1024)).toString('utf8').replace(/^\uFEFF/, '').trimStart();
  if (head.startsWith('<svg')) return true;
  return (head.startsWith('<?xml') || head.startsWith('<!--')) && /<svg[\s>]/i.test(head);
}

/**
 * 将本地 SVG 矢量图光栅化为高清 PNG（2x，边长封顶 2000px），自动加载系统字体以正确显示中文。
 */
export async function rasterizeSvg(data: Buffer): Promise<RasterizedSvg> {
  if (data.length === 0) throw new Error('SVG 图片为空文件');
  if (data.length > MAX_SVG_BYTES) throw new Error('SVG 文件超过 16 MiB 限制');
  const source = data.toString('utf8').replace(/^\uFEFF/, '');
  if (/<!(?:DOCTYPE|ENTITY)/i.test(source)) {
    throw new Error('不支持包含 DTD/ENTITY 声明的 SVG 文件');
  }
  if (!/<svg[\s>]/i.test(source)) {
    throw new Error('文件内容不是有效的 SVG 矢量图');
  }

  const { Resvg } = await import('@resvg/resvg-js');
  const font = {
    loadSystemFonts: true,
    defaultFontFamily: process.platform === 'win32' ? 'Microsoft YaHei' : 'sans-serif',
  };

  // 先探测原始尺寸，再决定高清倍率，避免超大 SVG 占满内存。
  const probe = new Resvg(source, { font });
  const naturalWidth = probe.width;
  const naturalHeight = probe.height;
  if (!naturalWidth || !naturalHeight || !Number.isFinite(naturalWidth) || !Number.isFinite(naturalHeight)) {
    throw new Error('SVG 缺少有效尺寸（请提供 width/height 或 viewBox）');
  }
  const longest = Math.max(naturalWidth, naturalHeight);
  const scale = longest * 2 <= MAX_RASTER_EDGE ? 2 : Math.max(1, MAX_RASTER_EDGE / longest);

  const renderer = scale === 1
    ? probe
    : new Resvg(source, {
      font,
      fitTo: { mode: 'zoom', value: scale },
    });
  const rendered = renderer.render();
  const png = Buffer.from(rendered.asPng());
  if (!png.length) throw new Error('SVG 转 PNG 失败');
  return { png, width: rendered.width, height: rendered.height };
}
