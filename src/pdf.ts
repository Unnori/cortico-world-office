import { compactText, type Images, type Unit } from './reading.ts';

export async function openPdf(data: Uint8Array) {
  const { getDocumentProxy, getResolvedPDFJS } = await import('unpdf');
  const pdf = await getDocumentProxy(new Uint8Array(data), {
    useSystemFonts: true,
    disableFontFace: true,
    useWorkerFetch: false,
    isOffscreenCanvasSupported: false,
    isImageDecoderSupported: false,
    maxImageSize: 16_000_000,
  });
  const { OPS, ImageKind } = await getResolvedPDFJS();
  type Page = Awaited<ReturnType<typeof pdf.getPage>>;
  type Pixels = { width: number; height: number; kind?: number; data?: Uint8Array | Uint8ClampedArray };
  const imageOps = new Set([OPS.paintImageXObject, OPS.paintInlineImageXObject, OPS.paintImageXObjectRepeat, OPS.paintInlineImageXObjectGroup]);

  async function pageImages(page: Page, sink?: Images) {
    const ops = await page.getOperatorList();
    const keys = new Set<string>();
    const links: string[] = [];
    let count = 0;
    for (const [index, op] of ops.fnArray.entries()) {
      if (!imageOps.has(op)) continue;
      const value = ops.argsArray[index]?.[0];
      if (typeof value === 'string') {
        if (keys.has(value)) continue;
        keys.add(value);
      }
      count++;
      if (!sink) continue;
      const image = typeof value === 'string' ? await new Promise<Pixels | null>((resolve) => {
        (value.startsWith('g_') ? page.commonObjs : page.objs).get(value, resolve);
      }) : value as Pixels | undefined;
      if (!image?.data || !image.width || !image.height) continue;
      const { PNG } = await import('pngjs');
      const { width, height, data, kind } = image;
      const pixelCount = width * height;
      const channels = data.length / pixelCount;
      if (![1, 3, 4].includes(channels) && kind !== ImageKind.GRAYSCALE_1BPP) continue;
      const png = new PNG({ width, height });
      const rgba = png.data;
      for (let p = 0; p < pixelCount; p++) {
        const out = p * 4;
        if (kind === ImageKind.GRAYSCALE_1BPP) {
          const col = p % width;
          const input = Math.floor(p / width) * Math.ceil(width / 8) + Math.floor(col / 8);
          rgba[out] = rgba[out + 1] = rgba[out + 2] = data[input] & (128 >> (col % 8)) ? 255 : 0;
        } else {
          rgba[out] = data[p * channels];
          rgba[out + 1] = channels > 1 ? data[p * channels + 1] : rgba[out];
          rgba[out + 2] = channels > 1 ? data[p * channels + 2] : rgba[out];
        }
        rgba[out + 3] = channels === 4 && kind !== ImageKind.GRAYSCALE_1BPP ? data[p * 4 + 3] : 255;
      }
      links.push(sink.add('page.png', PNG.sync.write(png)));
    }
    return { count, links };
  }

  return {
    async inspect(signal?: AbortSignal) {
      let images = 0;
      for (let i = 1; i <= pdf.numPages; i++) {
        signal?.throwIfAborted();
        const page = await pdf.getPage(i);
        try { images += (await pageImages(page)).count; }
        finally { page.cleanup(); }
      }
      return { pages: pdf.numPages, images };
    },
    async *units(offset: number, limit: number, sink?: Images): AsyncIterable<Unit> {
      for (let i = offset + 1; i <= Math.min(pdf.numPages, offset + limit); i++) {
        const page = await pdf.getPage(i);
        try {
          const text = await page.getTextContent();
          const plain = compactText(
            text.items.flatMap((item) => 'str' in item ? [item.str, item.hasEOL ? '\n' : ''] : []).join(''),
          );
          const pictures = sink ? (await pageImages(page, sink)).links : [];
          const body = [plain, ...pictures].filter(Boolean).join('\n');
          yield { text: body, prefix: body ? `[Page ${i}]\n` : '' };
        } finally {
          page.cleanup();
        }
      }
    },
    close: () => pdf.loadingTask.destroy(),
  };
}
