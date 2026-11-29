import type { Element } from '@xmldom/xmldom';
import { all, attribute, child, children, mediaParts, type Package, relationshipId } from './ooxml.ts';
import { compactText, type Images, type Unit } from './reading.ts';

export class Presentation {
  private readonly part: string;
  private readonly slides: string[];

  constructor(private readonly pkg: Package) {
    this.part = pkg.officePart();
    const root = pkg.xml(this.part).documentElement!;
    if (root.localName !== 'presentation') throw new Error('该文件不是 PowerPoint OpenXML 演示文稿');
    const relations = new Map(pkg.relations(this.part).filter((rel) => rel.type === 'slide').map((rel) => [rel.id, rel.part]));
    this.slides = children(child(root, 'sldIdLst'), 'sldId').map((slide) => {
      const part = relations.get(relationshipId(slide));
      if (!part) throw new Error('演示文稿缺少幻灯片关系');
      return part;
    });
  }

  inspect() { return { pages: this.slides.length, images: mediaParts(this.pkg, this.part).length }; }

  *units(offset: number, limit: number, images?: Images): Iterable<Unit> {
    const pkg = this.pkg;
    const read = (part: string, notes = false) => {
      const relationships = new Map(this.pkg.relations(part).filter((rel) => rel.type === 'image').map((rel) => [rel.id, rel.part]));
      const root = this.pkg.xml(part).documentElement!;
      function* walk(node: Element): Iterable<string> {
        if (node.localName === 'AlternateContent') {
          const fallback = child(node, 'Choice') ?? child(node, 'Fallback');
          if (fallback) yield* walk(fallback);
          return;
        }
        if (notes && node.localName === 'sp') {
          const placeholder = all(node, 'ph')[0];
          if (placeholder && attribute(placeholder, 'type') !== 'body') return;
        }
        if (node.localName === 'p' && node.namespaceURI?.includes('drawingml')) {
          const text = compactText([...children(node)].flatMap((item) => item.localName === 'br' ? ['\n']
            : children(item, 't').map((t) => t.textContent ?? '')).join(''));
          if (text) yield text;
          return;
        }
        if (images && node.localName === 'blip') {
          const target = relationships.get(attribute(node, 'embed'));
          if (target) yield images.part(pkg, target);
          return;
        }
        for (const item of children(node)) yield* walk(item);
      }
      const tree = child(child(root, 'cSld'), 'spTree');
      return tree ? [...walk(tree)].join('\n') : '';
    };
    for (let i = offset; i < Math.min(this.slides.length, offset + limit); i++) {
      const part = this.slides[i];
      const notes = this.pkg.relations(part).find((rel) => rel.type === 'notesSlide');
      const noteText = notes ? read(notes.part, true) : '';
      const slideText = read(part);
      const content = slideText + (noteText ? `${slideText ? '\n\n' : ''}[Notes]\n${noteText}` : '');
      yield { text: content, prefix: content ? `[Slide ${i + 1}]\n` : '' };
    }
  }
}
