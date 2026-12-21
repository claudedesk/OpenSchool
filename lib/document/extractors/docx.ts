import JSZip from 'jszip';

import { MaterialExtractionError } from '@/lib/server/material-extraction/errors';
import {
  parseXml,
  type SafeXmlNode,
} from '../../../packages/@openmaic/importer/src/parser/XmlParser';
import type { DocumentExtractorProvider } from '../types';
import { getDocumentExtractorManifestEntry } from './manifest';

/** Only text parts are inflated; each must stay under this size once unpacked. */
const MAX_PART_BYTES = 64 * 1024 * 1024;
const MAX_HEADING_LEVEL = 6;

interface ParagraphStyle {
  basedOn?: string;
  headingLevel?: number;
  numId?: string;
  listLevel?: number;
}

interface ListLevel {
  bullet: boolean;
  start: number;
}

interface NoteReference {
  kind: 'footnote' | 'endnote';
  id: string;
  label: string;
}

async function readPart(zip: JSZip, path: string): Promise<SafeXmlNode | undefined> {
  const file = zip.file(path);
  if (!file) return undefined;
  const size = (file as unknown as { _data?: { uncompressedSize?: number } })._data
    ?.uncompressedSize;
  if (size !== undefined && size > MAX_PART_BYTES) {
    throw new Error(`The Word file is too large to read: ${path} unpacks to ${size} bytes.`);
  }
  return parseXml(await file.async('string'));
}

/** The main document part named by the package, which is not always word/document.xml. */
async function mainDocumentPath(zip: JSZip): Promise<string> {
  const rels = await readPart(zip, '_rels/.rels');
  const target = rels
    ?.children('Relationship')
    .find((rel) => rel.attr('Type')?.endsWith('/officeDocument'))
    ?.attr('Target');
  return target?.replace(/^\//, '') || 'word/document.xml';
}

/** An on/off property: present without a value means on. */
function isOn(node: SafeXmlNode): boolean {
  return node.exists() && !['0', 'false', 'off'].includes(node.attr('w:val') ?? '');
}

function readStyles(root: SafeXmlNode | undefined): Map<string, ParagraphStyle> {
  const styles = new Map<string, ParagraphStyle>();
  for (const style of root?.children('style') ?? []) {
    const id = style.attr('w:styleId');
    if (!id) continue;
    const properties = style.child('pPr');
    const name = style.child('name').attr('w:val')?.toLowerCase() ?? '';
    const outline = properties.child('outlineLvl').numAttr('w:val');
    const named = /^heading (\d)$/.exec(name)?.[1];
    styles.set(id, {
      basedOn: style.child('basedOn').attr('w:val'),
      headingLevel:
        name === 'title'
          ? 1
          : named
            ? Number(named)
            : outline === undefined
              ? undefined
              : outline + 1,
      numId: properties.child('numPr').child('numId').attr('w:val'),
      listLevel: properties.child('numPr').child('ilvl').numAttr('w:val'),
    });
  }
  return styles;
}

/** A style's own value, or the nearest one it inherits through `basedOn`. */
function inherited<K extends keyof ParagraphStyle>(
  styles: Map<string, ParagraphStyle>,
  styleId: string | undefined,
  key: K,
): ParagraphStyle[K] {
  const seen = new Set<string>();
  for (let id = styleId; id && !seen.has(id); id = styles.get(id)?.basedOn) {
    seen.add(id);
    const value = styles.get(id)?.[key];
    if (value !== undefined) return value;
  }
  return undefined;
}

function readNumbering(root: SafeXmlNode | undefined): Map<string, Map<number, ListLevel>> {
  const abstract = new Map<string, Map<number, ListLevel>>();
  for (const definition of root?.children('abstractNum') ?? []) {
    const levels = new Map<number, ListLevel>();
    for (const level of definition.children('lvl')) {
      levels.set(level.numAttr('w:ilvl') ?? 0, {
        bullet: ['bullet', 'none'].includes(level.child('numFmt').attr('w:val') ?? ''),
        start: level.child('start').numAttr('w:val') ?? 1,
      });
    }
    abstract.set(definition.attr('w:abstractNumId') ?? '', levels);
  }
  const lists = new Map<string, Map<number, ListLevel>>();
  for (const list of root?.children('num') ?? []) {
    const levels = new Map(abstract.get(list.child('abstractNumId').attr('w:val') ?? ''));
    for (const override of list.children('lvlOverride')) {
      const index = override.numAttr('w:ilvl') ?? 0;
      const start = override.child('startOverride').numAttr('w:val');
      if (start !== undefined) {
        levels.set(index, { bullet: levels.get(index)?.bullet ?? false, start });
      }
    }
    lists.set(list.attr('w:numId') ?? '', levels);
  }
  return lists;
}

export const docxDocumentExtractorProvider: DocumentExtractorProvider = {
  ...getDocumentExtractorManifestEntry('local-docx')!,
  async extract({ buffer, fileName, fileSize, mimeType, config }) {
    config.signal?.throwIfAborted();
    const zip = await JSZip.loadAsync(buffer).catch((cause: unknown) => {
      // Word encrypts password-protected files into a container that is not a ZIP.
      throw new Error(
        'This file could not be opened as a Word document. It may be damaged or password-protected.',
        { cause },
      );
    });
    const documentPath = await mainDocumentPath(zip);
    const folder = documentPath.slice(0, documentPath.lastIndexOf('/') + 1);
    const [document, stylesRoot, numberingRoot, footnotes, endnotes] = await Promise.all(
      [
        documentPath,
        `${folder}styles.xml`,
        `${folder}numbering.xml`,
        `${folder}footnotes.xml`,
        `${folder}endnotes.xml`,
      ].map((path) => readPart(zip, path)),
    );
    config.signal?.throwIfAborted();
    const body = document?.child('body');
    if (!body?.exists()) throw new Error('The file is missing the required Word document part.');

    const { ommlToLatexJs } =
      await import('../../../packages/@openmaic/importer/src/utils/ommlToLatex');
    const styles = readStyles(stylesRoot);
    const lists = readNumbering(numberingRoot);
    const counters = new Map<string, number[]>();
    const notes: NoteReference[] = [];

    function mathText(node: SafeXmlNode, delimiter: '$' | '$$'): string {
      const latex = ommlToLatexJs(node.element!.toString());
      return latex ? `${delimiter}${latex}${delimiter}` : '[Equation could not be extracted]';
    }

    function noteMarker(kind: NoteReference['kind'], id: string | undefined): string {
      if (!id) return '';
      const known = notes.find((note) => note.kind === kind && note.id === id);
      if (known) return `[^${known.label}]`;
      const label = String(notes.length + 1);
      notes.push({ kind, id, label });
      return `[^${label}]`;
    }

    /** Text boxes sit inside a drawing, in the middle of the paragraph that anchors them. */
    function textBoxes(node: SafeXmlNode): string[] {
      if (node.localName === 'txbxContent') return blockTexts(node);
      return node
        .allChildren()
        .flatMap((child) =>
          child.localName === 'AlternateContent' ? alternate(child, textBoxes) : textBoxes(child),
        );
    }

    /** Word writes the same content twice for older readers: take one of them. */
    function alternate(node: SafeXmlNode, read: (branch: SafeXmlNode) => string[]): string[] {
      const choice = read(node.child('Choice'));
      return choice.length ? choice : read(node.child('Fallback'));
    }

    function runText(run: SafeXmlNode, boxes: string[]): string {
      const properties = run.child('rPr');
      if (isOn(properties.child('vanish'))) return '';
      let text = '';
      for (const node of run.allChildren()) {
        switch (node.localName) {
          case 't':
            text += node.text();
            break;
          case 'tab':
            text += '\t';
            break;
          case 'br':
          case 'cr':
            text += '\n';
            break;
          case 'noBreakHyphen':
            text += '-';
            break;
          case 'footnoteReference':
          case 'endnoteReference':
            text += noteMarker(
              node.localName === 'footnoteReference' ? 'footnote' : 'endnote',
              node.attr('w:id'),
            );
            break;
          case 'AlternateContent':
            boxes.push(...alternate(node, textBoxes));
            break;
          case 'drawing':
          case 'pict':
          case 'object':
            boxes.push(...textBoxes(node));
            break;
        }
      }
      const position = properties.child('vertAlign').attr('w:val');
      const marker = position === 'superscript' ? '^' : position === 'subscript' ? '_' : '';
      return marker && text.trim() && !text.startsWith('[^') ? `${marker}{${text.trim()}}` : text;
    }

    function inlineText(parent: SafeXmlNode, boxes: string[]): string {
      return parent
        .allChildren()
        .map((node) => {
          switch (node.localName) {
            case 'r':
              return runText(node, boxes);
            case 'oMath':
              return mathText(node, '$');
            case 'oMathPara':
              return node
                .children('oMath')
                .map((math) => mathText(math, '$$'))
                .join('\n');
            case 'AlternateContent': {
              return alternate(node, (branch) => [inlineText(branch, boxes)].filter(Boolean)).join(
                '',
              );
            }
            // Tracked deletions and the old place of moved text are not part of the document.
            case 'del':
            case 'moveFrom':
            case 'pPr':
              return '';
            // Links, fields, tracked insertions and content controls wrap ordinary runs.
            default:
              return inlineText(node, boxes);
          }
        })
        .join('');
    }

    function listMarker(numId: string, level: number): string {
      const definition = lists.get(numId);
      if (!definition) return '';
      const indent = '  '.repeat(level);
      const own = definition.get(level);
      if (own?.bullet) return `${indent}- `;
      const counts = counters.get(numId) ?? [];
      counts[level] = (counts[level] ?? (own?.start ?? 1) - 1) + 1;
      // A new item restarts the levels nested under it.
      counts.length = level + 1;
      counters.set(numId, counts);
      return `${indent}${counts[level]}. `;
    }

    function paragraphTexts(paragraph: SafeXmlNode): string[] {
      const boxes: string[] = [];
      const text = inlineText(paragraph, boxes).trim();
      if (!text) return boxes;

      const properties = paragraph.child('pPr');
      const styleId = properties.child('pStyle').attr('w:val');
      const outline = properties.child('outlineLvl').numAttr('w:val');
      const heading =
        outline === undefined ? inherited(styles, styleId, 'headingLevel') : outline + 1;
      // Outline level 9 is Word's "body text".
      if (heading !== undefined && heading <= 9) {
        const marks = '#'.repeat(Math.min(Math.max(heading, 1), MAX_HEADING_LEVEL));
        return [`${marks} ${text.replace(/\s+/g, ' ')}`, ...boxes];
      }

      const numbering = properties.child('numPr');
      const numId =
        numbering.child('numId').attr('w:val') ?? inherited(styles, styleId, 'numId') ?? '0';
      const level = Math.min(
        Math.max(
          numbering.child('ilvl').numAttr('w:val') ?? inherited(styles, styleId, 'listLevel') ?? 0,
          0,
        ),
        8,
      );
      return [(numId === '0' ? '' : listMarker(numId, level)) + text, ...boxes];
    }

    function tableText(table: SafeXmlNode): string {
      const rows = (parent: SafeXmlNode): SafeXmlNode[] =>
        unwrapped(parent).flatMap((node) => (node.localName === 'tr' ? [node] : []));
      return rows(table)
        .map((row) =>
          unwrapped(row)
            .filter((node) => node.localName === 'tc')
            .map((cell) => blockTexts(cell).join(' ').replace(/\s+/g, ' ').trim()),
        )
        .filter((cells) => cells.some(Boolean))
        .map((cells) => cells.join(' | '))
        .join('\n');
    }

    /** Child nodes with content controls and tracked-change wrappers opened up. */
    function unwrapped(parent: SafeXmlNode): SafeXmlNode[] {
      return parent.allChildren().flatMap((node) => {
        switch (node.localName) {
          case 'sdt':
            return unwrapped(node.child('sdtContent'));
          case 'customXml':
          case 'ins':
          case 'moveTo':
            return unwrapped(node);
          default:
            return [node];
        }
      });
    }

    function blockTexts(parent: SafeXmlNode): string[] {
      return unwrapped(parent)
        .flatMap((node) => {
          switch (node.localName) {
            case 'p':
              return paragraphTexts(node);
            case 'tbl':
              return [tableText(node)];
            case 'oMathPara':
              return node.children('oMath').map((math) => mathText(math, '$$'));
            case 'AlternateContent':
              return alternate(node, blockTexts);
            default:
              return [];
          }
        })
        .filter(Boolean);
    }

    const paragraphs = blockTexts(body);
    // Reading a note may reference another one, so the list can grow meanwhile.
    for (let index = 0; index < notes.length; index++) {
      const { kind, id, label } = notes[index];
      const note = (kind === 'footnote' ? footnotes : endnotes)
        ?.children(kind)
        .find((candidate) => candidate.attr('w:id') === id);
      const text = note ? blockTexts(note).join(' ') : '';
      if (text) paragraphs.push(`[^${label}]: ${text}`);
    }
    config.signal?.throwIfAborted();

    if (!paragraphs.length) {
      throw new MaterialExtractionError(
        'No text was found in this Word document. Scanned pages need a document service that supports OCR.',
        false,
        { reasonCode: 'no_text_extracted' },
      );
    }

    return {
      metadata: {
        providerId: 'local-docx',
        fileName,
        fileSize: fileSize ?? buffer.length,
        mimeType,
      },
      blocks: [{ id: 'document', type: 'markdown', text: paragraphs.join('\n\n') }],
      assets: [],
    };
  },
};
