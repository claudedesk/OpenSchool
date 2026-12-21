import {
  Document,
  FootnoteReferenceRun,
  HeadingLevel,
  Packer,
  Paragraph,
  Table,
  TableCell,
  TableRow,
  TextRun,
} from 'docx';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { extractDocument, selectDocumentExtractorProvider } from '@/lib/document';
import { DOCUMENT_MIME_TYPES } from '@/lib/document/mime';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const M = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

const run = (text: string, properties = '') =>
  `<w:r>${properties && `<w:rPr>${properties}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const paragraph = (content: string, properties = '') =>
  `<w:p>${properties && `<w:pPr>${properties}</w:pPr>`}${content}</w:p>`;

async function rawDocx(body: string, parts: Record<string, string> = {}): Promise<Buffer> {
  const zip = new JSZip();
  zip.file(
    'word/document.xml',
    `<w:document xmlns:w="${W}" xmlns:m="${M}" xmlns:mc="${MC}"><w:body>${body}</w:body></w:document>`,
  );
  for (const [path, xml] of Object.entries(parts)) zip.file(path, xml);
  return zip.generateAsync({ type: 'nodebuffer' });
}

async function extract(buffer: Buffer, signal?: AbortSignal) {
  return extractDocument({
    buffer,
    fileName: 'lesson.docx',
    mimeType: DOCUMENT_MIME_TYPES.docx,
    config: { providerId: 'local-docx', ...(signal ? { signal } : {}) },
  });
}

const textOf = async (buffer: Buffer) =>
  (await extract(buffer)).blocks.map((block) => block.text).join('\n\n');

describe('local Word extraction', () => {
  it('is the default for DOCX text, while OCR still goes to a service', () => {
    const mimeType = DOCUMENT_MIME_TYPES.docx;
    expect(selectDocumentExtractorProvider({ mimeType }).id).toBe('local-docx');
    expect(
      selectDocumentExtractorProvider({ mimeType, requiredCapabilities: { ocr: true } }).id,
    ).toBe('mineru');
  });

  it('reads headings, lists, tables and footnotes in document order', async () => {
    const cell = (text: string) => new TableCell({ children: [new Paragraph(text)] });
    const buffer = await Packer.toBuffer(
      new Document({
        numbering: {
          config: [{ reference: 'steps', levels: [{ level: 0, format: 'decimal', text: '%1.' }] }],
        },
        footnotes: { 1: { children: [new Paragraph('Measured in 2024.')] } },
        sections: [
          {
            children: [
              new Paragraph({ text: 'The water cycle', heading: HeadingLevel.HEADING_1 }),
              new Paragraph({
                children: [new TextRun('Water evaporates'), new FootnoteReferenceRun(1)],
              }),
              new Paragraph({ text: 'Heat', numbering: { reference: 'steps', level: 0 } }),
              new Paragraph({ text: 'Cool', numbering: { reference: 'steps', level: 0 } }),
              new Paragraph({ text: 'Rain', bullet: { level: 0 } }),
              new Table({
                rows: [
                  new TableRow({ children: [cell('Term'), cell('Meaning')] }),
                  new TableRow({ children: [cell('Vapor'), cell('Gas')] }),
                ],
              }),
              new Paragraph('The end'),
            ],
          },
        ],
      }),
    );
    const artifact = await extract(buffer);
    expect(artifact.metadata).toMatchObject({
      providerId: 'local-docx',
      fileName: 'lesson.docx',
      fileSize: buffer.length,
    });
    expect(artifact.blocks[0].text).toBe(
      [
        '# The water cycle',
        'Water evaporates[^1]',
        '1. Heat',
        '2. Cool',
        '- Rain',
        'Term | Meaning\nVapor | Gas',
        'The end',
        '[^1]: Measured in 2024.',
      ].join('\n\n'),
    );
  });

  it('keeps tracked insertions and links, and drops deletions and hidden text', async () => {
    const text = await textOf(
      await rawDocx(
        paragraph(
          run('Keep ') +
            `<w:ins>${run('added ')}</w:ins>` +
            `<w:del><w:r><w:delText>removed</w:delText></w:r></w:del>` +
            `<w:moveFrom>${run('moved away')}</w:moveFrom>` +
            `<w:hyperlink>${run('link')}</w:hyperlink>` +
            run('secret', '<w:vanish/>') +
            run(' shown', '<w:vanish w:val="0"/>'),
        ),
      ),
    );
    expect(text).toBe('Keep added link shown');
  });

  it('reads content controls, and text boxes once', async () => {
    const box = (text: string) => `<w:txbxContent>${paragraph(run(text))}</w:txbxContent>`;
    const text = await textOf(
      await rawDocx(
        `<w:sdt><w:sdtContent>${paragraph(run('In a control'))}</w:sdtContent></w:sdt>` +
          paragraph(
            run('Anchor') +
              `<w:r><mc:AlternateContent><mc:Choice><w:drawing>${box('Boxed')}</w:drawing></mc:Choice>` +
              `<mc:Fallback><w:pict>${box('Boxed')}</w:pict></mc:Fallback></mc:AlternateContent></w:r>`,
          ),
      ),
    );
    expect(text).toBe('In a control\n\nAnchor\n\nBoxed');
  });

  it('preserves scripts and native equations', async () => {
    const math =
      '<m:oMath><m:f><m:num><m:r><m:t>1</m:t></m:r></m:num><m:den><m:r><m:t>2</m:t></m:r></m:den></m:f></m:oMath>';
    const text = await textOf(
      await rawDocx(
        paragraph(run('H') + run('2', '<w:vertAlign w:val="subscript"/>') + run('O is ') + math),
      ),
    );
    expect(text).toMatch(/^H_\{2\}O is \$\\frac\s*\{?1\}?\s*\{?2\}?\$$/);
  });

  it('inherits heading levels and list numbering through styles, restarting nested levels', async () => {
    const level = (index: number) =>
      `<w:lvl w:ilvl="${index}"><w:start w:val="1"/><w:numFmt w:val="decimal"/></w:lvl>`;
    const item = (text: string, index: number) =>
      paragraph(run(text), `<w:numPr><w:ilvl w:val="${index}"/><w:numId w:val="5"/></w:numPr>`);
    const text = await textOf(
      await rawDocx(
        paragraph(run('Custom'), '<w:pStyle w:val="Mine"/>') +
          item('A', 0) +
          item('A1', 1) +
          item('B', 0) +
          item('B1', 1),
        {
          'word/styles.xml': `<w:styles xmlns:w="${W}"><w:style w:styleId="H2"><w:name w:val="heading 2"/></w:style><w:style w:styleId="Mine"><w:name w:val="Mine"/><w:basedOn w:val="H2"/></w:style></w:styles>`,
          'word/numbering.xml': `<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="0">${level(0)}${level(1)}</w:abstractNum><w:num w:numId="5"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
        },
      ),
    );
    expect(text).toBe(['## Custom', '1. A', '  1. A1', '2. B', '  1. B1'].join('\n\n'));
  });

  it('explains a document without text, and refuses files that are not Word documents', async () => {
    await expect(extract(await rawDocx('<w:p/>'))).rejects.toMatchObject({
      reasonCode: 'no_text_extracted',
      retryable: false,
    });
    await expect(extract(Buffer.from('not a zip'))).rejects.toThrow('password-protected');
    const other = await new JSZip().file('a.txt', 'x').generateAsync({ type: 'nodebuffer' });
    await expect(extract(other)).rejects.toThrow('missing the required Word document part');
  });

  it('stops when the caller has gone away', async () => {
    await expect(extract(await rawDocx(''), AbortSignal.abort())).rejects.toThrow();
  });
});
