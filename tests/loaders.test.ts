import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { readDocumentChunk, sanitizeSvgMarkup } from '../src/server/loaders/chunk-reader.js';
import { sanitizeDocxHtml } from '../src/server/loaders/docx-converter.js';
import { extractPptxSpeakerNotes, preparePptx } from '../src/server/loaders/pptx-converter.js';
import { RecentStore } from '../src/server/loaders/recent-store.js';
import { resolveDocumentDisplayName } from '../src/server/loaders/title-resolver.js';
import type { DocumentMeta } from '../src/shared/types.js';

describe('Loaders & Sanitizers', () => {
  let tempDir: string;

  beforeEach(async () => {
    tempDir = await fs.mkdtemp(path.join(os.tmpdir(), 'agy-doc-viewer-loaders-'));
  });

  afterEach(async () => {
    await fs.rm(tempDir, { recursive: true, force: true });
  });

  it('streams binary files in bounded Base64 chunks', async () => {
    const binPath = path.join(tempDir, 'payload.pdf');
    const source = Buffer.alloc(3500, 0x41);
    source.write('END', 3497);
    await fs.writeFile(binPath, source);

    const doc: DocumentMeta = {
      path: binPath,
      fileName: 'payload.pdf',
      extension: '.pdf',
      kind: 'pdf',
      mimeType: 'application/pdf',
      sizeBytes: source.length,
      modifiedAt: new Date().toISOString(),
    };

    const collected: Buffer[] = [];
    let offset = 0;
    let calls = 0;
    while (true) {
      const chunk = await readDocumentChunk(doc, { offset, length: 1024 });
      calls += 1;
      collected.push(Buffer.from(chunk.chunkBase64, 'base64'));
      offset = chunk.nextOffset;
      if (!chunk.hasMore) break;
    }

    const reconstructed = Buffer.concat(collected);
    expect(calls).toBe(4);
    expect(reconstructed.equals(source)).toBe(true);
  });

  it('sanitizes active scripts and event handlers in SVG files', () => {
    const dirtySvg = `<svg xmlns="http://www.w3.org/2000/svg" onload="alert(1)">
      <script>alert('xss')</script>
      <foreignObject><body>bad</body></foreignObject>
      <a xlink:href="javascript:alert(2)"><rect width="10" height="10" onclick="evil()"/></a>
    </svg>`;

    const clean = sanitizeSvgMarkup(dirtySvg);
    expect(clean).not.toContain('<script');
    expect(clean).not.toContain('foreignObject');
    expect(clean).not.toContain('onload');
    expect(clean).not.toContain('onclick');
    expect(clean).not.toContain('javascript:');
    expect(clean).toContain('<rect');
  });

  it('sanitizes DOCX HTML, extracts headings with IDs, and strips XSS', () => {
    const rawHtml = `
      <h1>Architecture Overview</h1>
      <p>Clean paragraph with <strong>bold</strong> text.</p>
      <script>window.pwned = true;</script>
      <img src="https://evil.example/tracker.png" onerror="alert(1)" />
      <img src="data:image/png;base64,iVBORw0KGgo=" alt="Embedded" />
      <h2>Data Flow</h2>
      <table><thead><tr><th>Step</th></tr></thead><tbody><tr><td>1</td></tr></tbody></table>
    `;

    const result = sanitizeDocxHtml(rawHtml);
    expect(result.truncated).toBe(false);
    expect(result.headings).toHaveLength(2);
    expect(result.headings[0]?.text).toBe('Architecture Overview');
    expect(result.headings[1]?.text).toBe('Data Flow');
    expect(result.html).toContain(`id="${result.headings[0]?.id}"`);
    expect(result.html).toContain('<table>');
    expect(result.html).toContain('data:image/png;base64,');
    expect(result.html).not.toContain('<script');
    expect(result.html).not.toContain('onerror');
    expect(result.html).not.toContain('https://evil.example');
  });

  it('persists, deduplicates, and auto-prunes missing recent documents', async () => {
    const store = new RecentStore(tempDir);
    const pathA = path.join(tempDir, 'a.pdf');
    const pathB = path.join(tempDir, 'b.png');
    await fs.writeFile(pathA, '%PDF-1.4');
    await fs.writeFile(pathB, Buffer.from([0x89, 0x50, 0x4e, 0x47]));

    const docA: DocumentMeta = {
      path: pathA,
      fileName: 'a.pdf',
      extension: '.pdf',
      kind: 'pdf',
      mimeType: 'application/pdf',
      sizeBytes: 120,
      modifiedAt: new Date().toISOString(),
    };
    const docB: DocumentMeta = {
      ...docA,
      path: pathB,
      fileName: 'b.png',
      extension: '.png',
      kind: 'image',
      mimeType: 'image/png',
    };

    await store.record(docA);
    await store.record(docB);
    await store.record(docA);

    const freshStore = new RecentStore(tempDir);
    const list = await freshStore.list();
    expect(list).toHaveLength(2);
    expect(list[0]?.fileName).toBe('a.pdf');
    expect(list[1]?.fileName).toBe('b.png');

    // Delete b.png from disk and verify list() prunes it automatically
    await fs.rm(pathB);
    const pruned = await freshStore.list();
    expect(pruned).toHaveLength(1);
    expect(pruned[0]?.fileName).toBe('a.pdf');
  });

  it('resolves readable titles for uploaded media_* files across DOCX, PPTX, and PDF', async () => {
    // DOCX with core title
    const docxZip = new JSZip();
    docxZip.file(
      'docProps/core.xml',
      '<cp:coreProperties><dc:title>Informe de Laboratorio 3</dc:title></cp:coreProperties>',
    );
    const mediaDocx = path.join(tempDir, 'media_1796426935800_368a1d1d.docx');
    await fs.writeFile(mediaDocx, await docxZip.generateAsync({ type: 'nodebuffer' }));
    expect(
      await resolveDocumentDisplayName({
        path: mediaDocx,
        fileName: path.basename(mediaDocx),
        kind: 'docx',
      }),
    ).toBe('Informe de Laboratorio 3');

    // PPTX with Slide 1 title fallback
    const pptxZip = new JSZip();
    pptxZip.file(
      'ppt/slides/slide1.xml',
      '<p:sld><a:p><a:r><a:t>Arquitectura Hexagonal en Node.js</a:t></a:r></a:p></p:sld>',
    );
    const mediaPptx = path.join(tempDir, 'media_1796426942486_20552208.pptx');
    await fs.writeFile(mediaPptx, await pptxZip.generateAsync({ type: 'nodebuffer' }));
    expect(
      await resolveDocumentDisplayName({
        path: mediaPptx,
        fileName: path.basename(mediaPptx),
        kind: 'pptx',
      }),
    ).toBe('Arquitectura Hexagonal en Node.js');

    // PDF with /Title metadata
    const mediaPdf = path.join(tempDir, 'media_1796426946627_b2c06b8f.pdf');
    await fs.writeFile(mediaPdf, '%PDF-1.4\n1 0 obj << /Title (Manual de Usuario) >> endobj\n%%EOF');
    expect(
      await resolveDocumentDisplayName({
        path: mediaPdf,
        fileName: path.basename(mediaPdf),
        kind: 'pdf',
      }),
    ).toBe('Manual de Usuario');

    // Explicit title takes precedence
    expect(
      await resolveDocumentDisplayName(
        {
          path: mediaPdf,
          fileName: path.basename(mediaPdf),
          kind: 'pdf',
        },
        'Nombre Original.pdf',
      ),
    ).toBe('Nombre Original.pdf');
  });

  it('extracts PPTX speaker notes and prepares native mode when LibreOffice is disabled', async () => {
    const zip = new JSZip();
    zip.file(
      'ppt/notesSlides/notesSlide1.xml',
      `<p:notes><a:p><a:r><a:t>Remember to explain the architecture diagram.</a:t></a:r></a:p><a:p><a:r><a:t>1</a:t></a:r></a:p></p:notes>`,
    );
    const pptxPath = path.join(tempDir, 'deck.pptx');
    await fs.writeFile(pptxPath, await zip.generateAsync({ type: 'nodebuffer' }));

    const notes = await extractPptxSpeakerNotes(pptxPath);
    expect(notes['1']).toBe('Remember to explain the architecture diagram.');

    const doc: DocumentMeta = {
      path: pptxPath,
      fileName: 'deck.pptx',
      extension: '.pptx',
      kind: 'pptx',
      mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      sizeBytes: 256,
      modifiedAt: new Date().toISOString(),
    };
    const prepared = await preparePptx(doc, tempDir, true);
    expect(prepared.renderMode).toBe('native');
    expect(prepared.notesBySlide['1']).toContain('architecture diagram');
  });
});
