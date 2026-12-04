import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { readDocumentChunk, sanitizeSvgMarkup } from '../src/server/loaders/chunk-reader.js';
import { sanitizeDocxHtml } from '../src/server/loaders/docx-converter.js';
import { extractPptxSpeakerNotes, preparePptx } from '../src/server/loaders/pptx-converter.js';
import { RecentStore } from '../src/server/loaders/recent-store.js';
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

  it('persists and deduplicates recent documents', async () => {
    const store = new RecentStore(tempDir);
    const docA: DocumentMeta = {
      path: path.join(tempDir, 'a.pdf'),
      fileName: 'a.pdf',
      extension: '.pdf',
      kind: 'pdf',
      mimeType: 'application/pdf',
      sizeBytes: 120,
      modifiedAt: new Date().toISOString(),
    };
    const docB: DocumentMeta = {
      ...docA,
      path: path.join(tempDir, 'b.png'),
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
