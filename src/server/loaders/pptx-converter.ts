import crypto from 'node:crypto';
import { execFile } from 'node:child_process';
import fs from 'node:fs';
import fsp from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { promisify } from 'node:util';
import JSZip from 'jszip';
import type { DocumentMeta, DocxPrepareResponse, PptxPrepareResponse } from '../../shared/types.js';

const execFileAsync = promisify(execFile);

let cachedSofficePath: string | null | undefined;

export function findLibreOfficeBinary(): string | null {
  if (cachedSofficePath !== undefined) {
    return cachedSofficePath;
  }

  const candidates: string[] = [];
  if (process.env.AGY_DOC_VIEWER_SOFFICE_PATH) {
    candidates.push(process.env.AGY_DOC_VIEWER_SOFFICE_PATH);
  }

  if (process.platform === 'win32') {
    candidates.push(
      'C:\\Program Files\\LibreOffice\\program\\soffice.exe',
      'C:\\Program Files (x86)\\LibreOffice\\program\\soffice.exe',
    );
  } else if (process.platform === 'darwin') {
    candidates.push('/Applications/LibreOffice.app/Contents/MacOS/soffice');
  } else {
    candidates.push('/usr/bin/soffice', '/usr/local/bin/soffice', '/snap/bin/libreoffice');
  }

  for (const candidate of candidates) {
    if (candidate && fs.existsSync(candidate)) {
      cachedSofficePath = candidate;
      return candidate;
    }
  }

  cachedSofficePath = null;
  return null;
}

export function getOfficeCachePdfPath(
  doc: DocumentMeta,
  subdir: 'pptx-pdf' | 'docx-pdf',
  dataDir?: string,
): string {
  const baseDir = dataDir
    ? path.join(dataDir, 'cache', subdir)
    : path.join(os.tmpdir(), 'agy-doc-viewer-cache', subdir);
  const hash = crypto
    .createHash('sha256')
    .update(`${doc.path}|${doc.sizeBytes}|${doc.modifiedAt}`)
    .digest('hex')
    .slice(0, 24);
  return path.join(baseDir, `${hash}.pdf`);
}

export function getPptxCachePdfPath(doc: DocumentMeta, dataDir?: string): string {
  return getOfficeCachePdfPath(doc, 'pptx-pdf', dataDir);
}

export function getDocxCachePdfPath(doc: DocumentMeta, dataDir?: string): string {
  return getOfficeCachePdfPath(doc, 'docx-pdf', dataDir);
}

async function convertOfficeToCachedPdf(
  doc: DocumentMeta,
  targetPdf: string,
  disableLibreOffice = false,
): Promise<boolean> {
  const soffice = disableLibreOffice ? null : findLibreOfficeBinary();
  if (!soffice) {
    return false;
  }
  if (fs.existsSync(targetPdf)) {
    return true;
  }

  try {
    const outDir = path.dirname(targetPdf);
    await fsp.mkdir(outDir, { recursive: true });
    const tempOutDir = await fsp.mkdtemp(path.join(outDir, 'conv-'));
    try {
      await execFileAsync(
        soffice,
        ['--headless', '--convert-to', 'pdf', '--outdir', tempOutDir, doc.path],
        { timeout: 30_000 },
      );

      const generatedFiles = await fsp.readdir(tempOutDir);
      const pdfFile = generatedFiles.find((f) => f.toLowerCase().endsWith('.pdf'));
      if (pdfFile) {
        await fsp.rename(path.join(tempOutDir, pdfFile), targetPdf);
        return true;
      }
    } finally {
      await fsp.rm(tempOutDir, { recursive: true, force: true });
    }
  } catch {
    // Graceful fallback to native client renderer.
  }

  return false;
}

function decodeXmlEntities(text: string): string {
  return text
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'");
}

/**
 * Extracts speaker notes per 1-based slide index from a .pptx archive.
 */
export async function extractPptxSpeakerNotes(pptxPath: string): Promise<Record<string, string>> {
  const notesBySlide: Record<string, string> = {};
  try {
    const buffer = await fsp.readFile(pptxPath);
    const zip = await JSZip.loadAsync(buffer);
    const noteFiles = Object.keys(zip.files).filter((name) =>
      /^ppt\/notesSlides\/notesSlide\d+\.xml$/i.test(name),
    );

    for (const fileName of noteFiles) {
      const match = fileName.match(/notesSlide(\d+)\.xml$/i);
      if (!match) continue;
      const slideNum = match[1];
      const xml = await zip.files[fileName].async('text');

      // Extract text runs inside paragraphs (<a:p> ... <a:t>...</a:t> ... </a:p>)
      const paragraphs: string[] = [];
      const pMatches = xml.match(/<a:p\b[\s\S]*?<\/a:p>/g) ?? [];
      for (const pXml of pMatches) {
        const runs = Array.from(pXml.matchAll(/<a:t[^>]*>([\s\S]*?)<\/a:t>/g)).map((m) =>
          decodeXmlEntities(m[1]),
        );
        const line = runs.join('').trim();
        // Skip standalone slide number placeholders
        if (line && line !== slideNum) {
          paragraphs.push(line);
        }
      }

      if (paragraphs.length > 0) {
        notesBySlide[slideNum] = paragraphs.join('\n');
      }
    }
  } catch {
    // Non-fatal: slides still render even if speaker notes cannot be parsed.
  }
  return notesBySlide;
}

/**
 * Hybrid PPTX preparation:
 * - Extracts speaker notes.
 * - If LibreOffice (soffice) is installed, converts the deck to a cached PDF for
 *   near-100% visual fidelity.
 * - Otherwise returns renderMode: 'native' so the UI renders slides purely in JS/TS.
 */
export async function preparePptx(
  doc: DocumentMeta,
  dataDir?: string,
  disableLibreOffice = false,
): Promise<PptxPrepareResponse> {
  const notesBySlide = await extractPptxSpeakerNotes(doc.path);
  const targetPdf = getPptxCachePdfPath(doc, dataDir);
  const converted = await convertOfficeToCachedPdf(doc, targetPdf, disableLibreOffice);

  return {
    path: doc.path,
    fileName: doc.fileName,
    renderMode: converted ? 'pdf' : 'native',
    notesBySlide,
  };
}

/**
 * Hybrid DOCX preparation:
 * - If LibreOffice (soffice) is installed, converts the DOCX to a cached PDF for
 *   exact Word-like page breaks, headers, footers, and margins.
 * - Otherwise returns renderMode: 'native' so the UI renders with docx-preview + visual page breaks.
 */
export async function prepareDocx(
  doc: DocumentMeta,
  dataDir?: string,
  disableLibreOffice = false,
): Promise<DocxPrepareResponse> {
  const targetPdf = getDocxCachePdfPath(doc, dataDir);
  const converted = await convertOfficeToCachedPdf(doc, targetPdf, disableLibreOffice);

  return {
    path: doc.path,
    fileName: doc.fileName,
    renderMode: converted ? 'pdf' : 'native',
  };
}
