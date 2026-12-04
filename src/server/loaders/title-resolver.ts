import fsp from 'node:fs/promises';
import JSZip from 'jszip';
import type { DocumentKind } from '../../shared/types.js';

const GENERATED_MEDIA_RE = /^media_\d+_[a-f0-9]+\.[a-z0-9]+$/i;
const MAX_DISPLAY_TITLE_LENGTH = 90;

export function isGeneratedMediaFilename(fileName: string): boolean {
  return GENERATED_MEDIA_RE.test(fileName);
}

function cleanTitle(raw: string | null | undefined): string | null {
  if (!raw) return null;
  const normalized = raw
    .replace(/[\r\n\t]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!normalized || normalized.length < 2) {
    return null;
  }
  if (normalized.length > MAX_DISPLAY_TITLE_LENGTH) {
    return `${normalized.slice(0, MAX_DISPLAY_TITLE_LENGTH - 1).trimEnd()}…`;
  }
  return normalized;
}

function decodeXmlEntities(text: string): string {
  return text
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'");
}

function extractCoreXmlTitle(xml: string): string | null {
  const match = xml.match(/<dc:title[^>]*>([\s\S]*?)<\/dc:title>/i);
  if (!match) return null;
  return cleanTitle(decodeXmlEntities(match[1].replace(/<[^>]+>/g, '')));
}

async function extractDocxTitle(filePath: string): Promise<string | null> {
  try {
    const buffer = await fsp.readFile(filePath);
    const zip = await JSZip.loadAsync(buffer);

    const coreFile = zip.files['docProps/core.xml'];
    if (coreFile) {
      const coreTitle = extractCoreXmlTitle(await coreFile.async('text'));
      if (coreTitle && !isGeneratedMediaFilename(coreTitle)) {
        return coreTitle;
      }
    }

    const docFile = zip.files['word/document.xml'];
    if (docFile) {
      const xml = await docFile.async('text');
      const paragraphs = xml.match(/<w:p\b[\s\S]*?<\/w:p>/g) ?? [];
      for (const pXml of paragraphs.slice(0, 12)) {
        const runs = Array.from(pXml.matchAll(/<w:t[^>]*>([\s\S]*?)<\/w:t>/g)).map((m) =>
          decodeXmlEntities(m[1]),
        );
        const text = cleanTitle(runs.join(''));
        if (text && text.length >= 4) {
          return text;
        }
      }
    }
  } catch {
    // Non-fatal fallback.
  }
  return null;
}

async function extractPptxTitle(filePath: string): Promise<string | null> {
  try {
    const buffer = await fsp.readFile(filePath);
    const zip = await JSZip.loadAsync(buffer);

    const coreFile = zip.files['docProps/core.xml'];
    if (coreFile) {
      const coreTitle = extractCoreXmlTitle(await coreFile.async('text'));
      if (coreTitle && !isGeneratedMediaFilename(coreTitle)) {
        return coreTitle;
      }
    }

    const slide1 = zip.files['ppt/slides/slide1.xml'];
    if (slide1) {
      const xml = await slide1.async('text');
      const paragraphs = xml.match(/<a:p\b[\s\S]*?<\/a:p>/g) ?? [];
      for (const pXml of paragraphs.slice(0, 10)) {
        const runs = Array.from(pXml.matchAll(/<a:t[^>]*>([\s\S]*?)<\/a:t>/g)).map((m) =>
          decodeXmlEntities(m[1]),
        );
        const text = cleanTitle(runs.join(''));
        if (text && text.length >= 4) {
          return text;
        }
      }
    }
  } catch {
    // Non-fatal fallback.
  }
  return null;
}

function decodePdfLiteralString(raw: string): string {
  return raw
    .replace(/\\n/g, ' ')
    .replace(/\\r/g, ' ')
    .replace(/\\t/g, ' ')
    .replace(/\\\(/g, '(')
    .replace(/\\\)/g, ')')
    .replace(/\\\\/g, '\\');
}

function decodePdfHexString(hex: string): string {
  const clean = hex.replace(/\s+/g, '');
  if (clean.length < 4 || clean.length % 2 !== 0) return '';
  const bytes = Buffer.from(clean, 'hex');
  // UTF-16BE BOM (FE FF)
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    let out = '';
    for (let i = 2; i + 1 < bytes.length; i += 2) {
      out += String.fromCharCode((bytes[i] << 8) | bytes[i + 1]);
    }
    return out;
  }
  return bytes.toString('latin1');
}

async function extractPdfTitle(filePath: string): Promise<string | null> {
  const handle = await fsp.open(filePath, 'r');
  try {
    const stat = await handle.stat();
    const sliceLen = Math.min(stat.size, 65_536);
    const headBuf = Buffer.allocUnsafe(sliceLen);
    await handle.read(headBuf, 0, sliceLen, 0);

    let combined = headBuf.toString('latin1');
    if (stat.size > sliceLen) {
      const tailOffset = Math.max(0, stat.size - sliceLen);
      const tailBuf = Buffer.allocUnsafe(stat.size - tailOffset);
      await handle.read(tailBuf, 0, tailBuf.length, tailOffset);
      combined += '\n' + tailBuf.toString('latin1');
    }

    // 1. XMP <dc:title><rdf:Alt><rdf:li ...>Title</rdf:li></rdf:Alt></dc:title>
    const xmpTitle = combined.match(
      /<dc:title[\s\S]*?<rdf:li[^>]*>([\s\S]*?)<\/rdf:li>[\s\S]*?<\/dc:title>/i,
    );
    if (xmpTitle) {
      const title = cleanTitle(decodeXmlEntities(xmpTitle[1]));
      if (title && !isGeneratedMediaFilename(title)) {
        return title;
      }
    }

    // 2. Classic PDF Info dictionary /Title (...) or /Title <FEFF...>
    const literalMatch = combined.match(/\/Title\s*\(([^()\\]*(?:\\.[^()\\]*)*)\)/);
    if (literalMatch) {
      const title = cleanTitle(decodePdfLiteralString(literalMatch[1]));
      if (title && !isGeneratedMediaFilename(title)) {
        return title;
      }
    }

    const hexMatch = combined.match(/\/Title\s*<([0-9a-fA-F\s]+)>/);
    if (hexMatch) {
      const title = cleanTitle(decodePdfHexString(hexMatch[1]));
      if (title && !isGeneratedMediaFilename(title)) {
        return title;
      }
    }
  } catch {
    // Non-fatal fallback.
  } finally {
    await handle.close();
  }
  return null;
}

export async function resolveDocumentDisplayName(
  target: { path: string; fileName: string; kind: DocumentKind; extension?: string },
  explicitTitle?: string,
): Promise<string> {
  const cleanedExplicit = cleanTitle(explicitTitle);
  if (cleanedExplicit) {
    return cleanedExplicit;
  }

  if (!isGeneratedMediaFilename(target.fileName)) {
    return target.fileName;
  }

  let extracted: string | null = null;
  if (target.kind === 'docx') {
    extracted = await extractDocxTitle(target.path);
  } else if (target.kind === 'pptx') {
    extracted = await extractPptxTitle(target.path);
  } else if (target.kind === 'pdf') {
    extracted = await extractPdfTitle(target.path);
  }

  if (extracted) {
    return extracted;
  }

  if (target.kind === 'image') {
    const extLabel = (target.extension ?? '').replace(/^\./, '').toUpperCase() || 'IMG';
    return `Imagen adjunta (${extLabel})`;
  }

  return target.fileName;
}
