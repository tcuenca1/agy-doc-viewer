import fs from 'node:fs/promises';
import { DEFAULT_CHUNK_BYTES } from '../../shared/constants.js';
import type { ChunkResponse, DocumentMeta } from '../../shared/types.js';

export interface ReadChunkOptions {
  offset?: number;
  length?: number;
}

/**
 * Reads a bounded binary slice of a validated document and encodes it as Base64.
 * For SVG files, sanitizes dangerous active content before returning chunks.
 */
export async function readDocumentChunk(
  doc: DocumentMeta,
  options: ReadChunkOptions = {},
): Promise<ChunkResponse> {
  const requestedOffset = Math.max(0, Math.floor(options.offset ?? 0));
  const requestedLength = Math.min(
    DEFAULT_CHUNK_BYTES,
    Math.max(1024, Math.floor(options.length ?? DEFAULT_CHUNK_BYTES)),
  );

  if (doc.mimeType === 'image/svg+xml') {
    const rawSvg = await fs.readFile(doc.path, 'utf8');
    const cleanSvgBuffer = Buffer.from(sanitizeSvgMarkup(rawSvg), 'utf8');
    const totalBytes = cleanSvgBuffer.length;
    const clampedOffset = Math.min(requestedOffset, totalBytes);
    const slice = cleanSvgBuffer.subarray(
      clampedOffset,
      Math.min(totalBytes, clampedOffset + requestedLength),
    );
    const nextOffset = clampedOffset + slice.length;
    return {
      path: doc.path,
      mimeType: doc.mimeType,
      offset: clampedOffset,
      length: slice.length,
      totalBytes,
      chunkBase64: slice.toString('base64'),
      hasMore: nextOffset < totalBytes,
      nextOffset,
    };
  }

  const handle = await fs.open(doc.path, 'r');
  try {
    const stat = await handle.stat();
    const totalBytes = stat.size;
    const clampedOffset = Math.min(requestedOffset, totalBytes);
    const bytesToRead = Math.max(0, Math.min(requestedLength, totalBytes - clampedOffset));

    const buffer = Buffer.allocUnsafe(bytesToRead);
    const { bytesRead } = await handle.read(buffer, 0, bytesToRead, clampedOffset);
    const actualSlice = buffer.subarray(0, bytesRead);
    const nextOffset = clampedOffset + bytesRead;

    return {
      path: doc.path,
      mimeType: doc.mimeType,
      offset: clampedOffset,
      length: bytesRead,
      totalBytes,
      chunkBase64: actualSlice.toString('base64'),
      hasMore: nextOffset < totalBytes,
      nextOffset,
    };
  } finally {
    await handle.close();
  }
}

/**
 * Strips script elements, foreignObject, inline event handlers, and javascript: URIs
 * from SVG markup so it can be safely previewed.
 */
export function sanitizeSvgMarkup(svg: string): string {
  return svg
    .replace(/<script[\s\S]*?<\/script>/gi, '')
    .replace(/<foreignObject[\s\S]*?<\/foreignObject>/gi, '')
    .replace(/\son[a-z]+\s*=\s*("[^"]*"|'[^']*'|[^\s>]+)/gi, '')
    .replace(/(href|xlink:href)\s*=\s*(['"])\s*javascript:[^'"]*\2/gi, '');
}
