import mammoth from 'mammoth';
import sanitizeHtml from 'sanitize-html';
import { MAX_DOCX_HTML_BYTES } from '../../shared/constants.js';
import type { DocumentMeta, DocxHeading, DocxResponse } from '../../shared/types.js';

const SANITIZE_OPTIONS: sanitizeHtml.IOptions = {
  allowedTags: [
    'h1',
    'h2',
    'h3',
    'h4',
    'h5',
    'h6',
    'p',
    'br',
    'hr',
    'ul',
    'ol',
    'li',
    'strong',
    'b',
    'em',
    'i',
    'u',
    's',
    'del',
    'sub',
    'sup',
    'blockquote',
    'pre',
    'code',
    'table',
    'thead',
    'tbody',
    'tfoot',
    'tr',
    'th',
    'td',
    'a',
    'img',
    'span',
    'div',
  ],
  allowedAttributes: {
    h1: ['id'],
    h2: ['id'],
    h3: ['id'],
    h4: ['id'],
    h5: ['id'],
    h6: ['id'],
    a: ['href', 'title'],
    img: ['src', 'alt', 'title', 'width', 'height'],
    th: ['colspan', 'rowspan'],
    td: ['colspan', 'rowspan'],
  },
  allowedSchemes: ['http', 'https', 'mailto'],
  allowedSchemesByTag: {
    img: ['data'],
  },
  allowProtocolRelative: false,
};

function slugifyHeading(text: string, index: number): string {
  const base = text
    .toLowerCase()
    .replace(/[^a-z0-9\s-]/g, '')
    .trim()
    .replace(/\s+/g, '-')
    .slice(0, 48);
  return base ? `sec-${index}-${base}` : `sec-${index}`;
}

function stripTags(html: string): string {
  return html.replace(/<[^>]+>/g, '').replace(/\s+/g, ' ').trim();
}

export function extractAndAnnotateHeadings(html: string): {
  html: string;
  headings: DocxHeading[];
} {
  const headings: DocxHeading[] = [];
  let counter = 0;

  const annotated = html.replace(
    /<h([1-6])(?:\s[^>]*)?>([\s\S]*?)<\/h\1>/gi,
    (_match, levelStr: string, innerHtml: string) => {
      const level = Number(levelStr);
      const text = stripTags(innerHtml);
      counter += 1;
      const id = slugifyHeading(text, counter);
      if (text) {
        headings.push({ id, level, text });
      }
      return `<h${level} id="${id}">${innerHtml}</h${level}>`;
    },
  );

  return { html: annotated, headings };
}

export function sanitizeDocxHtml(rawHtml: string): {
  html: string;
  headings: DocxHeading[];
  truncated: boolean;
} {
  const clean = sanitizeHtml(rawHtml, SANITIZE_OPTIONS);
  const { html: withIds, headings } = extractAndAnnotateHeadings(clean);

  const byteLen = Buffer.byteLength(withIds, 'utf8');
  if (byteLen <= MAX_DOCX_HTML_BYTES) {
    return { html: withIds, headings, truncated: false };
  }

  // Safely truncate at a tag boundary to stay below the 1 MiB CallToolResult cap.
  const sliced = Buffer.from(withIds, 'utf8')
    .subarray(0, MAX_DOCX_HTML_BYTES)
    .toString('utf8');
  const lastCloseTag = sliced.lastIndexOf('</');
  const safeSlice = lastCloseTag > 0 ? sliced.slice(0, lastCloseTag) : sliced;

  return {
    html: `${safeSlice}<p class="docx-truncated-notice"><em>[Document preview truncated to stay within MCP message size limits.]</em></p>`,
    headings,
    truncated: true,
  };
}

export async function convertDocxToHtml(doc: DocumentMeta): Promise<DocxResponse> {
  const result = await mammoth.convertToHtml(
    { path: doc.path },
    {
      convertImage: mammoth.images.imgElement(async (image) => {
        const base64 = await image.read('base64');
        return {
          src: `data:${image.contentType};base64,${base64}`,
        };
      }),
    },
  );

  const { html, headings, truncated } = sanitizeDocxHtml(result.value);
  const warnings = result.messages
    .filter((msg) => msg.type === 'warning')
    .map((msg) => msg.message)
    .slice(0, 10);

  return {
    path: doc.path,
    fileName: doc.fileName,
    html,
    headings,
    warnings,
    truncated,
  };
}
