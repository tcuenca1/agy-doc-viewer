import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { z } from 'zod';
import {
  APP_NAME,
  APP_RESOURCE_MIME,
  APP_RESOURCE_URI,
  APP_VERSION,
  DEFAULT_CHUNK_BYTES,
} from '../shared/constants.js';
import type {
  ChunkResponse,
  DocxPrepareResponse,
  DocxResponse,
  OpenDocumentSuccessPayload,
  OpenLauncherPayload,
  PptxPrepareResponse,
  RecentDocumentsResponse,
  UiPreferences,
} from '../shared/types.js';
import { readDocumentChunk } from './loaders/chunk-reader.js';
import { convertDocxToHtml } from './loaders/docx-converter.js';
import {
  getDocxCachePdfPath,
  getPptxCachePdfPath,
  prepareDocx,
  preparePptx,
} from './loaders/pptx-converter.js';
import { PreferencesStore } from './loaders/preferences-store.js';
import { RecentStore } from './loaders/recent-store.js';
import { resolveDocumentDisplayName } from './loaders/title-resolver.js';
import { loadAppHtml } from './resources/ui-loader.js';
import {
  DocumentAccessError,
  PathValidator,
  type PathValidatorOptions,
} from './security/path-validator.js';

export interface DocViewerServerOptions extends PathValidatorOptions {
  dataDir?: string;
  htmlPath?: string;
}

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KiB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MiB`;
}

function toToolError(error: unknown): {
  isError: true;
  content: Array<{ type: 'text'; text: string }>;
} {
  if (error instanceof DocumentAccessError) {
    return {
      isError: true,
      content: [{ type: 'text', text: `[${error.code}] ${error.message}` }],
    };
  }
  const message = error instanceof Error ? error.message : String(error);
  return {
    isError: true,
    content: [{ type: 'text', text: `Unexpected error: ${message}` }],
  };
}

export function createDocViewerServer(options: DocViewerServerOptions = {}): McpServer {
  const validator = new PathValidator({
    allowedRoots: options.allowedRoots,
    maxFileBytes: options.maxFileBytes,
  });
  const recentStore = new RecentStore(options.dataDir);
  const preferencesStore = new PreferencesStore(options.dataDir);

  const server = new McpServer(
    {
      name: APP_NAME,
      version: APP_VERSION,
    },
    {
      capabilities: {
        resources: {},
        tools: {},
      },
    },
  );

  // 1. Register the self-contained MCP App HTML resource (SEP-1865)
  server.registerResource(
    'agy-doc-viewer-app',
    APP_RESOURCE_URI,
    {
      description: 'Self-contained HTML UI for Agy Doc Viewer (PDF, DOCX, Images).',
      mimeType: APP_RESOURCE_MIME,
      _meta: {
        ui: {
          prefersBorder: false,
        },
      },
    },
    async () => {
      const html = await loadAppHtml({ htmlPath: options.htmlPath });
      return {
        contents: [
          {
            uri: APP_RESOURCE_URI,
            mimeType: APP_RESOURCE_MIME,
            text: html,
          },
        ],
      };
    },
  );

  const handleOpenDocument = async (args: {
    path?: string;
    page?: number;
    title?: string;
  }) => {
    const recent = await recentStore.list();

    if (!args.path || !args.path.trim()) {
      const payload: OpenLauncherPayload = {
        mode: 'launcher',
        recent,
        allowedRoots: validator.allowedRoots,
      };
      return {
        content: [
          {
            type: 'text' as const,
            text: `Opened Doc Viewer launcher (${recent.length} recent document(s)).`,
          },
        ],
        structuredContent: payload,
      };
    }

    try {
      const doc = validator.validate(args.path, args.page);
      doc.displayName = await resolveDocumentDisplayName(doc, args.title);
      const updatedRecent = await recentStore.record(doc);
      const payload: OpenDocumentSuccessPayload = {
        mode: 'document',
        document: doc,
        recent: updatedRecent,
      };

      const label = doc.displayName || doc.fileName;
      const pageHint = doc.initialPage ? ` at page ${doc.initialPage}` : '';
      return {
        content: [
          {
            type: 'text' as const,
            text: `Opened ${doc.kind.toUpperCase()} document "${label}" (${formatBytes(doc.sizeBytes)})${pageHint} from ${doc.path}.`,
          },
        ],
        structuredContent: payload,
      };
    } catch (error) {
      if (error instanceof DocumentAccessError && error.code === 'NOT_FOUND') {
        await recentStore.remove(args.path);
      }
      return toToolError(error);
    }
  };

  // 2. Side pane + Global entrypoint tool (also callable by the agent to drive the pane)
  server.registerTool(
    'open_document',
    {
      title: 'Doc Viewer',
      description:
        'Open a local PDF, DOCX, PPTX, or image file (.pdf, .docx, .pptx, .jpg, .jpeg, .png, .webp, .svg) in Antigravity Doc Viewer. Omit path to open the recent documents launcher.',
      inputSchema: {
        path: z
          .string()
          .optional()
          .describe('Absolute or ~/ local file path to open in the viewer.'),
        page: z
          .number()
          .int()
          .min(1)
          .optional()
          .describe('Optional initial 1-based page number for PDF files.'),
        title: z
          .string()
          .optional()
          .describe(
            'Optional human-readable document title or original filename (useful for uploaded media_* files).',
          ),
      },
      _meta: {
        ui: {
          resourceUri: APP_RESOURCE_URI,
        },
        'com.google.antigravity/ui': {
          entrypoints: [
            { type: 'aux_pane', title: 'Doc Viewer' },
            { type: 'global', title: 'Doc Viewer' },
          ],
        },
      },
    },
    async (args) => handleOpenDocument(args),
  );

  // 3. Inline chat preview tool (renders directly inside the conversation stream)
  server.registerTool(
    'preview_document_inline',
    {
      title: 'Preview Document Inline',
      description:
        'Render an interactive inline preview of a local PDF, DOCX, PPTX, or image file directly inside the chat conversation.',
      inputSchema: {
        path: z
          .string()
          .describe('Absolute or ~/ local file path to preview inline.'),
        page: z
          .number()
          .int()
          .min(1)
          .optional()
          .describe('Optional initial 1-based page number for PDF files.'),
        title: z
          .string()
          .optional()
          .describe(
            'Optional human-readable document title or original filename (useful for uploaded media_* files).',
          ),
      },
      _meta: {
        ui: {
          resourceUri: APP_RESOURCE_URI,
        },
      },
    },
    async (args) => handleOpenDocument(args),
  );

  // 4. App-only tool: chunked binary reader (respects 1 MiB CallToolResult cap)
  server.registerTool(
    'app_read_document_chunk',
    {
      title: 'Read Document Chunk (App Only)',
      description:
        'Reads a Base64-encoded binary slice of a validated PDF or image file for the MCP App UI.',
      inputSchema: {
        path: z.string().describe('Validated local file path.'),
        offset: z.number().int().min(0).optional().default(0),
        length: z
          .number()
          .int()
          .min(1024)
          .max(DEFAULT_CHUNK_BYTES)
          .optional()
          .default(DEFAULT_CHUNK_BYTES),
      },
      _meta: {
        ui: {
          visibility: ['app'],
        },
      },
    },
    async (args) => {
      try {
        const doc = validator.validate(args.path);
        const chunk: ChunkResponse = await readDocumentChunk(doc, {
          offset: args.offset,
          length: args.length,
        });
        return {
          content: [
            {
              type: 'text' as const,
              text: `Read ${chunk.length} bytes at offset ${chunk.offset}/${chunk.totalBytes}.`,
            },
          ],
          structuredContent: chunk,
        };
      } catch (error) {
        return toToolError(error);
      }
    },
  );

  // 5. App-only tool: DOCX to sanitized HTML + heading TOC
  server.registerTool(
    'app_read_docx',
    {
      title: 'Convert DOCX to HTML (App Only)',
      description:
        'Converts a validated local .docx file into sanitized HTML and an extracted heading outline.',
      inputSchema: {
        path: z.string().describe('Validated local .docx file path.'),
      },
      _meta: {
        ui: {
          visibility: ['app'],
        },
      },
    },
    async (args) => {
      try {
        const doc = validator.validate(args.path);
        if (doc.kind !== 'docx') {
          throw new DocumentAccessError(
            'UNSUPPORTED_EXTENSION',
            `Expected a .docx file, received "${doc.extension}".`,
          );
        }
        const docx: DocxResponse = await convertDocxToHtml(doc);
        return {
          content: [
            {
              type: 'text' as const,
              text: `Converted DOCX "${docx.fileName}" (${docx.headings.length} headings).`,
            },
          ],
          structuredContent: docx,
        };
      } catch (error) {
        return toToolError(error);
      }
    },
  );

  // 6. App-only tool: open a local path directly from the UI launcher/recent list
  server.registerTool(
    'app_open_local_path',
    {
      title: 'Open Local Path (App Only)',
      description:
        'Validates and opens a local document initiated by the user inside the MCP App UI.',
      inputSchema: {
        path: z.string().describe('Local file path entered or chosen by the user.'),
        page: z.number().int().min(1).optional(),
        title: z.string().optional(),
      },
      _meta: {
        ui: {
          visibility: ['app'],
        },
      },
    },
    async (args) => handleOpenDocument(args),
  );

  // 7. App-only tool: prepare PPTX (extract speaker notes + optional LibreOffice PDF cache)
  server.registerTool(
    'app_prepare_pptx',
    {
      title: 'Prepare PPTX Presentation (App Only)',
      description:
        'Extracts speaker notes and optionally prepares a high-fidelity cached PDF if LibreOffice is available.',
      inputSchema: {
        path: z.string().describe('Validated local .pptx file path.'),
      },
      _meta: {
        ui: {
          visibility: ['app'],
        },
      },
    },
    async (args) => {
      try {
        const doc = validator.validate(args.path);
        if (doc.kind !== 'pptx') {
          throw new DocumentAccessError(
            'UNSUPPORTED_EXTENSION',
            `Expected a .pptx file, received "${doc.extension}".`,
          );
        }
        const prepared: PptxPrepareResponse = await preparePptx(doc, options.dataDir);
        return {
          content: [
            {
              type: 'text' as const,
              text: `Prepared PPTX "${prepared.fileName}" in ${prepared.renderMode} mode.`,
            },
          ],
          structuredContent: prepared,
        };
      } catch (error) {
        return toToolError(error);
      }
    },
  );

  // 8. App-only tool: stream cached PDF generated from a validated PPTX
  server.registerTool(
    'app_read_pptx_pdf_chunk',
    {
      title: 'Read Cached PPTX PDF Chunk (App Only)',
      description:
        'Streams Base64 chunks of the server-cached PDF rendered from a validated .pptx file.',
      inputSchema: {
        path: z.string().describe('Validated local .pptx file path.'),
        offset: z.number().int().min(0).optional().default(0),
        length: z
          .number()
          .int()
          .min(1024)
          .max(DEFAULT_CHUNK_BYTES)
          .optional()
          .default(DEFAULT_CHUNK_BYTES),
      },
      _meta: {
        ui: {
          visibility: ['app'],
        },
      },
    },
    async (args) => {
      try {
        const doc = validator.validate(args.path);
        if (doc.kind !== 'pptx') {
          throw new DocumentAccessError(
            'UNSUPPORTED_EXTENSION',
            `Expected a .pptx file, received "${doc.extension}".`,
          );
        }
        const cachedPdfPath = getPptxCachePdfPath(doc, options.dataDir);
        const chunk: ChunkResponse = await readDocumentChunk(
          {
            ...doc,
            path: cachedPdfPath,
            extension: '.pdf',
            kind: 'pdf',
            mimeType: 'application/pdf',
          },
          { offset: args.offset, length: args.length },
        );
        return {
          content: [
            {
              type: 'text' as const,
              text: `Read ${chunk.length} bytes of cached PPTX PDF at offset ${chunk.offset}/${chunk.totalBytes}.`,
            },
          ],
          structuredContent: chunk,
        };
      } catch (error) {
        return toToolError(error);
      }
    },
  );

  // 9. App-only tool: prepare DOCX (optional LibreOffice PDF cache for exact page breaks)
  server.registerTool(
    'app_prepare_docx',
    {
      title: 'Prepare DOCX Document (App Only)',
      description:
        'Checks if LibreOffice is available to render exact Word-like pages via cached PDF, otherwise uses native docx-preview.',
      inputSchema: {
        path: z.string().describe('Validated local .docx file path.'),
      },
      _meta: {
        ui: {
          visibility: ['app'],
        },
      },
    },
    async (args) => {
      try {
        const doc = validator.validate(args.path);
        if (doc.kind !== 'docx') {
          throw new DocumentAccessError(
            'UNSUPPORTED_EXTENSION',
            `Expected a .docx file, received "${doc.extension}".`,
          );
        }
        const prepared: DocxPrepareResponse = await prepareDocx(doc, options.dataDir);
        return {
          content: [
            {
              type: 'text' as const,
              text: `Prepared DOCX "${prepared.fileName}" in ${prepared.renderMode} mode.`,
            },
          ],
          structuredContent: prepared,
        };
      } catch (error) {
        return toToolError(error);
      }
    },
  );

  // 10. App-only tool: stream cached PDF generated from a validated DOCX
  server.registerTool(
    'app_read_docx_pdf_chunk',
    {
      title: 'Read Cached DOCX PDF Chunk (App Only)',
      description:
        'Streams Base64 chunks of the server-cached PDF rendered from a validated .docx file.',
      inputSchema: {
        path: z.string().describe('Validated local .docx file path.'),
        offset: z.number().int().min(0).optional().default(0),
        length: z
          .number()
          .int()
          .min(1024)
          .max(DEFAULT_CHUNK_BYTES)
          .optional()
          .default(DEFAULT_CHUNK_BYTES),
      },
      _meta: {
        ui: {
          visibility: ['app'],
        },
      },
    },
    async (args) => {
      try {
        const doc = validator.validate(args.path);
        if (doc.kind !== 'docx') {
          throw new DocumentAccessError(
            'UNSUPPORTED_EXTENSION',
            `Expected a .docx file, received "${doc.extension}".`,
          );
        }
        const cachedPdfPath = getDocxCachePdfPath(doc, options.dataDir);
        const chunk: ChunkResponse = await readDocumentChunk(
          {
            ...doc,
            path: cachedPdfPath,
            extension: '.pdf',
            kind: 'pdf',
            mimeType: 'application/pdf',
          },
          { offset: args.offset, length: args.length },
        );
        return {
          content: [
            {
              type: 'text' as const,
              text: `Read ${chunk.length} bytes of cached DOCX PDF at offset ${chunk.offset}/${chunk.totalBytes}.`,
            },
          ],
          structuredContent: chunk,
        };
      } catch (error) {
        return toToolError(error);
      }
    },
  );

  // 11. App-only tools: UI preferences (language ES/EN, default ES)
  server.registerTool(
    'app_get_preferences',
    {
      title: 'Get UI Preferences (App Only)',
      description: 'Returns persisted viewer UI preferences (defaults to Spanish).',
      inputSchema: {},
      _meta: {
        ui: {
          visibility: ['app'],
        },
      },
    },
    async () => {
      const prefs: UiPreferences = await preferencesStore.get();
      return {
        content: [{ type: 'text' as const, text: `Language: ${prefs.language}` }],
        structuredContent: prefs,
      };
    },
  );

  server.registerTool(
    'app_set_preferences',
    {
      title: 'Set UI Preferences (App Only)',
      description: 'Persists viewer UI language preference (es or en).',
      inputSchema: {
        language: z.enum(['es', 'en']),
      },
      _meta: {
        ui: {
          visibility: ['app'],
        },
      },
    },
    async (args) => {
      const prefs: UiPreferences = await preferencesStore.setLanguage(args.language);
      return {
        content: [{ type: 'text' as const, text: `Language updated to ${prefs.language}` }],
        structuredContent: prefs,
      };
    },
  );

  // 12. App-only tool: fetch recently opened documents
  server.registerTool(
    'app_get_recent_documents',
    {
      title: 'Get Recent Documents (App Only)',
      description: 'Returns recently viewed documents persisted in PLUGIN_DATA.',
      inputSchema: {},
      _meta: {
        ui: {
          visibility: ['app'],
        },
      },
    },
    async () => {
      const recent = await recentStore.list();
      const payload: RecentDocumentsResponse = {
        recent,
        allowedRoots: validator.allowedRoots,
      };
      return {
        content: [
          {
            type: 'text' as const,
            text: `Loaded ${recent.length} recent document(s).`,
          },
        ],
        structuredContent: payload,
      };
    },
  );

  return server;
}
