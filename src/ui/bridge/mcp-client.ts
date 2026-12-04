import type { App } from '@modelcontextprotocol/ext-apps';
import { DEFAULT_CHUNK_BYTES } from '../../shared/constants.js';
import type {
  ChunkResponse,
  DocxPrepareResponse,
  DocxResponse,
  PptxPrepareResponse,
  RecentDocumentsResponse,
  UiLanguage,
  UiPreferences,
  ViewerToolPayload,
} from '../../shared/types.js';

function decodeBase64ToBytes(base64: string): Uint8Array {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

function extractErrorMessage(result: {
  isError?: boolean;
  content?: Array<{ type: string; text?: string }>;
}): string {
  const textBlock = result.content?.find((item) => item.type === 'text' && item.text);
  return textBlock?.text ?? 'Tool call failed.';
}

export class DocViewerMcpClient {
  constructor(private readonly app: App) {}

  canUpdateModelContext(): boolean {
    const caps = this.app.getHostCapabilities();
    return Boolean(caps?.updateModelContext);
  }

  async openLocalPath(path: string, page?: number): Promise<ViewerToolPayload> {
    const result = await this.app.callServerTool({
      name: 'app_open_local_path',
      arguments: page ? { path, page } : { path },
    });
    if (result.isError || !result.structuredContent) {
      throw new Error(extractErrorMessage(result));
    }
    return result.structuredContent as unknown as ViewerToolPayload;
  }

  async getRecentDocuments(): Promise<RecentDocumentsResponse> {
    const result = await this.app.callServerTool({
      name: 'app_get_recent_documents',
      arguments: {},
    });
    if (result.isError || !result.structuredContent) {
      throw new Error(extractErrorMessage(result));
    }
    return result.structuredContent as unknown as RecentDocumentsResponse;
  }

  async getPreferences(): Promise<UiPreferences> {
    try {
      const result = await this.app.callServerTool({
        name: 'app_get_preferences',
        arguments: {},
      });
      if (!result.isError && result.structuredContent) {
        return result.structuredContent as unknown as UiPreferences;
      }
    } catch {
      // Fallback to Spanish default.
    }
    return { language: 'es' };
  }

  async setLanguagePreference(language: UiLanguage): Promise<UiPreferences> {
    try {
      const result = await this.app.callServerTool({
        name: 'app_set_preferences',
        arguments: { language },
      });
      if (!result.isError && result.structuredContent) {
        return result.structuredContent as unknown as UiPreferences;
      }
    } catch {
      // Non-fatal.
    }
    return { language };
  }

  async prepareDocx(path: string): Promise<DocxPrepareResponse> {
    const result = await this.app.callServerTool({
      name: 'app_prepare_docx',
      arguments: { path },
    });
    if (result.isError || !result.structuredContent) {
      throw new Error(extractErrorMessage(result));
    }
    return result.structuredContent as unknown as DocxPrepareResponse;
  }

  async readDocxCachedPdf(
    path: string,
    onProgress?: (loadedBytes: number, totalBytes: number) => void,
  ): Promise<{ bytes: Uint8Array; mimeType: string }> {
    return this.streamBinaryTool('app_read_docx_pdf_chunk', path, onProgress);
  }

  async readDocx(path: string): Promise<DocxResponse> {
    const result = await this.app.callServerTool({
      name: 'app_read_docx',
      arguments: { path },
    });
    if (result.isError || !result.structuredContent) {
      throw new Error(extractErrorMessage(result));
    }
    return result.structuredContent as unknown as DocxResponse;
  }

  async preparePptx(path: string): Promise<PptxPrepareResponse> {
    const result = await this.app.callServerTool({
      name: 'app_prepare_pptx',
      arguments: { path },
    });
    if (result.isError || !result.structuredContent) {
      throw new Error(extractErrorMessage(result));
    }
    return result.structuredContent as unknown as PptxPrepareResponse;
  }

  async readPptxCachedPdf(
    path: string,
    onProgress?: (loadedBytes: number, totalBytes: number) => void,
  ): Promise<{ bytes: Uint8Array; mimeType: string }> {
    return this.streamBinaryTool('app_read_pptx_pdf_chunk', path, onProgress);
  }

  /**
   * Downloads a binary document via chunked app-only tool calls so large files
   * never exceed Antigravity's 1 MiB CallToolResult limit.
   */
  async readBinaryDocument(
    path: string,
    onProgress?: (loadedBytes: number, totalBytes: number) => void,
  ): Promise<{ bytes: Uint8Array; mimeType: string }> {
    return this.streamBinaryTool('app_read_document_chunk', path, onProgress);
  }

  private async streamBinaryTool(
    toolName: 'app_read_document_chunk' | 'app_read_pptx_pdf_chunk' | 'app_read_docx_pdf_chunk',
    path: string,
    onProgress?: (loadedBytes: number, totalBytes: number) => void,
  ): Promise<{ bytes: Uint8Array; mimeType: string }> {
    const chunks: Uint8Array[] = [];
    let offset = 0;
    let totalBytes = 0;
    let mimeType = 'application/octet-stream';

    while (true) {
      const result = await this.app.callServerTool({
        name: toolName,
        arguments: {
          path,
          offset,
          length: DEFAULT_CHUNK_BYTES,
        },
      });

      if (result.isError || !result.structuredContent) {
        throw new Error(extractErrorMessage(result));
      }

      const chunk = result.structuredContent as unknown as ChunkResponse;
      mimeType = chunk.mimeType;
      totalBytes = chunk.totalBytes;

      if (chunk.chunkBase64.length > 0) {
        chunks.push(decodeBase64ToBytes(chunk.chunkBase64));
      }

      offset = chunk.nextOffset;
      onProgress?.(offset, totalBytes);

      if (!chunk.hasMore) {
        break;
      }
    }

    const merged = new Uint8Array(totalBytes);
    let cursor = 0;
    for (const part of chunks) {
      merged.set(part, cursor);
      cursor += part.byteLength;
    }

    return { bytes: merged, mimeType };
  }

  async attachContext(text: string): Promise<void> {
    if (!this.canUpdateModelContext()) {
      return;
    }
    await this.app.updateModelContext({
      content: [{ type: 'text', text }],
    });
  }

  async clearContext(): Promise<void> {
    if (!this.canUpdateModelContext()) {
      return;
    }
    await this.app.updateModelContext({
      content: [],
    });
  }
}
