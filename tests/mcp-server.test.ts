import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { createDocViewerServer } from '../src/server/server.js';
import { APP_RESOURCE_MIME, APP_RESOURCE_URI } from '../src/shared/constants.js';
import type { ChunkResponse, OpenDocumentSuccessPayload, OpenLauncherPayload } from '../src/shared/types.js';

describe('Agy Doc Viewer MCP Server (SEP-1865)', () => {
  let tempDir: string;
  let client: Client;
  let closePair: () => Promise<void>;

  beforeEach(async () => {
    tempDir = await fs.mkdtemp(path.join(os.tmpdir(), 'agy-doc-viewer-mcp-'));
    const htmlPath = path.join(tempDir, 'mock-app.html');
    await fs.writeFile(htmlPath, '<!doctype html><html><body>Mock App</body></html>');

    const server = createDocViewerServer({
      allowedRoots: [tempDir],
      dataDir: path.join(tempDir, 'data'),
      htmlPath,
    });

    const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
    client = new Client({ name: 'test-host', version: '1.0.0' }, {});

    await server.connect(serverTransport);
    await client.connect(clientTransport);

    closePair = async () => {
      await client.close();
      await server.close();
    };
  });

  afterEach(async () => {
    await closePair();
    await fs.rm(tempDir, { recursive: true, force: true });
  });

  it('registers UI resource with text/html;profile=mcp-app MIME type', async () => {
    const resources = await client.listResources();
    const uiRes = resources.resources.find((r) => r.uri === APP_RESOURCE_URI);
    expect(uiRes).toBeDefined();
    expect(uiRes?.mimeType).toBe(APP_RESOURCE_MIME);

    const read = await client.readResource({ uri: APP_RESOURCE_URI });
    expect(read.contents).toHaveLength(1);
    const first = read.contents[0];
    expect(first?.mimeType).toBe(APP_RESOURCE_MIME);
    expect('text' in first && first.text).toContain('Mock App');
  });

  it('exposes SEP-1865 UI metadata, aux_pane/global entrypoints, and app-only visibility', async () => {
    const list = await client.listTools();
    const byName = new Map(list.tools.map((t) => [t.name, t]));

    const openDoc = byName.get('open_document');
    expect(openDoc?._meta).toMatchObject({
      ui: { resourceUri: APP_RESOURCE_URI },
      'com.google.antigravity/ui': {
        entrypoints: [
          { type: 'aux_pane', title: 'Doc Viewer' },
          { type: 'global', title: 'Doc Viewer' },
        ],
      },
    });

    const inlinePreview = byName.get('preview_document_inline');
    expect(inlinePreview?._meta).toEqual({
      ui: { resourceUri: APP_RESOURCE_URI },
    });

    for (const appToolName of [
      'app_read_document_chunk',
      'app_read_docx',
      'app_prepare_docx',
      'app_read_docx_pdf_chunk',
      'app_prepare_pptx',
      'app_read_pptx_pdf_chunk',
      'app_get_preferences',
      'app_set_preferences',
      'app_open_local_path',
      'app_get_recent_documents',
    ]) {
      expect(byName.get(appToolName)?._meta).toEqual({
        ui: { visibility: ['app'] },
      });
    }
  });

  it('returns launcher payload when open_document is invoked with empty {} args', async () => {
    const result = await client.callTool({
      name: 'open_document',
      arguments: {},
    });

    expect(result.isError).toBeFalsy();
    const structured = result.structuredContent as OpenLauncherPayload;
    expect(structured.mode).toBe('launcher');
    expect(Array.isArray(structured.recent)).toBe(true);
    expect(structured.allowedRoots.length).toBeGreaterThan(0);
  });

  it('opens a local PNG and streams its binary contents via app_read_document_chunk', async () => {
    const pngPath = path.join(tempDir, 'pixel.png');
    const pngBytes = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
    await fs.writeFile(pngPath, pngBytes);

    const openRes = await client.callTool({
      name: 'open_document',
      arguments: { path: pngPath },
    });
    expect(openRes.isError).toBeFalsy();
    const openPayload = openRes.structuredContent as OpenDocumentSuccessPayload;
    expect(openPayload.mode).toBe('document');
    expect(openPayload.document.kind).toBe('image');

    const chunkRes = await client.callTool({
      name: 'app_read_document_chunk',
      arguments: { path: openPayload.document.path, offset: 0 },
    });
    expect(chunkRes.isError).toBeFalsy();
    const chunkPayload = chunkRes.structuredContent as ChunkResponse;
    expect(chunkPayload.hasMore).toBe(false);
    expect(Buffer.from(chunkPayload.chunkBase64, 'base64').equals(pngBytes)).toBe(true);
  });

  it('defaults UI language preference to Spanish and persists changes', async () => {
    const initial = await client.callTool({
      name: 'app_get_preferences',
      arguments: {},
    });
    expect(initial.isError).toBeFalsy();
    expect(initial.structuredContent).toEqual({ language: 'es' });

    const updated = await client.callTool({
      name: 'app_set_preferences',
      arguments: { language: 'en' },
    });
    expect(updated.isError).toBeFalsy();
    expect(updated.structuredContent).toEqual({ language: 'en' });

    const reread = await client.callTool({
      name: 'app_get_preferences',
      arguments: {},
    });
    expect(reread.structuredContent).toEqual({ language: 'en' });
  });
});
