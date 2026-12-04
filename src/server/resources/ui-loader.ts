import fs from 'node:fs/promises';
import path from 'node:path';

export interface UiLoaderOptions {
  /** Explicit path to the bundled single-file HTML (e.g. from env AGY_DOC_VIEWER_HTML). */
  htmlPath?: string;
}

/**
 * Loads the self-contained MCP App HTML document on demand.
 * Reading fresh from disk enables fast UI iteration during development.
 */
export async function loadAppHtml(options: UiLoaderOptions = {}): Promise<string> {
  const candidates = buildCandidatePaths(options.htmlPath);

  for (const candidate of candidates) {
    try {
      const content = await fs.readFile(candidate, 'utf8');
      if (content.trim().length > 0) {
        return content;
      }
    } catch {
      // Try next candidate.
    }
  }

  return `<!doctype html>
<html lang="en">
  <head>
    <meta charset="UTF-8" />
    <title>Agy Doc Viewer — UI Bundle Missing</title>
    <style>
      body { font-family: system-ui, sans-serif; padding: 24px; color: #e11d48; }
      code { background: rgba(0,0,0,0.08); padding: 2px 6px; border-radius: 4px; }
    </style>
  </head>
  <body>
    <h2>Agy Doc Viewer UI bundle not found</h2>
    <p>Run <code>npm run build</code> to generate <code>dist/ui/index.html</code>.</p>
  </body>
</html>`;
}

function buildCandidatePaths(explicitPath?: string): string[] {
  const paths: string[] = [];
  if (explicitPath) {
    paths.push(path.resolve(explicitPath));
  }
  if (process.env.AGY_DOC_VIEWER_HTML) {
    paths.push(path.resolve(process.env.AGY_DOC_VIEWER_HTML));
  }

  // When running from dist/server/index.cjs -> ../ui/index.html
  if (typeof __dirname === 'string') {
    paths.push(path.resolve(__dirname, '../ui/index.html'));
    paths.push(path.resolve(__dirname, '../../dist/ui/index.html'));
  }

  // Fallback relative to CWD
  paths.push(path.resolve(process.cwd(), 'dist/ui/index.html'));

  return paths;
}
