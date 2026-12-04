import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { createDocViewerServer } from './server.js';

interface CliConfig {
  dataDir?: string;
  allowedRoots?: string[];
  maxFileBytes?: number;
  htmlPath?: string;
}

function parseCliArgs(argv: string[]): CliConfig {
  const config: CliConfig = {};

  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i];
    if (arg.startsWith('--data-dir=')) {
      config.dataDir = arg.slice('--data-dir='.length);
    } else if (arg === '--data-dir' && argv[i + 1]) {
      config.dataDir = argv[++i];
    } else if (arg.startsWith('--allowed-roots=')) {
      config.allowedRoots = splitRoots(arg.slice('--allowed-roots='.length));
    } else if (arg === '--allowed-roots' && argv[i + 1]) {
      config.allowedRoots = splitRoots(argv[++i]);
    } else if (arg.startsWith('--max-file-mb=')) {
      const mb = Number(arg.slice('--max-file-mb='.length));
      if (Number.isFinite(mb) && mb > 0) {
        config.maxFileBytes = Math.floor(mb * 1024 * 1024);
      }
    } else if (arg.startsWith('--html-path=')) {
      config.htmlPath = arg.slice('--html-path='.length);
    }
  }

  if (!config.allowedRoots && process.env.AGY_DOC_VIEWER_ALLOWED_ROOTS) {
    config.allowedRoots = splitRoots(process.env.AGY_DOC_VIEWER_ALLOWED_ROOTS);
  }

  if (!config.maxFileBytes && process.env.AGY_DOC_VIEWER_MAX_FILE_MB) {
    const mb = Number(process.env.AGY_DOC_VIEWER_MAX_FILE_MB);
    if (Number.isFinite(mb) && mb > 0) {
      config.maxFileBytes = Math.floor(mb * 1024 * 1024);
    }
  }

  return config;
}

function splitRoots(raw: string): string[] {
  const delimiter = process.platform === 'win32' ? ';' : ':';
  // Also support comma-separated lists if the user passed commas.
  const parts = raw.includes(delimiter) ? raw.split(delimiter) : raw.split(',');
  return parts.map((p) => p.trim()).filter(Boolean);
}

async function main(): Promise<void> {
  const config = parseCliArgs(process.argv.slice(2));
  const server = createDocViewerServer(config);
  const transport = new StdioServerTransport();
  await server.connect(transport);
}

main().catch((error) => {
  console.error('[agy-doc-viewer] Fatal startup error:', error);
  process.exit(1);
});
