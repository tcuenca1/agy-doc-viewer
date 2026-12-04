import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { DocumentAccessError, PathValidator } from '../src/server/security/path-validator.js';

describe('PathValidator', () => {
  let tempRoot: string;
  let outsideRoot: string;

  beforeEach(async () => {
    tempRoot = await fs.mkdtemp(path.join(os.tmpdir(), 'agy-doc-viewer-allowed-'));
    outsideRoot = await fs.mkdtemp(path.join(os.tmpdir(), 'agy-doc-viewer-outside-'));
  });

  afterEach(async () => {
    await fs.rm(tempRoot, { recursive: true, force: true });
    await fs.rm(outsideRoot, { recursive: true, force: true });
  });

  it('accepts valid supported files inside allowed roots', async () => {
    const pdfPath = path.join(tempRoot, 'sample.pdf');
    await fs.writeFile(pdfPath, '%PDF-1.4\n%%EOF\n');

    const validator = new PathValidator({ allowedRoots: [tempRoot] });
    const meta = validator.validate(pdfPath, 2);

    expect(meta.fileName).toBe('sample.pdf');
    expect(meta.kind).toBe('pdf');
    expect(meta.mimeType).toBe('application/pdf');
    expect(meta.initialPage).toBe(2);
    expect(meta.sizeBytes).toBeGreaterThan(0);
  });

  it('rejects files outside allowed roots (including path traversal)', async () => {
    const secretFile = path.join(outsideRoot, 'diagram.png');
    await fs.writeFile(secretFile, Buffer.from([0x89, 0x50, 0x4e, 0x47]));

    const validator = new PathValidator({ allowedRoots: [tempRoot] });
    const traversal = path.join(tempRoot, '..', path.basename(outsideRoot), 'diagram.png');

    expect(() => validator.validate(traversal)).toThrowError(DocumentAccessError);
    try {
      validator.validate(traversal);
    } catch (err) {
      expect((err as DocumentAccessError).code).toBe('OUTSIDE_ALLOWED_ROOTS');
    }
  });

  it('blocks sensitive directories even inside allowed roots', async () => {
    const sshDir = path.join(tempRoot, '.ssh');
    await fs.mkdir(sshDir, { recursive: true });
    const disguised = path.join(sshDir, 'notes.pdf');
    await fs.writeFile(disguised, '%PDF-1.4');

    const validator = new PathValidator({ allowedRoots: [tempRoot] });
    expect(() => validator.validate(disguised)).toThrowError(DocumentAccessError);
    try {
      validator.validate(disguised);
    } catch (err) {
      expect((err as DocumentAccessError).code).toBe('SENSITIVE_PATH');
    }
  });

  it('rejects unsupported file extensions', async () => {
    const txtPath = path.join(tempRoot, 'notes.txt');
    await fs.writeFile(txtPath, 'plain text');

    const validator = new PathValidator({ allowedRoots: [tempRoot] });
    try {
      validator.validate(txtPath);
      expect.fail('Expected UNSUPPORTED_EXTENSION');
    } catch (err) {
      expect((err as DocumentAccessError).code).toBe('UNSUPPORTED_EXTENSION');
    }
  });

  it('enforces maximum file size limit', async () => {
    const bigPng = path.join(tempRoot, 'large.png');
    await fs.writeFile(bigPng, Buffer.alloc(4096, 1));

    const validator = new PathValidator({
      allowedRoots: [tempRoot],
      maxFileBytes: 1024,
    });

    try {
      validator.validate(bigPng);
      expect.fail('Expected FILE_TOO_LARGE');
    } catch (err) {
      expect((err as DocumentAccessError).code).toBe('FILE_TOO_LARGE');
    }
  });

  it('rejects missing files and directories', async () => {
    const validator = new PathValidator({ allowedRoots: [tempRoot] });

    try {
      validator.validate(path.join(tempRoot, 'missing.pdf'));
      expect.fail('Expected NOT_FOUND');
    } catch (err) {
      expect((err as DocumentAccessError).code).toBe('NOT_FOUND');
    }

    try {
      validator.validate(tempRoot);
      expect.fail('Expected NOT_A_FILE');
    } catch (err) {
      expect((err as DocumentAccessError).code).toBe('NOT_A_FILE');
    }
  });
});
