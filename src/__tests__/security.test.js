import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { createDocument, readDocument, safePath } from '../document.js';

const ROOT = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'docx-forge-sec-')));
process.env.DOCX_FORGE_ROOT = ROOT;
const OUTSIDE = path.join(os.tmpdir(), 'docx-forge-outside-' + Date.now() + '.docx');

describe('path confinement (CWE-22)', () => {
  it('writes inside the root with a relative path', async () => {
    const r = await createDocument({ title: 'Ok', content: 'x', outputPath: 'sub/ok.docx' });
    assert.equal(r.filePath, path.join(ROOT, 'sub/ok.docx'));
  });
  it('refuses an absolute path outside the root', async () => {
    await assert.rejects(createDocument({ title: 'X', content: 'x', outputPath: OUTSIDE }), /outside/);
    assert.equal(fs.existsSync(OUTSIDE), false);
  });
  it('refuses ../ traversal', async () => {
    await assert.rejects(createDocument({ title: 'X', content: 'x', outputPath: '../../evil.docx' }), /outside/);
  });
  it('refuses a symlink that points out of the root', async () => {
    fs.symlinkSync(os.tmpdir(), path.join(ROOT, 'link'));
    await assert.rejects(createDocument({ title: 'X', content: 'x', outputPath: 'link/evil.docx' }), /outside/);
  });
  it('refuses other file types', () => {
    assert.throws(() => safePath('notes.sh'), /Only/);
  });
  it('refuses reading outside the root', async () => {
    await assert.rejects(readDocument({ filePath: '/etc/passwd.docx' }), /outside/);
  });
});
