import test from 'node:test';
import assert from 'node:assert/strict';
import { sanitizeDriveFileName, buildDriveMultipartForm } from './googleDrive';

test('sanitizeDriveFileName preserves Arabic and strips unsafe characters', () => {
  assert.equal(sanitizeDriveFileName('مجلد / المبيعات: 2026?.xlsx'), 'مجلد___المبيعات__2026_.xlsx');
  assert.equal(sanitizeDriveFileName('   '), 'excel_academy_export');
  assert.equal(sanitizeDriveFileName('معادلاتي المهمة.xlsx'), 'معادلاتي_المهمة.xlsx');
});

test('buildDriveMultipartForm creates metadata and file parts', async () => {
  const payload = new Blob(['{"ok":true}'], { type: 'application/json' });
  const form = buildDriveMultipartForm(payload, 'backup.json', 'application/json');
  const metadataPart = form.get('metadata');
  const filePart = form.get('file');

  assert.ok(metadataPart instanceof Blob);
  assert.ok(filePart instanceof Blob);

  const metaJson = JSON.parse(await metadataPart.text()) as { name: string; mimeType: string };
  assert.equal(metaJson.name, 'backup.json');
  assert.equal(metaJson.mimeType, 'application/json');
});
