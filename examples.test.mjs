import assert from 'node:assert/strict';
import test from 'node:test';
import { inputDateTime, isActive } from './offboarding-spfx/requestPresentation.ts';
import { statuses, subsidiaries } from './it-asset-inventory-spfx/AssetTypes.ts';
import { countRow, getAll } from './institutional-memory-spfx/dashboardData.ts';

test('offboarding displays the scheduled time and recognizes an active request', () => {
  assert.equal(inputDateTime('2026-01-01T23:30:00Z'), '2026-01-02T00:30');
  assert.equal(isActive('Queued for immediate execution'), true);
  assert.equal(isActive('Completed'), false);
});

test('asset inventory includes a review state and fictional reference values', () => {
  assert.ok(statuses.includes('Needs review'));
  assert.ok(subsidiaries.includes('Example Operations'));
});

test('dashboard paginates data and excludes folders from totals', async () => {
  const file = { Id: 1, Created: '2026-01-02T10:00:00Z', FSObjType: 0 };
  const folder = { ...file, Id: 2, FSObjType: 1 };
  const pages = {
    'https://example.com/first': { value: [file], '@odata.nextLink': 'second' },
    'https://example.com/second': { value: [folder] },
  };
  const items = await getAll('https://example.com/first', async url => ({ ok: true, json: async () => pages[url] }));
  assert.equal(items.length, 2);
  const result = countRow('Example Operations', items, [], new Date('2026-01-02T12:00:00Z'));
  assert.equal(result.allFiles, 1);
  assert.equal(result.libraryToday, 1);
});
