import { test } from 'node:test';
import assert from 'node:assert/strict';
import {
  applyTagChanges,
  functionAccountIds,
  protectionReason,
  tagDef,
  tagPatch,
  userTags,
} from '../src/config/tags.ts';

const config = {
  attribute: 'extensionAttribute10',
  tags: [
    { id: 'function', label: 'Function account', protected: true },
    { id: 'device', label: 'Device / bot', protected: true },
    { id: 'alumni', label: 'Alumni' },
  ],
};
const tagged = (value, id = 'u') => ({ id, onPremisesExtensionAttributes: { extensionAttribute10: value } });

test('tags are read by id or label, deduplicated, and unknown tags are kept as typed', () => {
  assert.deepEqual(userTags(tagged('Function account; device;FUNCTION, Drucker HN'), config), [
    'function',
    'device',
    'Drucker HN',
  ]);
  assert.deepEqual(userTags({ id: 'u' }, config), []);
  assert.equal(tagDef('drucker hn', config).label, 'drucker hn');
  assert.deepEqual(tagPatch(['function', ' alumni '], config), {
    onPremisesExtensionAttributes: { extensionAttribute10: 'function;alumni' },
  });
  assert.deepEqual(tagPatch([], config), { onPremisesExtensionAttributes: { extensionAttribute10: null } });
});

test('protected tags and configured manager function accounts protect an account', () => {
  assert.equal(protectionReason(tagged('alumni'), new Set(), config), undefined);
  assert.equal(protectionReason(tagged('device;alumni'), new Set(), config), 'Device / bot');
  const ids = functionAccountIds({ departments: { IT: { manager: 'function', functionAccount: 'fa' }, X: {} } });
  assert.deepEqual([...ids], ['fa']);
  assert.equal(protectionReason(tagged('', 'fa'), ids, config), 'Manager function account');
  assert.equal(protectionReason(tagged('function', 'fa'), ids, config), 'Function account');
});

test('bulk tag changes add and remove several tags and leave the others alone', () => {
  const changes = { alumni: 'add', device: 'remove', 'Drucker HN': 'add' };
  assert.deepEqual(applyTagChanges(['function', 'Device / bot'], changes, config), [
    'function',
    'alumni',
    'Drucker HN',
  ]);
  assert.deepEqual(applyTagChanges(['alumni', 'drucker hn'], changes, config), ['alumni', 'drucker hn']);
  assert.deepEqual(applyTagChanges(['function'], {}, config), ['function']);
});
