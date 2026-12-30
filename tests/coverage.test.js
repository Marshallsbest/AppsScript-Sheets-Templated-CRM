'use strict';
/**
 * Coverage guard: every top-level function in the library and bound
 * template scripts must be named in its module's test file, so a new
 * function without a unit test fails the suite (definition of done:
 * new function => new unit test). Naming is a floor, not proof of
 * depth — the tests themselves assert real behaviour.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { ROOT } = require('./helpers/harness');

const MODULES = [
  ['next/library/Shared.js', 'tests/shared.test.js', 75],
  ['next/library/Feeder.js', 'tests/feeder.test.js', 17],
  ['next/library/Working.js', 'tests/working.test.js', 101],
  ['next/template/MS_CRM_Menu_Script.js', 'tests/template.test.js', 103],
  ['next/template/MS_CRM_Sidebar_Script.js', 'tests/template.test.js', 1],
  ['next/template/MS_CRM_WebApp_Script.js', 'tests/template.test.js', 1],
];

function topLevelFunctions(rel) {
  const code = fs.readFileSync(path.join(ROOT, rel), 'utf8');
  return [...code.matchAll(/^function ([A-Za-z_$][\w$]*)\s*\(/gm)]
    .map((m) => m[1]);
}

MODULES.forEach(([source, testFile, expectedCount]) => {
  test('coverage: every function in ' + source + ' has a named test',
    () => {
      const functions = topLevelFunctions(source);
      assert.equal(functions.length, expectedCount,
        source + ' function count changed — update this guard and ' +
        'add tests for the new function(s)');
      const tests = fs.readFileSync(path.join(ROOT, testFile), 'utf8');
      const missing = functions.filter((name) =>
        !new RegExp('\\b' + name.replace(/\$/g, '\\$') + '\\b')
          .test(tests));
      assert.deepEqual(missing, [],
        'functions with no test naming them in ' + testFile);
    });
});

test('coverage: Blueprints.js and Types.js declare no functions', () => {
  assert.deepEqual(topLevelFunctions('next/library/Blueprints.js'), []);
  assert.deepEqual(topLevelFunctions('next/library/Types.js'), []);
});
