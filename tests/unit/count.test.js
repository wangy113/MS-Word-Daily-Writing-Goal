import test from 'node:test';
import assert from 'node:assert/strict';
import { countWords, countWordsDashSplit } from '../../src/js/core/count.js';

const cases = [
  ['', 0], [null, 0], ['   ', 0], ['hello', 1], ['hello world', 2], ['Hello  world', 2], ['Hello\tworld', 2],
  ['one\rtwo\nthree', 3], ['up-to-date', 1], ['post office', 2], ['343-44', 1], ['and\u{2014}ooff!\u{2014}collided', 1],
  ['and \u{2014} ooff! \u{2014} collided', 5], ['* * *', 3], ['***', 1], ['well . . . I', 5], ["don't", 1], ['and/or', 1],
  ['1,000 words', 2], ['A & B', 3], ['10\u{00A0}km', 1], ['a\u{202F}b', 1], ['a\u{2003}b', 2], ['a\u{3000}b', 2],
  ['cell1\u0007cell2', 2], ['\u{4F60}\u{597D}\u{4E16}\u{754C}', 4], ['Hello \u{4E16}\u{754C}', 3], ['\u{4F60}\u{597D}\u{FF0C}\u{4E16}\u{754C}\u{3002}', 6],
  ['\u{3053}\u{3093}\u{306B}\u{3061}\u{306F}', 5], ['\u{D55C}\u{AD6D}\u{C5B4} \u{B2E8}\u{C5B4}', 2], ['caf\u{00E9} na\u{00EF}ve', 2],
];
for (const [text, n] of cases) {
  test(`countWords(${JSON.stringify(text)}) = ${n}`, () => assert.equal(countWords(text), n));
}
test('dash-split variant', () => {
  assert.equal(countWordsDashSplit('and\u{2014}ooff!\u{2014}collided'), 3);
  assert.equal(countWordsDashSplit('343\u{2013}44'), 2);
});
test('1 MB of text counts quickly', () => {
  const text = 'lorem ipsum dolor sit amet '.repeat(40000);
  const t = performance.now();
  assert.equal(countWords(text), 200000);
  assert.ok(performance.now() - t < 250);
});
