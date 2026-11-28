import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const DOCS = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..', 'docs');
const xml = fs.readFileSync(path.join(DOCS, 'manifest.xml'), 'utf8');
const BASE = 'https://wangy113.github.io/MS-Word-Daily-Writing-Goal/';

test('top-level elements are in the order Office requires', () => {
  const order = ['Id', 'Version', 'ProviderName', 'DefaultLocale', 'DisplayName', 'Description', 'IconUrl', 'HighResolutionIconUrl', 'SupportUrl', 'AppDomains', 'Hosts', 'DefaultSettings', 'Permissions', 'VersionOverrides'];
  let at = -1;
  for (const el of order) {
    const i = xml.indexOf('<' + el);
    assert.ok(i > at, `${el} missing or out of order`);
    at = i;
  }
  const dff = xml.slice(xml.indexOf('<DesktopFormFactor>'));
  assert.ok(dff.indexOf('<GetStarted>') < dff.indexOf('<ExtensionPoint'));
});

test('Id is a GUID and matches the install page', () => {
  const id = /<Id>([^<]+)<\/Id>/.exec(xml)[1];
  assert.match(id, /^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/);
  const install = fs.readFileSync(path.join(DOCS, 'install.html'), 'utf8');
  assert.ok(install.split(id).length - 1 >= 3, 'install page uses the same Id');
  assert.equal((install.match(/[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}/g) || []).filter((g) => g !== id).length, 0);
});

test('every resid is defined, ids and strings are within limits', () => {
  const defined = new Map([...xml.matchAll(/<bt:(Image|Url|String) id="([^"]+)" DefaultValue="([^"]*)"/g)].map((m) => [m[2], m[3]]));
  for (const m of xml.matchAll(/resid="([^"]+)"/g)) assert.ok(defined.has(m[1]), 'undefined resid ' + m[1]);
  for (const id of defined.keys()) assert.ok(id.length <= 32, id);
  const short = xml.slice(xml.indexOf('<bt:ShortStrings>'), xml.indexOf('</bt:ShortStrings>'));
  for (const m of short.matchAll(/DefaultValue="([^"]*)"/g)) assert.ok(m[1].length <= 125);
  const long = xml.slice(xml.indexOf('<bt:LongStrings>'), xml.indexOf('</bt:LongStrings>'));
  for (const m of long.matchAll(/DefaultValue="([^"]*)"/g)) assert.ok(m[1].length <= 250);
  assert.ok(/<DisplayName DefaultValue="[^"]{1,125}"/.test(xml));
  assert.ok(/<Description DefaultValue="[^"]{1,250}"/.test(xml));
});

test('every address is https on the Pages site and the file exists', () => {
  const urls = [...xml.matchAll(/DefaultValue="(https?:[^"]+)"/g)].map((m) => m[1]);
  assert.ok(urls.length >= 8);
  for (const u of urls) {
    assert.ok(u.startsWith(BASE), u);
    assert.ok(fs.existsSync(path.join(DOCS, u.slice(BASE.length))), 'missing file for ' + u);
  }
});

test('icons are PNGs of the stated size', () => {
  for (const size of [16, 32, 64, 80]) {
    const b = fs.readFileSync(path.join(DOCS, 'assets', `icon-${size}.png`));
    assert.equal(b.toString('latin1', 1, 4), 'PNG');
    assert.equal(b.readUInt32BE(16), size); assert.equal(b.readUInt32BE(20), size);
  }
});

test('one task pane button, set to reopen with the document; full document permission', () => {
  assert.equal(xml.split('<TaskpaneId>Office.AutoShowTaskpaneWithDocument</TaskpaneId>').length - 1, 1);
  assert.ok(xml.includes('<Permissions>ReadWriteDocument</Permissions>'));
  assert.ok(xml.includes('<OfficeTab id="TabHome">'));
  assert.ok(!xml.includes('FunctionFile'));
});
