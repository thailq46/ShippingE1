import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import test from 'node:test';

const ROOT = process.cwd();
const readText = (rel) => fs.readFileSync(path.join(ROOT, rel), 'utf8');

test('Native Edge/IE password reveal & clear icons are hidden globally and inside SettingsPage', () => {
  const tokensCss = readText('src/styles/tokens.css');
  const tmCss = readText('src/styles/template-manager.css');
  const settingsSrc = readText('src/pages/SettingsPage.jsx');

  assert.match(tokensCss, /input::-ms-reveal,\s*input::-ms-clear\s*\{[^}]*display:\s*none;/s);
  assert.match(tmCss, /\.tm-password-wrap input::-ms-reveal,\s*\.tm-password-wrap input::-ms-clear\s*\{[^}]*display:\s*none;/s);
  assert.match(tmCss, /\.tm-password-wrap input\s*\{[^}]*width:\s*100%;[^}]*padding-right:\s*40px;/s);
  assert.match(settingsSrc, /className="tm-eye-btn"/);
  assert.match(settingsSrc, /showTplKey \? 'Ẩn API Key' : 'Hiện API Key'/);
  assert.match(settingsSrc, /showOpKey \? 'Ẩn API Key' : 'Hiện API Key'/);
});

test('Active template card highlights background, left accent bar, title, meta & version badge', () => {
  const tmCss = readText('src/styles/template-manager.css');

  assert.match(tmCss, /\.tm-group-card\.active\s*\{[^}]*background:\s*var\(--primary-soft\);/s);
  assert.match(tmCss, /\.tm-group-card\.active\s*\{[^}]*border-color:\s*var\(--primary\);/s);
  assert.match(tmCss, /\.tm-group-card\.active\s*\{[^}]*inset 3px 0 0 var\(--primary\)/s);
  assert.match(tmCss, /\.tm-group-card\.active:hover\s*\{[^}]*background:\s*var\(--primary-soft\);/s);
  assert.match(tmCss, /\.tm-group-card\.active \.tm-group-name\s*\{[^}]*color:\s*var\(--primary\);[^}]*font-weight:\s*700;/s);
  assert.match(tmCss, /\.tm-group-card\.active \.tm-ver-badge\s*\{[^}]*background:\s*var\(--primary\);[^}]*color:\s*var\(--primary-foreground\);/s);
  assert.match(tmCss, /\.tm-group-card\.active \.tm-group-meta\s*\{[^}]*color:\s*var\(--text-main\);/s);
});
