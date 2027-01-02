import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import test from 'node:test';

const ROOT = process.cwd();
const readText = (rel) => fs.readFileSync(path.join(ROOT, rel), 'utf8');

test('useTemplateManager.createFamilyWithVersion validates inputs, creates real v1 & syncs immediately', () => {
  const hookSrc = readText('src/hooks/useTemplateManager.js');
  const start = hookSrc.indexOf('const createFamilyWithVersion = useCallback(');
  const end = hookSrc.indexOf('const duplicateFamily = useCallback(');
  assert.ok(start !== -1 && end > start, 'Could not locate createFamilyWithVersion');
  const block = hookSrc.slice(start, end);

  // Validation guards before any write
  assert.match(block, /Tên hãng hiển thị không được để trống/);
  assert.match(block, /Cần ít nhất 1 cột trong bảng hàng hóa/);
  assert.match(block, /Vui lòng nhập Ghi chú thay đổi trước khi lưu/);

  // Creates real v1 (never v2) with UUID IDs
  assert.match(block, /const familyId = generateTemplateFamilyId\(\);/);
  assert.match(block, /const versionId = generateTemplateVersionId\(\);/);
  assert.match(block, /version:\s*1,/);
  assert.match(block, /latestVersion:\s*1,/);
  assert.match(block, /activeVersionId:\s*versionId,/);

  // Persists locally & auto-syncs v1 to Google Sheets
  assert.match(block, /templateStorage\.saveFamily\(newFamily\)/);
  assert.match(block, /templateStorage\.saveVersion\(newVersion\)/);
  assert.match(block, /templateSync\.createVersion\(/);
  assert.match(block, /createdByEmail:\s*newVersion\.createdByEmail,/);
  assert.match(block, /rawFile,/);
  assert.match(block, /if \(serverVersion\.versionId !== versionId\)\s*\{\s*await templateStorage\.deleteVersion\(versionId\);/);
  assert.match(block, /setBlankPreviewVersionByFamily\(/);

  // Exported alongside existing createFamily
  assert.match(hookSrc, /return\s*\{[\s\S]*?\bcreateFamily,\s*\bcreateFamilyWithVersion,/);
});

test('TemplateModal uses clean unsaved draft mode for + Thêm mẫu mới (no fake v1 / misleading v2 button)', () => {
  const modalSrc = readText('src/components/modals/TemplateModal.jsx');
  const cssSrc = readText('src/styles/template-manager.css');

  // + Thêm mẫu mới opens draft mode instead of persisting a placeholder family
  assert.match(modalSrc, /const \[isCreatingNew, setIsCreatingNew\] = useState\(false\);/);
  assert.match(modalSrc, /onClick=\{startCreateNew\}/);
  assert.doesNotMatch(modalSrc, /await createFamily\(\);/);

  // Guard effect so selectedFamily never overwrites new-template draft
  assert.match(modalSrc, /if \(!open \|\| isCreatingNew \|\| !selectedFamily \|\| !activeVersionObj\) return;/);
  assert.match(modalSrc, /if \(!open\)\s*\{\s*setIsCreatingNew\(false\);\s*\}/);

  // Sidebar dashed draft card + header draft badges + hidden History tab while unsaved
  assert.match(modalSrc, /className="tm-group-card active is-draft-new"/);
  assert.match(modalSrc, /Nháp · Chưa lưu/);
  assert.match(modalSrc, /\{!isCreatingNew && \(\s*<button[\s\S]*?Lịch sử phiên bản/);

  // Footer shows Hủy tạo mới & Lưu & tạo v1 for new drafts, Lưu thành vN for existing templates
  assert.match(modalSrc, /Hủy tạo mới/);
  assert.match(modalSrc, /isCreatingNew\s*\?\s*'Lưu & tạo v1'\s*:\s*`Lưu thành v\$\{nextVersionNumber\}`/);
  assert.match(modalSrc, /isCreatingNew\s*\?\s*await createFamilyWithVersion\(payload\)\s*:\s*await saveNewVersion\(/);
  assert.match(modalSrc, /setActiveTab\(isCreatingNew \? 'editor' : 'history'\);/);

  // Uploading Excel auto-fills brand name & keywords for new/placeholder templates only
  assert.match(modalSrc, /const isPlaceholderName =\s*!draftName\.trim\(\) \|\| \/\^Hãng mới \\d\+\$\/i\.test\(draftName\.trim\(\)\);/);
  assert.match(modalSrc, /if \(detectedName && \(isCreatingNew \|\| isPlaceholderName\)\)/);
  assert.match(modalSrc, /setDraftName\(detectedName\);/);
  assert.match(modalSrc, /setDraftKeywords\(detectedName\.toLowerCase\(\)\);/);
  assert.match(modalSrc, /Khởi tạo từ file \$\{file\.name\}/);

  // Clicking existing card or duplicating exits draft mode
  assert.match(modalSrc, /setIsCreatingNew\(false\);\s*setSelectedFamilyId\(family\.familyId\);/);
  assert.match(modalSrc, /setIsCreatingNew\(false\);\s*await duplicateFamily\(family\.familyId\);/);

  // CSS classes exist
  assert.match(cssSrc, /\.tm-group-card\.is-draft-new\s*\{[^}]*border-style:\s*dashed;/s);
  assert.match(cssSrc, /\.tm-ver-badge\.is-draft\s*\{/);
  assert.match(cssSrc, /\.tm-sync-chip\.draft\s*\{/);
});
