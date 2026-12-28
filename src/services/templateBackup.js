function formatDateCompact() {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  return `${y}${m}${d}`;
}

export function exportTemplatesBackupJson(families, versions) {
  const sanitizedVersions = (versions || []).map((v) => {
    const {rawFile: _strip, ...rest} = v;
    return {
      ...rest,
      rawFile: null,
    };
  });

  const payload = {
    format: 'delivery-v2-templates-backup',
    version: 2,
    exportedAt: new Date().toISOString(),
    families: families || [],
    versions: sanitizedVersions,
  };

  const fileName = `bbgh-templates-backup-${formatDateCompact()}.json`;
  const blob = new Blob([JSON.stringify(payload, null, 2)], {
    type: 'application/json;charset=utf-8',
  });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = fileName;
  document.body.appendChild(link);
  link.click();
  link.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
  return fileName;
}

export async function parseTemplatesBackupFile(file) {
  if (!file) throw new Error('Chưa chọn file sao lưu JSON.');
  const raw = await file.text();
  let parsed;
  try {
    parsed = JSON.parse(raw);
  } catch {
    throw new Error('File không đúng định dạng JSON.');
  }

  if (
    !Array.isArray(parsed?.families) ||
    !Array.isArray(parsed?.versions) ||
    parsed.families.length === 0
  ) {
    throw new Error(
      'Cấu trúc JSON không hợp lệ (cần mảng "families" và "versions").',
    );
  }

  const invalidFamily = parsed.families.find(
    (f) => !f?.familyId || !f?.name,
  );
  if (invalidFamily) {
    throw new Error('Có hãng trong file JSON thiếu familyId hoặc name.');
  }

  const invalidVersion = parsed.versions.find(
    (v) => !v?.versionId || !v?.familyId || !v?.schema,
  );
  if (invalidVersion) {
    throw new Error(
      'Có phiên bản trong file JSON thiếu versionId, familyId hoặc schema.',
    );
  }

  return {
    families: parsed.families,
    versions: parsed.versions.map((v) => ({...v, rawFile: null})),
    exportedAt: parsed.exportedAt || '',
  };
}

export function mergeBackupData(currentFamilies, currentVersions, incoming) {
  const familyMap = new Map(currentFamilies.map((f) => [f.familyId, f]));
  const versionMap = new Map(currentVersions.map((v) => [v.versionId, v]));

  let addedFamilies = 0;
  let addedVersions = 0;

  incoming.versions.forEach((v) => {
    if (!versionMap.has(v.versionId)) {
      versionMap.set(v.versionId, {
        ...v,
        syncStatus: v.syncStatus || 'local',
      });
      addedVersions += 1;
    }
  });

  incoming.families.forEach((f) => {
    if (!familyMap.has(f.familyId)) {
      familyMap.set(f.familyId, {
        ...f,
        syncStatus: f.syncStatus || 'local',
      });
      addedFamilies += 1;
    } else {
      const existing = familyMap.get(f.familyId);
      const maxVer = Math.max(
        Number(existing.latestVersion) || 0,
        Number(f.latestVersion) || 0,
      );
      familyMap.set(f.familyId, {
        ...existing,
        latestVersion: maxVer,
      });
    }
  });

  return {
    families: Array.from(familyMap.values()),
    versions: Array.from(versionMap.values()),
    addedFamilies,
    addedVersions,
  };
}
