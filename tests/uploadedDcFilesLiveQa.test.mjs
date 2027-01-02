import assert from 'node:assert/strict';
import fs from 'node:fs';
import test from 'node:test';
import {
  DEFAULT_COLUMN_MAPPING,
  parseDcShipmentFile,
  splitQtyIntoPallets,
  validateAndNormalizePlanRowInput,
} from '../src/services/orderPacking.js';

const UPLOAD_DIR =
  'C:/Users/xinph/.gemini/antigravity/brain/176fedc5-3567-42e8-aadd-f9838cfc6413/.user_uploaded';

const REAL_FILES = [
  {
    model: '4CS4',
    fileName: 'VN_4CS4_Shipments_202670105-08-09.xlsm',
    path: `${UPLOAD_DIR}/media_1798872514965_301b716d.xlsm`,
  },
  {
    model: 'PKK4',
    fileName: 'VN_PKK4_Shipments_05-07-08-09Jan.xlsm',
    path: `${UPLOAD_DIR}/media_1798872515113_9140a865.xlsm`,
  },
  {
    model: 'CGY4',
    fileName: 'CGY4_Shipments_20270105-07-08-09.xlsm',
    path: `${UPLOAD_DIR}/media_1798872515332_30201e1d.xlsm`,
  },
];

const hasAllFiles = REAL_FILES.every((f) => fs.existsSync(f.path));

function readArrayBuffer(filePath) {
  const buf = fs.readFileSync(filePath);
  return buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);
}

test(
  'Live uploaded P26 .xlsm files: detectedHeaders, Select options, row validation & quick-pick remapping',
  {skip: !hasAllFiles},
  () => {
    for (const entry of REAL_FILES) {
      const ab = readArrayBuffer(entry.path);
      const t0 = performance.now();
      const parsed = parseDcShipmentFile(ab, entry.fileName, DEFAULT_COLUMN_MAPPING);
      const elapsed = Math.round(performance.now() - t0);

      assert.ok(parsed.rows.length > 0, `${entry.model}: must extract rows`);
      assert.ok(parsed.detectedHeaders.length >= 10, `${entry.model}: must detect headers`);

      // Verify every header is clean for custom Select rendering (valid Excel col, single-line label)
      const optionKeys = new Set();
      let dupLabelCount = 0;
      const seenLabels = new Set();
      for (const h of parsed.detectedHeaders) {
        assert.match(h.col, /^[A-Z]+$/, `${entry.model}: invalid col letter ${h.col}`);
        assert.ok(h.label.length > 0, `${entry.model}: empty header label at ${h.col}`);
        assert.doesNotMatch(h.label, /[\r\n]/, `${entry.model}: newline in header label ${h.col}`);
        const key = `${h.col}::${h.label}`;
        assert.equal(optionKeys.has(key), false, `${entry.model}: duplicate key ${key}`);
        optionKeys.add(key);
        const low = h.label.toLowerCase();
        if (seenLabels.has(low)) dupLabelCount += 1;
        seenLabels.add(low);
      }

      // Required mapped columns must exist
      for (const reqKey of ['shipDate', 'sku', 'qty', 'dn']) {
        assert.ok(
          parsed.mappedColumns[reqKey],
          `${entry.model}: missing mapped column for ${reqKey}`,
        );
      }

      // Validate every parsed row & verify no formula injection / scientific notation / invalid qty
      let validationErrors = 0;
      let sciNotationDn = 0;
      let formulaRisk = 0;
      let totalQty = 0;
      let dupSkuDnPairs = 0;
      const skuDnCounts = new Map();

      for (const r of parsed.rows) {
        const res = validateAndNormalizePlanRowInput({
          shipDate: r.shipDate,
          sku: r.sku,
          qty: String(r.qty),
          dn: r.dn,
          remark: r.remark,
          country: r.country,
          forwarder: r.forwarder,
          ncuCu: r.ncuCu,
        });
        if (!res.ok) validationErrors += 1;
        if (/e\+/i.test(String(r.dn || ''))) sciNotationDn += 1;
        if (/^[=+\-@]/.test(String(r.sku || ''))) formulaRisk += 1;
        totalQty += Number(r.qty) || 0;

        if (r.sku && r.dn) {
          const k = `${r.sku}|${r.dn}`;
          skuDnCounts.set(k, (skuDnCounts.get(k) || 0) + 1);
        }

        // Verify pallet splitting invariant with sample spec (1000 pcs/full PL)
        const parts = splitQtyIntoPallets(r.qty, 1000);
        const sumParts = parts.reduce((s, p) => s + p.qty, 0);
        assert.equal(sumParts, r.qty, `${entry.model}: pallet split mismatch for qty=${r.qty}`);
      }

      for (const count of skuDnCounts.values()) {
        if (count > 1) dupSkuDnPairs += 1;
      }

      assert.equal(validationErrors, 0, `${entry.model}: unexpected row validation errors`);
      assert.equal(sciNotationDn, 0, `${entry.model}: DN converted to scientific notation`);
      assert.equal(formulaRisk, 0, `${entry.model}: formula injection risk in SKU`);

      console.log(
        `[LIVE QA ${entry.model}] ${entry.fileName} | ${elapsed}ms | rows=${parsed.rows.length} | qty=${totalQty.toLocaleString('en-US')} | headers=${parsed.detectedHeaders.length} (dupLabels=${dupLabelCount}) | dupSkuDnPairs=${dupSkuDnPairs} | dateCol=${parsed.mappedColumns.shipDate} (${parsed.mappedHeaders.shipDate}) | remarkCol=${parsed.mappedColumns.remark} (${parsed.mappedHeaders.remark})`,
      );
    }

    // Verify quick-pick remapping PKK4 Remark from SW (E) -> Remark (F)
    const pkk4 = REAL_FILES.find((f) => f.model === 'PKK4');
    const pkk4Ab = readArrayBuffer(pkk4.path);
    const defaultParsed = parseDcShipmentFile(pkk4Ab, pkk4.fileName, DEFAULT_COLUMN_MAPPING);
    const remapped = parseDcShipmentFile(pkk4Ab, pkk4.fileName, {
      ...DEFAULT_COLUMN_MAPPING,
      dcSource: {
        ...DEFAULT_COLUMN_MAPPING.dcSource,
        remark: 'Remark, SW',
      },
    });
    assert.equal(defaultParsed.mappedHeaders.remark, 'SW');
    assert.equal(remapped.mappedHeaders.remark, 'Remark');
    assert.notEqual(defaultParsed.mappedColumns.remark, remapped.mappedColumns.remark);
  },
);
