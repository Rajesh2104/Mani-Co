import test from 'node:test';
import assert from 'node:assert/strict';
import http from 'node:http';
import ExcelJS from 'exceljs';
import { createDatabase } from '../server/db.js';
import { createApp } from '../server/app.js';
import {
  colIndexToLetter,
  letterToColIndex,
  evaluateCellDisplay,
  computeWorkbookDiff,
} from '../shared/excelUtils.js';

function startTestServer() {
  const db = createDatabase(':memory:', { seedSampleWorkbook: false });
  const app = createApp(db);
  return new Promise((resolve) => {
    const server = http.createServer(app);
    server.listen(0, '127.0.0.1', () => {
      const addr = server.address();
      resolve({ server, db, baseUrl: `http://127.0.0.1:${addr.port}` });
    });
  });
}

async function jsonReq(baseUrl, path, { method = 'GET', body, cookie } = {}) {
  const res = await fetch(`${baseUrl}${path}`, {
    method,
    headers: {
      ...(body !== undefined ? { 'Content-Type': 'application/json' } : {}),
      ...(cookie ? { Cookie: cookie } : {}),
    },
    body: body !== undefined ? JSON.stringify(body) : undefined,
  });
  const setCookie = res.headers.get('set-cookie');
  const data = await res.json();
  return { status: res.status, data, setCookie: setCookie ? setCookie.split(';')[0] : null };
}

test('Excel utils: column indexing, formulas, and diff', () => {
  assert.equal(colIndexToLetter(0), 'A');
  assert.equal(colIndexToLetter(25), 'Z');
  assert.equal(colIndexToLetter(26), 'AA');
  assert.equal(letterToColIndex('AA'), 26);

  const sheet = {
    cells: {
      A1: { v: 10 },
      A2: { v: 20 },
      A3: { v: '=SUM(A1:A2)' },
      A4: { v: '=AVERAGE(A1:A2)' },
      A5: { v: '=IF(A3>25,"High","Low")' },
    },
  };
  assert.equal(evaluateCellDisplay(sheet, 'A3'), 30);
  assert.equal(evaluateCellDisplay(sheet, 'A4'), 15);
  assert.equal(evaluateCellDisplay(sheet, 'A5'), 'High');

  const diff = computeWorkbookDiff(
    { sheets: [{ id: 's1', name: 'Sheet1', cells: { A1: { v: 10 }, B1: { v: 'Keep' }, C1: { v: 'Old' } } }] },
    {
      sheets: [
        {
          id: 's1',
          name: 'Sheet1',
          cells: {
            A1: { v: 25, editedBy: 'u1', editedByName: 'User 1', editedAt: '2026-12-29T10:00:00Z' },
            B1: { v: 'Keep' },
            D1: { v: 'New', editedBy: 'u1', editedByName: 'User 1', editedAt: '2026-12-29T10:01:00Z' },
          },
        },
      ],
    }
  );
  assert.deepEqual(diff.stats, { added: 1, modified: 1, deleted: 1, totalChanged: 3 });
  assert.equal(diff.bySheet.Sheet1.A1.changeType, 'modified');
  assert.equal(diff.bySheet.Sheet1.C1.changeType, 'deleted');
  assert.equal(diff.bySheet.Sheet1.D1.changeType, 'added');
});

test('Multi-user login, Excel upload, editing with timestamps, version access, restore, and highlighted export', async (t) => {
  const { server, baseUrl } = await startTestServer();
  t.after(() => server.close());

  // 1. Unauthenticated request blocked
  const unauth = await jsonReq(baseUrl, '/api/workbooks');
  assert.equal(unauth.status, 401);

  // 2. Wrong password rejected
  const badLogin = await jsonReq(baseUrl, '/api/auth/login', {
    method: 'POST',
    body: { userId: 'admin', password: 'wrong' },
  });
  assert.equal(badLogin.status, 401);

  // 3. Admin logs in and creates a custom user ID + password
  const adminLogin = await jsonReq(baseUrl, '/api/auth/login', {
    method: 'POST',
    body: { userId: 'admin', password: 'admin123' },
  });
  assert.equal(adminLogin.status, 200);
  const adminCookie = adminLogin.setCookie;
  assert.ok(adminCookie);

  const createUserRes = await jsonReq(baseUrl, '/api/users', {
    method: 'POST',
    cookie: adminCookie,
    body: { userId: 'ananya', displayName: 'Ananya Rao', password: 'secret99', role: 'editor' },
  });
  assert.equal(createUserRes.status, 201);

  // 4. New user logs in with User ID + password
  const ananyaLogin = await jsonReq(baseUrl, '/api/auth/login', {
    method: 'POST',
    body: { userId: 'ananya', password: 'secret99' },
  });
  assert.equal(ananyaLogin.status, 200);
  assert.equal(ananyaLogin.data.user.userId, 'ananya');
  const ananyaCookie = ananyaLogin.setCookie;

  // Also login user2 and viewer
  const user2Login = await jsonReq(baseUrl, '/api/auth/login', {
    method: 'POST',
    body: { userId: 'user2', password: 'pass123' },
  });
  const user2Cookie = user2Login.setCookie;

  const viewerLogin = await jsonReq(baseUrl, '/api/auth/login', {
    method: 'POST',
    body: { userId: 'viewer', password: 'pass123' },
  });
  const viewerCookie = viewerLogin.setCookie;

  // 5. Upload a real .xlsx file created with ExcelJS
  const xl = new ExcelJS.Workbook();
  const ws = xl.addWorksheet('Sales');
  ws.getCell('A1').value = 'Item';
  ws.getCell('B1').value = 'Price';
  ws.getCell('A2').value = 'Widget';
  ws.getCell('B2').value = 100;
  ws.getCell('B3').value = { formula: 'B2*2', result: 200 };
  const xlBuf = Buffer.from(await xl.xlsx.writeBuffer());

  const uploadRes = await fetch(`${baseUrl}/api/workbooks/upload`, {
    method: 'POST',
    headers: {
      Cookie: adminCookie,
      'Content-Type': 'application/octet-stream',
      'X-File-Name': encodeURIComponent('sales_import.xlsx'),
    },
    body: xlBuf,
  });
  assert.equal(uploadRes.status, 201);
  const uploadData = await uploadRes.json();
  const wbId = uploadData.workbook.id;

  // 5b. Unshared sheet is hidden & blocked for non-creators until creator grants access
  const ananyaListBefore = await jsonReq(baseUrl, '/api/workbooks', { cookie: ananyaCookie });
  assert.equal(ananyaListBefore.data.workbooks.length, 0);
  const ananyaBlocked = await jsonReq(baseUrl, `/api/workbooks/${wbId}`, { cookie: ananyaCookie });
  assert.equal(ananyaBlocked.status, 403);

  // Creator grants ananya 'edit' access and creates a sheet-only read-only login
  const grantAnanya = await jsonReq(baseUrl, `/api/workbooks/${wbId}/permissions`, {
    method: 'POST',
    cookie: adminCookie,
    body: { userId: 'ananya', permission: 'edit' },
  });
  assert.equal(grantAnanya.status, 200);

  const createRo = await jsonReq(baseUrl, `/api/workbooks/${wbId}/permissions`, {
    method: 'POST',
    cookie: adminCookie,
    body: { createReadOnlyUser: true, userId: 'client_ro', displayName: 'Client RO', password: 'ro1234' },
  });
  assert.equal(createRo.status, 201);

  const roLogin = await jsonReq(baseUrl, '/api/auth/login', {
    method: 'POST',
    body: { userId: 'client_ro', password: 'ro1234' },
  });
  assert.equal(roLogin.status, 200);
  const roCookie = roLogin.setCookie;

  const roList = await jsonReq(baseUrl, '/api/workbooks', { cookie: roCookie });
  assert.equal(roList.data.workbooks.length, 1);
  assert.equal(roList.data.workbooks[0].myAccess, 'read');

  // 6. Ananya edits B2 (100 -> 150) and adds C2 ('Updated') with recorded edit timestamp -> v2
  const v1Get = await jsonReq(baseUrl, `/api/workbooks/${wbId}`, { cookie: ananyaCookie });
  assert.equal(v1Get.data.version.versionNum, 1);
  assert.equal(v1Get.data.snapshot.sheets[0].cells.B2.v, 100);

  const v2Snap = structuredClone(v1Get.data.snapshot);
  const editTs1 = '2026-12-29T13:15:00.000Z';
  v2Snap.sheets[0].cells.B2 = { v: 150 };
  v2Snap.sheets[0].cells.C2 = { v: 'Reviewed' };

  const saveV2 = await jsonReq(baseUrl, `/api/workbooks/${wbId}/versions`, {
    method: 'POST',
    cookie: ananyaCookie,
    body: {
      baseVersionNum: 1,
      snapshot: v2Snap,
      commitMessage: 'Updated widget price',
      cellTimestamps: { Sales: { B2: editTs1, C2: editTs1 } },
    },
  });
  assert.equal(saveV2.status, 201);
  assert.equal(saveV2.data.version.versionNum, 2);
  assert.equal(saveV2.data.diff.stats.modified, 1);
  assert.equal(saveV2.data.diff.stats.added, 1);
  assert.equal(saveV2.data.diff.bySheet.Sales.B2.editedBy, 'ananya');
  assert.equal(saveV2.data.diff.bySheet.Sales.B2.editedAt, editTs1);

  // 7. Concurrency conflict check: grant user2 edit access, then user2 trying to save against stale baseVersionNum=1 fails with 409
  await jsonReq(baseUrl, `/api/workbooks/${wbId}/permissions`, {
    method: 'POST',
    cookie: adminCookie,
    body: { userId: 'user2', permission: 'edit' },
  });
  const conflictSave = await jsonReq(baseUrl, `/api/workbooks/${wbId}/versions`, {
    method: 'POST',
    cookie: user2Cookie,
    body: {
      baseVersionNum: 1,
      snapshot: v2Snap,
      commitMessage: 'Stale save',
    },
  });
  assert.equal(conflictSave.status, 409);

  // 8. Sheet-only read-only user cannot save edits (403), but can view versions
  const roSave = await jsonReq(baseUrl, `/api/workbooks/${wbId}/versions`, {
    method: 'POST',
    cookie: roCookie,
    body: {
      baseVersionNum: 2,
      snapshot: v2Snap,
      commitMessage: 'Should fail',
    },
  });
  assert.equal(roSave.status, 403);

  // 9. user2 edits against v2 (deletes C2 and modifies A2) -> v3
  const v3Snap = structuredClone(saveV2.data.snapshot);
  v3Snap.sheets[0].cells.A2 = { v: 'Widget Pro' };
  delete v3Snap.sheets[0].cells.C2;

  const saveV3 = await jsonReq(baseUrl, `/api/workbooks/${wbId}/versions`, {
    method: 'POST',
    cookie: user2Cookie,
    body: {
      baseVersionNum: 2,
      snapshot: v3Snap,
      commitMessage: 'Renamed product and cleared C2',
    },
  });
  assert.equal(saveV3.status, 201);
  assert.equal(saveV3.data.version.versionNum, 3);
  assert.equal(saveV3.data.diff.bySheet.Sales.A2.changeType, 'modified');
  assert.equal(saveV3.data.diff.bySheet.Sales.C2.changeType, 'deleted');

  // 10. Access any historical version at any time (v1, v2, v3) and compare v3 vs v1 (using read-only user)
  const getV1 = await jsonReq(baseUrl, `/api/workbooks/${wbId}/versions/1`, { cookie: roCookie });
  assert.equal(getV1.status, 200);
  assert.equal(getV1.data.snapshot.sheets[0].cells.B2.v, 100);

  const compareV3vsV1 = await jsonReq(baseUrl, `/api/workbooks/${wbId}/versions/3?compareTo=1`, {
    cookie: roCookie,
  });
  assert.equal(compareV3vsV1.status, 200);
  assert.equal(compareV3vsV1.data.diff.bySheet.Sales.A2.oldValue, 'Widget');
  assert.equal(compareV3vsV1.data.diff.bySheet.Sales.A2.newValue, 'Widget Pro');
  assert.equal(compareV3vsV1.data.diff.bySheet.Sales.B2.oldValue, 100);
  assert.equal(compareV3vsV1.data.diff.bySheet.Sales.B2.newValue, 150);

  // 11. Cell history query across versions
  const cellEdits = await jsonReq(
    baseUrl,
    `/api/workbooks/${wbId}/edits?sheetName=Sales&cellRef=B2`,
    { cookie: roCookie }
  );
  assert.equal(cellEdits.status, 200);
  assert.equal(cellEdits.data.edits.length, 1);
  assert.equal(cellEdits.data.edits[0].editedBy, 'ananya');
  assert.equal(cellEdits.data.edits[0].editedAt, editTs1);

  // 12. Restore v1 -> creates v4 non-destructively
  const restoreRes = await jsonReq(baseUrl, `/api/workbooks/${wbId}/versions/1/restore`, {
    method: 'POST',
    cookie: adminCookie,
    body: {},
  });
  assert.equal(restoreRes.status, 201);
  assert.equal(restoreRes.data.version.versionNum, 4);
  assert.equal(restoreRes.data.version.restoredFromVersionNum, 1);
  assert.equal(restoreRes.data.snapshot.sheets[0].cells.B2.v, 100);

  // 13. Export highlighted .xlsx for v2 and verify ExcelJS fill + note are present
  const exportRes = await fetch(
    `${baseUrl}/api/workbooks/${wbId}/versions/2/export?highlights=1`,
    { headers: { Cookie: roCookie } }
  );
  assert.equal(exportRes.status, 200);
  const exportedBuf = Buffer.from(await exportRes.arrayBuffer());
  const readBack = new ExcelJS.Workbook();
  await readBack.xlsx.load(exportedBuf);
  const salesSheet = readBack.getWorksheet('Sales');
  assert.equal(salesSheet.getCell('B2').value, 150);
  assert.equal(salesSheet.getCell('B2').fill.fgColor.argb, 'FFFEF3C7');
  assert.ok(salesSheet.getCell('B2').note);
});
