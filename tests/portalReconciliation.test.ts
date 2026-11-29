import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import fsSync from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import type { AddressInfo } from 'node:net';
import ExcelJS from 'exceljs';
import type {
  BookInvoiceSummary,
  ClientRecord,
  ImsInvoiceRecord,
  ReconciliationRun,
  UserRecord,
} from '../src/shared/types.ts';

async function buildMultiSheetGstr2bWorkbookBuffer(): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();

  // Sheet 1: Read me (typical first sheet in full GST Portal GSTR-2B workbook)
  const readme = wb.addWorksheet('Read me');
  readme.addRow(['Goods and Services Tax - GSTR-2B']);
  readme.addRow(['Auto-drafted ITC Statement']);

  // Sheet 2: ITC Available summary
  const summary = wb.addWorksheet('ITC Available');
  summary.addRow(['Summary of ITC Available']);
  summary.addRow(['Heading', 'Integrated Tax(₹)', 'Central Tax(₹)', 'State/UT Tax(₹)']);
  summary.addRow(['All other ITC', 11160, 0, 0]);

  // Sheet 3: B2B with 2-row header where vertically merged lower cells are blank (re-saved Excel variant)
  const b2b = wb.addWorksheet('B2B');
  b2b.addRow(['Goods and Services Tax - GSTR-2B']);
  b2b.addRow(['Taxable inward supplies received from registered persons']);
  b2b.addRow([]);
  b2b.addRow([
    'GSTIN of supplier',
    'Trade/Legal name',
    'Invoice Details',
    '',
    '',
    '',
    'Place of supply',
    'Supply Attract Reverse Charge',
    'Taxable Value (₹)',
    'Tax Amount',
    '',
    '',
    '',
    'GSTR-1/1A/IFF/GSTR-5 Period',
    'GSTR-1/1A/IFF/GSTR-5 Filing Date',
    'ITC Availability',
    'Reason',
    'Source',
  ]);
  b2b.addRow([
    '', // vertically merged from row above
    '',
    'Invoice number',
    'Invoice type',
    'Invoice Date',
    'Invoice Value(₹)',
    '',
    '',
    '',
    'Integrated Tax(₹)',
    'Central Tax(₹)',
    'State/UT Tax(₹)',
    'Cess(₹)',
    '',
    '',
    '',
    '',
    '',
  ]);
  b2b.addRow([
    '09JFIPK9485R1ZY',
    'SHIRI RADHE LOGISTICS',
    '476',
    'Regular',
    '03/10/2026',
    73160,
    'Delhi',
    'No',
    62000,
    11160,
    0,
    0,
    0,
    "Oct'26",
    '09/11/2026',
    'Yes',
    '',
    '',
  ]);
  // Harmless formatting differences in invoice number (spaces/hyphens/case)
  b2b.addRow([
    '09AARFS2414B1ZB',
    'S.R. INTERNATIONAL',
    ' se-s332-2627 ',
    'Regular',
    '29/10/2026',
    4720,
    'Delhi',
    'No',
    4000,
    720,
    0,
    0,
    0,
    "Oct'26",
    '12/11/2026',
    'Yes',
    '',
    '',
  ]);
  // Footer total row must be ignored
  b2b.addRow(['Total', '', '', '', '', 77880, '', '', 66000, 11880, 0, 0, 0, '', '', '', '', '']);

  return Buffer.from(await wb.xlsx.writeBuffer());
}

async function runPortalReconciliationTests() {
  const tmpRoot = await fs.mkdtemp(path.join(os.tmpdir(), 'legomark-portal-recon-'));
  const tmpDataDir = path.join(tmpRoot, 'data');
  const tmpStorageDir = path.join(tmpRoot, 'storage');

  process.env.DATA_DIR = tmpDataDir;
  process.env.STORAGE_DIR = tmpStorageDir;
  process.env.DISABLE_AUTO_START = '1';

  let httpServer: import('http').Server | null = null;

  try {
    const [{ app }, storage, auth, reconciler] = await Promise.all([
      import('../server.ts'),
      import('../src/server/storage.ts'),
      import('../src/server/auth.ts'),
      import('../src/server/reconciler.ts'),
    ]);

    const adminUser: UserRecord = {
      id: 'admin-recon-test',
      name: 'Recon Admin',
      email: 'recon-admin@test.local',
      role: 'admin',
      passwordHash: auth.hashPassword('TestPass#2026'),
      assignedClientIds: [],
      active: true,
      createdAt: '2026-11-29T10:00:00.000Z',
      updatedAt: '2026-11-29T10:00:00.000Z',
    };

    const client: ClientRecord = {
      id: 'client-recon-test',
      name: 'ASR SHIPPING',
      gstin: '07DRCPS8617F2ZH',
      stateCode: '07',
      defaultFinancialYear: '2026-27',
      defaultReturnPeriod: '10/2026',
      notes: '',
      createdBy: adminUser.id,
      createdAt: '2026-11-29T10:00:00.000Z',
      updatedAt: '2026-11-29T10:00:00.000Z',
    };

    await storage.updateDb((state) => {
      state.users.push(adminUser);
      state.clients.push(client);
    });

    httpServer = app.listen(0, '127.0.0.1');
    await new Promise<void>((resolve) => httpServer!.once('listening', resolve));
    const port = (httpServer.address() as AddressInfo).port;
    const baseUrl = `http://127.0.0.1:${port}`;
    const { token } = auth.createSessionToken(adminUser.id);

    const actualBooksPath = path.resolve(
      process.cwd(),
      'storage/uploads/3744009f-8e25-4723-9ad1-eb6966324c52/recon_e7c22cd3-ed48-4f0b-9922-8d055887d4ee/BUSY_Purchase_Register_2026-27_10_2026_2026-11-29T16-26-39-302Z.xlsx'
    );
    const actualGstr2bPath = path.resolve(
      process.cwd(),
      'storage/uploads/3744009f-8e25-4723-9ad1-eb6966324c52/recon_e7c22cd3-ed48-4f0b-9922-8d055887d4ee/B2B_102026_07DRCPS8617F2ZH_GSTR2B_29112026.xlsx'
    );
    const actualImsCsvPath = path.resolve(
      process.cwd(),
      'public/assets/aistudio/IMS_B2B_A_07DRCPS8617F2ZH_29112026_54d162a1.csv'
    );

    // A. Test uploading ONLY an IMS CSV file (no GSTR-2B required)
    const imsBuf = await fs.readFile(actualImsCsvPath);
    const booksBuf = fsSync.existsSync(actualBooksPath)
      ? await fs.readFile(actualBooksPath)
      : null;

    if (booksBuf) {
      const formIms = new FormData();
      formIms.append(
        'booksFile',
        new Blob([new Uint8Array(booksBuf)], {
          type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        }),
        'BUSY_Purchase_Register_2026-27_10_2026.xlsx'
      );
      formIms.append(
        'imsFile',
        new Blob([new Uint8Array(imsBuf)], { type: 'text/csv' }),
        'IMS_B2B_A_07DRCPS8617F2ZH_29112026_54d162a1.csv'
      );
      formIms.append('financialYear', '2026-27');
      formIms.append('returnPeriod', '11/2026');

      const imsRes = await fetch(`${baseUrl}/api/clients/${client.id}/reconciliations`, {
        method: 'POST',
        headers: { Authorization: `Bearer ${token}` },
        body: formIms,
      });
      assert.equal(imsRes.status, 201, 'Independent IMS CSV upload must succeed');
      const { reconciliation: imsRun } = (await imsRes.json()) as {
        reconciliation: ReconciliationRun;
      };
      assert.equal(imsRun.portalFormat, 'IMS');
      assert.equal(imsRun.summary.totalBooks, 7);
      assert.equal(imsRun.summary.totalIms, 22);
      const firstImsRow = imsRun.rows.find((r) => r.imsRecord)?.imsRecord;
      assert.ok(firstImsRow);
      assert.equal(firstImsRow.status, 'Accepted');
      assert.equal(firstImsRow.portalFormat, 'IMS');
      assert.notEqual(Number(firstImsRow.invoiceValue), 0);
    }

    // B & C & D & E & F. Test uploading ONLY the actual GSTR-2B Excel file (no IMS required)
    if (booksBuf && fsSync.existsSync(actualGstr2bPath)) {
      const gstr2bBuf = await fs.readFile(actualGstr2bPath);
      const formGstr2b = new FormData();
      formGstr2b.append(
        'booksFile',
        new Blob([new Uint8Array(booksBuf)], {
          type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        }),
        'BUSY_Purchase_Register_2026-27_10_2026.xlsx'
      );
      formGstr2b.append(
        'imsFile',
        new Blob([new Uint8Array(gstr2bBuf)], {
          type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        }),
        'B2B_102026_07DRCPS8617F2ZH_GSTR2B_29112026.xlsx'
      );
      formGstr2b.append('financialYear', '2026-27');
      formGstr2b.append('returnPeriod', '10/2026');

      const gstrRes = await fetch(`${baseUrl}/api/clients/${client.id}/reconciliations`, {
        method: 'POST',
        headers: { Authorization: `Bearer ${token}` },
        body: formGstr2b,
      });
      assert.equal(gstrRes.status, 201, 'Independent GSTR-2B Excel upload must succeed');
      const { reconciliation: gstrRun } = (await gstrRes.json()) as {
        reconciliation: ReconciliationRun;
      };
      assert.equal(gstrRun.portalFormat, 'GSTR-2B');
      assert.equal(gstrRun.summary.totalBooks, 7);
      assert.equal(gstrRun.summary.totalIms, 139);
      assert.equal(gstrRun.summary.exactMatch, 5);
      assert.equal(gstrRun.summary.possibleMatch, 0);
      assert.equal(gstrRun.summary.missingInIms, 2);
      assert.equal(gstrRun.summary.missingInBooks, 134);
      assert.equal(gstrRun.summary.gstMismatch, 0);
      assert.equal(gstrRun.summary.valueMismatch, 0);

      // Verify NO portal record in the 139-row GSTR-2B file was parsed as 0.00
      const zeroPortalRows = gstrRun.rows.filter(
        (r) => r.imsRecord && Number(r.imsRecord.invoiceValue) === 0
      );
      assert.equal(zeroPortalRows.length, 0, 'No GSTR-2B invoice should be parsed as ₹0.00');

      // Specifically verify Invoice 476 (SHIRI RADHE LOGISTICS, missing HSN in Books)
      const row476 = gstrRun.rows.find(
        (r) => r.supplierGstin === '09JFIPK9485R1ZY' && r.invoiceNumber === '476'
      );
      assert.ok(row476, 'Invoice 476 must be present in reconciliation results');
      assert.equal(row476.status, 'Exact Match');
      assert.equal(row476.bookRecord?.invoiceDate, '2026-10-03');
      assert.equal(row476.bookRecord?.invoiceValue, '73160.00');
      assert.equal(row476.imsRecord?.portalFormat, 'GSTR-2B');
      assert.equal(row476.imsRecord?.invoiceDate, '2026-10-03');
      assert.equal(row476.imsRecord?.taxableValue, '62000.00');
      assert.equal(row476.imsRecord?.integratedTax, '11160.00');
      assert.equal(row476.imsRecord?.centralTax, '0.00');
      assert.equal(row476.imsRecord?.stateTax, '0.00');
      assert.equal(row476.imsRecord?.invoiceValue, '73160.00');
      assert.equal(row476.imsRecord?.itcAvailability, 'Yes');
      assert.equal(row476.imsRecord?.status, '', 'GSTR-2B must keep IMS Action status separate');
      assert.equal(row476.imsRecord?.sourceReturnPeriod, "Oct'26");
      assert.equal(row476.diffInvoiceValue, '0.00');
      assert.equal(row476.diffIgst, '0.00');

      // Verify SMART SERVICES 293/26-27 (Books) and 294/26-27 (GSTR-2B) are NOT matched at all
      const row293 = gstrRun.rows.find(
        (r) => r.supplierGstin === '24ENAPK2233J1ZA' && r.bookRecord?.invoiceNumber === '293/26-27'
      );
      const row294 = gstrRun.rows.find(
        (r) => r.supplierGstin === '24ENAPK2233J1ZA' && r.imsRecord?.invoiceNumber === '294/26-27'
      );
      assert.ok(row293, 'Books invoice 293/26-27 must appear independently');
      assert.equal(row293.status, 'Missing in IMS');
      assert.equal(row293.imsRecord, undefined);
      assert.ok(row294, 'GSTR-2B invoice 294/26-27 must appear independently');
      assert.equal(row294.status, 'Missing in Books');
      assert.equal(row294.bookRecord, undefined);
    }

    // Multi-sheet GSTR-2B workbook (Read me + ITC Available + B2B with merged blank sub-header cells + Total row)
    const multiSheetBuf = await buildMultiSheetGstr2bWorkbookBuffer();
    const parsedMulti = await reconciler.parsePortalFile(multiSheetBuf, 'GSTR2B_Full_Workbook.xlsx');
    assert.equal(parsedMulti.portalFormat, 'GSTR-2B');
    assert.equal(parsedMulti.records.length, 2, 'Total footer row must be skipped');
    assert.equal(parsedMulti.records[0].invoiceNumber, '476');
    assert.equal(parsedMulti.records[0].invoiceValue, '73160.00');
    assert.equal(parsedMulti.records[0].taxableValue, '62000.00');
    assert.equal(parsedMulti.records[0].integratedTax, '11160.00');
    assert.equal(parsedMulti.records[0].itcAvailability, 'Yes');
    assert.equal(parsedMulti.records[1].normalizedInvoiceNo, 'SES3322627');

    // G. Verify missing, duplicate, value mismatch, GST mismatch (incl. head mismatch), and date mismatch on GSTR-2B records
    const testBooks: BookInvoiceSummary[] = [
      {
        key: '09JFIPK9485R1ZY::476',
        supplierGstin: '09JFIPK9485R1ZY',
        supplierName: 'SHIRI RADHE LOGISTICS',
        invoiceNumber: '476',
        normalizedInvoiceNo: '476',
        invoiceDate: '2026-10-03',
        taxableValue: '62000.00',
        cgst: '0.00',
        sgst: '0.00',
        igst: '11160.00',
        cess: '0.00',
        invoiceValue: '73160.00',
        rowNumbers: [5],
      },
      {
        key: '09AARFS2414B1ZB::SES3322627',
        supplierGstin: '09AARFS2414B1ZB',
        supplierName: 'S.R. INTERNATIONAL',
        invoiceNumber: 'SE/S332/2627',
        normalizedInvoiceNo: 'SES3322627',
        invoiceDate: '2026-10-29',
        taxableValue: '4000.00',
        cgst: '360.00',
        sgst: '360.00',
        igst: '0.00', // Tax head mismatch: Books CGST+SGST vs GSTR-2B IGST (same total tax 720)
        cess: '0.00',
        invoiceValue: '4720.00',
        rowNumbers: [6],
      },
      {
        key: '07AAFCT5406M1Z3::INVVALDIFF',
        supplierGstin: '07AAFCT5406M1Z3',
        supplierName: 'VAL SUPPLIER',
        invoiceNumber: 'INV-VAL-DIFF',
        normalizedInvoiceNo: 'INVVALDIFF',
        invoiceDate: '2026-10-15',
        taxableValue: '1050.00',
        cgst: '90.00',
        sgst: '90.00',
        igst: '0.00',
        cess: '0.00',
        invoiceValue: '1230.00',
        rowNumbers: [7],
      },
      {
        key: '09AACCC6708N1ZA::ONLYINBOOKS',
        supplierGstin: '09AACCC6708N1ZA',
        supplierName: 'MISSING PORTAL',
        invoiceNumber: 'ONLY-IN-BOOKS',
        normalizedInvoiceNo: 'ONLYINBOOKS',
        invoiceDate: '2026-10-01',
        taxableValue: '5500.00',
        cgst: '495.00',
        sgst: '495.00',
        igst: '0.00',
        cess: '0.00',
        invoiceValue: '6490.00',
        rowNumbers: [8],
      },
      {
        key: '09DUPTEST000001::DUP100',
        supplierGstin: '09DUPTEST000001',
        supplierName: 'DUP SUPPLIER',
        invoiceNumber: 'DUP-100',
        normalizedInvoiceNo: 'DUP100',
        invoiceDate: '2026-10-10',
        taxableValue: '1000.00',
        cgst: '0.00',
        sgst: '0.00',
        igst: '180.00',
        cess: '0.00',
        invoiceValue: '1180.00',
        rowNumbers: [9],
      },
      {
        key: '09DUPTEST000001::DUP100',
        supplierGstin: '09DUPTEST000001',
        supplierName: 'DUP SUPPLIER',
        invoiceNumber: 'DUP-100',
        normalizedInvoiceNo: 'DUP100',
        invoiceDate: '2026-10-10',
        taxableValue: '1000.00',
        cgst: '0.00',
        sgst: '0.00',
        igst: '180.00',
        cess: '0.00',
        invoiceValue: '1180.00',
        rowNumbers: [11],
      },
    ];

    const extraPortal: ImsInvoiceRecord[] = [
      ...parsedMulti.records,
      {
        key: '07AAFCT5406M1Z3::INVVALDIFF',
        portalFormat: 'GSTR-2B',
        supplierGstin: '07AAFCT5406M1Z3',
        tradeName: 'VAL SUPPLIER',
        invoiceNumber: 'INV VAL DIFF',
        normalizedInvoiceNo: 'INVVALDIFF',
        invoiceType: 'Regular',
        invoiceDate: '2026-10-15',
        invoiceValue: '1180.00',
        status: '',
        itcAvailability: 'Yes',
        placeOfSupply: 'Delhi',
        taxableValue: '1000.00',
        integratedTax: '0.00',
        centralTax: '90.00',
        stateTax: '90.00',
        cess: '0.00',
        remarks: '',
        source: 'E-Invoice',
        sourceReturnPeriod: "Oct'26",
        sourceFilingStatus: '',
        sourceReturnFilingDate: '10/11/2026',
        filingFrequency: '',
        rowNumber: 9,
      },
      {
        key: '27ONLYPORTAL001::P999',
        portalFormat: 'GSTR-2B',
        supplierGstin: '27ONLYPORTAL001',
        tradeName: 'ONLY PORTAL SUPPLIER',
        invoiceNumber: 'P-999',
        normalizedInvoiceNo: 'P999',
        invoiceType: 'Regular',
        invoiceDate: '2026-10-18',
        invoiceValue: '1180.00',
        status: '',
        itcAvailability: 'Yes',
        placeOfSupply: 'Delhi',
        taxableValue: '1000.00',
        integratedTax: '180.00',
        centralTax: '0.00',
        stateTax: '0.00',
        cess: '0.00',
        remarks: '',
        source: '',
        sourceReturnPeriod: "Oct'26",
        sourceFilingStatus: '',
        sourceReturnFilingDate: '10/11/2026',
        filingFrequency: '',
        rowNumber: 10,
      },
    ];

    const edgeRecon = reconciler.reconcileBooksVsIms(testBooks, extraPortal);
    assert.equal(edgeRecon.summary.exactMatch, 1, 'Invoice 476 must be Exact Match');
    assert.equal(edgeRecon.summary.gstMismatch, 1, 'CGST/SGST vs IGST head mismatch must be GST Mismatch');
    assert.equal(edgeRecon.summary.valueMismatch, 1, 'Value difference with same GST must be Value Mismatch');
    assert.equal(edgeRecon.summary.missingInIms, 1);
    assert.equal(edgeRecon.summary.missingInBooks, 1);
    assert.equal(edgeRecon.summary.duplicate, 2);

    const headMismatchRow = edgeRecon.rows.find((r) => r.status === 'GST Mismatch');
    assert.ok(headMismatchRow?.reason.includes('tax head mismatch'));

    // Ensure malformed Excel with unmapped financial headers fails loudly instead of silently returning ₹0.00
    const badWb = new ExcelJS.Workbook();
    const badSheet = badWb.addWorksheet('Sheet1');
    badSheet.addRow(['GSTIN of supplier', 'Invoice number', 'Unknown Col 1', 'Unknown Col 2']);
    badSheet.addRow(['09JFIPK9485R1ZY', '476', 100, 18]);
    const badBuf = Buffer.from(await badWb.xlsx.writeBuffer());
    await assert.rejects(
      () => reconciler.parsePortalFile(badBuf, 'broken_portal.xlsx'),
      /Could not locate GST Portal IMS \/ GSTR-2B/
    );

    // Regression tests for strict invoice-number matching (no false-positive Possible Match)
    const makeBook = (invoiceNumber: string, overrides?: Partial<BookInvoiceSummary>): BookInvoiceSummary => ({
      key: `24ENAPK2233J1ZA::${invoiceNumber.replace(/[^A-Za-z0-9]/g, '').toUpperCase()}`,
      supplierGstin: '24ENAPK2233J1ZA',
      supplierName: 'SMART SERVICES',
      invoiceNumber,
      normalizedInvoiceNo: invoiceNumber.replace(/[^A-Za-z0-9]/g, '').toUpperCase(),
      invoiceDate: '2026-10-30',
      taxableValue: '2000.00',
      cgst: '0.00',
      sgst: '0.00',
      igst: '360.00',
      cess: '0.00',
      invoiceValue: '2360.00',
      rowNumbers: [5],
      ...overrides,
    });
    const makePortal = (invoiceNumber: string, overrides?: Partial<ImsInvoiceRecord>): ImsInvoiceRecord => ({
      key: `24ENAPK2233J1ZA::${invoiceNumber.replace(/[^A-Za-z0-9]/g, '').toUpperCase()}`,
      portalFormat: 'GSTR-2B',
      supplierGstin: '24ENAPK2233J1ZA',
      tradeName: 'SMART SERVICES',
      invoiceNumber,
      normalizedInvoiceNo: invoiceNumber.replace(/[^A-Za-z0-9]/g, '').toUpperCase(),
      invoiceType: 'Regular',
      invoiceDate: '2026-10-30',
      invoiceValue: '2360.00',
      status: '',
      itcAvailability: 'Yes',
      placeOfSupply: 'Delhi',
      taxableValue: '2000.00',
      integratedTax: '360.00',
      centralTax: '0.00',
      stateTax: '0.00',
      cess: '0.00',
      remarks: '',
      source: '',
      sourceReturnPeriod: "Oct'26",
      sourceFilingStatus: '',
      sourceReturnFilingDate: '10/11/2026',
      filingFrequency: '',
      rowNumber: 7,
      ...overrides,
    });

    // 1. 293/26-27 and 294/26-27 with identical GSTIN, date, taxable, IGST, total MUST NOT match
    const reg1 = reconciler.reconcileBooksVsIms(
      [makeBook('293/26-27')],
      [makePortal('294/26-27')]
    );
    assert.equal(reg1.summary.exactMatch, 0);
    assert.equal(reg1.summary.possibleMatch, 0);
    assert.equal(reg1.summary.missingInIms, 1);
    assert.equal(reg1.summary.missingInBooks, 1);
    assert.equal(reg1.rows.find((r) => r.bookRecord)?.invoiceNumber, '293/26-27');
    assert.equal(reg1.rows.find((r) => r.imsRecord)?.invoiceNumber, '294/26-27');

    // 2. 293/26-27 and 293/26-27 MUST match as Exact Match
    const reg2 = reconciler.reconcileBooksVsIms(
      [makeBook('293/26-27')],
      [makePortal('293/26-27')]
    );
    assert.equal(reg2.summary.exactMatch, 1);
    assert.equal(reg2.summary.possibleMatch, 0);
    assert.equal(reg2.summary.missingInIms, 0);
    assert.equal(reg2.summary.missingInBooks, 0);

    // 3. Harmless spaces, letter-case, and consistent separator differences MUST still match
    const reg3 = reconciler.reconcileBooksVsIms(
      [
        makeBook('  293 /  26-27  '),
        makeBook('se/s332/2627', { supplierGstin: '09AARFS2414B1ZB', key: '09AARFS2414B1ZB::SES3322627' }),
      ],
      [
        makePortal('293-26-27'),
        makePortal(' SE-S332-2627 ', { supplierGstin: '09AARFS2414B1ZB', key: '09AARFS2414B1ZB::SES3322627' }),
      ]
    );
    assert.equal(reg3.summary.exactMatch, 2);
    assert.equal(reg3.summary.possibleMatch, 0);

    // 4. Different invoice numbers with identical GSTIN, date, taxable value & tax amounts remain separate
    //    (including boundary-collision trap "29/326-27" vs "293/26-27" and fuzzy suffix "30061050" vs "A7R27I0030061050")
    const reg4 = reconciler.reconcileBooksVsIms(
      [
        makeBook('29/326-27'),
        makeBook('30061050', { supplierGstin: '07AABCR1718E1ZR' }),
        makeBook('1001'),
      ],
      [
        makePortal('293/26-27'),
        makePortal('A7R27I0030061050', { supplierGstin: '07AABCR1718E1ZR' }),
        makePortal('1002'),
      ]
    );
    assert.equal(reg4.summary.exactMatch, 0);
    assert.equal(reg4.summary.possibleMatch, 0);
    assert.equal(reg4.summary.missingInIms, 3);
    assert.equal(reg4.summary.missingInBooks, 3);

    // 5. Safe leading-zero normalization (e.g. "00293/26-27" vs "293/26-27") still produces genuine Possible Match
    const reg5 = reconciler.reconcileBooksVsIms(
      [makeBook('00293/26-27')],
      [makePortal('293/26-27')]
    );
    assert.equal(reg5.summary.possibleMatch, 1);
    assert.equal(reg5.summary.exactMatch, 0);

    console.log('9. IMS & GSTR-2B portal reconciliation tests (including Invoice 476 & strict matching) PASSED!');
  } finally {
    if (httpServer) {
      await new Promise<void>((resolve) => httpServer!.close(() => resolve()));
    }
    await fs.rm(tmpRoot, { recursive: true, force: true });
  }
}

runPortalReconciliationTests().catch((err) => {
  console.error('Portal reconciliation test failed:', err);
  process.exit(1);
});
