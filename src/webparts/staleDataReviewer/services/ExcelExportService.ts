import ExcelJS from 'exceljs';
import { IScannedUserRecord } from '../models/ScanModels';

// ─── Colour palette ───────────────────────────────────────────────────────────
const COLORS = {
  headerBg    : 'FF0078D4', // Microsoft blue
  headerFg    : 'FFFFFFFF', // white
  Active      : 'FF107C10', // green
  Inactive    : 'FFC19C00', // amber
  Disabled    : 'FFA4262C', // red
  Deleted     : 'FFD83B01', // orange
  NotFound    : 'FF605E5C', // grey
  altRow      : 'FFF3F9FF', // light-blue alternate row
  borderColor : 'FFD0D0D0', // light-grey border
  summaryKey  : 'FFF5F5F5', // summary label background
};

// ─── Helpers ──────────────────────────────────────────────────────────────────
function styleHeader(row: ExcelJS.Row): void {
  row.height = 22;
  row.eachCell(cell => {
    cell.fill      = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.headerBg } };
    cell.font      = { color: { argb: COLORS.headerFg }, bold: true, size: 11 };
    cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: false };
    cell.border    = { bottom: { style: 'thin', color: { argb: COLORS.borderColor } } };
  });
}

function styleDataCell(cell: ExcelJS.Cell, rowIndex: number): void {
  cell.alignment = { vertical: 'middle', wrapText: false };
  if (rowIndex % 2 === 0) {
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.altRow } };
  }
  cell.border = { bottom: { style: 'hair', color: { argb: COLORS.borderColor } } };
}

function styleStatusCell(cell: ExcelJS.Cell, status: string): void {
  const argb = (COLORS as Record<string, string>)[status] ?? COLORS.NotFound;
  cell.fill      = { type: 'pattern', pattern: 'solid', fgColor: { argb } };
  cell.font      = { color: { argb: 'FFFFFFFF' }, bold: true, size: 10 };
  cell.alignment = { horizontal: 'center', vertical: 'middle' };
}

function toExcelDate(value: string | undefined): Date | string {
  if (!value) return '-';
  const d = new Date(value);
  return isNaN(d.getTime()) ? value : d;
}

function downloadBlob(blob: Blob, fileName: string): void {
  const url  = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href     = url;
  link.download = fileName;
  link.click();
  URL.revokeObjectURL(url);
}

// ─── Summary sheet ────────────────────────────────────────────────────────────
function addSummarySheet(
  workbook  : ExcelJS.Workbook,
  users     : IScannedUserRecord[],
  listName  : string,
  siteUrl   : string
): void {
  const sheet = workbook.addWorksheet('Summary');
  sheet.getColumn(1).width = 28;
  sheet.getColumn(2).width = 40;

  // Title
  sheet.mergeCells('A1:B1');
  const titleCell     = sheet.getCell('A1');
  titleCell.value     = 'Stale User Data Reviewer — Scan Report';
  titleCell.font      = { bold: true, size: 14, color: { argb: COLORS.headerBg } };
  titleCell.alignment = { horizontal: 'center', vertical: 'middle' };
  sheet.getRow(1).height = 30;
  sheet.addRow([]);

  const infoRows: [string, string | number][] = [
    ['Site',        siteUrl],
    ['List',        listName],
    ['Scan date',   new Date().toLocaleString()],
    ['Total users', users.length],
  ];

  infoRows.forEach(([label, value]) => {
    const row       = sheet.addRow([label, value]);
    row.height      = 18;
    const lc        = row.getCell(1);
    lc.font         = { bold: true, size: 11 };
    lc.fill         = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.summaryKey } };
    lc.alignment    = { vertical: 'middle' };
    const vc        = row.getCell(2);
    vc.font         = { size: 11 };
    vc.alignment    = { vertical: 'middle' };
  });

  sheet.addRow([]);

  const breakdownHeader = sheet.addRow(['Status', 'Count']);
  styleHeader(breakdownHeader);

  const statusRows: [string, number][] = [
    ['Active',    users.filter(u => u.status === 'Active').length],
    ['Inactive',  users.filter(u => u.status === 'Inactive').length],
    ['Disabled',  users.filter(u => u.status === 'Disabled').length],
    ['Deleted',   users.filter(u => u.status === 'Deleted').length],
    ['NotFound',  users.filter(u => u.status === 'NotFound').length],
  ];

  statusRows.forEach(([status, count]) => {
    const row  = sheet.addRow([status === 'NotFound' ? 'Not found' : status, count]);
    row.height = 18;
    const sc   = row.getCell(1);
    const argb = (COLORS as Record<string, string>)[status] ?? COLORS.NotFound;
    sc.fill    = { type: 'pattern', pattern: 'solid', fgColor: { argb } };
    sc.font    = { color: { argb: 'FFFFFFFF' }, bold: true };
    sc.alignment = { vertical: 'middle', horizontal: 'center' };
    const cc   = row.getCell(2);
    cc.font    = { bold: true, size: 12 };
    cc.alignment = { vertical: 'middle', horizontal: 'center' };
  });
}

// ─── User scan results sheet (items expanded to rows) ─────────────────────────
function addUserResultsSheet(
  workbook : ExcelJS.Workbook,
  users    : IScannedUserRecord[]
): void {
  const sheet = workbook.addWorksheet('User scan results');

  sheet.columns = [
    { key: 'displayName',   header: 'User',                  width: 25 },
    { key: 'status',        header: 'Status',                width: 14 },
    { key: 'jobTitle',      header: 'Job Title',             width: 22 },
    { key: 'email',         header: 'Email / UPN',           width: 38 },
    { key: 'managerName',   header: 'Manager Name',          width: 25 },
    { key: 'managerEmail',  header: 'Manager Email',         width: 38 },
    { key: 'lastSignIn',    header: 'Last Interactive Sign-In', width: 24, style: { numFmt: 'yyyy-mm-dd hh:mm:ss' } },
    { key: 'itemId',        header: 'Item ID',               width: 12 },
    { key: 'fields',        header: 'Fields',                width: 40 },
    { key: 'notes',         header: 'Notes',                 width: 45 },
  ];

  styleHeader(sheet.getRow(1));

  let dataRowIndex = 0;

  users.forEach(user => {
    // Collect unique item IDs
    const uniqueItemIds: number[] = user.occurrences && user.occurrences.length > 0
      ? Array.from(new Set(
          user.occurrences
            .map(o => Number(o.itemId))
            .filter(id => !isNaN(id) && id > 0)
        ))
      : [];

    const rowsToWrite = uniqueItemIds.length > 0 ? uniqueItemIds : [null];
    const displayEmail = user.email || user.userPrincipalName || '-';
    const lastSignIn   = toExcelDate(user.lastSignInDateTime);
    const notes        = user.validationMessage || '-';

    rowsToWrite.forEach(itemId => {
      // Only show fields that reference this specific item ID.
      // Fall back to all fieldTitles when there are no itemId-filtered occurrences.
      let fieldTitles: string;
      if (itemId !== null && user.occurrences && user.occurrences.length > 0) {
        const fieldsForItem = Array.from(new Set(
          user.occurrences
            .filter(o => Number(o.itemId) === itemId)
            .map(o => o.fieldTitle)
            .filter(Boolean)
        ));
        fieldTitles = fieldsForItem.length > 0 ? fieldsForItem.join(', ') : '-';
      } else {
        fieldTitles = (user.fieldTitles || []).join(', ') || '-';
      }

      const row = sheet.addRow({
        displayName  : user.displayName || '-',
        status       : user.status || '-',
        jobTitle     : user.jobTitle     || '-',
        email        : displayEmail,
        managerName  : user.managerName  || '-',
        managerEmail : user.managerEmail || '-',
        lastSignIn,
        itemId       : itemId !== null ? itemId : '-',
        fields       : fieldTitles,
        notes,
      });

      row.height = 18;
      row.eachCell(cell => styleDataCell(cell, dataRowIndex));
      styleStatusCell(row.getCell('status'), user.status || '');
      dataRowIndex++;
    });
  });

  sheet.views      = [{ state: 'frozen', ySplit: 1 }];
  sheet.autoFilter = { from: 'A1', to: 'J1' };
}

// ─── Shared workbook builder ──────────────────────────────────────────────────
function buildWorkbook(
  users    : IScannedUserRecord[],
  listName : string,
  siteUrl  : string
): ExcelJS.Workbook {
  const workbook        = new ExcelJS.Workbook();
  workbook.creator      = 'Stale User Data Reviewer';
  workbook.description  = `Stale user scan for ${listName}`;
  workbook.created      = new Date();
  addSummarySheet(workbook, users, listName, siteUrl);
  addUserResultsSheet(workbook, users);
  return workbook;
}

// ─── Buffer export (for Save to SharePoint) ───────────────────────────────────
export async function buildExcelBuffer(
  users    : IScannedUserRecord[],
  listName : string,
  siteUrl  : string
): Promise<{ buffer: ArrayBuffer; fileName: string }> {
  const date     = new Date().toISOString().slice(0, 10);
  const safeName = listName.replace(/[^a-zA-Z0-9_-]/g, '_');
  const fileName = `StaleUserScan_${safeName}_${date}.xlsx`;
  const buffer   = await buildWorkbook(users, listName, siteUrl).xlsx.writeBuffer() as ArrayBuffer;
  return { buffer, fileName };
}

// ─── Main export function (download to browser) ───────────────────────────────
export async function exportOrphanedUserReport(
  users    : IScannedUserRecord[],
  listName : string,
  siteUrl  : string
): Promise<void> {
  const { buffer, fileName } = await buildExcelBuffer(users, listName, siteUrl);
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  });
  downloadBlob(blob, fileName);
}
