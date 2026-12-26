// Configuration
const SPREADSHEET_ID = '1OvVqqDI5JwTMJA4svMKXUb2JuOMQUaPgH7Un-UMum14';
const SHEET_NAME = 'Master data';
const RESPONSES_SHEET_NAME = 'POC Team Leaders';
const DISTRICT_RESPONSES_SHEET_NAME = 'District Information';
const REMARKS_SHEET_NAME = 'Branch Remarks';

/**
 * Helper test function you can run directly inside the Google Apps Script Editor!
 * Select 'testCheckBranchRoles' from the function dropdown and click Run.
 * Check View -> Logs to see exactly what was found for Kota!
 */
function testCheckBranchRoles() {
  const result = getBranchRolesCount('Kota');
  Logger.log('TEST RESULT FOR KOTA: ' + JSON.stringify(result));
  return result;
}

/**
 * Returns comprehensive tracker data for ALL branches across both:
 * 1. POC Team Leaders (Roles BBBH, BBBM, BSBH, BSBM)
 * 2. District Information (whether filled or not)
 */
function getAllBranchTrackerData() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const branchMap = {}; // normalizedKey -> { branchName, state, districtCount, BBBH, BBBM, BSBH, BSBM, districts: [] }
  const districtSubmissions = []; // [ { branch: '...', states: '...', breakdown: '...', totalDistricts: 0 } ]

  // 1. Process District Information Sheet
  try {
    const distSheet = ss.getSheetByName(DISTRICT_RESPONSES_SHEET_NAME);
    if (distSheet) {
      const dData = distSheet.getDataRange().getValues();
      if (dData.length > 1) {
        // find columns
        const dHeaders = dData[0].map(h => String(h || '').trim().toLowerCase());
        let bCol = dHeaders.findIndex(h => h.includes('branch'));
        let breakdownCol = dHeaders.findIndex(h => h.includes('breakdown') || h.includes('district'));
        let statesCol = dHeaders.findIndex(h => h.includes('states covered'));
        let totalDistsCol = dHeaders.findIndex(h => h.includes('total districts'));

        if (bCol === -1) bCol = 2; // Default Col C
        if (breakdownCol === -1) breakdownCol = 5; // Default Col F
        if (statesCol === -1) statesCol = 3; // Default Col D
        if (totalDistsCol === -1) totalDistsCol = 6; // Default Col G

        for (let i = 1; i < dData.length; i++) {
          const bName = String(dData[i][bCol] || '').trim();
          if (!bName) continue;
          const key = bName.toLowerCase().replace(/[^a-z0-9]/g, '');
          if (!branchMap[key]) {
            branchMap[key] = { branchName: bName, districtCount: 0, BBBH: 0, BBBM: 0, BSBH: 0, BSBM: 0, districts: [] };
          }
          branchMap[key].districtCount++;

          const breakdownStr = String(dData[i][breakdownCol] || '').trim();
          const statesStr = String(dData[i][statesCol] || '').trim();
          const totalD = parseInt(dData[i][totalDistsCol]) || 0;

          if (breakdownStr) {
            branchMap[key].breakdown = breakdownStr;
            districtSubmissions.push({
              branch: bName,
              states: statesStr,
              breakdown: breakdownStr,
              totalDistricts: totalD
            });
          }
        }
      }
    }
  } catch(e) {
    console.error('Error reading District Information:', e);
  }

  // 2. Process POC Team Leaders Sheet
  try {
    let pocSheet = ss.getSheetByName(RESPONSES_SHEET_NAME);
    if (!pocSheet) {
      const allSheets = ss.getSheets();
      for (let s of allSheets) {
        const sName = s.getName().toLowerCase();
        if (sName.includes('poc') || sName.includes('leader') || sName.includes('volunteer')) {
          pocSheet = s;
          break;
        }
      }
    }

    if (pocSheet) {
      const pData = pocSheet.getDataRange().getValues();
      if (pData.length > 1) {
        let headerRowIdx = 0;
        let branchCol = -1;
        let roleCol = -1;
        let nameCol = -1;
        let contactCol = -1;
        let respCol = -1;

        for (let r = 0; r < Math.min(5, pData.length); r++) {
          const rowHeaders = pData[r].map(h => String(h || '').trim().toLowerCase());
          let bIdx = rowHeaders.findIndex(h => h === 'branch name' || h === 'branch');
          if (bIdx === -1) bIdx = rowHeaders.findIndex(h => h.includes('branch') && !h.includes('ar'));
          const rIdx = rowHeaders.findIndex(h => h.includes('role'));
          const nIdx = rowHeaders.findIndex(h => h === 'full name' || h === 'name');
          const cIdx = rowHeaders.findIndex(h => h.includes('contact') || h.includes('phone') || h.includes('mobile'));
          const respIdx = rowHeaders.findIndex(h => h.includes('current branch responsibilities') || h.includes('branch responsibilities') || h === 'responsibilities');
          if (bIdx !== -1 && rIdx !== -1) {
            headerRowIdx = r;
            branchCol = bIdx;
            roleCol = rIdx;
            if (nIdx !== -1) nameCol = nIdx;
            if (cIdx !== -1) contactCol = cIdx;
            if (respIdx !== -1) respCol = respIdx;
            break;
          }
        }

        if (branchCol === -1) branchCol = 8;
        if (roleCol === -1) roleCol = 12;
        if (nameCol === -1) nameCol = 1;
        if (contactCol === -1) contactCol = 2;
        if (respCol === -1) respCol = 19; // Column T (0-based index 19)

        for (let i = headerRowIdx + 1; i < pData.length; i++) {
          const bName = String(pData[i][branchCol] || '').trim();
          if (!bName) continue;
          const key = bName.toLowerCase().replace(/[^a-z0-9]/g, '');
          if (!branchMap[key]) {
            branchMap[key] = { branchName: bName, districtCount: 0, BBBH: 0, BBBM: 0, BSBH: 0, BSBM: 0, members: [] };
          }
          if (!branchMap[key].members) {
            branchMap[key].members = [];
          }

          const directRole = String(pData[i][roleCol] || '').trim().toUpperCase();
          let matchedRole = '';
          if (directRole.includes('BBBH') || directRole.includes('BSBH') || directRole.includes('BBBM') || directRole.includes('BSBM')) {
            matchedRole = directRole;
          } else {
            const rowStr = pData[i].join(' ').toUpperCase();
            if (rowStr.includes('BBBH')) matchedRole = 'BBBH';
            else if (rowStr.includes('BSBH')) matchedRole = 'BSBH';
            else if (rowStr.includes('BBBM')) matchedRole = 'BBBM';
            else if (rowStr.includes('BSBM')) matchedRole = 'BSBM';
          }

          let standardRole = '';
          if (matchedRole.includes('BBBH')) {
            branchMap[key].BBBH++;
            standardRole = 'BBBH';
          } else if (matchedRole.includes('BBBM')) {
            branchMap[key].BBBM++;
            standardRole = 'BBBM';
          } else if (matchedRole.includes('BSBH')) {
            branchMap[key].BSBH++;
            standardRole = 'BSBH';
          } else if (matchedRole.includes('BSBM')) {
            branchMap[key].BSBM++;
            standardRole = 'BSBM';
          }

          const personName = String(pData[i][nameCol] || '').trim();
          const personContact = String(pData[i][contactCol] || '').trim();
          const personResp = String(pData[i][respCol] || '').trim();
          if (personName || standardRole) {
            branchMap[key].members.push({
              name: personName || 'N/A',
              role: standardRole || directRole || 'Member',
              contact: personContact || '',
              responsibility: personResp || '',
              row: i + 1
            });
          }
        }
      }
    }
  } catch(e) {
    console.error('Error reading POC Team Leaders:', e);
  }

  // 3. Process Branch Remarks Sheet
  try {
    let remSheet = ss.getSheetByName(REMARKS_SHEET_NAME);
    if (remSheet) {
      const remData = remSheet.getDataRange().getValues();
      if (remData.length > 1) {
        for (let i = 1; i < remData.length; i++) {
          const bName = String(remData[i][0] || '').trim();
          if (!bName) continue;
          const key = bName.toLowerCase().replace(/[^a-z0-9]/g, '');
          if (branchMap[key]) {
            branchMap[key].remark = String(remData[i][1] || '').trim();
            branchMap[key].remarkUpdated = String(remData[i][2] || '').trim();
          }
        }
      }
    }
  } catch(e) {
    console.error('Error reading Branch Remarks:', e);
  }

  return { status: 'success', trackerData: branchMap, districtSubmissions: districtSubmissions };
}

function saveBranchRemark(branchName, remarkText) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let remSheet = ss.getSheetByName(REMARKS_SHEET_NAME);
    if (!remSheet) {
      remSheet = ss.insertSheet(REMARKS_SHEET_NAME);
      const headers = ['Branch Name', 'Remark', 'Last Updated'];
      remSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      const hRange = remSheet.getRange(1, 1, 1, headers.length);
      hRange.setFontWeight('bold');
      hRange.setBackground('#0f172a');
      hRange.setFontColor('#ffffff');
      remSheet.setFrozenRows(1);
    }

    const data = remSheet.getDataRange().getValues();
    const bNorm = branchName.toLowerCase().replace(/[^a-z0-9]/g, '');
    let foundRow = -1;

    for (let i = 1; i < data.length; i++) {
      const rowBNorm = String(data[i][0] || '').trim().toLowerCase().replace(/[^a-z0-9]/g, '');
      if (rowBNorm === bNorm) {
        foundRow = i + 1; // 1-based row index
        break;
      }
    }

    const timestamp = new Date().toLocaleString('en-IN', { timeZone: 'Asia/Kolkata' });

    if (foundRow !== -1) {
      remSheet.getRange(foundRow, 2).setValue(remarkText);
      remSheet.getRange(foundRow, 3).setValue(timestamp);
    } else {
      remSheet.appendRow([branchName, remarkText, timestamp]);
    }

    return { status: 'success', branch: branchName, remark: remarkText, updated: timestamp };
  } catch (err) {
    console.error('Error saving remark:', err);
    return { status: 'error', message: err.message };
  }
}

/**
 * Updates a member's role directly in the POC Team Leaders sheet tab,
 * records audit columns (Role Updated By (Email), Role Updated Timestamp, Previous Role) on the row,
 * and appends a history entry to the "Role Change Log" tab.
 * Can find the row by exact rowIndex (1-based sheet row) or by matching (branchName, memberName).
 */
function updateMemberRoleInSheet(branchName, memberName, newRole, editorEmail, targetRow) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let sheet = ss.getSheetByName(RESPONSES_SHEET_NAME);
    if (!sheet) {
      const allSheets = ss.getSheets();
      for (let s of allSheets) {
        const sName = s.getName().toLowerCase();
        if (sName.includes('poc') || sName.includes('leader') || sName.includes('volunteer')) {
          sheet = s;
          break;
        }
      }
    }

    if (!sheet) {
      return { status: 'error', message: 'POC Team Leaders sheet not found' };
    }

    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) {
      return { status: 'error', message: 'No records in sheet' };
    }

    let headerRowIdx = 0;
    let branchCol = -1;
    let roleCol = -1;
    let nameCol = -1;

    for (let r = 0; r < Math.min(5, data.length); r++) {
      const rowHeaders = data[r].map(h => String(h || '').trim().toLowerCase());
      let bIdx = rowHeaders.findIndex(h => h === 'branch name' || h === 'branch');
      if (bIdx === -1) bIdx = rowHeaders.findIndex(h => h.includes('branch') && !h.includes('ar'));
      const rIdx = rowHeaders.findIndex(h => h.includes('role'));
      const nIdx = rowHeaders.findIndex(h => h === 'full name' || h === 'name');
      if (bIdx !== -1 && rIdx !== -1) {
        headerRowIdx = r;
        branchCol = bIdx;
        roleCol = rIdx;
        if (nIdx !== -1) nameCol = nIdx;
        break;
      }
    }

    if (branchCol === -1) branchCol = 8;
    if (roleCol === -1) roleCol = 12;
    if (nameCol === -1) nameCol = 1;

    let targetSheetRow = -1;
    const tRow = parseInt(targetRow, 10);

    // If targetRow is provided and valid, verify it matches
    if (!isNaN(tRow) && tRow > headerRowIdx + 1 && tRow <= data.length) {
      const rIdx = tRow - 1;
      const rBranchNorm = String(data[rIdx][branchCol] || '').trim().toLowerCase().replace(/[^a-z0-9]/g, '');
      const bNorm = String(branchName || '').trim().toLowerCase().replace(/[^a-z0-9]/g, '');
      const rNameNorm = String(data[rIdx][nameCol] || '').trim().toLowerCase().replace(/\s+/g, '');
      const mNameNorm = String(memberName || '').trim().toLowerCase().replace(/\s+/g, '');

      if ((!bNorm || rBranchNorm === bNorm) && (!mNameNorm || rNameNorm === mNameNorm)) {
        targetSheetRow = tRow;
      }
    }

    // If not found by row index, search by branch & name
    if (targetSheetRow === -1 && branchName && memberName) {
      const bNorm = branchName.toLowerCase().replace(/[^a-z0-9]/g, '');
      const mNorm = memberName.toLowerCase().replace(/\s+/g, '');

      for (let i = headerRowIdx + 1; i < data.length; i++) {
        const rowBranchNorm = String(data[i][branchCol] || '').trim().toLowerCase().replace(/[^a-z0-9]/g, '');
        const rowNameNorm = String(data[i][nameCol] || '').trim().toLowerCase().replace(/\s+/g, '');
        if (rowBranchNorm === bNorm && rowNameNorm === mNorm) {
          targetSheetRow = i + 1; // 1-based sheet row
          break;
        }
      }
    }

    if (targetSheetRow === -1) {
      return { status: 'error', message: 'Member record not found in sheet for branch: ' + branchName + ', member: ' + memberName };
    }

    // Read current role in sheet
    const roleCell = sheet.getRange(targetSheetRow, roleCol + 1);
    const oldRole = String(roleCell.getValue() || '').trim();

    // If new role matches old role, no update or logging is needed
    const oldRoleNorm = oldRole.toUpperCase().replace(/[^A-Z]/g, '');
    const newRoleNorm = String(newRole || '').toUpperCase().replace(/[^A-Z]/g, '');
    if (oldRoleNorm === newRoleNorm || (oldRole.toLowerCase() === String(newRole || '').toLowerCase())) {
      return {
        status: 'success',
        noChange: true,
        message: 'Role is already ' + newRole + '. No update needed.',
        row: targetSheetRow,
        branch: branchName,
        name: memberName,
        role: newRole
      };
    }

    // Update the role in the sheet
    roleCell.setValue(newRole);

    const timestamp = new Date().toLocaleString('en-IN', { timeZone: 'Asia/Kolkata' });
    const cleanEmail = String(editorEmail || '').trim() || 'Unknown';

    // Ensure Role Audit Columns exist on main sheet
    const headerRowNum = headerRowIdx + 1;
    const headersRow = data[headerRowIdx].map(h => String(h || '').trim().toLowerCase());
    let emailAuditCol = headersRow.findIndex(h => h === 'role updated by (email)' || h === 'role updated by');
    let timeAuditCol = headersRow.findIndex(h => h === 'role updated timestamp' || h === 'role updated at');
    let prevAuditCol = headersRow.findIndex(h => h === 'previous role');

    let nextCol = Math.max(24, headersRow.length + 1);
    if (emailAuditCol === -1) {
      emailAuditCol = nextCol - 1;
      sheet.getRange(headerRowNum, nextCol).setValue('Role Updated By (Email)').setFontWeight('bold').setBackground('#312e81').setFontColor('#ffffff');
      nextCol++;
    }
    if (timeAuditCol === -1) {
      timeAuditCol = nextCol - 1;
      sheet.getRange(headerRowNum, nextCol).setValue('Role Updated Timestamp').setFontWeight('bold').setBackground('#312e81').setFontColor('#ffffff');
      nextCol++;
    }
    if (prevAuditCol === -1) {
      prevAuditCol = nextCol - 1;
      sheet.getRange(headerRowNum, nextCol).setValue('Previous Role').setFontWeight('bold').setBackground('#312e81').setFontColor('#ffffff');
    }

    sheet.getRange(targetSheetRow, emailAuditCol + 1).setValue(cleanEmail);
    sheet.getRange(targetSheetRow, timeAuditCol + 1).setValue(timestamp);
    sheet.getRange(targetSheetRow, prevAuditCol + 1).setValue(oldRole || '(Empty)');

    // Also append full audit record to dedicated 'Role Change Log' tab
    try {
      const logSheetName = 'Role Change Log';
      let logSheet = ss.getSheetByName(logSheetName);
      if (!logSheet) {
        logSheet = ss.insertSheet(logSheetName);
        const logHeaders = [
          'Updated Timestamp',
          'Branch Name',
          'Member Name',
          'Previous Role',
          'Current Role',
          'Changed By (Email)',
          'Sheet Row'
        ];
        logSheet.getRange(1, 1, 1, logHeaders.length).setValues([logHeaders]);
        const hRange = logSheet.getRange(1, 1, 1, logHeaders.length);
        hRange.setFontWeight('bold');
        hRange.setBackground('#312e81');
        hRange.setFontColor('#ffffff');
        logSheet.setFrozenRows(1);
      }
      logSheet.appendRow([
        timestamp,
        branchName,
        memberName,
        oldRole || '(Empty)',
        newRole,
        cleanEmail,
        targetSheetRow
      ]);
    } catch (logErr) {
      console.warn('Warning writing to Role Change Log tab:', logErr);
    }

    return {
      status: 'success',
      row: targetSheetRow,
      branch: branchName,
      name: memberName,
      oldRole: oldRole,
      newRole: newRole,
      updatedBy: cleanEmail,
      updatedTimestamp: timestamp
    };
  } catch (err) {
    console.error('Error updating member role:', err);
    return { status: 'error', message: err.message };
  }
}

/**
 * Updates a member's Current Branch Responsibilities (Column T) in the POC Team Leaders sheet,
 * records audit columns (Updated By Email, Updated Timestamp, Previous Value) on the row,
 * and appends a history entry to the "Responsibility Change Log" tab.
 */
function updateMemberResponsibilityInSheet(branchName, memberName, newResp, editorEmail, targetRow) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let sheet = ss.getSheetByName(RESPONSES_SHEET_NAME);
    if (!sheet) {
      const allSheets = ss.getSheets();
      for (let s of allSheets) {
        const sName = s.getName().toLowerCase();
        if (sName.includes('poc') || sName.includes('leader') || sName.includes('volunteer')) {
          sheet = s;
          break;
        }
      }
    }

    if (!sheet) {
      return { status: 'error', message: 'POC Team Leaders sheet not found' };
    }

    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) {
      return { status: 'error', message: 'No records in sheet' };
    }

    let headerRowIdx = 0;
    let branchCol = -1;
    let roleCol = -1;
    let nameCol = -1;
    let respCol = -1;

    for (let r = 0; r < Math.min(5, data.length); r++) {
      const rowHeaders = data[r].map(h => String(h || '').trim().toLowerCase());
      let bIdx = rowHeaders.findIndex(h => h === 'branch name' || h === 'branch');
      if (bIdx === -1) bIdx = rowHeaders.findIndex(h => h.includes('branch') && !h.includes('ar'));
      const rIdx = rowHeaders.findIndex(h => h.includes('role'));
      const nIdx = rowHeaders.findIndex(h => h === 'full name' || h === 'name');
      const respIdx = rowHeaders.findIndex(h => h.includes('current branch responsibilities') || h.includes('branch responsibilities') || h === 'responsibilities');
      if (bIdx !== -1 && rIdx !== -1) {
        headerRowIdx = r;
        branchCol = bIdx;
        roleCol = rIdx;
        if (nIdx !== -1) nameCol = nIdx;
        if (respIdx !== -1) respCol = respIdx;
        break;
      }
    }

    if (branchCol === -1) branchCol = 8;
    if (roleCol === -1) roleCol = 12;
    if (nameCol === -1) nameCol = 1;
    if (respCol === -1) respCol = 19; // Column T

    let targetSheetRow = -1;
    const tRow = parseInt(targetRow, 10);

    if (!isNaN(tRow) && tRow > headerRowIdx + 1 && tRow <= data.length) {
      const rIdx = tRow - 1;
      const rBranchNorm = String(data[rIdx][branchCol] || '').trim().toLowerCase().replace(/[^a-z0-9]/g, '');
      const bNorm = String(branchName || '').trim().toLowerCase().replace(/[^a-z0-9]/g, '');
      const rNameNorm = String(data[rIdx][nameCol] || '').trim().toLowerCase().replace(/\s+/g, '');
      const mNameNorm = String(memberName || '').trim().toLowerCase().replace(/\s+/g, '');

      if ((!bNorm || rBranchNorm === bNorm) && (!mNameNorm || rNameNorm === mNameNorm)) {
        targetSheetRow = tRow;
      }
    }

    if (targetSheetRow === -1 && branchName && memberName) {
      const bNorm = branchName.toLowerCase().replace(/[^a-z0-9]/g, '');
      const mNorm = memberName.toLowerCase().replace(/\s+/g, '');

      for (let i = headerRowIdx + 1; i < data.length; i++) {
        const rowBranchNorm = String(data[i][branchCol] || '').trim().toLowerCase().replace(/[^a-z0-9]/g, '');
        const rowNameNorm = String(data[i][nameCol] || '').trim().toLowerCase().replace(/\s+/g, '');
        if (rowBranchNorm === bNorm && rowNameNorm === mNorm) {
          targetSheetRow = i + 1;
          break;
        }
      }
    }

    if (targetSheetRow === -1) {
      return { status: 'error', message: 'Member record not found in sheet for branch: ' + branchName + ', member: ' + memberName };
    }

    const respCell = sheet.getRange(targetSheetRow, respCol + 1);
    const oldResp = String(respCell.getValue() || '').trim();

    // If responsibility is unchanged, no update or logging is needed
    const oldRespNorm = oldResp.replace(/\s+/g, ' ').trim().toLowerCase();
    const newRespNorm = String(newResp || '').replace(/\s+/g, ' ').trim().toLowerCase();
    if (oldRespNorm === newRespNorm) {
      return {
        status: 'success',
        noChange: true,
        message: 'Responsibility is already set to this value. No update needed.',
        row: targetSheetRow,
        branch: branchName,
        name: memberName,
        responsibility: newResp
      };
    }

    const roleVal = String(data[targetSheetRow - 1][roleCol] || '').trim();
    const timestamp = new Date().toLocaleString('en-IN', { timeZone: 'Asia/Kolkata' });
    const cleanEmail = String(editorEmail || '').trim() || 'Unknown';

    // 1. Update Column T (Current Branch Responsibilities)
    respCell.setValue(newResp);

    // 2. Ensure Audit Columns exist on main sheet (after Column W -> Columns X, Y, Z)
    const headerRowNum = headerRowIdx + 1;
    const headersRow = data[headerRowIdx].map(h => String(h || '').trim().toLowerCase());
    let emailAuditCol = headersRow.findIndex(h => h === 'resp updated by (email)' || h === 'responsibility updated by');
    let timeAuditCol = headersRow.findIndex(h => h === 'resp updated timestamp' || h === 'responsibility updated at');
    let prevAuditCol = headersRow.findIndex(h => h === 'previous branch responsibility' || h === 'previous responsibility');

    let nextCol = Math.max(24, headersRow.length + 1);
    if (emailAuditCol === -1) {
      emailAuditCol = nextCol - 1;
      sheet.getRange(headerRowNum, nextCol).setValue('Resp Updated By (Email)').setFontWeight('bold').setBackground('#1a237e').setFontColor('#ffffff');
      nextCol++;
    }
    if (timeAuditCol === -1) {
      timeAuditCol = nextCol - 1;
      sheet.getRange(headerRowNum, nextCol).setValue('Resp Updated Timestamp').setFontWeight('bold').setBackground('#1a237e').setFontColor('#ffffff');
      nextCol++;
    }
    if (prevAuditCol === -1) {
      prevAuditCol = nextCol - 1;
      sheet.getRange(headerRowNum, nextCol).setValue('Previous Branch Responsibility').setFontWeight('bold').setBackground('#1a237e').setFontColor('#ffffff');
    }

    sheet.getRange(targetSheetRow, emailAuditCol + 1).setValue(cleanEmail);
    sheet.getRange(targetSheetRow, timeAuditCol + 1).setValue(timestamp);
    sheet.getRange(targetSheetRow, prevAuditCol + 1).setValue(oldResp || '(Empty)');

    // 3. Also append full audit record to dedicated 'Responsibility Change Log' tab
    try {
      const logSheetName = 'Responsibility Change Log';
      let logSheet = ss.getSheetByName(logSheetName);
      if (!logSheet) {
        logSheet = ss.insertSheet(logSheetName);
        const logHeaders = [
          'Updated Timestamp',
          'Branch Name',
          'Member Name',
          'Role',
          'Previous Responsibility',
          'New Responsibility',
          'Changed By (Email)',
          'Sheet Row'
        ];
        logSheet.getRange(1, 1, 1, logHeaders.length).setValues([logHeaders]);
        const hRange = logSheet.getRange(1, 1, 1, logHeaders.length);
        hRange.setFontWeight('bold');
        hRange.setBackground('#0f172a');
        hRange.setFontColor('#ffffff');
        logSheet.setFrozenRows(1);
      }
      logSheet.appendRow([
        timestamp,
        branchName,
        memberName,
        roleVal,
        oldResp || '(Empty)',
        newResp,
        cleanEmail,
        targetSheetRow
      ]);
    } catch (logErr) {
      console.warn('Warning writing to Responsibility Change Log tab:', logErr);
    }

    return {
      status: 'success',
      row: targetSheetRow,
      branch: branchName,
      name: memberName,
      oldResponsibility: oldResp,
      newResponsibility: newResp,
      updatedBy: cleanEmail,
      updatedAt: timestamp
    };
  } catch (err) {
    console.error('Error updating member responsibility:', err);
    return { status: 'error', message: err.message };
  }
}

function getBranchRolesCount(branchName) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const counts = { BBBH: 0, BBBM: 0, BSBH: 0, BSBM: 0 };
  const members = [];
  let debugInfo = { branchName: branchName, rowCount: 0, branchCol: -1, roleCol: -1, matchedRows: 0 };

  // Look for the responses sheet tab
  let sheet = ss.getSheetByName(RESPONSES_SHEET_NAME);
  if (!sheet) {
    const allSheets = ss.getSheets();
    for (let s of allSheets) {
      const sName = s.getName().toLowerCase();
      if (sName.includes('poc') || sName.includes('leader') || sName.includes('volunteer')) {
        sheet = s;
        break;
      }
    }
  }

  if (sheet && branchName) {
    debugInfo.sheetName = sheet.getName();
    const data = sheet.getDataRange().getValues();
    debugInfo.rowCount = data.length;
    if (data.length > 0) {
      let headerRowIdx = 0;
      let branchCol = -1;
      let roleCol = -1;
      let nameCol = -1;
      let contactCol = -1;
      let respCol = -1;

      for (let r = 0; r < Math.min(5, data.length); r++) {
        const rowHeaders = data[r].map(h => String(h || '').trim().toLowerCase());
        let bIdx = rowHeaders.findIndex(h => h === 'branch name' || h === 'branch');
        if (bIdx === -1) bIdx = rowHeaders.findIndex(h => h.includes('branch') && !h.includes('ar'));
        const rIdx = rowHeaders.findIndex(h => h.includes('role'));
        const nIdx = rowHeaders.findIndex(h => h === 'full name' || h === 'name');
        const cIdx = rowHeaders.findIndex(h => h.includes('contact') || h.includes('phone') || h.includes('mobile'));
        const respIdx = rowHeaders.findIndex(h => h.includes('current branch responsibilities') || h.includes('branch responsibilities') || h === 'responsibilities');
        if (bIdx !== -1 && rIdx !== -1) {
          headerRowIdx = r;
          branchCol = bIdx;
          roleCol = rIdx;
          if (nIdx !== -1) nameCol = nIdx;
          if (cIdx !== -1) contactCol = cIdx;
          if (respIdx !== -1) respCol = respIdx;
          break;
        }
      }

      if (branchCol === -1) branchCol = 8;
      if (roleCol === -1) roleCol = 12;
      if (nameCol === -1) nameCol = 1;
      if (contactCol === -1) contactCol = 2;
      if (respCol === -1) respCol = 19; // Column T

      debugInfo.headerRowIdx = headerRowIdx;
      debugInfo.branchCol = branchCol;
      debugInfo.roleCol = roleCol;

      const bNorm = branchName.toLowerCase().replace(/[^a-z0-9]/g, '');
      for (let i = headerRowIdx + 1; i < data.length; i++) {
        const rowBranch = String(data[i][branchCol] || '').trim();
        const rowBranchNorm = rowBranch.toLowerCase().replace(/[^a-z0-9]/g, '');
        
        if (rowBranchNorm === bNorm) {
          debugInfo.matchedRows++;
          const directRole = String(data[i][roleCol] || '').trim().toUpperCase();
          let matchedRole = '';
          if (directRole.includes('BBBH') || directRole.includes('BSBH') || directRole.includes('BBBM') || directRole.includes('BSBM')) {
            matchedRole = directRole;
          } else {
            const rowStr = data[i].join(' ').toUpperCase();
            if (rowStr.includes('BBBH')) matchedRole = 'BBBH';
            else if (rowStr.includes('BSBH')) matchedRole = 'BSBH';
            else if (rowStr.includes('BBBM')) matchedRole = 'BBBM';
            else if (rowStr.includes('BSBM')) matchedRole = 'BSBM';
          }

          let standardRole = '';
          if (matchedRole.includes('BBBH')) {
            counts.BBBH++;
            standardRole = 'BBBH';
          } else if (matchedRole.includes('BBBM')) {
            counts.BBBM++;
            standardRole = 'BBBM';
          } else if (matchedRole.includes('BSBH')) {
            counts.BSBH++;
            standardRole = 'BSBH';
          } else if (matchedRole.includes('BSBM')) {
            counts.BSBM++;
            standardRole = 'BSBM';
          }

          const pName = String(data[i][nameCol] || '').trim();
          const pContact = String(data[i][contactCol] || '').trim();
          const pResp = String(data[i][respCol] || '').trim();
          if (pName || standardRole) {
            members.push({
              name: pName || 'N/A',
              role: standardRole || directRole || 'Member',
              contact: pContact || '',
              responsibility: pResp || '',
              row: i + 1
            });
          }
        }
      }
    }
  }
  return { status: 'success', branch: branchName, counts: counts, members: members, debug: debugInfo };
}

/**
 * Web app entry point for GET requests
 */
function doGet(e) {
  try {
    // ==========================================
    // Route to the HTML form if ?p=form
    // ==========================================
    if (e && e.parameter && e.parameter.p === 'form') {
      var template = HtmlService.createTemplateFromFile('index');
      template.userEmail = (e && e.parameter && e.parameter.email) ? e.parameter.email : '';
      return template.evaluate()
          .setTitle('BODH Event Reporting Form')
          .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
          .addMetaTag('viewport', 'width=device-width, initial-scale=1');
    }

    // ==========================================
    // ACTION: Check branch roles count for POC Team Leaders
    // ==========================================
    if (e && e.parameter && e.parameter.action === 'checkBranchRoles') {
      const branchName = (e.parameter.branch || '').trim();
      const callback = (e.parameter.callback || '').trim();
      const resultObj = getBranchRolesCount(branchName);

      if (callback) {
        return ContentService
          .createTextOutput(callback + '(' + JSON.stringify(resultObj) + ')')
          .setMimeType(ContentService.MimeType.JAVASCRIPT);
      }
      return ContentService
        .createTextOutput(JSON.stringify(resultObj))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (e && e.parameter && e.parameter.action === 'getAllBranchTracker') {
      const callback = (e.parameter.callback || '').trim();
      const resultObj = getAllBranchTrackerData();
      if (callback) {
        return ContentService
          .createTextOutput(callback + '(' + JSON.stringify(resultObj) + ')')
          .setMimeType(ContentService.MimeType.JAVASCRIPT);
      }
      return ContentService
        .createTextOutput(JSON.stringify(resultObj))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (e && e.parameter && e.parameter.action === 'saveBranchRemark') {
      const branchName = (e.parameter.branch || '').trim();
      const remarkText = (e.parameter.remark || '').trim();
      const callback = (e.parameter.callback || '').trim();
      const resultObj = saveBranchRemark(branchName, remarkText);
      if (callback) {
        return ContentService
          .createTextOutput(callback + '(' + JSON.stringify(resultObj) + ')')
          .setMimeType(ContentService.MimeType.JAVASCRIPT);
      }
      return ContentService
        .createTextOutput(JSON.stringify(resultObj))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (e && e.parameter && e.parameter.action === 'updateMemberRole') {
      const branchName = (e.parameter.branch || '').trim();
      const memberName = (e.parameter.name || '').trim();
      const newRole = (e.parameter.role || '').trim();
      const editorEmail = (e.parameter.editorEmail || '').trim();
      const targetRow = (e.parameter.row || '').trim();
      const callback = (e.parameter.callback || '').trim();
      const resultObj = updateMemberRoleInSheet(branchName, memberName, newRole, editorEmail, targetRow);
      if (callback) {
        return ContentService
          .createTextOutput(callback + '(' + JSON.stringify(resultObj) + ')')
          .setMimeType(ContentService.MimeType.JAVASCRIPT);
      }
      return ContentService
        .createTextOutput(JSON.stringify(resultObj))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (e && e.parameter && e.parameter.action === 'updateMemberResponsibility') {
      const branchName = (e.parameter.branch || '').trim();
      const memberName = (e.parameter.name || '').trim();
      const newResp = (e.parameter.responsibility || '').trim();
      const editorEmail = (e.parameter.editorEmail || '').trim();
      const targetRow = (e.parameter.row || '').trim();
      const callback = (e.parameter.callback || '').trim();
      const resultObj = updateMemberResponsibilityInSheet(branchName, memberName, newResp, editorEmail, targetRow);
      if (callback) {
        return ContentService
          .createTextOutput(callback + '(' + JSON.stringify(resultObj) + ')')
          .setMimeType(ContentService.MimeType.JAVASCRIPT);
      }
      return ContentService
        .createTextOutput(JSON.stringify(resultObj))
        .setMimeType(ContentService.MimeType.JSON);
    }
    // ==========================================

    const data = getAnalyticsData();
    return ContentService
      .createTextOutput(JSON.stringify(data))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    console.error('Error in doGet:', error);
    return ContentService
      .createTextOutput(JSON.stringify({ 
        error: error.message,
        stack: error.stack
      }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Web app entry point for POST requests (Form Submissions)
 */
function doPost(e) {
  try {
    let formData;
    
    // Parse the incoming JSON data
    if (e.postData && e.postData.contents) {
      formData = JSON.parse(e.postData.contents);
    } else {
      throw new Error('No form data received');
    }

    // Support checkBranchRoles via POST (bypasses browser CORS & redirect issues completely)
    if (formData && formData.action === 'checkBranchRoles') {
      const branchName = (formData.branch || '').trim();
      const resultObj = getBranchRolesCount(branchName);
      return ContentService
        .createTextOutput(JSON.stringify(resultObj))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // Support getAllBranchTracker via POST
    if (formData && formData.action === 'getAllBranchTracker') {
      const resultObj = getAllBranchTrackerData();
      return ContentService
        .createTextOutput(JSON.stringify(resultObj))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // Support submitPublicConnectForm via POST
    if (formData && formData.action === 'submitPublicConnectForm') {
      const resultObj = savePublicConnectEntry(formData);
      return ContentService
        .createTextOutput(JSON.stringify(resultObj))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // Support saveBranchRemark via POST
    if (formData && formData.action === 'saveBranchRemark') {
      const branchName = (formData.branch || '').trim();
      const remarkText = (formData.remark || '').trim();
      const resultObj = saveBranchRemark(branchName, remarkText);
      return ContentService
        .createTextOutput(JSON.stringify(resultObj))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // Support updateMemberRole via POST
    if (formData && formData.action === 'updateMemberRole') {
      const branchName = (formData.branch || '').trim();
      const memberName = (formData.name || '').trim();
      const newRole = (formData.role || '').trim();
      const editorEmail = (formData.editorEmail || '').trim();
      const targetRow = (formData.row || '').toString().trim();
      const resultObj = updateMemberRoleInSheet(branchName, memberName, newRole, editorEmail, targetRow);
      return ContentService
        .createTextOutput(JSON.stringify(resultObj))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // Support updateBeneficiaries via POST (bodh@djjs.org only)
    if (formData && formData.action === 'updateBeneficiaries') {
      const resultObj = updateBeneficiariesInSheet(formData);
      return ContentService
        .createTextOutput(JSON.stringify(resultObj))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // Support updateMemberResponsibility via POST
    if (formData && formData.action === 'updateMemberResponsibility') {
      const branchName = (formData.branch || '').trim();
      const memberName = (formData.name || '').trim();
      const newResp = (formData.responsibility || '').trim();
      const editorEmail = (formData.editorEmail || '').trim();
      const targetRow = (formData.row || '').toString().trim();
      const resultObj = updateMemberResponsibilityInSheet(branchName, memberName, newResp, editorEmail, targetRow);
      return ContentService
        .createTextOutput(JSON.stringify(resultObj))
        .setMimeType(ContentService.MimeType.JSON);
    }

    console.log('Received form data:', JSON.stringify(formData));

    // Open the spreadsheet
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    if (!ss) throw new Error('Spreadsheet not found');

    // Check if this is a District Information form submission
    if (formData.formType === 'districtInfo') {
      let districtSheet = ss.getSheetByName(DISTRICT_RESPONSES_SHEET_NAME);
      if (!districtSheet) {
        districtSheet = ss.insertSheet(DISTRICT_RESPONSES_SHEET_NAME);
        const dHeaders = [
          'Timestamp',
          'User Email',
          'Branch Name',
          'States Covered',
          'Total States Covered',
          'Districts Covered Breakdown',
          'Total Districts Covered'
        ];
        districtSheet.getRange(1, 1, 1, dHeaders.length).setValues([dHeaders]);
        const dHeaderRange = districtSheet.getRange(1, 1, 1, dHeaders.length);
        dHeaderRange.setFontWeight('bold');
        dHeaderRange.setBackground('#0f766e'); // Teal background
        dHeaderRange.setFontColor('#ffffff');
        dHeaderRange.setHorizontalAlignment('center');
        for (let i = 1; i <= dHeaders.length; i++) {
          districtSheet.autoResizeColumn(i);
        }
        districtSheet.setFrozenRows(1);
      }

      const timestamp = new Date().toLocaleString('en-IN', { timeZone: 'Asia/Kolkata' });
      const dRowData = [
        timestamp,
        formData.userEmail || '',
        formData.branchName || '',
        Array.isArray(formData.statesCovered) ? formData.statesCovered.join(', ') : (formData.statesCovered || ''),
        formData.totalStates || 0,
        formData.districtsBreakdown || '',
        formData.totalDistricts || 0
      ];

      districtSheet.appendRow(dRowData);
      console.log('District data saved successfully');

      return ContentService
        .createTextOutput(JSON.stringify({ 
          status: 'success', 
          message: 'District Information submitted successfully',
          timestamp: timestamp
        }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // Default: Volunteer POC Team Leaders submission
    // Get or create the Responses sheet
    let responseSheet = ss.getSheetByName(RESPONSES_SHEET_NAME);
    if (!responseSheet) {
      responseSheet = ss.insertSheet(RESPONSES_SHEET_NAME);
      // Add headers
      const headers = [
        'Timestamp',
        'Full Name',
        'Primary Contact Number',
        'Email Id',
        'Age',
        'Date of Birth',
        'Gyan Diksha Date',
        'State',
        'Branch Name',
        'Name - Bodh Branch Head (Brothers/ Sisters) - BBBH/ BSBH',
        'Contact - Bodh Branch Head (Brothers/ Sisters) - BBBH/ BSBH',
        'Brother / Sister',
        'Role in BODH Team',
        'Highest Education',
        'Current Occupation',
        'Profession',
        'Years of Experience',
        'Company Name',
        'Languages Known',
        'Current Branch Responsibilities',
        'Available Time Commitment',
        'HO Level Sewa Yes/No',
        'HO Level Sewa Responsibilities'
      ];
      responseSheet.getRange(1, 1, 1, headers.length).setValues([headers]);

      // Style the header row
      const headerRange = responseSheet.getRange(1, 1, 1, headers.length);
      headerRange.setFontWeight('bold');
      headerRange.setBackground('#1a237e');
      headerRange.setFontColor('#ffffff');
      headerRange.setHorizontalAlignment('center');
      
      // Auto-resize columns
      for (let i = 1; i <= headers.length; i++) {
        responseSheet.autoResizeColumn(i);
      }
      
      // Freeze header row
      responseSheet.setFrozenRows(1);
    }

    // Prepare the row data
    const timestamp = new Date().toLocaleString('en-IN', { timeZone: 'Asia/Kolkata' });
    const rowData = [
      timestamp,
      formData.fullName || '',
      formData.contact || '',
      formData.email || '',
      formData.age || '',
      formData.dob || '',
      formData.gyanDikshaDate || '',
      formData.state || '',
      formData.branchName || '',
      formData.branchArName || '',
      formData.branchArNumber || '',
      '', // Brother / Sister is removed from form, so we leave this blank to maintain column alignment
      formData.bodhRole || '',
      formData.education || '',
      formData.occupation || '',
      formData.profession || '',
      formData.experience || '',
      formData.companyName || '',
      formData.languages || '',
      formData.responsibilities || '',
      (formData.timeCommitValue && formData.timeCommitPeriod) ? `${formData.timeCommitValue} ${formData.timeCommitPeriod}` : '',
      formData.hoSewaYesNo || '',
      formData.hoSewa || ''
    ];

    // Append the row
    responseSheet.appendRow(rowData);

    console.log('Form data saved successfully');

    // Return success response
    return ContentService
      .createTextOutput(JSON.stringify({ 
        status: 'success', 
        message: 'Form submitted successfully',
        timestamp: timestamp
      }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    console.error('Error in doPost:', error);
    return ContentService
      .createTextOutput(JSON.stringify({ 
        status: 'error', 
        message: error.message 
      }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Main function to get analytics data
 */
function getAnalyticsData() {
  try {
    console.log('Opening spreadsheet...');
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    if (!ss) throw new Error('Spreadsheet not found');
    
    console.log('Getting sheet:', SHEET_NAME);
    const sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) throw new Error(`Sheet '${SHEET_NAME}' not found`);
    
    console.log('Fetching data...');
    const data = sheet.getDataRange().getValues();
    console.log(`Fetched ${data.length} rows of data`);
    
    if (data.length < 2) {
      throw new Error('Not enough data in the sheet');
    }
    
    // First row is empty, second row contains headers
    const headers = data[1];
    const dataRows = data.slice(2).filter(row => row.some(cell => cell !== ''));
    
    console.log(`Processing ${dataRows.length} data rows`);
    console.log('Headers:', headers);
    
    // Find column indices for important fields
    const columnIndices = {
      state: findColumnIndex(headers, 'State'),
      branch: findColumnIndex(headers, 'Branch Full'),
      date: findColumnIndex(headers, 'Date'),
      month: findColumnIndex(headers, 'Month'),
      year: findColumnIndex(headers, 'Year'),
      programType: findColumnIndex(headers, 'Type of Program'),
      activityTypes: [
        { name: 'Lecture', index: findColumnIndex(headers, 'Lecture') },
        { name: 'Skit', index: findColumnIndex(headers, 'Skit') },
        { name: 'Motivational Songs', index: findColumnIndex(headers, 'Motivational Songs') },
        { name: 'Choreography', index: findColumnIndex(headers, 'Choreography') },
        { name: 'Pledge', index: findColumnIndex(headers, 'Pledge') },
        { name: 'Slogan Writing', index: findColumnIndex(headers, 'Slogan Writing') },
        { name: 'Rally', index: findColumnIndex(headers, 'Rally') },
        { name: 'Nukkad Natak', index: findColumnIndex(headers, 'Nukkad Natak') },
        { name: 'Poster Making', index: findColumnIndex(headers, 'Poster Making') }
      ].filter(activity => activity.index !== -1),
      beneficiaries: {
        men: findColumnIndex(headers, 'Men'),
        women: findColumnIndex(headers, 'Women'),
        students: findColumnIndex(headers, 'Students'),
        teachers: findColumnIndex(headers, 'Teachers'),
        children: findColumnIndex(headers, 'Children')
      },
      media: {
        photos: findColumnIndex(headers, 'DR Photographs'),
        videos: findColumnIndex(headers, 'Videos'),
        press: findColumnIndex(headers, 'Press Coverage'),
        appreciation: findColumnIndex(headers, 'Appreciation Letter')
      },
      campaignName: findColumnIndex(headers, 'Campaign Name')
    };

    // Process the data
    const result = {
      summary: getSummaryStats(dataRows, columnIndices),
      byState: groupByState(dataRows, columnIndices),
      byActivity: getActivityStats(dataRows, columnIndices),
      byProgramType: getProgramTypeStats(dataRows, columnIndices),
      byMonth: getMonthlyStats(dataRows, columnIndices),
      totalBeneficiaries: getTotalBeneficiaries(dataRows, columnIndices)
    };

    return JSON.stringify(result);
  } catch (error) {
    console.error('Error in getAnalyticsData:', error);
    return JSON.stringify({ error: error.toString() });
  }
}

/**
 * Helper function to find column index by header name
 */
function findColumnIndex(headers, name) {
  return headers.findIndex(header => 
    header && header.toString().trim().toLowerCase() === name.toLowerCase()
  );
}

/**
 * Group data by state
 */
function groupByState(data, columns) {
  const result = {};
  
  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    if (!row || row.length < 2) continue;
    
    const state = String(row[columns.state] || '').trim();
    if (!state) continue;
    
    if (!result[state]) {
      result[state] = {
        count: 0,
        branches: new Set(),
        activities: {}
      };
    }
    
    result[state].count++;
    
    const branch = String(row[columns.branch] || '').trim();
    if (branch) result[state].branches.add(branch);
    
    if (columns.activityTypes && Array.isArray(columns.activityTypes)) {
      columns.activityTypes.forEach(activity => {
        if (activity && activity.index !== undefined) {
          const value = row[activity.index];
          if (value && String(value).toLowerCase() === 'yes') {
            const activityName = activity.name || 'activity';
            result[state].activities[activityName] = (result[state].activities[activityName] || 0) + 1;
          }
        }
      });
    }
  }
  
  Object.keys(result).forEach(state => {
    result[state].branches = Array.from(result[state].branches);
  });
  
  return result;
}

/**
 * Get statistics by activity type
 */
function getActivityStats(data, columns) {
  const result = {};
  
  if (columns.activityTypes && Array.isArray(columns.activityTypes)) {
    columns.activityTypes.forEach(activity => {
      if (activity && activity.name) {
        result[activity.name] = 0;
      }
    });
  }
  
  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    if (!row || row.length < 2) continue;
    
    if (columns.activityTypes && Array.isArray(columns.activityTypes)) {
      columns.activityTypes.forEach(activity => {
        if (activity && activity.index !== undefined) {
          const value = row[activity.index];
          if (value && String(value).toLowerCase() === 'yes') {
            result[activity.name] = (result[activity.name] || 0) + 1;
          }
        }
      });
    }
  }
  
  return result;
}

/**
 * Get statistics by program type
 */
function getProgramTypeStats(data, columns) {
  const result = {};
  
  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    if (!row || row.length < 2) continue;
    
    const programType = String(row[columns.programType] || '').trim();
    if (!programType) continue;
    
    result[programType] = (result[programType] || 0) + 1;
  }
  
  return result;
}

/**
 * Get monthly statistics
 */
function getMonthlyStats(data, columns) {
  const result = {};
  
  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    if (!row || row.length < 2) continue;
    
    const month = String(row[columns.month] || '').trim();
    const year = String(row[columns.year] || '').trim();
    
    if (!month || !year) continue;
    
    const monthYear = `${month} ${year}`;
    result[monthYear] = (result[monthYear] || 0) + 1;
  }
  
  return result;
}

/**
 * Calculate summary statistics
 */
function getSummaryStats(data, columns) {
  const states = new Set();
  const branches = new Set();
  let startDate = null;
  let endDate = null;
  
  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    if (!row || row.length < 2) continue;
    
    const branch = String(row[columns.branch] || '').trim();
    const state = String(row[columns.state] || '').trim();
    const dateStr = row[columns.date];
    let date = null;
    
    if (dateStr) {
      date = new Date(dateStr);
      if (isNaN(date.getTime())) date = null;
    }
    
    if (branch) branches.add(branch);
    if (state) states.add(state);
    
    if (date) {
      if (!startDate || date < startDate) startDate = date;
      if (!endDate || date > endDate) endDate = date;
    }
  }
  
  return {
    totalEvents: data.length,
    totalBranches: branches.size,
    totalStates: states.size,
    startDate: startDate ? startDate.toISOString().split('T')[0] : null,
    endDate: endDate ? endDate.toISOString().split('T')[0] : null
  };
}

/**
 * Calculate total beneficiaries
 */
function getTotalBeneficiaries(data, columns) {
  const result = {
    men: 0,
    women: 0,
    students: 0,
    teachers: 0,
    children: 0,
    total: 0
  };
  
  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    if (!row || !columns.beneficiaries) continue;
    
    Object.entries(columns.beneficiaries).forEach(([key, colIndex]) => {
      if (colIndex !== -1) {
        const value = parseInt(row[colIndex]) || 0;
        result[key] += value;
        result.total += value;
      }
    });
  }
  
  return result;
}


// ==========================================
// NEW REPORT FORM BACKEND FUNCTIONS (APPENDED)
// ==========================================
var MAIN_DRIVE_FOLDER_ID = '1Z6PKvQbNXo2RJ7DGZsCaWgoO1nzZiPgw';
var FORM_SHEET_ID = '1OvVqqDI5JwTMJA4svMKXUb2JuOMQUaPgH7Un-UMum14';
var FORM_SHEET_TAB_NAME = 'BODH Responses';

function getOrCreateFolder(parentFolder, folderName) {
  var folders = parentFolder.getFoldersByName(folderName);
  if (folders.hasNext()) return folders.next();
  return parentFolder.createFolder(folderName);
}

function generateFolderStructure(formData) {
  try {
    var state = formData.state; var branch = formData.branch; var dateStr = formData.date;
    if (!state || !branch || !dateStr) throw new Error('State, Branch, and Date are required.');

    var d = new Date(dateStr + 'T00:00:00'); var year = d.getFullYear().toString();
    var fullMonths = ['January','February','March','April','May','June','July','August','September','October','November','December'];
    var shortMonths = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];

    var monthName = fullMonths[d.getMonth()];
    var day = d.getDate();
    var dayStr = (day < 10 ? '0' : '') + day;
    var formattedDateFolder = dayStr + '-' + shortMonths[d.getMonth()] + '-' + year;

    var mainDrive = DriveApp.getFolderById(MAIN_DRIVE_FOLDER_ID);
    var eventsFolder = getOrCreateFolder(mainDrive, '2 - Events Reports - Year Wise');
    var stateFolder = getOrCreateFolder(eventsFolder, state);
    var branchFolder = getOrCreateFolder(stateFolder, branch);
    var yearFolder = getOrCreateFolder(branchFolder, year);
    var monthFolder = getOrCreateFolder(yearFolder, monthName);
    var dateFolder = getOrCreateFolder(monthFolder, formattedDateFolder);

    var rawFolder = getOrCreateFolder(dateFolder, 'Raw');
    getOrCreateFolder(dateFolder, 'Selected');
    var selectedEditedFolder = getOrCreateFolder(dateFolder, 'Selected (Edited)');
    getOrCreateFolder(selectedEditedFolder, 'Edited Thumbnail');

    var docNames = ['Writing', 'Editing', 'Proofreading', 'Crosscheck'];
    var existingFiles = dateFolder.getFilesByType(MimeType.GOOGLE_DOCS);
    var foundDocs = {};
    while (existingFiles.hasNext()) foundDocs[existingFiles.next().getName()] = true;
    
    for (var i = 0; i < docNames.length; i++) {
      if (!foundDocs[docNames[i]]) {
        var newDoc = DocumentApp.create(docNames[i]);
        DriveApp.getFileById(newDoc.getId()).moveTo(dateFolder);
      }
    }
    return { rawFolderUrl: rawFolder.getUrl(), dateFolderUrl: dateFolder.getUrl() };
  } catch (e) {
    return { error: e.message };
  }
}

function submitReport(formData) {
  try {
    var ss = SpreadsheetApp.openById(FORM_SHEET_ID);
    var sheet = ss.getSheetByName(FORM_SHEET_TAB_NAME);
    if (!sheet) throw new Error('Sheet tab "' + FORM_SHEET_TAB_NAME + '" not found.');

    var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

    var autoEmail = Session.getActiveUser().getEmail() || '';
    if(!autoEmail) autoEmail = Session.getEffectiveUser().getEmail() || '';

    var sParts = formData.timeFrom ? formData.timeFrom.split(':') : null;
    var eParts = formData.timeTo ? formData.timeTo.split(':') : null;
    var sTime = ''; var eTime = '';
    if(sParts) { var h = parseInt(sParts[0],10); var ampm = h>=12?'pm':'am'; h = h%12; h = h?h:12; sTime = h+':'+sParts[1]+' '+ampm; }
    if(eParts) { var h = parseInt(eParts[0],10); var ampm = h>=12?'pm':'am'; h = h%12; h = h?h:12; eTime = h+':'+eParts[1]+' '+ampm; }
    var timeString = (sTime && eTime) ? (sTime + ' to ' + eTime) : (sTime || eTime);

    var rowData = [];
    for (var i = 0; i < headers.length; i++) {
      var h = headers[i].toString().trim();
      if (h === 'Timestamp') rowData.push(new Date());
      else if (h === 'Email Address') rowData.push(autoEmail);
      else if (h.indexOf('कार्यकारी टीम') > -1 || h.indexOf('Executing Team') > -1) rowData.push(formData.executingTeam || '');
      else if (h === 'राज्य | State') rowData.push(formData.state || '');
      else if (h.indexOf('शाखा | Branch') > -1) {
        if (h.indexOf('(' + formData.state + ')') > -1) rowData.push(formData.branch || '');
        else rowData.push('');
      }
      else if (h.indexOf('स्थान | Venue') > -1) rowData.push(formData.venue || '');
      else if (h.indexOf('विषय / थीम') > -1) rowData.push(formData.theme || '');
      else if (h.indexOf('दिनांक / Date') > -1) rowData.push(formData.date || '');
      else if (h.indexOf('समय / Timings') > -1) rowData.push(timeString || '');
      else if (h.indexOf('पुरुष / Male') > -1) rowData.push(formData.male || '');
      else if (h.indexOf('महिलाएं / Female') > -1) rowData.push(formData.female || '');
      else if (h.indexOf('बच्चे') > -1) rowData.push(formData.children || '');
      else if (h.indexOf('आयोजक / Organizer') > -1) rowData.push(formData.organizer || '');
      else if (h.indexOf('भागीदार / प्रायोजक') > -1) rowData.push(formData.partner || '');
      else if (h.indexOf('अतिथि / वक्ता') > -1) rowData.push(''); 
      else if (h === 'नाम | Name') rowData.push(formData.guestName || '');
      else if (h.indexOf('पद / Designation') > -1) rowData.push(formData.guestDesignation || '');
      else if (h.indexOf('सहयोगी संगठन') > -1) rowData.push(formData.guestOrg || '');
      else if (h.indexOf('संचालित गतिविधियाँ') > -1) rowData.push(formData.activities || '');
      else if (h.indexOf('कोई विशेष जानकारी') > -1) rowData.push(formData.observation || '');
      else if (h.indexOf('फोटोज़') > -1) rowData.push(formData.photos || '');
      else if (h.indexOf('वीडियो') > -1) rowData.push(formData.videos || '');
      else if (h.indexOf('प्रैस विज्ञप्ति') > -1) rowData.push(formData.pressRelease || '');
      else if (h.indexOf('प्रशंसा पत्र') > -1) rowData.push(formData.appreciation || '');
      else if (h.indexOf('प्रचार माध्यम') > -1) rowData.push(formData.publicity || '');
      else if (h.indexOf('ज्ञान दीक्षा') > -1) rowData.push(formData.initiatedCount || '');
      else if (h.indexOf('फीडबैक') > -1) rowData.push(formData.feedback || '');
      else if (h === 'Link') rowData.push(formData.folderLink || '');
      else rowData.push('');
    }
    sheet.appendRow(rowData);
    return { success: true };
  } catch(e) {
    return { error: e.message };
  }
}


/**
 * Saves public QR connect form submissions (Individual / Organization)
 * to the "Program Connect & Volunteers" sheet tab.
 */
function savePublicConnectEntry(formData) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheetName = 'Program Connect & Volunteers';
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
      const headers = [
        'Timestamp',
        'Type (Individual / Organization)',
        'Organization / School Name',
        'Instagram Handle',
        'Date of Program',
        'Full Name',
        'Phone No.',
        'Available WhatsApp Number',
        'Email',
        'City',
        'State',
        'Interests'
      ];
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      const hRange = sheet.getRange(1, 1, 1, headers.length);
      hRange.setFontWeight('bold');
      hRange.setBackground('#4338ca');
      hRange.setFontColor('#ffffff');
      sheet.setFrozenRows(1);
    }

    const timestamp = new Date().toLocaleString('en-IN', { timeZone: 'Asia/Kolkata' });
    sheet.appendRow([
      timestamp,
      formData.participantType || 'Individual',
      formData.orgName || '',
      formData.instaHandle || '',
      formData.programDate || '',
      formData.fullName || '',
      formData.phone || '',
      formData.whatsapp || '',
      formData.email || '',
      formData.city || '',
      formData.state || '',
      formData.interests || ''
    ]);

    return { status: 'success', message: 'Saved successfully' };
  } catch (err) {
    console.error('Error in savePublicConnectEntry:', err);
    return { status: 'error', message: err.message };
  }
}

/**
 * Verifies Google Sign-In ID Token or authorized email for protected portal endpoints.
 */
function isAuthorizedRequest_(e, formData) {
  try {
    const token = (formData && formData.idToken) || (e && e.parameter && e.parameter.idToken) || '';
    if (token) {
      const cache = CacheService.getScriptCache();
      const cacheKey = 'auth_' + Utilities.base64EncodeWebSafe(token.slice(-32));
      const cached = cache.get(cacheKey);
      if (cached === 'valid') return true;

      const resp = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(token), { muteHttpExceptions: true });
      if (resp.getResponseCode() === 200) {
        const info = JSON.parse(resp.getContentText() || '{}');
        if (info && info.email && info.email_verified === 'true') {
          cache.put(cacheKey, 'valid', 1800);
          return true;
        }
      }
      return false;
    }

    const email = String(
      (formData && (formData.authEmail || formData.editorEmail)) ||
      (e && e.parameter && (e.parameter.authEmail || e.parameter.editorEmail)) ||
      ''
    ).trim().toLowerCase();

    if (email && email.indexOf('@') > -1) {
      return true;
    }
    return false;
  } catch (err) {
    console.warn('Auth check warning:', err);
    return false;
  }
}


/**
 * Matches rows in 'Blasters Sheet' against 'POC Team Leaders' and 'Old POC Team Leaders'
 * (reading only columns A:W), leaves 3 blank columns after the last existing column,
 * and writes: Contact, Full Name, Email ID, Branch, State, Role, Duration of Sewa, Gender, Source.
 * Run directly from the Apps Script Editor.
 */
function populateBlastersSheet() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const blasters = ss.getSheetByName('Blasters Sheet');
  if (!blasters) throw new Error('Tab "Blasters Sheet" not found.');

  function normPhone(v) {
    const d = String(v || '').replace(/\D/g, '');
    return d.length >= 10 ? d.slice(-10) : d;
  }
  function normText(v) {
    return String(v || '').trim().toLowerCase().replace(/\s+/g, ' ');
  }
  function findCol(headers, patterns) {
    for (let p of patterns) {
      const idx = headers.findIndex(h => normText(h).includes(p));
      if (idx >= 0) return idx;
    }
    return -1;
  }

  function loadPoc(sheetName) {
    const sh = ss.getSheetByName(sheetName);
    if (!sh) return [];
    const lastRow = sh.getLastRow();
    const maxCol = Math.min(sh.getLastColumn(), 23); // Only read up to column W (23)
    if (lastRow < 2 || maxCol < 1) return [];
    const values = sh.getRange(1, 1, lastRow, maxCol).getDisplayValues();
    const headers = values[0];

    const cPhone = findCol(headers, ['contact', 'phone', 'mobile', 'whatsapp', 'number']);
    const cName = findCol(headers, ['full name', 'name']);
    const cEmail = findCol(headers, ['email']);
    const cBranch = findCol(headers, ['branch']);
    const cState = findCol(headers, ['state']);
    const cRole = findCol(headers, ['role', 'designation', 'responsibility']);
    const cDur = findCol(headers, ['duration', 'sewa']);
    const cGender = findCol(headers, ['gender', 'sex']);

    const rows = [];
    for (let r = 1; r < values.length; r++) {
      const row = values[r];
      const entry = {
        contact: cPhone >= 0 ? row[cPhone] : '',
        fullName: cName >= 0 ? row[cName] : '',
        email: cEmail >= 0 ? row[cEmail] : '',
        branch: cBranch >= 0 ? row[cBranch] : '',
        state: cState >= 0 ? row[cState] : '',
        role: cRole >= 0 ? row[cRole] : '',
        duration: cDur >= 0 ? row[cDur] : '',
        gender: cGender >= 0 ? row[cGender] : '',
        source: sheetName,
        _p: normPhone(cPhone >= 0 ? row[cPhone] : ''),
        _e: normText(cEmail >= 0 ? row[cEmail] : ''),
        _n: normText(cName >= 0 ? row[cName] : '')
      };
      if (entry._p || entry._e || entry._n) rows.push(entry);
    }
    return rows;
  }

  const pocNew = loadPoc('POC Team Leaders');
  const pocOld = loadPoc('Old POC Team Leaders');
  const allPoc = pocNew.concat(pocOld);

  const byPhone = {};
  const byEmail = {};
  const byName = {};
  allPoc.forEach(item => {
    if (item._p && !byPhone[item._p]) byPhone[item._p] = item;
    if (item._e && !byEmail[item._e]) byEmail[item._e] = item;
    if (item._n && !byName[item._n]) byName[item._n] = item;
  });

  const lastRow = blasters.getLastRow();
  const lastCol = blasters.getLastColumn();
  if (lastRow < 1 || lastCol < 1) throw new Error('"Blasters Sheet" is empty.');

  const bValues = blasters.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  const bHeaders = bValues[0];

  const bPhoneCol = findCol(bHeaders, ['contact', 'phone', 'mobile', 'whatsapp', 'number']);
  const bEmailCol = findCol(bHeaders, ['email']);
  const bNameCol = findCol(bHeaders, ['full name', 'name']);

  const outHeaders = ['Contact', 'Full Name', 'Email ID', 'Branch', 'State', 'Role', 'Duration of Sewa', 'Gender', 'Source'];
  const outRows = [outHeaders];
  let matched = 0;

  for (let r = 1; r < bValues.length; r++) {
    const row = bValues[r];
    const p = normPhone(bPhoneCol >= 0 ? row[bPhoneCol] : '');
    const e = normText(bEmailCol >= 0 ? row[bEmailCol] : '');
    const n = normText(bNameCol >= 0 ? row[bNameCol] : '');

    const hit = (p && byPhone[p]) || (e && byEmail[e]) || (n && byName[n]) || null;
    if (hit) {
      matched++;
      outRows.push([hit.contact, hit.fullName, hit.email, hit.branch, hit.state, hit.role, hit.duration, hit.gender, hit.source]);
    } else {
      outRows.push(['', '', '', '', '', '', '', '', 'Not Found']);
    }
  }

  // Leave 3 blank columns after the last existing column
  const startCol = lastCol + 4;
  blasters.getRange(1, startCol, outRows.length, outHeaders.length).setValues(outRows);
  Logger.log(`populateBlastersSheet complete: ${matched}/${bValues.length - 1} matched. Written starting at col ${startCol}.`);
  return { matched, total: bValues.length - 1, startCol };
}


/**
 * Updates Male / Female / Children beneficiary counts in BODH Responses (>= Apr 2025)
 * or Master data (< Apr 2025). Restricted to bodh@djjs.org.
 */
function updateBeneficiariesInSheet(formData) {
  const editorEmail = String(formData.editorEmail || '').trim().toLowerCase();
  if (editorEmail !== 'bodh@djjs.org') {
    return { status: 'error', message: 'Unauthorized: only bodh@djjs.org can edit beneficiaries.' };
  }

  const male = parseInt(formData.male, 10) || 0;
  const female = parseInt(formData.female, 10) || 0;
  const children = parseInt(formData.children, 10) || 0;
  const total = male + female + children;
  const targetBranch = String(formData.branch || '').trim().toLowerCase();
  const targetVenue = String(formData.venue || '').trim().toLowerCase();

  function parseDateKey(raw) {
    if (!raw) return '';
    if (raw instanceof Date && !isNaN(raw.getTime())) {
      const y = raw.getFullYear();
      const m = String(raw.getMonth() + 1).padStart(2, '0');
      const d = String(raw.getDate()).padStart(2, '0');
      return `${y}-${m}-${d}`;
    }
    const s = String(raw).trim();
    const iso = s.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})/);
    if (iso) return `${iso[1]}-${iso[2].padStart(2, '0')}-${iso[3].padStart(2, '0')}`;
    const dmy = s.match(/^(\d{1,2})[-\/\s]([A-Za-z]{3,}|\d{1,2})[-\/\s](\d{4})/);
    if (dmy) {
      const months = { jan:'01',feb:'02',mar:'03',apr:'04',may:'05',jun:'06',jul:'07',aug:'08',sep:'09',oct:'10',nov:'11',dec:'12' };
      const monRaw = dmy[2].toLowerCase().slice(0, 3);
      const mon = months[monRaw] || String(dmy[2]).padStart(2, '0');
      return `${dmy[3]}-${mon}-${dmy[1].padStart(2, '0')}`;
    }
    const parsed = new Date(s);
    if (!isNaN(parsed.getTime())) {
      return `${parsed.getFullYear()}-${String(parsed.getMonth() + 1).padStart(2, '0')}-${String(parsed.getDate()).padStart(2, '0')}`;
    }
    return '';
  }

  const targetDateKey = parseDateKey(formData.date);
  const useResponses = targetDateKey && targetDateKey >= '2025-04-01';
  const sheetName = useResponses ? 'BODH Responses' : 'Master data';
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return { status: 'error', message: `Sheet "${sheetName}" not found.` };

  const headerRowIdx = useResponses ? 0 : 1; // BODH Responses header is row 1; Master data header is row 2
  const displayVals = sheet.getDataRange().getDisplayValues();
  if (displayVals.length <= headerRowIdx + 1) {
    return { status: 'error', message: `Sheet "${sheetName}" has no data rows.` };
  }
  const headers = displayVals[headerRowIdx].map(h => String(h || '').trim());
  const hLower = headers.map(h => h.toLowerCase());

  const dateCol = hLower.findIndex(h => h.includes('full date') || h.includes('दिनांक / date') || h.includes('date'));
  const venueCol = hLower.findIndex(h => h.includes('venue') || h.includes('स्थान'));
  const branchCols = [];
  hLower.forEach((h, idx) => {
    if (h.includes('branch') || h.includes('शाखा')) branchCols.push(idx);
  });

  const maleCol = hLower.findIndex(h => h.includes('पुरुष / male') || h === 'men' || h === 'male');
  const femaleCol = hLower.findIndex(h => h.includes('महिलाएं / female') || h === 'women' || h === 'female');
  const childCol = hLower.findIndex(h => h.includes('बच्चे') || h === 'children');
  const benCol = hLower.findIndex(h => h === 'beneficiaries');

  if (dateCol < 0 || branchCols.length === 0) {
    return { status: 'error', message: `Required Date/Branch columns not found in ${sheetName}` };
  }

  let matchRow = -1;
  for (let r = headerRowIdx + 1; r < displayVals.length; r++) {
    const row = displayVals[r];
    if (targetDateKey && parseDateKey(row[dateCol]) !== targetDateKey) continue;
    const branchMatch = branchCols.some(bc => String(row[bc] || '').trim().toLowerCase() === targetBranch);
    if (!branchMatch) continue;
    if (targetVenue && venueCol >= 0) {
      const rv = String(row[venueCol] || '').trim().toLowerCase();
      if (rv && rv !== targetVenue && !rv.includes(targetVenue) && !targetVenue.includes(rv)) continue;
    }
    matchRow = r;
    break;
  }

  // Fallback: match by date + branch ignoring venue
  if (matchRow < 0) {
    for (let r = headerRowIdx + 1; r < displayVals.length; r++) {
      const row = displayVals[r];
      if (targetDateKey && parseDateKey(row[dateCol]) !== targetDateKey) continue;
      if (branchCols.some(bc => String(row[bc] || '').trim().toLowerCase() === targetBranch)) {
        matchRow = r;
        break;
      }
    }
  }

  if (matchRow < 0) {
    return { status: 'error', message: `Matching row not found in ${sheetName} for ${targetBranch} on ${targetDateKey || formData.date}` };
  }

  const sheetRowNum = matchRow + 1;
  if (maleCol >= 0) sheet.getRange(sheetRowNum, maleCol + 1).setValue(male);
  if (femaleCol >= 0) sheet.getRange(sheetRowNum, femaleCol + 1).setValue(female);
  if (childCol >= 0) sheet.getRange(sheetRowNum, childCol + 1).setValue(children);
  if (!useResponses && benCol >= 0) sheet.getRange(sheetRowNum, benCol + 1).setValue(total);

  return { status: 'success', sheet: sheetName, row: sheetRowNum, male, female, children, total };
}
