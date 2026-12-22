/**
 * PROJECT DHWANI V2: COMPLETE INTERNAL SHEETS + PORTAL + ONBOARDING AUTOMATION
 * Client Sheet (READ ONLY): YantraQ Aurora Phase 2
 * Internal Sheet (WRITE):  YantraQ Dhwani V2 - Internal
 *
 * Setup:
 * 1. Open Internal Sheet > Extensions > Apps Script, paste this entire file, and save.
 * 2. Update PORTAL_URL below once your V2 Netlify portal is deployed.
 * 3. Run `Dhwani V2 > Install / repair auto-sync` once and approve permissions.
 */

const DHWANI = Object.freeze({
  CLIENT_ID: '1CzL9HGHRzQN-OogNrVr86iQKyV7J6QIHkxbceAnFBFk',
  INTERNAL_ID: '1wnwwMEpN5y4b8CHzCVjg78cNWXWIGe8d9dRVDcejXpY',
  SAMPLE_TAB: 'Sampling Audio',
  PRODUCTION_TAB: 'Production Audio',
  DIRECTORY_TAB: 'Contributor Directory',
  V1_TAB: 'Delivered for V1',
  SAMPLING_DASH_TAB: 'Dhwani V2 Sampling Dashboard',
  LEGACY_DASH_TAB: 'Dhwani V2 Dashboard',
  PRODUCTION_DASH_TAB: 'Dhwani V2 Production Dashboard',
  CLIENT_SYNC_HEADERS: ['Status', 'Client Feedback', 'Rework Audio File', 'Comments'],
  TARGET_LANGUAGES: ['Marathi', 'Tamil', 'Telugu', 'Kannada', 'Bengali', 'Malayalam', 'Punjabi', 'Gujarati'],
  TARGET_VOICES_PER_LANG: 30,

  // Official Project Dhwani V2 Links
  GUIDE_URL: 'https://docs.google.com/document/d/1zP5BfcU-GDHMi_o2F-IEbmDRU_odS1P5yRXeHkrPnzI/edit?tab=t.0',
  LINKS_URL: 'https://docs.google.com/document/d/1zP5BfcU-GDHMi_o2F-IEbmDRU_odS1P5yRXeHkrPnzI/edit?tab=t.ylnenj31rcc4',
  WHATSAPP_GROUP_URL: 'https://chat.whatsapp.com/KlTi9ACKllhJUidVFWUfaU',
  DISCORD_URL: 'https://discord.gg/2ZcQqqF3r',
  WEBSITE_URL: 'https://yantraqai.com/',
  PORTAL_URL: 'https://dhwani-production.netlify.app/', // Update with your new V2 Netlify URL after deploy

  // Email settings
  SENDER_ALIAS: 'yq.aiteam@gmail.com',
  SENDER_NAME: 'Team YantraQ AI',
  AUTO_SEND_ONBOARDING_EMAIL: true
});

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Dhwani V2')
    .addItem('🔄 Sync Client & Refresh Dashboards', 'syncDhwaniV2')
    .addItem('⚙️ Install / Repair Auto-Sync (5 min)', 'setupDhwaniV2')
    .addSeparator()
    .addItem('🔒 Close Selected Contributor Portal', 'closeSelectedContributorPortal')
    .addItem('🔓 Open Selected Contributor Portal', 'openSelectedContributorPortal')
    .addSeparator()
    .addItem('📧 Send Pending Onboarding Emails', 'sendPendingOnboardingEmails')
    .addItem('🚨 Audit V1 Duplicates', 'auditDhwaniV1Duplicates')
    .addToUi();
}

function setupDhwaniV2() {
  const internal = SpreadsheetApp.openById(DHWANI.INTERNAL_ID);
  ensureTabsAndSchema_(internal);
  installV1WarningFormatting_(internal);

  ScriptApp.getProjectTriggers().forEach(t => {
    if (['syncDhwaniV2', 'dhwaniV1GuardOnEdit'].includes(t.getHandlerFunction())) {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('syncDhwaniV2').timeBased().everyMinutes(5).create();
  ScriptApp.newTrigger('dhwaniV1GuardOnEdit').forSpreadsheet(internal).onEdit().create();

  syncDhwaniV2();
  internal.toast('5-min Auto-Sync, Dashboards, Portal Controls & V1 Warnings enabled!', 'Dhwani V2 Setup Complete', 8);
}

function syncDhwaniV2() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return;
  try {
    const client = SpreadsheetApp.openById(DHWANI.CLIENT_ID);
    const internal = SpreadsheetApp.openById(DHWANI.INTERNAL_ID);
    ensureTabsAndSchema_(internal);

    const source = requireSheet_(client, DHWANI.SAMPLE_TAB);
    const target = requireSheet_(internal, DHWANI.SAMPLE_TAB);

    const clientRows = source.getDataRange().getDisplayValues();
    const targetRows = target.getDataRange().getDisplayValues();
    validateHeaders_(clientRows[0], 'client');
    validateHeaders_(targetRows[0], 'internal');

    target.getRange(1, 11, 1, 4).setValues([DHWANI.CLIENT_SYNC_HEADERS]);
    target.setFrozenRows(1);

    const clientMap = new Map();
    const duplicateKeys = new Set();
    clientRows.slice(1).forEach(row => {
      if (!isSample_(row)) return;
      const key = sampleKey_(row);
      if (!key) return;
      if (clientMap.has(key)) duplicateKeys.add(key);
      else clientMap.set(key, row);
    });

    const syncColsKN = [];
    const approvedList = [];
    const unmatched = [];
    const byBatch = new Map();
    const byLanguage = new Map();
    const byBatchLanguage = new Map();
    let matched = 0;
    let total = 0;
    let missingContact = 0;

    const directory = getDirectory_(internal);
    const v1 = getV1Exclusions_(internal);
    const production = requireSheet_(internal, DHWANI.PRODUCTION_TAB);
    const existingProd = getExistingProduction_(production);
    const newProductionRows = [];
    const contactBackfills = [];

    targetRows.slice(1).forEach((row, index) => {
      if (!isSample_(row)) {
        syncColsKN.push(['', '', '', '']);
        return;
      }
      total++;
      const key = sampleKey_(row);
      const src = key && !duplicateKeys.has(key) ? clientMap.get(key) : undefined;
      let rawStatus = '';
      let feedback = '';
      let reworkFile = String(row[12] || '').trim(); // Preserve internal Col M if client Col M is empty
      let comments = String(row[13] || '').trim();
      let state = 'Pending';

      if (src) {
        matched++;
        rawStatus = String(src[10] || '').trim();
        feedback = String(src[11] || '').trim();
        const clientRework = String(src[12] || '').trim();
        const clientComment = String(src[13] || '').trim();
        if (clientRework) reworkFile = clientRework;
        comments = clientComment;
        state = classifyStatus_(rawStatus);
      } else {
        unmatched.push((index + 2) + ': ' + (row[5] || '') + ' (' + (row[3] || '') + ')');
      }

      syncColsKN.push([rawStatus, feedback, reworkFile, comments]);
      bump_(byBatch, clean_(row[1]) || '(No batch)', state);
      bump_(byLanguage, clean_(row[3]) || '(No language)', state);
      bump_(byBatchLanguage,
        (clean_(row[1]) || '(No batch)') + '\u0001' + (clean_(row[3]) || '(No language)'), state);

      if (state === 'Approved' && src) {
        const srNo = String(row[0] || '').trim();
        const batch = String(row[1] || '').trim();
        const name = String(row[5] || '').trim();
        const lang = String(row[3] || '').trim();
        const personKey = personKey_(name, lang);
        const info = directory.get(personKey) || directory.byName.get(clean_(name)) || { email: '', mobile: '' };

        approvedList.push({
          srNo, batch, language: lang, name,
          email: info.email || '',
          mobile: info.mobile || '',
          status: rawStatus || 'Approved'
        });

        // Strict V2 rules: V1 contributors cannot enter V2; 1 language per contributor only
        if (!personKey || v1.names.has(clean_(name))) return;
        if (info.email && v1.emails.has(clean_(info.email))) return;
        if (!info.email) missingContact++;

        const alreadyInProd = existingProd.byPersonKey.has(personKey) ||
          existingProd.byName.has(clean_(name)) ||
          (info.email && existingProd.byEmail.has(clean_(info.email)));

        if (!alreadyInProd) {
          let emailStatus = 'Pending';
          if (DHWANI.AUTO_SEND_ONBOARDING_EMAIL && info.email) {
            const sentResult = trySendOnboardingEmail_(name, info.email, lang);
            emailStatus = sentResult.ok ? ('Sent (' + formatToday_() + ')') : ('Error: ' + sentResult.error);
          } else if (!info.email) {
            emailStatus = 'No Email';
          }
          newProductionRows.push([name, info.email, info.mobile, lang, emailStatus, false, 'Open']);
          existingProd.byPersonKey.set(personKey, { row: -1, email: info.email, mobile: info.mobile });
          existingProd.byName.add(clean_(name));
          if (info.email) existingProd.byEmail.add(clean_(info.email));
        } else {
          const found = existingProd.byPersonKey.get(personKey);
          if (found && found.row > 1) {
            if (!found.email && info.email) contactBackfills.push({ row: found.row, col: 2, val: info.email });
            if (!found.mobile && info.mobile) contactBackfills.push({ row: found.row, col: 3, val: info.mobile });
          }
        }
      }
    });

    // Write K:N in Internal Sampling Audio
    if (syncColsKN.length) {
      target.getRange(2, 11, syncColsKN.length, 4).setValues(syncColsKN);
    }
    if (target.getLastRow() > syncColsKN.length + 1) {
      target.getRange(syncColsKN.length + 2, 11, target.getLastRow() - syncColsKN.length - 1, 4).clearContent();
    }

    // Append new approved contributors to Production Audio (Cols A:G only)
    if (newProductionRows.length) {
      const startRow = Math.max(production.getLastRow() + 1, 2);
      production.getRange(startRow, 1, newProductionRows.length, 7).setValues(newProductionRows);
      applyProductionValidations_(production);
    }
    contactBackfills.forEach(u => production.getRange(u.row, u.col).setValue(u.val));

    renderSamplingDashboard_(internal.getSheetByName(DHWANI.SAMPLING_DASH_TAB), {
      total, matched, unmatched, duplicateKeys: [...duplicateKeys],
      byBatch, byLanguage, byBatchLanguage, approvedList,
      newProduction: newProductionRows.length, missingContact
    });

    renderProductionDashboard_(internal.getSheetByName(DHWANI.PRODUCTION_DASH_TAB), production);

    SpreadsheetApp.flush();
    console.log('Dhwani V2 sync complete: ' + matched + '/' + total + ' samples matched; +' + newProductionRows.length + ' production rows.');
  } finally {
    lock.releaseLock();
  }
}

/* ============================================================================
 * SCHEMA & ONE-TIME SAFE MIGRATION FOR PRODUCTION AUDIO
 * ============================================================================ */

function ensureTabsAndSchema_(internal) {
  // Rename legacy dashboard tab if it exists
  const legacyDash = internal.getSheetByName(DHWANI.LEGACY_DASH_TAB);
  if (legacyDash && !internal.getSheetByName(DHWANI.SAMPLING_DASH_TAB)) {
    legacyDash.setName(DHWANI.SAMPLING_DASH_TAB);
  }
  if (!internal.getSheetByName(DHWANI.SAMPLING_DASH_TAB)) {
    internal.insertSheet(DHWANI.SAMPLING_DASH_TAB);
  }
  if (!internal.getSheetByName(DHWANI.PRODUCTION_DASH_TAB)) {
    internal.insertSheet(DHWANI.PRODUCTION_DASH_TAB);
  }

  let dir = internal.getSheetByName(DHWANI.DIRECTORY_TAB);
  if (!dir) dir = internal.insertSheet(DHWANI.DIRECTORY_TAB);
  if (!String(dir.getRange('A1').getValue()).trim()) {
    dir.getRange('A1:H1').setValues([['Name', 'Email ID', 'Mobile Number', 'Language', 'Age', 'Gender', 'Native Place', 'Current Place']]);
    dir.getRange('A1:H1').setFontWeight('bold').setBackground('#dceffd');
    dir.setFrozenRows(1);
  }

  const prod = requireSheet_(internal, DHWANI.PRODUCTION_TAB);
  const firstRow = prod.getRange(1, 1, 1, Math.max(7, prod.getLastColumn())).getDisplayValues()[0];
  const h0 = clean_(firstRow[0]), h1 = clean_(firstRow[1]), h2 = clean_(firstRow[2]), h3 = clean_(firstRow[3]);

  // Migrate old V1/early-V2 3-col layout (Name | Email ID | Language | Audio 1...) -> 7-col layout
  if (h0 === 'name' && h1 === 'email id' && h2 === 'language' && (h3 === '' || h3.startsWith('audio'))) {
    prod.insertColumnAfter(2); // C = Mobile Number
    prod.insertColumnsAfter(4, 3); // E = Onboarding Email, F = WhatsApp Joined, G = Portal Access
    prod.getRange('A1:G1').setValues([['Name', 'Email ID', 'Mobile Number', 'Language', 'Onboarding Email', 'WhatsApp Joined', 'Portal Access']]);
    const lastRow = prod.getLastRow();
    if (lastRow > 1) {
      const directory = getDirectory_(internal);
      const vals = prod.getRange(2, 1, lastRow - 1, 7).getDisplayValues();
      const updated = vals.map(r => {
        const name = String(r[0] || '').trim();
        const lang = String(r[3] || '').trim();
        const info = directory.get(personKey_(name, lang)) || directory.byName.get(clean_(name)) || { mobile: '' };
        return [
          r[0],
          r[1],
          r[2] || info.mobile || '',
          r[3],
          r[4] || 'Pending (Click Send Menu)',
          r[5] === 'TRUE' || r[5] === true,
          r[6] || 'Open'
        ];
      });
      prod.getRange(2, 1, updated.length, 7).setValues(updated);
    }
  } else if (!h0) {
    prod.getRange('A1:G1').setValues([['Name', 'Email ID', 'Mobile Number', 'Language', 'Onboarding Email', 'WhatsApp Joined', 'Portal Access']]);
  }

  prod.getRange('A1:G1').setFontWeight('bold').setBackground('#0d2c4d').setFontColor('#ffffff');
  prod.setFrozenRows(1);
  prod.setFrozenColumns(4);
  applyProductionValidations_(prod);
}

function applyProductionValidations_(prod) {
  const maxRows = Math.max(50, prod.getLastRow() + 20);
  // WhatsApp Joined checkboxes (Col F)
  const cbRule = SpreadsheetApp.newDataValidation().requireCheckbox().build();
  prod.getRange(2, 6, maxRows - 1, 1).setDataValidation(cbRule);

  // Portal Access dropdown (Col G)
  const portalRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Open', 'Closed'], true)
    .setAllowInvalid(false)
    .build();
  prod.getRange(2, 7, maxRows - 1, 1).setDataValidation(portalRule);

  // Audio N Status dropdowns
  const lastCol = prod.getLastColumn();
  if (lastCol >= 8) {
    const headers = prod.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
    const statusRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(['In Review', 'Approved', 'Rework', 'Fail'], true)
      .setAllowInvalid(true)
      .build();
    headers.forEach((h, idx) => {
      if (clean_(h).endsWith('status')) {
        prod.getRange(2, idx + 1, maxRows - 1, 1).setDataValidation(statusRule);
      }
    });
  }
}

/* ============================================================================
 * 1-CLICK PORTAL CLOSE / OPEN CONTROLS
 * ============================================================================ */

function closeSelectedContributorPortal() {
  setSelectedPortalAccess_('Closed');
}

function openSelectedContributorPortal() {
  setSelectedPortalAccess_('Open');
}

function setSelectedPortalAccess_(newState) {
  const internal = SpreadsheetApp.openById(DHWANI.INTERNAL_ID);
  const ui = SpreadsheetApp.getUi();
  const activeSheet = internal.getActiveSheet();
  const activeRange = activeSheet.getActiveRange();
  if (!activeRange) {
    ui.alert('Please click on a contributor row in Production Audio or Dhwani V2 Production Dashboard first.');
    return;
  }

  const prod = requireSheet_(internal, DHWANI.PRODUCTION_TAB);
  const tabName = activeSheet.getName();
  let targetRow = -1;

  if (tabName === DHWANI.PRODUCTION_TAB) {
    targetRow = activeRange.getRow();
  } else if (tabName === DHWANI.PRODUCTION_DASH_TAB) {
    const rowVals = activeSheet.getRange(activeRange.getRow(), 1, 1, 4).getDisplayValues()[0];
    const targetEmail = clean_(rowVals[1]);
    const targetName = clean_(rowVals[0]);
    if (!targetName) {
      ui.alert('Please select a contributor row inside the Contributor Tracker table.');
      return;
    }
    const prodVals = prod.getRange(2, 1, Math.max(1, prod.getLastRow() - 1), 2).getDisplayValues();
    for (let i = 0; i < prodVals.length; i++) {
      if ((targetEmail && clean_(prodVals[i][1]) === targetEmail) || clean_(prodVals[i][0]) === targetName) {
        targetRow = i + 2;
        break;
      }
    }
  } else {
    ui.alert('Please select a contributor row in "' + DHWANI.PRODUCTION_TAB + '" or "' + DHWANI.PRODUCTION_DASH_TAB + '".');
    return;
  }

  if (targetRow < 2 || targetRow > prod.getLastRow()) {
    ui.alert('Please select a valid contributor row (row 2 or below).');
    return;
  }

  const name = String(prod.getRange(targetRow, 1).getValue() || '').trim();
  if (!name) {
    ui.alert('Selected row has no contributor name.');
    return;
  }

  const cell = prod.getRange(targetRow, 7);
  cell.setValue(newState);
  if (newState === 'Closed') {
    cell.setBackground('#f4cccc').setFontColor('#9c1010').setFontWeight('bold');
  } else {
    cell.setBackground('#d9ead3').setFontColor('#137333').setFontWeight('bold');
  }

  renderProductionDashboard_(internal.getSheetByName(DHWANI.PRODUCTION_DASH_TAB), prod);
  internal.toast(name + ' portal is now ' + newState.toUpperCase() + '.', 'Portal Access Updated', 6);
}

/* ============================================================================
 * AUTOMATIC & MANUAL ONBOARDING EMAIL (FROM YANTRAQ MAIL)
 * ============================================================================ */

function sendPendingOnboardingEmails() {
  const internal = SpreadsheetApp.openById(DHWANI.INTERNAL_ID);
  const prod = requireSheet_(internal, DHWANI.PRODUCTION_TAB);
  const lastRow = prod.getLastRow();
  if (lastRow < 2) {
    SpreadsheetApp.getUi().alert('No contributors in Production Audio yet.');
    return;
  }

  const rows = prod.getRange(2, 1, lastRow - 1, 5).getDisplayValues();
  let sentCount = 0;
  let skippedCount = 0;

  rows.forEach((r, idx) => {
    const name = String(r[0] || '').trim();
    const email = String(r[1] || '').trim();
    const lang = String(r[3] || '').trim();
    const status = String(r[4] || '').trim();
    if (!name || !email || !email.includes('@')) {
      skippedCount++;
      return;
    }
    if (status.toLowerCase().startsWith('sent')) {
      skippedCount++;
      return;
    }
    const res = trySendOnboardingEmail_(name, email, lang);
    prod.getRange(idx + 2, 5).setValue(res.ok ? ('Sent (' + formatToday_() + ')') : ('Error: ' + res.error));
    if (res.ok) sentCount++;
  });

  renderProductionDashboard_(internal.getSheetByName(DHWANI.PRODUCTION_DASH_TAB), prod);
  SpreadsheetApp.getUi().alert('✅ Sent ' + sentCount + ' onboarding email(s). Skipped: ' + skippedCount + '.');
}

function trySendOnboardingEmail_(name, email, language) {
  const subject = 'Congratulations! Selected for Project Dhwani V2 Production (' + language + ') — YantraQ AI';
  const plainBody =
    'Hi ' + name + ',\n\n' +
    'Congratulations! Your voice sample for ' + language + ' has been APPROVED for Project Dhwani V2 production with YantraQ AI Private Limited.\n\n' +
    'MANDATORY NEXT STEPS BEFORE RECORDING:\n' +
    '1. Read the full Production Guidelines: ' + DHWANI.GUIDE_URL + '\n' +
    '2. Join our Mandatory WhatsApp Production Group: ' + DHWANI.WHATSAPP_GROUP_URL + '\n' +
    '3. Join YantraQ Discord Community: ' + DHWANI.DISCORD_URL + '\n' +
    '4. Open Important Links (Consent Form, Video Guide & War Room): ' + DHWANI.LINKS_URL + '\n' +
    '5. Production Recording Portal: ' + DHWANI.PORTAL_URL + '\n\n' +
    'Important Reminders:\n' +
    '- Complete Batch 1 (first 12 chunks, 5-6 mins each) within 24-48 hours of onboarding.\n' +
    '- Wait for our team approval before starting Batch 2 (next 12 chunks).\n' +
    '- Background noise removal is mandatory BEFORE uploading to the portal.\n\n' +
    'Best regards,\nTeam YantraQ AI\n' + DHWANI.WEBSITE_URL;

  const htmlBody =
    '<div style="margin:0;background:#f1f5fa;padding:24px 10px;font-family:Arial,Helvetica,sans-serif;color:#1d3650;">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:620px;margin:0 auto;background:#ffffff;border-radius:14px;overflow:hidden;border:1px solid #dbe6f2;">' +
    '<tr><td style="background:#0d2c4d;padding:24px;text-align:center;">' +
    '<div style="display:inline-block;background:#f97316;color:#fff;font-size:11px;font-weight:700;padding:4px 12px;border-radius:999px;">YANTRAQ AI · PROJECT DHWANI V2</div>' +
    '<h1 style="color:#ffffff;font-size:24px;margin:10px 0 6px;">🎉 Congratulations, ' + escapeHtml_(name) + '!</h1>' +
    '<div style="color:#dcecf7;font-size:14px;">You are approved for <strong>' + escapeHtml_(language) + '</strong> Production</div>' +
    '</td></tr>' +
    '<tr><td style="padding:24px 28px;font-size:14.5px;line-height:1.7;">' +
    '<p style="margin:0 0 12px;">Your sample has passed review! You can now begin Phase 2 production (24 chunks × 5–6 minutes = 2 hours total, ₹750/hr = <strong>₹1,500</strong>).</p>' +
    '<div style="background:#fff7ed;border:1px solid #fed7aa;border-radius:10px;padding:14px 16px;margin:14px 0;">' +
    '<strong style="color:#9a3412;">🚨 Mandatory Steps Before Recording:</strong><br>' +
    '1. <strong>Join the WhatsApp Production Group (Mandatory):</strong> <a href="' + DHWANI.WHATSAPP_GROUP_URL + '">Join WhatsApp Group</a><br>' +
    '2. <strong>Read V2 Production Guidelines:</strong> <a href="' + DHWANI.GUIDE_URL + '">Open Production Guide</a><br>' +
    '3. <strong>Submit Consent Form &amp; Watch Noise-Removal Video Guide:</strong> <a href="' + DHWANI.LINKS_URL + '">Open Important Links</a><br>' +
    '4. <strong>Join Discord Support:</strong> <a href="' + DHWANI.DISCORD_URL + '">Join Discord</a><br>' +
    '5. <strong>Production Recording Portal:</strong> <a href="' + DHWANI.PORTAL_URL + '">' + DHWANI.PORTAL_URL + '</a>' +
    '</div>' +
    '<div style="background:#edf6fb;border-radius:10px;padding:14px 16px;font-size:13.5px;">' +
    '<strong>Key Production Rules:</strong><br>' +
    '• <strong>Batch 1 (Chunks 1–12):</strong> Submit within <strong>24–48 hours</strong>, then wait for team approval.<br>' +
    '• <strong>Batch 2 (Chunks 13–24):</strong> Submit within <strong>24–48 hours</strong> after Batch 1 approval.<br>' +
    '• <strong>Noise Cleanup:</strong> Removing background noise BEFORE uploading is mandatory.<br>' +
    '• <strong>Payout:</strong> Processed within a max of 45 days from your first production submission.' +
    '</div>' +
    '<p style="margin:18px 0 0;">Best regards,<br><strong>Team YantraQ AI</strong><br><a href="' + DHWANI.WEBSITE_URL + '">' + DHWANI.WEBSITE_URL + '</a></p>' +
    '</td></tr></table></div>';

  try {
    // Use yq.aiteam@gmail.com if running under it or configured as Gmail Send-As alias
    GmailApp.sendEmail(email, subject, plainBody, {
      from: DHWANI.SENDER_ALIAS,
      name: DHWANI.SENDER_NAME,
      htmlBody: htmlBody
    });
    return { ok: true };
  } catch (aliasErr) {
    try {
      GmailApp.sendEmail(email, subject, plainBody, {
        name: DHWANI.SENDER_NAME,
        htmlBody: htmlBody
      });
      return { ok: true };
    } catch (err) {
      return { ok: false, error: err.message };
    }
  }
}

/* ============================================================================
 * DASHBOARD 1: DHWANI V2 SAMPLING DASHBOARD
 * ============================================================================ */

function renderSamplingDashboard_(sheet, data) {
  sheet.clear();
  const navy = '#0b2d59', blue = '#e5f4ff', orange = '#ff922b';

  sheet.getRange('A1:H1').merge()
    .setValue('PROJECT DHWANI V2 | SAMPLING DASHBOARD')
    .setFontSize(16).setFontWeight('bold').setFontColor('#ffffff').setBackground(navy);
  sheet.getRange('A1:H1').setBorder(false, false, true, false, false, false, orange, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  sheet.getRange('A2').setValue('Last Refreshed').setFontWeight('bold');
  sheet.getRange('B2').setValue(new Date()).setNumberFormat('dd-mmm-yyyy hh:mm:ss');

  sheet.getRange('A3:B8').setValues([
    ['Total Samples in Internal', data.total],
    ['Matched to Client Records', data.matched],
    ['Unmatched / Review Required', data.unmatched.length],
    ['New Production Added (This Sync)', data.newProduction],
    ['Approved Missing Directory Email/Phone', data.missingContact],
    ['Target Voices per Language', DHWANI.TARGET_VOICES_PER_LANG]
  ]);
  sheet.getRange('A3:A8').setFontWeight('bold').setBackground('#f8f9fa');

  let all = { Total: 0, Approved: 0, Rework: 0, Rejected: 0, Pending: 0, Other: 0 };
  data.byBatch.forEach(v => Object.keys(all).forEach(k => { all[k] += v[k]; }));
  sheet.getRange('D3:E8').setValues([
    ['Approved', all.Approved],
    ['Rework', all.Rework],
    ['Rejected', all.Rejected],
    ['Pending', all.Pending],
    ['Other Status', all.Other],
    ['TOTAL SAMPLES', all.Total]
  ]);
  sheet.getRange('D3:D8').setFontWeight('bold');
  sheet.getRange('E3').setBackground('#d9ead3').setFontColor('#137333').setFontWeight('bold');
  sheet.getRange('E4').setBackground('#fff2cc').setFontColor('#9a3412').setFontWeight('bold');
  sheet.getRange('E5').setBackground('#f4cccc').setFontColor('#9c1010').setFontWeight('bold');
  sheet.getRange('E6').setBackground('#cfe2f3').setFontColor('#0b2d59').setFontWeight('bold');
  sheet.getRange('E8').setBackground(blue).setFontWeight('bold');

  // Batch Summary
  const batchHeaders = ['Batch', 'Total', 'Approved', 'Rework', 'Rejected', 'Pending', 'Other'];
  let rPtr = 10;
  rPtr = writeSectionTable_(sheet, rPtr, 'BATCH SUMMARY', batchHeaders, summaryRows_(data.byBatch, false), true);

  // Language Summary (with Target Gap)
  const langHeaders = ['Language', 'Total', 'Approved', 'Rework', 'Rejected', 'Pending', 'Target (30)', 'Gap to 30'];
  const langMapAll = new Map();
  DHWANI.TARGET_LANGUAGES.forEach(l => langMapAll.set(clean_(l), { label: l, Total: 0, Approved: 0, Rework: 0, Rejected: 0, Pending: 0, Other: 0 }));
  data.byLanguage.forEach((v, k) => {
    const existing = langMapAll.get(k) || { label: k, Total: 0, Approved: 0, Rework: 0, Rejected: 0, Pending: 0, Other: 0 };
    Object.keys(v).forEach(st => { existing[st] += v[st]; });
    langMapAll.set(k, existing);
  });
  const langRows = [...langMapAll.values()]
    .sort((a, b) => a.label.localeCompare(b.label))
    .map(x => [x.label, x.Total, x.Approved, x.Rework, x.Rejected, x.Pending, DHWANI.TARGET_VOICES_PER_LANG, Math.max(0, DHWANI.TARGET_VOICES_PER_LANG - x.Approved)]);
  rPtr = writeSectionTable_(sheet, rPtr, 'LANGUAGE COVERAGE SUMMARY (8 REQUIRED LANGUAGES)', langHeaders, langRows, true);

  // Batch x Language Summary
  const bothHeaders = ['Batch', 'Language', 'Total', 'Approved', 'Rework', 'Rejected', 'Pending', 'Other'];
  rPtr = writeSectionTable_(sheet, rPtr, 'BATCH × LANGUAGE SUMMARY', bothHeaders, summaryRows_(data.byBatchLanguage, true), true);

  // Approved Roster
  const appHeaders = ['Sr. No.', 'Batch', 'Language', 'Contributor Name', 'Email ID', 'Mobile Number', 'Sample Status'];
  const appRows = data.approvedList.map(a => [a.srNo, a.batch, a.language, a.name, a.email, a.mobile, a.status]);
  rPtr = writeSectionTable_(sheet, rPtr, 'APPROVED SPEAKERS LIST (AUTO-MOVED TO PRODUCTION)', appHeaders, appRows, false);
  if (appRows.length) {
    sheet.getRange(rPtr - appRows.length - 1, 7, appRows.length, 1).setBackground('#d9ead3').setFontColor('#137333').setFontWeight('bold');
  }

  // Matching / Data Warnings
  sheet.getRange(rPtr, 1).setValue('MATCHING / DATA WARNINGS').setFontWeight('bold').setFontColor(navy);
  const warnings = [];
  data.unmatched.slice(0, 100).forEach(x => warnings.push(['Unmatched internal row ' + x]));
  data.duplicateKeys.slice(0, 100).forEach(x => warnings.push(['Duplicate client key ' + x.replace(/\u0001/g, ' / ')]));
  if (!warnings.length) warnings.push(['No sample matching warnings ✅']);
  sheet.getRange(rPtr + 1, 1, warnings.length, 1).setValues(warnings);

  sheet.setFrozenRows(2);
  sheet.autoResizeColumns(1, 8);
}

/* ============================================================================
 * DASHBOARD 2: DHWANI V2 PRODUCTION DASHBOARD
 * ============================================================================ */

function renderProductionDashboard_(sheet, prodSheet) {
  sheet.clear();
  const navy = '#0b2d59', orange = '#ff922b';

  sheet.getRange('A1:O1').merge()
    .setValue('PROJECT DHWANI V2 | PRODUCTION DASHBOARD')
    .setFontSize(16).setFontWeight('bold').setFontColor('#ffffff').setBackground(navy);
  sheet.getRange('A1:O1').setBorder(false, false, true, false, false, false, orange, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  sheet.getRange('A2').setValue('Last Refreshed').setFontWeight('bold');
  sheet.getRange('B2').setValue(new Date()).setNumberFormat('dd-mmm-yyyy hh:mm:ss');

  const lastRow = prodSheet.getLastRow();
  const lastCol = prodSheet.getLastColumn();
  const data = lastRow >= 1 && lastCol >= 1 ? prodSheet.getRange(1, 1, lastRow, lastCol).getDisplayValues() : [[]];
  const headers = data[0] || [];

  // Identify dynamic Audio N columns (works for 1..24..30+)
  const audioCols = [];
  for (let c = 7; c < headers.length; c++) {
    const m = String(headers[c] || '').trim().match(/^Audio\s+(\d+)$/i);
    if (m) {
      audioCols.push({ num: parseInt(m[1], 10), audioIdx: c, statusIdx: c + 1 });
    }
  }

  let totalContribs = 0, portalOpen = 0, portalClosed = 0, waJoined = 0, emailSent = 0;
  let totalChunks = 0, batch1Done = 0, batch2Done = 0;
  let totApproved = 0, totInReview = 0, totRework = 0, totFail = 0;

  const langStats = new Map();
  const trackerRows = [];

  for (let r = 1; r < data.length; r++) {
    const row = data[r];
    const name = String(row[0] || '').trim();
    const email = String(row[1] || '').trim();
    const mobile = String(row[2] || '').trim();
    const lang = String(row[3] || '').trim();
    const emailStatus = String(row[4] || '').trim();
    const joined = String(row[5] || '').toUpperCase() === 'TRUE';
    const portalAccess = String(row[6] || 'Open').trim() || 'Open';

    if (!name && !email) continue;
    totalContribs++;
    if (portalAccess.toLowerCase() === 'closed') portalClosed++;
    else portalOpen++;
    if (joined) waJoined++;
    if (emailStatus.toLowerCase().startsWith('sent')) emailSent++;

    let uploaded = 0, b1 = 0, b2 = 0, app = 0, rev = 0, rew = 0, fail = 0;
    audioCols.forEach(ac => {
      const link = String(row[ac.audioIdx] || '').trim();
      const st = String(row[ac.statusIdx] || '').trim().toLowerCase();
      if (link || st) {
        uploaded++;
        if (ac.num <= 12) b1++;
        else if (ac.num <= 24) b2++;

        if (st.includes('approved') || st === 'pass') app++;
        else if (st.includes('rework')) rew++;
        else if (st.includes('fail') || st.includes('reject')) fail++;
        else rev++;
      }
    });

    totalChunks += uploaded;
    if (b1 >= 12) batch1Done++;
    if (b1 >= 12 && b2 >= 12) batch2Done++;
    totApproved += app;
    totInReview += rev;
    totRework += rew;
    totFail += fail;

    const lKey = lang || '(Unspecified)';
    if (!langStats.has(lKey)) {
      langStats.set(lKey, { contribs: 0, b1Done: 0, b2Done: 0, uploaded: 0, app: 0, rev: 0, rew: 0, fail: 0 });
    }
    const ls = langStats.get(lKey);
    ls.contribs++;
    if (b1 >= 12) ls.b1Done++;
    if (b1 >= 12 && b2 >= 12) ls.b2Done++;
    ls.uploaded += uploaded;
    ls.app += app;
    ls.rev += rev;
    ls.rew += rew;
    ls.fail += fail;

    const waFormula = buildWhatsAppFormula_(mobile, name, lang);
    trackerRows.push([
      name, email, mobile, lang, portalAccess, emailStatus || 'Pending',
      joined ? 'Yes' : 'No', waFormula,
      uploaded, b1 + '/12', b2 + '/12', app, rev, rew, fail
    ]);
  }

  // Top KPI Blocks
  sheet.getRange('A3:B8').setValues([
    ['Total Approved Contributors', totalContribs],
    ['Portal Open / Closed', portalOpen + ' Open / ' + portalClosed + ' Closed'],
    ['Onboarding Email Sent', emailSent + ' / ' + totalContribs],
    ['WhatsApp Group Joined', waJoined + ' / ' + totalContribs],
    ['Batch 1 Completed (12 Chunks)', batch1Done],
    ['Batch 2 Completed (24 Chunks)', batch2Done]
  ]);
  sheet.getRange('A3:A8').setFontWeight('bold').setBackground('#f8f9fa');

  sheet.getRange('D3:E8').setValues([
    ['Total Audio Chunks Uploaded', totalChunks],
    ['Approved Chunks', totApproved],
    ['In Review Chunks', totInReview],
    ['Rework Chunks', totRework],
    ['Fail / Rejected Chunks', totFail],
    ['Active Languages', langStats.size]
  ]);
  sheet.getRange('D3:D8').setFontWeight('bold').setBackground('#f8f9fa');
  sheet.getRange('E4').setBackground('#d9ead3').setFontColor('#137333').setFontWeight('bold');
  sheet.getRange('E5').setBackground('#cfe2f3').setFontColor('#0b2d59').setFontWeight('bold');
  sheet.getRange('E6').setBackground('#fff2cc').setFontColor('#9a3412').setFontWeight('bold');
  sheet.getRange('E7').setBackground('#f4cccc').setFontColor('#9c1010').setFontWeight('bold');

  // Language Summary
  let rPtr = 10;
  const langHdr = ['Language', 'Contributors', 'Batch 1 Done (12)', 'Batch 2 Done (24)', 'Total Chunks', 'Approved', 'In Review', 'Rework', 'Fail'];
  const langRows = [...langStats.entries()]
    .sort((a, b) => a[0].localeCompare(b[0]))
    .map(([l, s]) => [l, s.contribs, s.b1Done, s.b2Done, s.uploaded, s.app, s.rev, s.rew, s.fail]);
  rPtr = writeSectionTable_(sheet, rPtr, 'LANGUAGE-WISE PRODUCTION SUMMARY', langHdr, langRows, false);

  // Contributor Tracker Table
  const trkHdr = [
    'Name', 'Email ID', 'Mobile Number', 'Language', 'Portal Access',
    'Onboarding Email', 'WA Joined', '1-Click WhatsApp', 'Uploaded',
    'Batch 1', 'Batch 2', 'Approved', 'In Review', 'Rework', 'Fail'
  ];
  sheet.getRange(rPtr, 1).setValue('CONTRIBUTOR PRODUCTION TRACKER (Select a row & use Dhwani V2 menu to Open/Close Portal)')
    .setFontWeight('bold').setFontColor(navy);
  sheet.getRange(rPtr + 1, 1, 1, trkHdr.length).setValues([trkHdr])
    .setFontWeight('bold').setBackground('#dceffd').setFontColor(navy);

  if (trackerRows.length) {
    const startDataRow = rPtr + 2;
    const rng = sheet.getRange(startDataRow, 1, trackerRows.length, trkHdr.length);
    rng.setValues(trackerRows);
    rng.setBorder(true, true, true, true, true, true);

    for (let i = 0; i < trackerRows.length; i++) {
      const rowNum = startDataRow + i;
      const pAccess = trackerRows[i][4];
      const waOk = trackerRows[i][6] === 'Yes';
      sheet.getRange(rowNum, 5)
        .setBackground(pAccess.toLowerCase() === 'closed' ? '#f4cccc' : '#d9ead3')
        .setFontColor(pAccess.toLowerCase() === 'closed' ? '#9c1010' : '#137333')
        .setFontWeight('bold');
      sheet.getRange(rowNum, 7)
        .setBackground(waOk ? '#d9ead3' : '#fff2cc')
        .setFontColor(waOk ? '#137333' : '#9a3412');
    }
    sheet.getRange(startDataRow, 12, trackerRows.length, 1).setBackground('#d9ead3');
    sheet.getRange(startDataRow, 13, trackerRows.length, 1).setBackground('#cfe2f3');
    sheet.getRange(startDataRow, 14, trackerRows.length, 1).setBackground('#fff2cc');
    sheet.getRange(startDataRow, 15, trackerRows.length, 1).setBackground('#f4cccc');
  }

  sheet.setFrozenRows(2);
  sheet.autoResizeColumns(1, trkHdr.length);
}

function buildWhatsAppFormula_(mobile, name, lang) {
  let digits = String(mobile || '').replace(/\D/g, '');
  if (!digits) return 'No Mobile';
  if (digits.length === 10) digits = '91' + digits;
  const msg =
    'Hi ' + name + '! Congratulations! Your ' + lang + ' voice sample is APPROVED for Project Dhwani V2 (YantraQ AI).\n\n' +
    '1. Join WhatsApp Production Group (Mandatory): ' + DHWANI.WHATSAPP_GROUP_URL + '\n' +
    '2. Production Guidelines: ' + DHWANI.GUIDE_URL + '\n' +
    '3. Important Links (Consent Form & Video Guide): ' + DHWANI.LINKS_URL + '\n' +
    '4. Discord Support: ' + DHWANI.DISCORD_URL + '\n' +
    '5. Recording Portal: ' + DHWANI.PORTAL_URL;
  return '=HYPERLINK("https://wa.me/' + digits + '?text=' + encodeURIComponent(msg) + '", "💬 Send WhatsApp")';
}

/* ============================================================================
 * SHARED HELPERS & V1 DUPLICATE GUARD
 * ============================================================================ */

function writeSectionTable_(sheet, row, title, headers, rows, colorSummaryCols) {
  sheet.getRange(row, 1).setValue(title).setFontWeight('bold').setFontColor('#0b2d59');
  sheet.getRange(row + 1, 1, 1, headers.length).setValues([headers])
    .setFontWeight('bold').setBackground('#dceffd').setFontColor('#0b2d59');
  if (rows.length) {
    const rng = sheet.getRange(row + 2, 1, rows.length, headers.length);
    rng.setValues(rows);
    rng.setBorder(true, true, true, true, true, true);
    if (colorSummaryCols && headers.length >= 6) {
      const appCol = headers.indexOf('Approved') + 1;
      const rewCol = headers.indexOf('Rework') + 1;
      const rejCol = headers.indexOf('Rejected') + 1;
      const penCol = headers.indexOf('Pending') + 1;
      if (appCol > 0) sheet.getRange(row + 2, appCol, rows.length, 1).setBackground('#d9ead3');
      if (rewCol > 0) sheet.getRange(row + 2, rewCol, rows.length, 1).setBackground('#fff2cc');
      if (rejCol > 0) sheet.getRange(row + 2, rejCol, rows.length, 1).setBackground('#f4cccc');
      if (penCol > 0) sheet.getRange(row + 2, penCol, rows.length, 1).setBackground('#cfe2f3');
    }
    return row + rows.length + 3;
  }
  return row + 4;
}

function requireSheet_(book, name) {
  const sheet = book.getSheetByName(name);
  if (!sheet) throw new Error('Missing tab: ' + name + ' in ' + book.getName());
  return sheet;
}

function validateHeaders_(row, label) {
  if (!row || clean_(row[0]) !== 'sr. no.' || clean_(row[1]) !== 'batch' ||
      clean_(row[3]) !== 'language' || clean_(row[5]) !== 'name') {
    throw new Error('Unexpected ' + label + ' Sampling Audio headers. Stopped to prevent wrong-row sync.');
  }
  if (label === 'client' && (clean_(row[10]) !== 'status' || clean_(row[11]) !== 'client feedback')) {
    throw new Error('Client K/L no longer match Status/Client Feedback. No changes made.');
  }
}

function clean_(value) {
  return String(value == null ? '' : value).trim().replace(/\s+/g, ' ').toLowerCase();
}
function isSample_(row) { return !!(clean_(row[0]) && clean_(row[5]) && clean_(row[3])); }
function sampleKey_(row) {
  const sr = clean_(row[0]), batch = clean_(row[1]);
  const name = clean_(row[5]), lang = clean_(row[3]);
  return sr && batch && name && lang ? [sr, batch, name, lang].join('\u0001') : '';
}
function personKey_(name, language) {
  const n = clean_(name), l = clean_(language);
  return n && l ? n + '\u0001' + l : '';
}
function classifyStatus_(status) {
  const s = clean_(status);
  if (!s || s === 'pending') return 'Pending';
  if (s === 'approved' || s === 'approve' || s === 'rework approved') return 'Approved';
  if (s === 'rework' || s === 'resample' || s === 'resampling' || s === 'rework required') return 'Rework';
  if (s === 'rejected' || s === 'reject') return 'Rejected';
  return 'Other';
}

function getDirectory_(book) {
  const dir = requireSheet_(book, DHWANI.DIRECTORY_TAB);
  const v = dir.getDataRange().getDisplayValues();
  const map = new Map();
  map.byName = new Map();
  v.slice(1).forEach(row => {
    const name = String(row[0] || '').trim();
    const email = String(row[1] || '').trim();
    const mobile = String(row[2] || '').trim();
    const lang = String(row[3] || '').trim();
    const key = personKey_(name, lang);
    const info = { email, mobile };
    if (key) map.set(key, info);
    if (clean_(name) && !map.byName.has(clean_(name))) map.byName.set(clean_(name), info);
  });
  return map;
}

function getExistingProduction_(sheet) {
  const rows = sheet.getLastRow();
  const byPersonKey = new Map();
  const byName = new Set();
  const byEmail = new Set();
  if (rows >= 2) {
    sheet.getRange(2, 1, rows - 1, 4).getDisplayValues().forEach((r, i) => {
      const name = String(r[0] || '').trim();
      const email = String(r[1] || '').trim();
      const mobile = String(r[2] || '').trim();
      const lang = String(r[3] || '').trim();
      const key = personKey_(name, lang);
      if (key && !byPersonKey.has(key)) byPersonKey.set(key, { row: i + 2, email, mobile });
      if (clean_(name)) byName.add(clean_(name));
      if (clean_(email)) byEmail.add(clean_(email));
    });
  }
  return { byPersonKey, byName, byEmail };
}

function bump_(map, key, status) {
  if (!map.has(key)) map.set(key, { Total: 0, Approved: 0, Rework: 0, Rejected: 0, Pending: 0, Other: 0 });
  const r = map.get(key);
  r.Total++;
  r[status]++;
}

function summaryRows_(map, splitKey) {
  return [...map.entries()].sort((a, b) => a[0].localeCompare(b[0], undefined, { numeric: true }))
    .map(([name, c]) => [...(splitKey ? name.split('\u0001') : [name]),
      c.Total, c.Approved, c.Rework, c.Rejected, c.Pending, c.Other]);
}

function formatToday_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd-MMM');
}

function escapeHtml_(s) {
  return String(s || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function getV1Exclusions_(book) {
  const sh = requireSheet_(book, DHWANI.V1_TAB);
  const last = sh.getLastRow();
  const rows = last > 1 ? sh.getRange(2, 1, last - 1, 2).getDisplayValues() : [];
  return {
    names: new Set(rows.map(r => clean_(r[0])).filter(Boolean)),
    emails: new Set(rows.map(r => clean_(r[1])).filter(Boolean))
  };
}

function installV1WarningFormatting_(book) {
  requireSheet_(book, DHWANI.V1_TAB);
  const samples = requireSheet_(book, DHWANI.SAMPLE_TAB);
  const production = requireSheet_(book, DHWANI.PRODUCTION_TAB);
  const rules = [
    [samples, '=AND($F2<>"",COUNTIF(INDIRECT("\'Delivered for V1\'!$A$2:$A$1000"),TRIM($F2))>0)'],
    [production, '=AND($A2<>"",OR(COUNTIF(INDIRECT("\'Delivered for V1\'!$A$2:$A$1000"),TRIM($A2))>0,AND($B2<>"",COUNTIF(INDIRECT("\'Delivered for V1\'!$B$2:$B$1000"),TRIM($B2))>0)))']
  ];
  rules.forEach(([sh, formula]) => {
    const existing = sh.getConditionalFormatRules().filter(rule => {
      const cond = rule.getBooleanCondition();
      return !(cond && cond.getCriteriaType() === SpreadsheetApp.BooleanCriteria.CUSTOM_FORMULA &&
        String(cond.getCriteriaValues()[0] || '').includes('Delivered for V1'));
    });
    const columns = sh.getName() === DHWANI.SAMPLE_TAB ? 14 : 4;
    const target = sh.getRange(2, 1, Math.max(1, sh.getMaxRows() - 1), columns);
    const highlight = SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(formula)
      .setBackground('#ffd6d6').setFontColor('#9c1010')
      .setRanges([target]).build();
    sh.setConditionalFormatRules([highlight, ...existing]);
  });
}

function dhwaniV1GuardOnEdit(e) {
  if (!e || !e.range) return;
  const book = e.source, sh = e.range.getSheet(), name = sh.getName();
  if (![DHWANI.SAMPLE_TAB, DHWANI.PRODUCTION_TAB].includes(name)) return;
  const colStart = e.range.getColumn(), colEnd = e.range.getLastColumn();
  if (name === DHWANI.SAMPLE_TAB && (colStart > 6 || colEnd < 6)) return;
  if (name === DHWANI.PRODUCTION_TAB && (colStart > 2 || colEnd < 1)) return;
  const v1 = getV1Exclusions_(book);
  const first = Math.max(e.range.getRow(), 2), last = e.range.getLastRow();
  if (last < first) return;
  const values = name === DHWANI.SAMPLE_TAB
    ? sh.getRange(first, 6, last - first + 1, 1).getDisplayValues()
    : sh.getRange(first, 1, last - first + 1, 2).getDisplayValues();
  const hits = values.map((row, i) => {
    const isMatch = v1.names.has(clean_(row[0])) ||
      (name === DHWANI.PRODUCTION_TAB && row[1] && v1.emails.has(clean_(row[1])));
    return isMatch ? (row[0] || row[1]) + ' (row ' + (first + i) + ')' : '';
  }).filter(Boolean);
  if (hits.length) {
    book.toast('V1 already delivered: ' + hits.slice(0, 4).join(', ') +
      '. Do NOT send new V2 sample/production.',
      '🚨 DUPLICATE V1 CONTRIBUTOR', 15);
  }
}

function auditDhwaniV1Duplicates() {
  const book = SpreadsheetApp.openById(DHWANI.INTERNAL_ID);
  const v1 = getV1Exclusions_(book);
  const matches = [];
  [[DHWANI.SAMPLE_TAB, 6, 1], [DHWANI.PRODUCTION_TAB, 1, 2]].forEach(([tab, startCol, width]) => {
    const sh = requireSheet_(book, tab);
    if (sh.getLastRow() < 2) return;
    sh.getRange(2, startCol, sh.getLastRow() - 1, width)
      .getDisplayValues().forEach((row, i) => {
        if (v1.names.has(clean_(row[0])) ||
            (width === 2 && row[1] && v1.emails.has(clean_(row[1]))))
          matches.push(tab + ' row ' + (i + 2) + ': ' + (row[0] || row[1]));
      });
  });
  Logger.log(matches.length ? matches.join('\n') : 'No V1 duplicates detected.');
  book.toast(matches.length + ' V1 duplicate row(s). Check Apps Script execution log.', 'V1 Audit', 12);
  return matches;
}
