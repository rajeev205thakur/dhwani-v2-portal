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
  CB_DATA_ID: '1tNobZ-NYWvaudj9vH_BWNY27y1rpKeMRLBgt0AoyZXg',
  CB_FORM_TAB: 'Form responses 1',
  SAMPLES_V2_ID: '1kIscbfLowwma-vZHwQXIa40byZ0lFJFjtBAA2ATR8x4',
  SAMPLES_V2_TAB: 'Sample for V2',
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
  WHATSAPP_GROUP_URL: 'https://chat.whatsapp.com/FrI6oizSgpp5ftTwHDj1US',
  DISCORD_URL: 'https://discord.gg/2ZcQqqF3r',
  WEBSITE_URL: 'https://yantraqai.com/',
  PORTAL_URL: 'https://dhwani-v2-portal.netlify.app/', // Live V2 Netlify Portal URL

  // Email settings
  SENDER_ALIAS: 'yq.aiteam@gmail.com',
  SENDER_NAME: 'Team YantraQ AI',
  AUTO_SEND_ONBOARDING_EMAIL: true // Auto-send strictly from yq.aiteam@gmail.com (never personal Gmail)
});

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Dhwani V2')
    .addItem('🔄 Sync Client & Refresh Dashboards', 'syncDhwaniV2')
    .addItem('📇 Sync Contributor Directory Only', 'syncContributorDirectoryManual')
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

    const warnings = [];
    syncContributorDirectory_(internal, warnings);

    const source = requireSheet_(client, DHWANI.SAMPLE_TAB);
    const target = requireSheet_(internal, DHWANI.SAMPLE_TAB);

    const clientRows = source.getDataRange().getDisplayValues();
    const targetRows = target.getDataRange().getDisplayValues();
    validateHeaders_(clientRows[0], 'client');
    validateHeaders_(targetRows[0], 'internal');

    target.getRange(1, 11, 1, 4).setValues([DHWANI.CLIENT_SYNC_HEADERS]);
    target.setFrozenRows(1);

    // Map existing rows in Internal Sampling Audio (including any staged draft rows)
    const internalMap = new Map();
    const internalStatusGrid = [];
    targetRows.slice(1).forEach((row, idx) => {
      internalStatusGrid.push([
        String(row[10] || '').trim(),
        String(row[11] || '').trim(),
        String(row[12] || '').trim(),
        String(row[13] || '').trim()
      ]);
      if (!isSample_(row)) return;
      const key = sampleKey_(row);
      if (key && !internalMap.has(key)) {
        internalMap.set(key, { idx, row });
      }
    });

    const directory = getDirectory_(internal);
    const v1 = getV1Exclusions_(internal);
    const production = requireSheet_(internal, DHWANI.PRODUCTION_TAB);
    compactBlankProductionRows_(production);
    const existingProd = getExistingProduction_(production);
    const samplingDash = internal.getSheetByName(DHWANI.SAMPLING_DASH_TAB);
    const previousApprovedOrder = getPreviousSamplingApprovedOrder_(samplingDash, existingProd);

    const clientKeysSeen = new Set();
    const clientSpeakerKeys = new Set();
    const clientSpeakerLang = new Map();
    const duplicateKeys = new Set();
    const approvedByKey = new Map();
    const byBatch = new Map();
    const byLanguage = new Map();
    const byBatchLanguage = new Map();

    let totalClient = 0;
    let matchedExisting = 0;
    let appendedFromClient = 0;
    let missingContact = 0;

    const currentApprovedKeys = new Set();
    const currentApprovedNames = new Set();
    const newProductionRows = [];
    const contactBackfills = [];
    const newInternalSampleRows = [];

    // Client Sheet ('Sampling Audio') is the SINGLE source of truth for Sampling Dashboard & Production
    clientRows.slice(1).forEach(src => {
      if (!isSample_(src)) return;
      const key = sampleKey_(src);
      if (!key) return;
      if (clientKeysSeen.has(key)) {
        duplicateKeys.add(key);
        return;
      }
      clientKeysSeen.add(key);
      totalClient++;

      // Check Name + Language duplication & multi-language rules (Email/Mobile may be shared by vendors)
      const rowName = String(src[5] || '').trim();
      const rowLang = String(src[3] || '').trim();
      const rowPKey = personKey_(rowName, rowLang);
      const rowNKey = clean_(rowName);
      if (rowPKey) {
        if (clientSpeakerKeys.has(rowPKey)) {
          warnings.push('Duplicate Sample (Name + Language): ' + rowName + ' (' + rowLang + ')');
        } else {
          clientSpeakerKeys.add(rowPKey);
        }
      }
      if (rowNKey && rowLang) {
        const prevLang = clientSpeakerLang.get(rowNKey);
        if (prevLang && clean_(prevLang) !== clean_(rowLang)) {
          warnings.push('Multi-Language Duplicate in Sampling: ' + rowName + ' (' + prevLang + ' & ' + rowLang + ')');
        } else if (!prevLang) {
          clientSpeakerLang.set(rowNKey, rowLang);
        }
      }

      const rawStatus = String(src[10] || '').trim();
      const feedback = String(src[11] || '').trim();
      const clientRework = String(src[12] || '').trim();
      const comments = String(src[13] || '').trim();
      const state = classifyStatus_(rawStatus);

      const intHit = internalMap.get(key);
      if (intHit) {
        matchedExisting++;
        const existingRework = String(intHit.row[12] || '').trim();
        internalStatusGrid[intHit.idx] = [
          rawStatus,
          feedback,
          clientRework || existingRework,
          comments
        ];
      } else {
        appendedFromClient++;
        const row14 = [];
        for (let c = 0; c < 14; c++) {
          row14.push(src[c] == null ? '' : String(src[c]).trim());
        }
        newInternalSampleRows.push(row14);
      }

      const batchLabel = clean_(src[1]) || '(No batch)';
      const langLabel = clean_(src[3]) || '(No language)';
      bump_(byBatch, batchLabel, state);
      bump_(byLanguage, langLabel, state);
      bump_(byBatchLanguage, batchLabel + '\u0001' + langLabel, state);

      if (state === 'Approved') {
        const srNo = String(src[0] || '').trim();
        const batch = String(src[1] || '').trim();
        const name = String(src[5] || '').trim();
        const lang = String(src[3] || '').trim();
        const personKey = personKey_(name, lang);
        const info = lookupDirectoryContact_(directory, name, lang);

        if (!info.email || !info.mobile) {
          missingContact++;
          warnings.push('Missing Directory contact for Approved speaker: ' + name + ' (' + lang + ')');
        }

        if (personKey && !approvedByKey.has(personKey)) {
          approvedByKey.set(personKey, {
            srNo, batch, language: lang, name,
            email: info.email || '',
            mobile: info.mobile || '',
            status: rawStatus || 'Approved'
          });
        }

        // Strict V2 rules: V1 contributors cannot enter V2 (checked by Name only; vendor emails may be shared)
        if (!personKey) return;
        if (v1.names.has(clean_(name))) {
          warnings.push('V1 Duplicate Blocked from Production: ' + name + ' (' + lang + ') matches Delivered for V1');
          return;
        }

        // Strict V2 rule: 1 language per contributor only; never deduplicate by Email/Mobile
        const exactProdEntry = existingProd.byPersonKey.get(personKey);
        const sameNameProdEntry = existingProd.byName.get(clean_(name));
        if (!exactProdEntry && sameNameProdEntry && clean_(sameNameProdEntry.lang) !== clean_(lang)) {
          warnings.push('Multi-Language Duplicate Blocked in Production: ' + name + ' (' + lang + ' skipped; already in ' + sameNameProdEntry.lang + ')');
          return;
        }

        currentApprovedKeys.add(personKey);
        currentApprovedNames.add(clean_(name));

        if (!exactProdEntry) {
          let emailStatus = 'Pending';
          if (DHWANI.AUTO_SEND_ONBOARDING_EMAIL && info.email) {
            const sentResult = trySendOnboardingEmail_(name, info.email, lang);
            emailStatus = sentResult.ok ? ('Sent (' + formatToday_() + ')') : ('Error: ' + sentResult.error);
          } else if (!info.email) {
            emailStatus = 'No Email';
          }
          const createdEntry = { row: -1, email: info.email, mobile: info.mobile, lang };
          newProductionRows.push([name, info.email, formatPhoneText_(info.mobile), lang, emailStatus, false, 'Open']);
          existingProd.byPersonKey.set(personKey, createdEntry);
          if (!sameNameProdEntry) existingProd.byName.set(clean_(name), createdEntry);
        } else if (exactProdEntry.row > 1) {
          if (!exactProdEntry.email && info.email) {
            contactBackfills.push({ row: exactProdEntry.row, col: 2, val: info.email, isPhone: false });
            exactProdEntry.email = info.email;
          }
          if (!exactProdEntry.mobile && info.mobile) {
            contactBackfills.push({ row: exactProdEntry.row, col: 3, val: formatPhoneText_(info.mobile), isPhone: true });
            exactProdEntry.mobile = info.mobile;
          }
          const stLower = clean_(exactProdEntry.emailStatus);
          if (DHWANI.AUTO_SEND_ONBOARDING_EMAIL && info.email && !stLower.startsWith('sent')) {
            const sentResult = trySendOnboardingEmail_(name, info.email, lang);
            const newSt = sentResult.ok ? ('Sent (' + formatToday_() + ')') : ('Error: ' + sentResult.error);
            if (newSt !== exactProdEntry.emailStatus) {
              contactBackfills.push({ row: exactProdEntry.row, col: 5, val: newSt, isPhone: false });
              exactProdEntry.emailStatus = newSt;
            }
          }
        }
      }
    });

    // Preserve strict bottom-append order for Approved Speakers List on Sampling Dashboard
    const approvedList = [];
    const pushedApprovedKeys = new Set();
    previousApprovedOrder.forEach(pKey => {
      if (approvedByKey.has(pKey) && !pushedApprovedKeys.has(pKey)) {
        approvedList.push(approvedByKey.get(pKey));
        pushedApprovedKeys.add(pKey);
      }
    });
    approvedByKey.forEach((item, pKey) => {
      if (!pushedApprovedKeys.has(pKey)) {
        approvedList.push(item);
        pushedApprovedKeys.add(pKey);
      }
    });

    // Count staged draft rows in Internal Sampling Audio (kept untouched, NOT counted on Dashboard)
    let stagedDrafts = 0;
    targetRows.slice(1).forEach(row => {
      if (!isSample_(row)) return;
      const key = sampleKey_(row);
      if (key && !clientKeysSeen.has(key)) stagedDrafts++;
    });

    // Update K:N on existing Internal Sampling Audio rows & append any missing Client rows at the bottom
    if (internalStatusGrid.length) {
      target.getRange(2, 11, internalStatusGrid.length, 4).setValues(internalStatusGrid);
    }
    if (newInternalSampleRows.length) {
      const lastSampleRow = Math.max(getLastDataRow_(target, 1), getLastDataRow_(target, 6));
      const appendStart = Math.max(lastSampleRow + 1, 2);
      target.getRange(appendStart, 1, newInternalSampleRows.length, 14).setValues(newInternalSampleRows);
    }
    const finalSampleLastRow = Math.max(getLastDataRow_(target, 1), getLastDataRow_(target, 6));
    if (finalSampleLastRow >= 2) {
      const allColKN = target.getRange(2, 11, finalSampleLastRow - 1, 4).getDisplayValues();
      colorSamplingStatuses_(target, allColKN);
    }

    // Remove stale 0-audio rows from Production Audio if no longer Approved (or V1-blocked)
    removeStaleUnstartedProductionRows_(production, currentApprovedKeys);

    // Append new approved contributors strictly at the bottom of Production Audio
    if (newProductionRows.length) {
      const lastDataRow = getLastDataRow_(production, 1);
      const startRow = Math.max(lastDataRow + 1, 2);
      production.getRange(startRow, 3, newProductionRows.length, 1).setNumberFormat('@');
      production.getRange(startRow, 1, newProductionRows.length, 7).setValues(newProductionRows);
    }
    contactBackfills.forEach(u => {
      const cell = production.getRange(u.row, u.col);
      if (u.isPhone) cell.setNumberFormat('@');
      cell.setValue(u.val);
    });
    applyProductionValidations_(production);

    renderSamplingDashboard_(samplingDash, {
      total: totalClient,
      matched: matchedExisting,
      appendedFromClient,
      stagedDrafts,
      duplicateKeys: [...duplicateKeys],
      warnings,
      byBatch,
      byLanguage,
      byBatchLanguage,
      approvedList,
      newProduction: newProductionRows.length,
      missingContact
    });

    renderProductionDashboard_(internal.getSheetByName(DHWANI.PRODUCTION_DASH_TAB), production);

    SpreadsheetApp.flush();
    console.log('Dhwani V2 sync complete: ' + totalClient + ' client samples, ' + stagedDrafts + ' internal drafts, +' + newProductionRows.length + ' production rows.');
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
        const info = lookupDirectoryContact_(directory, name, lang);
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
  applySamplingValidationsAndColors_(requireSheet_(internal, DHWANI.SAMPLE_TAB));
  applyProductionValidations_(prod);
}

function applySamplingValidationsAndColors_(sampleSheet) {
  const maxRows = Math.max(100, sampleSheet.getLastRow() + 30);
  const kRange = sampleSheet.getRange(2, 11, maxRows - 1, 1);
  const sampleRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Approved', 'Rework', 'Rejected', 'Pending'], true)
    .setAllowInvalid(true)
    .build();
  kRange.setDataValidation(sampleRule);
  installStatusColorRules_(sampleSheet, [kRange], true);
}

function colorSamplingStatuses_(sampleSheet, syncColsKN) {
  const bgs = [];
  const fgs = [];
  const weights = [];
  syncColsKN.forEach(r => {
    const st = classifyStatus_(r[0]);
    if (st === 'Approved') {
      bgs.push(['#d9ead3']); fgs.push(['#137333']); weights.push(['bold']);
    } else if (st === 'Rework') {
      bgs.push(['#fff2cc']); fgs.push(['#9a3412']); weights.push(['bold']);
    } else if (st === 'Rejected') {
      bgs.push(['#f4cccc']); fgs.push(['#9c1010']); weights.push(['bold']);
    } else if (String(r[0] || '').trim()) {
      bgs.push(['#e8f0fe']); fgs.push(['#0b2d59']); weights.push(['bold']);
    } else {
      bgs.push([null]); fgs.push(['#202124']); weights.push(['normal']);
    }
  });
  if (bgs.length) {
    const rng = sampleSheet.getRange(2, 11, bgs.length, 1);
    rng.setBackgrounds(bgs).setFontColors(fgs).setFontWeights(weights);
  }
}

function installStatusColorRules_(sheet, ranges, includePending) {
  const statusWords = ['In Review', 'Approved', 'Rework', 'Rejected', 'Pending', 'Fail', 'Pass'];
  const existing = sheet.getConditionalFormatRules().filter(rule => {
    const cond = rule.getBooleanCondition();
    if (!cond) return true;
    const vals = cond.getCriteriaValues() || [];
    const valStr = String(vals[0] || '').trim();
    return !statusWords.includes(valStr);
  });

  const makeRule = (text, bg, fg) => SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo(text)
    .setBackground(bg)
    .setFontColor(fg)
    .setBold(true)
    .setRanges(ranges)
    .build();

  const newRules = [
    makeRule('Approved', '#d9ead3', '#137333'),
    makeRule('Rework', '#fff2cc', '#9a3412'),
    makeRule('Rejected', '#f4cccc', '#9c1010'),
    makeRule('In Review', '#cfe2f3', '#0b2d59')
  ];
  if (includePending) {
    newRules.push(makeRule('Pending', '#e8f0fe', '#0b2d59'));
  }
  sheet.setConditionalFormatRules([...newRules, ...existing]);
}

function applyProductionValidations_(prod) {
  const lastDataRow = getLastDataRow_(prod, 1);
  // Clear stray checkboxes/validations below actual contributors so getLastRow stays clean
  const maxGridRows = prod.getMaxRows();
  if (maxGridRows > lastDataRow) {
    const clearStart = Math.max(2, lastDataRow + 1);
    const clearCount = maxGridRows - clearStart + 1;
    if (clearCount > 0) {
      prod.getRange(clearStart, 6, clearCount, 2).clearDataValidations().clearContent();
    }
  }
  if (lastDataRow < 2) return;

  // WhatsApp Joined checkboxes (Col F) for existing contributor rows only
  const cbRule = SpreadsheetApp.newDataValidation().requireCheckbox().build();
  prod.getRange(2, 6, lastDataRow - 1, 1).setDataValidation(cbRule);

  // Portal Access dropdown (Col G) for existing contributor rows only
  const portalRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Open', 'Closed'], true)
    .setAllowInvalid(false)
    .build();
  prod.getRange(2, 7, lastDataRow - 1, 1).setDataValidation(portalRule);

  // Audio N Status dropdowns & conditional colors (In Review, Approved, Rework, Rejected)
  const lastCol = prod.getLastColumn();
  if (lastCol >= 8) {
    const headers = prod.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
    const statusRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(['In Review', 'Approved', 'Rework', 'Rejected'], true)
      .setAllowInvalid(true)
      .build();
    const applyRows = Math.max(100, lastDataRow + 20);
    const statusRanges = [];
    headers.forEach((h, idx) => {
      if (clean_(h).endsWith('status')) {
        const rng = prod.getRange(2, idx + 1, applyRows - 1, 1);
        rng.setDataValidation(statusRule);
        statusRanges.push(rng);
      }
    });
    if (statusRanges.length) {
      installStatusColorRules_(prod, statusRanges, false);
    }
  }
}

function getLastDataRow_(sheet, colIndex) {
  const maxR = sheet.getLastRow();
  if (maxR < 1) return 1;
  const vals = sheet.getRange(1, colIndex, maxR, 1).getDisplayValues();
  for (let i = vals.length - 1; i >= 0; i--) {
    if (String(vals[i][0] || '').trim() !== '') return i + 1;
  }
  return 1;
}

function removeStaleUnstartedProductionRows_(production, approvedKeys) {
  const lastCol = Math.max(8, production.getLastColumn());
  const lastRow = getLastDataRow_(production, 1);
  if (lastRow < 2) return;
  const rows = production.getRange(2, 1, lastRow - 1, lastCol).getDisplayValues();
  for (let i = rows.length - 1; i >= 0; i--) {
    const r = rows[i];
    const name = String(r[0] || '').trim();
    const email = String(r[1] || '').trim();
    const lang = String(r[3] || '').trim();
    if (!name && !email) continue;
    const hasUploadedAudio = r.slice(7).some(cell => String(cell || '').trim() !== '');
    if (hasUploadedAudio) continue; // Never delete anyone who already uploaded audio
    const key = personKey_(name, lang);
    const isStillApproved = key && approvedKeys.has(key);
    if (!isStillApproved) {
      production.deleteRow(i + 2);
    }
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
    const targetName = clean_(rowVals[0]);
    const targetLang = clean_(rowVals[3]);
    if (!targetName) {
      ui.alert('Please select a contributor row inside the Contributor Tracker table.');
      return;
    }
    const prodLast = getLastDataRow_(prod, 1);
    const prodVals = prodLast >= 2 ? prod.getRange(2, 1, prodLast - 1, 4).getDisplayValues() : [];
    for (let i = 0; i < prodVals.length; i++) {
      const pName = clean_(prodVals[i][0]);
      const pLang = clean_(prodVals[i][3]);
      if (pName === targetName && (!targetLang || !pLang || pLang === targetLang)) {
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

function resolveCurrentMailbox_() {
  const tryEmail = (raw) => {
    const s = String(raw || '').trim();
    const m = s.match(/<([^>]+)>/);
    const addr = clean_(m ? m[1] : s);
    return addr.includes('@') ? addr : '';
  };

  let eff = '';
  try { eff = tryEmail(Session.getEffectiveUser().getEmail()); } catch (_) {}
  if (eff) return eff;
  try { eff = tryEmail(Session.getActiveUser().getEmail()); } catch (_) {}
  if (eff) return eff;

  try {
    const cache = CacheService.getUserCache();
    const cached = cache ? tryEmail(cache.get('dhwani_v2_mailbox')) : '';
    if (cached) return cached;

    const threads = GmailApp.search('in:sent', 0, 5);
    for (let i = 0; i < threads.length; i++) {
      const msgs = threads[i].getMessages();
      for (let j = msgs.length - 1; j >= 0; j--) {
        const fromAddr = tryEmail(msgs[j].getFrom());
        if (fromAddr) {
          if (cache) cache.put('dhwani_v2_mailbox', fromAddr, 21600);
          return fromAddr;
        }
      }
    }
  } catch (_) {}
  return '';
}

function canSendAsOfficialYantraQ_() {
  const target = clean_(DHWANI.SENDER_ALIAS);
  try {
    const eff = resolveCurrentMailbox_();
    if (eff === target) return { ok: true, isAlias: false, effective: eff };
    const aliases = GmailApp.getAliases().map(a => clean_(a));
    if (aliases.includes(target)) return { ok: true, isAlias: true, effective: eff || 'alias' };
    return { ok: false, effective: eff || 'unknown' };
  } catch (err) {
    return { ok: false, effective: 'unknown', error: err.message };
  }
}

function sendPendingOnboardingEmails() {
  const ui = SpreadsheetApp.getUi();
  const senderCheck = canSendAsOfficialYantraQ_();
  if (!senderCheck.ok) {
    ui.alert(
      '❌ Personal Gmail Blocked',
      'Onboarding emails can ONLY be sent from ' + DHWANI.SENDER_ALIAS + ' (never from personal email: ' + senderCheck.effective + ').\n\n' +
      'To send from ' + DHWANI.SENDER_ALIAS + ':\n' +
      '1. Re-install/run the script while signed in as ' + DHWANI.SENDER_ALIAS + ', OR\n' +
      '2. Add ' + DHWANI.SENDER_ALIAS + ' under Gmail > Settings > Accounts > "Send mail as".',
      ui.ButtonSet.OK
    );
    return;
  }

  const internal = SpreadsheetApp.openById(DHWANI.INTERNAL_ID);
  const prod = requireSheet_(internal, DHWANI.PRODUCTION_TAB);
  const lastRow = getLastDataRow_(prod, 1);
  if (lastRow < 2) {
    ui.alert('No contributors in Production Audio yet.');
    return;
  }

  const rows = prod.getRange(2, 1, lastRow - 1, 5).getDisplayValues();
  const pendingTargets = [];
  rows.forEach((r, idx) => {
    const name = String(r[0] || '').trim();
    const email = String(r[1] || '').trim();
    const lang = String(r[3] || '').trim();
    const status = String(r[4] || '').trim();
    if (!name || !email || !email.includes('@')) return;
    if (status.toLowerCase().startsWith('sent')) return;
    pendingTargets.push({ rowNum: idx + 2, name, email, lang });
  });

  if (!pendingTargets.length) {
    ui.alert('All contributors with valid emails already have onboarding emails marked Sent.');
    return;
  }

  const preview = pendingTargets.slice(0, 8).map(t => '• ' + t.name + ' (' + t.lang + ') — ' + t.email).join('\n') +
    (pendingTargets.length > 8 ? ('\n...and ' + (pendingTargets.length - 8) + ' more') : '');
  const confirm = ui.alert(
    'Send ' + pendingTargets.length + ' Onboarding Email(s) from ' + DHWANI.SENDER_ALIAS + '?',
    preview,
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  let sentCount = 0;
  pendingTargets.forEach(t => {
    const res = trySendOnboardingEmail_(t.name, t.email, t.lang);
    prod.getRange(t.rowNum, 5).setValue(res.ok ? ('Sent (' + formatToday_() + ')') : ('Error: ' + res.error));
    if (res.ok) sentCount++;
  });

  renderProductionDashboard_(internal.getSheetByName(DHWANI.PRODUCTION_DASH_TAB), prod);
  ui.alert('✅ Sent ' + sentCount + ' onboarding email(s) from ' + DHWANI.SENDER_ALIAS + '.');
}

function trySendOnboardingEmail_(name, email, language) {
  const senderCheck = canSendAsOfficialYantraQ_();
  if (!senderCheck.ok) {
    return { ok: false, error: 'Blocked (Use ' + DHWANI.SENDER_ALIAS + ')' };
  }

  const subject = 'Congratulations! Selected for Project Dhwani V2 Production (' + language + ') — YantraQ AI';
  const plainBody =
    'Hi ' + name + ',\n\n' +
    'Congratulations! Your voice sample for ' + language + ' has been APPROVED for Project Dhwani V2 production with YantraQ AI Private Limited.\n\n' +
    'PROJECT OVERVIEW:\n' +
    '- Total Output: 24 chunks x 5-6 minutes each (~2 hours total, single-person mono recording)\n' +
    '- Payout: Rs. 750 per hour of approved audio (Rs. 1,500 total), processed within a maximum of 45 days from your first production submission\n' +
    '- Workflow: Batch 1 (Chunks 1-12) within 24-48 hours -> wait for team approval -> Batch 2 (Chunks 13-24) within 24-48 hours\n\n' +
    'MANDATORY STEPS BEFORE RECORDING:\n' +
    '1. Join WhatsApp Production Group (Mandatory): ' + DHWANI.WHATSAPP_GROUP_URL + '\n' +
    '2. Read Full V2 Production Guidelines: ' + DHWANI.GUIDE_URL + '\n' +
    '3. Open Important Links (Consent Form, Noise-Removal Video Guide & War Room): ' + DHWANI.LINKS_URL + '\n' +
    '4. Join YantraQ Discord Support: ' + DHWANI.DISCORD_URL + '\n' +
    '5. Production Recording Portal: ' + DHWANI.PORTAL_URL + '\n\n' +
    'IMPORTANT QUALITY RULES:\n' +
    '- Strictly silent room, natural conversational flow (not script reading), NO background noise.\n' +
    '- Removing background noise BEFORE uploading to the portal is mandatory.\n' +
    '- Use only your single assigned language (' + language + ').\n' +
    '- If rework is requested (within 1 month window), resubmit within 24-48 hours.\n\n' +
    'Best regards,\nTeam YantraQ AI\n' + DHWANI.WEBSITE_URL;

  const htmlBody = buildOnboardingEmailHtml_(name, language);

  try {
    const opts = { name: DHWANI.SENDER_NAME, htmlBody: htmlBody };
    if (senderCheck.isAlias) opts.from = DHWANI.SENDER_ALIAS;
    GmailApp.sendEmail(email, subject, plainBody, opts);
    return { ok: true };
  } catch (err) {
    return { ok: false, error: err.message };
  }
}

function buildOnboardingEmailHtml_(name, language) {
  return (
    '<div style="margin:0;background:#eef3f9;padding:28px 12px;font-family:Arial,Helvetica,sans-serif;color:#1d3650;">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:640px;margin:0 auto;background:#ffffff;border-radius:16px;overflow:hidden;border:1px solid #d7e3f1;">' +
    '<tr><td style="background:#0d2c4d;padding:28px 26px;text-align:center;border-bottom:4px solid #f97316;">' +
    '<div style="display:inline-block;background:#f97316;color:#ffffff;font-size:11px;font-weight:700;letter-spacing:0.8px;padding:5px 14px;border-radius:999px;">YANTRAQ AI · PROJECT DHWANI V2</div>' +
    '<h1 style="color:#ffffff;font-size:24px;line-height:1.3;margin:14px 0 6px;">Congratulations, ' + escapeHtml_(name) + '!</h1>' +
    '<div style="color:#dcecf7;font-size:14.5px;">You have been selected for <strong style="color:#ffffff;">' + escapeHtml_(language) + '</strong> Production</div>' +
    '</td></tr>' +
    '<tr><td style="padding:26px 28px;font-size:14.5px;line-height:1.65;color:#1e293b;">' +
    '<p style="margin:0 0 14px;">Hi <strong>' + escapeHtml_(name) + '</strong>,</p>' +
    '<p style="margin:0 0 16px;">Your voice sample for <strong>' + escapeHtml_(language) + '</strong> has passed quality review! Welcome to <strong>Project Dhwani V2</strong> by <strong>YantraQ AI Private Limited</strong>.</p>' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#f8fafc;border:1px solid #e2e8f0;border-radius:12px;margin:0 0 18px;">' +
    '<tr><td style="padding:14px 16px;font-size:13.5px;line-height:1.6;">' +
    '<div style="font-weight:700;color:#0d2c4d;margin-bottom:6px;">Project Snapshot</div>' +
    '• <strong>Scope:</strong> 24 chunks × 5–6 minutes each (2 hours total, single-speaker mono recording)<br>' +
    '• <strong>Compensation:</strong> ₹750 per hour of approved audio (<strong>₹1,500 total</strong>)<br>' +
    '• <strong>Payout Timeline:</strong> Processed within a maximum of <strong>45 days</strong> from your first production submission<br>' +
    '• <strong>Schedule:</strong> <strong>Batch 1 (Chunks 1–12)</strong> within <strong>24–48 hrs</strong> → Wait for approval → <strong>Batch 2 (Chunks 13–24)</strong> within <strong>24–48 hrs</strong>' +
    '</td></tr></table>' +
    '<div style="background:#fff7ed;border:1px solid #fed7aa;border-radius:12px;padding:16px 18px;margin:0 0 18px;">' +
    '<div style="font-weight:700;color:#9a3412;font-size:14.5px;margin-bottom:10px;">Mandatory Steps Before Recording</div>' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="font-size:13.8px;line-height:1.75;color:#1e293b;">' +
    '<tr><td>1. <strong>Join Mandatory WhatsApp Production Group:</strong> <a href="' + DHWANI.WHATSAPP_GROUP_URL + '" style="color:#0b57d0;font-weight:700;">Join WhatsApp Group</a></td></tr>' +
    '<tr><td>2. <strong>Read Complete Production Guidelines:</strong> <a href="' + DHWANI.GUIDE_URL + '" style="color:#0b57d0;font-weight:700;">Open Production Guide</a></td></tr>' +
    '<tr><td>3. <strong>Submit Consent Form, Watch Noise-Removal Video Guide &amp; War Room:</strong> <a href="' + DHWANI.LINKS_URL + '" style="color:#0b57d0;font-weight:700;">Open Important Links</a></td></tr>' +
    '<tr><td>4. <strong>Join YantraQ Discord Community:</strong> <a href="' + DHWANI.DISCORD_URL + '" style="color:#0b57d0;font-weight:700;">Join Discord Server</a></td></tr>' +
    '<tr><td>5. <strong>Production Recording Portal:</strong> <a href="' + DHWANI.PORTAL_URL + '" style="color:#0b57d0;font-weight:700;">Open Recording Portal</a></td></tr>' +
    '</table>' +
    '<div style="margin-top:14px;text-align:center;">' +
    '<a href="' + DHWANI.WHATSAPP_GROUP_URL + '" style="display:inline-block;background:#16a34a;color:#ffffff;text-decoration:none;font-weight:700;font-size:13.5px;padding:10px 18px;border-radius:8px;margin:4px;">Join WhatsApp Group</a>' +
    '<a href="' + DHWANI.PORTAL_URL + '" style="display:inline-block;background:#0d2c4d;color:#ffffff;text-decoration:none;font-weight:700;font-size:13.5px;padding:10px 18px;border-radius:8px;margin:4px;">Open Recording Portal</a>' +
    '</div></div>' +
    '<div style="background:#edf6fb;border:1px solid #cfe2f3;border-radius:12px;padding:15px 18px;font-size:13.5px;line-height:1.65;">' +
    '<div style="font-weight:700;color:#0b2d59;margin-bottom:6px;">Key Quality &amp; Recording Rules</div>' +
    '• <strong>Zero Background Noise:</strong> Record in a quiet room and <strong>remove background noise BEFORE uploading</strong> (check the video guide in Important Links).<br>' +
    '• <strong>Natural Speech Only:</strong> Speak naturally like a real conversation — avoid script-reading tone, unnatural pauses, echo/reverb, or low volume.<br>' +
    '• <strong>Single Language &amp; Single Speaker:</strong> Record strictly in <strong>' + escapeHtml_(language) + '</strong> alone (V1 contributors / multiple languages are not allowed).<br>' +
    '• <strong>Rework Window:</strong> Rework requests can come within 1 month; please re-submit within <strong>24–48 hours</strong>.' +
    '</div>' +
    '<p style="margin:20px 0 0;font-size:13.5px;color:#475569;">If you face any issue while recording or uploading, ping us in the WhatsApp Production Group or join the Open War Room link from Important Links.<br><br>Best regards,<br><strong style="color:#0d2c4d;">Team YantraQ AI</strong><br><a href="' + DHWANI.WEBSITE_URL + '" style="color:#0b57d0;">' + DHWANI.WEBSITE_URL + '</a></p>' +
    '</td></tr></table></div>'
  );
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
    ['Total Samples (Client Sheet)', data.total],
    ['Matched / Added from Client', data.matched + ' matched / +' + data.appendedFromClient + ' added'],
    ['Staged Drafts (Internal Only)', data.stagedDrafts],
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
  (data.warnings || []).slice(0, 100).forEach(w => warnings.push([w]));
  data.duplicateKeys.slice(0, 100).forEach(x => warnings.push(['Duplicate client key ' + x.replace(/\u0001/g, ' / ')]));
  if (!warnings.length) warnings.push(['No data or V1 warnings ✅']);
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
    ['Rejected Chunks', totFail],
    ['Active Languages', langStats.size]
  ]);
  sheet.getRange('D3:D8').setFontWeight('bold').setBackground('#f8f9fa');
  sheet.getRange('E4').setBackground('#d9ead3').setFontColor('#137333').setFontWeight('bold');
  sheet.getRange('E5').setBackground('#cfe2f3').setFontColor('#0b2d59').setFontWeight('bold');
  sheet.getRange('E6').setBackground('#fff2cc').setFontColor('#9a3412').setFontWeight('bold');
  sheet.getRange('E7').setBackground('#f4cccc').setFontColor('#9c1010').setFontWeight('bold');

  // Language Summary
  let rPtr = 10;
  const langHdr = ['Language', 'Contributors', 'Batch 1 Done (12)', 'Batch 2 Done (24)', 'Total Chunks', 'Approved', 'In Review', 'Rework', 'Rejected'];
  const langRows = [...langStats.entries()]
    .sort((a, b) => a[0].localeCompare(b[0]))
    .map(([l, s]) => [l, s.contribs, s.b1Done, s.b2Done, s.uploaded, s.app, s.rev, s.rew, s.fail]);
  rPtr = writeSectionTable_(sheet, rPtr, 'LANGUAGE-WISE PRODUCTION SUMMARY', langHdr, langRows, false);

  // Contributor Tracker Table
  const trkHdr = [
    'Name', 'Email ID', 'Mobile Number', 'Language', 'Portal Access',
    'Onboarding Email', 'WA Joined', '1-Click WhatsApp', 'Uploaded',
    'Batch 1', 'Batch 2', 'Approved', 'In Review', 'Rework', 'Rejected'
  ];
  sheet.getRange(rPtr, 1).setValue('CONTRIBUTOR PRODUCTION TRACKER (Select a row & use Dhwani V2 menu to Open/Close Portal)')
    .setFontWeight('bold').setFontColor(navy);
  sheet.getRange(rPtr + 1, 1, 1, trkHdr.length).setValues([trkHdr])
    .setFontWeight('bold').setBackground('#dceffd').setFontColor(navy);

  if (trackerRows.length) {
    const startDataRow = rPtr + 2;
    sheet.getRange(startDataRow, 3, trackerRows.length, 1).setNumberFormat('@');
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

function syncContributorDirectoryManual() {
  const internal = SpreadsheetApp.openById(DHWANI.INTERNAL_ID);
  ensureTabsAndSchema_(internal);
  const warnings = [];
  const res = syncContributorDirectory_(internal, warnings);
  const msg = '✅ Directory Sync complete! Added: ' + res.added + ', Backfilled: ' + res.updated +
    (warnings.length ? ('\n\nWarnings:\n' + warnings.join('\n')) : '');
  SpreadsheetApp.getUi().alert(msg);
}

function syncContributorDirectory_(internal, warnings) {
  const dir = requireSheet_(internal, DHWANI.DIRECTORY_TAB);
  const lastRow = getLastDataRow_(dir, 1);
  const existing = lastRow >= 2 ? dir.getRange(2, 1, lastRow - 1, 8).getDisplayValues() : [];

  const byPersonKey = new Map();
  const byName = new Map();
  const dirtyRows = new Map();

  existing.forEach((r, idx) => {
    const rec = r.slice(0, 8).map(v => String(v || '').trim());
    while (rec.length < 8) rec.push('');
    const entry = { row: idx + 2, data: rec };
    const pKey = personKey_(rec[0], rec[3]);
    const nKey = clean_(rec[0]);
    if (pKey && !byPersonKey.has(pKey)) byPersonKey.set(pKey, entry);
    if (nKey && !byName.has(nKey)) byName.set(nKey, entry);
  });

  const rowsToAppend = [];
  const upsert = (cand) => {
    const name = String(cand.name || '').trim();
    if (!name) return;
    const email = String(cand.email || '').trim();
    const mobile = formatPhoneText_(cand.mobile);
    const lang = String(cand.lang || '').trim();
    const age = String(cand.age || '').trim();
    const gender = String(cand.gender || '').trim();
    const nativePlace = String(cand.nativePlace || '').trim();
    const currentPlace = String(cand.currentPlace || '').trim();

    // Deduplicate strictly by Name + Language (vendor teams may share Email/Mobile across speakers)
    const pKey = personKey_(name, lang);
    const nKey = clean_(name);
    const existingEntry = (pKey && byPersonKey.get(pKey)) ||
      (!lang && nKey ? byName.get(nKey) : null);

    if (existingEntry) {
      const incoming = [name, email, mobile, lang, age, gender, nativePlace, currentPlace];
      let changed = false;
      for (let c = 1; c < 8; c++) {
        if (!existingEntry.data[c] && incoming[c]) {
          existingEntry.data[c] = incoming[c];
          changed = true;
        }
      }
      if (changed) dirtyRows.set(existingEntry.row, existingEntry.data);
      return;
    }

    const rowData = [name, email, mobile, lang, age, gender, nativePlace, currentPlace];
    const newEntry = { row: -1, data: rowData };
    rowsToAppend.push(rowData);
    if (pKey && !byPersonKey.has(pKey)) byPersonKey.set(pKey, newEntry);
    if (nKey && !byName.has(nKey)) byName.set(nKey, newEntry);
  };

  // 1. Sync from Dhwani V2 CB Data -> Form responses 1
  pullExternalDirectorySource_(DHWANI.CB_DATA_ID, DHWANI.CB_FORM_TAB, headers => ({
    name: findColIdx_(headers, ['full name', 'name'], 1),
    mobile: findColIdx_(headers, ['phone', 'whatsapp', 'mobile'], 2),
    email: findColIdx_(headers, ['email'], 3),
    gender: findColIdx_(headers, ['gender'], 4),
    age: findColIdx_(headers, ['age'], 5),
    currentPlace: findColIdx_(headers, ['city', 'current'], 6),
    lang: findColIdx_(headers, ['native language', 'language'], 7),
    nativePlace: findColIdx_(headers, ['region', 'district', 'originally', 'native'], 8)
  }), upsert, warnings);

  // 2. Sync from Project Dhwani Samples_V2 -> Sample for V2
  pullExternalDirectorySource_(DHWANI.SAMPLES_V2_ID, DHWANI.SAMPLES_V2_TAB, headers => ({
    name: findColIdx_(headers, ['name'], 0),
    email: findColIdx_(headers, ['email'], 1),
    mobile: findColIdx_(headers, ['phone', 'mobile'], 2),
    age: findColIdx_(headers, ['age'], 3),
    gender: findColIdx_(headers, ['gender'], 4),
    nativePlace: findColIdx_(headers, ['native'], 5),
    currentPlace: findColIdx_(headers, ['current'], 6),
    lang: findColIdx_(headers, ['language'], 7)
  }), upsert, warnings);

  dirtyRows.forEach((rowData, rowNum) => {
    dir.getRange(rowNum, 3).setNumberFormat('@');
    dir.getRange(rowNum, 1, 1, 8).setValues([rowData]);
  });

  if (rowsToAppend.length) {
    const appendStart = Math.max(lastRow + 1, 2);
    dir.getRange(appendStart, 3, rowsToAppend.length, 1).setNumberFormat('@');
    dir.getRange(appendStart, 1, rowsToAppend.length, 8).setValues(rowsToAppend);
  }

  return { added: rowsToAppend.length, updated: dirtyRows.size };
}

function pullExternalDirectorySource_(spreadsheetId, tabName, colMapper, upsertFn, warnings) {
  try {
    const book = SpreadsheetApp.openById(spreadsheetId);
    const sh = book.getSheetByName(tabName);
    if (!sh) {
      if (warnings) warnings.push('Directory source tab missing: "' + tabName + '"');
      return;
    }
    const vals = sh.getDataRange().getDisplayValues();
    if (vals.length < 2) return;
    const cols = colMapper(vals[0].map(h => clean_(h)));
    for (let i = 1; i < vals.length; i++) {
      const r = vals[i];
      upsertFn({
        name: r[cols.name],
        email: r[cols.email],
        mobile: r[cols.mobile],
        lang: r[cols.lang],
        age: r[cols.age],
        gender: r[cols.gender],
        nativePlace: r[cols.nativePlace],
        currentPlace: r[cols.currentPlace]
      });
    }
  } catch (err) {
    if (warnings) {
      warnings.push('Cannot access directory source "' + tabName + '" (' + spreadsheetId + '): ' + err.message);
    }
  }
}

function findColIdx_(headers, needles, fallbackIdx) {
  for (let n = 0; n < needles.length; n++) {
    const idx = headers.findIndex(h => h.includes(needles[n]));
    if (idx !== -1) return idx;
  }
  return fallbackIdx;
}

function formatPhoneText_(value) {
  return String(value == null ? '' : value).trim().replace(/^'+/, '');
}

function skeletonKey_(name, language) {
  const n = clean_(name).replace(/[^a-z0-9]/g, '').replace(/[aeiou]/g, '');
  const l = clean_(language);
  return n && l ? n + '\u0001' + l : '';
}

function getDirectory_(book) {
  const dir = requireSheet_(book, DHWANI.DIRECTORY_TAB);
  const v = dir.getDataRange().getDisplayValues();
  const byPersonKey = new Map();
  const byName = new Map();
  const bySkeletonLang = new Map();
  v.slice(1).forEach(row => {
    const name = String(row[0] || '').trim();
    const email = String(row[1] || '').trim();
    const mobile = formatPhoneText_(row[2]);
    const lang = String(row[3] || '').trim();
    if (!name) return;
    const key = personKey_(name, lang);
    const skKey = skeletonKey_(name, lang);
    const info = { email, mobile };
    if (key) byPersonKey.set(key, info);
    if (clean_(name) && !byName.has(clean_(name))) byName.set(clean_(name), info);
    if (skKey) {
      if (!bySkeletonLang.has(skKey)) bySkeletonLang.set(skKey, info);
      else bySkeletonLang.set(skKey, null); // Ambiguous skeleton: never guess
    }
  });
  return { byPersonKey, byName, bySkeletonLang };
}

function lookupDirectoryContact_(directory, name, lang) {
  const pKey = personKey_(name, lang);
  const skKey = skeletonKey_(name, lang);
  return directory.byPersonKey.get(pKey) ||
    directory.byName.get(clean_(name)) ||
    (skKey && directory.bySkeletonLang.get(skKey)) ||
    { email: '', mobile: '' };
}

function compactBlankProductionRows_(production) {
  const lastRow = getLastDataRow_(production, 1);
  if (lastRow < 2) return;
  const lastCol = Math.max(8, production.getLastColumn());
  const rows = production.getRange(2, 1, lastRow - 1, lastCol).getDisplayValues();
  let runEnd = -1;
  for (let i = rows.length - 1; i >= 0; i--) {
    const r = rows[i];
    const hasIdentity = String(r[0] || '').trim() !== '' || String(r[1] || '').trim() !== '';
    const hasAudio = r.slice(7).some(cell => String(cell || '').trim() !== '');
    if (!hasIdentity && !hasAudio) {
      if (runEnd === -1) runEnd = i;
    } else if (runEnd !== -1) {
      const startRow = i + 3; // first blank row in contiguous run
      const count = runEnd - i;
      production.deleteRows(startRow, count);
      runEnd = -1;
    }
  }
  if (runEnd !== -1) {
    production.deleteRows(2, runEnd + 1);
  }
}

function getPreviousSamplingApprovedOrder_(samplingDash, existingProd) {
  const order = [];
  if (samplingDash && samplingDash.getLastRow() >= 2) {
    const vals = samplingDash.getRange(1, 1, samplingDash.getLastRow(), 4).getDisplayValues();
    let inSection = false;
    for (let i = 0; i < vals.length; i++) {
      const colA = clean_(vals[i][0]);
      if (colA === 'sr. no.' && clean_(vals[i][2]) === 'language' && clean_(vals[i][3]) === 'contributor name') {
        inSection = true;
        continue;
      }
      if (inSection) {
        if (!vals[i][3] || colA.startsWith('matching')) break;
        const pKey = personKey_(vals[i][3], vals[i][2]);
        if (pKey) order.push(pKey);
      }
    }
  }
  if (!order.length && existingProd && existingProd.byPersonKey) {
    existingProd.byPersonKey.forEach((_, pKey) => order.push(pKey));
  }
  return order;
}

function getExistingProduction_(sheet) {
  const rows = getLastDataRow_(sheet, 1);
  const byPersonKey = new Map();
  const byName = new Map();
  if (rows >= 2) {
    sheet.getRange(2, 1, rows - 1, 5).getDisplayValues().forEach((r, i) => {
      const name = String(r[0] || '').trim();
      const email = String(r[1] || '').trim();
      const mobile = formatPhoneText_(r[2]);
      const lang = String(r[3] || '').trim();
      const emailStatus = String(r[4] || '').trim();
      if (!name && !email) return;
      const entry = { row: i + 2, email, mobile, lang, emailStatus };
      const key = personKey_(name, lang);
      if (key && !byPersonKey.has(key)) byPersonKey.set(key, entry);
      if (clean_(name) && !byName.has(clean_(name))) byName.set(clean_(name), entry);
    });
  }
  return { byPersonKey, byName };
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
  const rows = last > 1 ? sh.getRange(2, 1, last - 1, 1).getDisplayValues() : [];
  const names = new Set();
  rows.forEach(r => {
    const n = clean_(r[0]);
    if (n) names.add(n);
  });
  return { names };
}

function installV1WarningFormatting_(book) {
  requireSheet_(book, DHWANI.V1_TAB);
  const samples = requireSheet_(book, DHWANI.SAMPLE_TAB);
  const production = requireSheet_(book, DHWANI.PRODUCTION_TAB);
  // Check Name only for V1 duplicates (vendor teams may share Email/Mobile across speakers)
  const rules = [
    [samples, '=AND($F2<>"",COUNTIF(INDIRECT("\'Delivered for V1\'!$A$2:$A$1000"),TRIM($F2))>0)'],
    [production, '=AND($A2<>"",COUNTIF(INDIRECT("\'Delivered for V1\'!$A$2:$A$1000"),TRIM($A2))>0)']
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
  if (name === DHWANI.PRODUCTION_TAB && (colStart > 1 || colEnd < 1)) return;
  const v1 = getV1Exclusions_(book);
  const first = Math.max(e.range.getRow(), 2), last = e.range.getLastRow();
  if (last < first) return;
  const colIdx = name === DHWANI.SAMPLE_TAB ? 6 : 1;
  const values = sh.getRange(first, colIdx, last - first + 1, 1).getDisplayValues();
  const hits = values.map((row, i) => {
    return v1.names.has(clean_(row[0])) ? (row[0] + ' (row ' + (first + i) + ')') : '';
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
  [[DHWANI.SAMPLE_TAB, 6], [DHWANI.PRODUCTION_TAB, 1]].forEach(([tab, colIdx]) => {
    const sh = requireSheet_(book, tab);
    if (sh.getLastRow() < 2) return;
    sh.getRange(2, colIdx, sh.getLastRow() - 1, 1)
      .getDisplayValues().forEach((row, i) => {
        if (v1.names.has(clean_(row[0]))) {
          matches.push(tab + ' row ' + (i + 2) + ': ' + row[0]);
        }
      });
  });
  Logger.log(matches.length ? matches.join('\n') : 'No V1 duplicates detected.');
  book.toast(matches.length + ' V1 duplicate row(s). Check Apps Script execution log.', 'V1 Audit', 12);
  return matches;
}
