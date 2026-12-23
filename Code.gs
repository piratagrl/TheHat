/**
 * ============================================================================
 * SHELLEY FAMILY SECRET SANTA — Google Apps Script Backend (Code.gs)
 * ============================================================================
 *
 * SETUP INSTRUCTIONS (Standalone Google Apps Script Web App — 2 Files):
 * 1. Create a new Google Sheet (e.g. "Shelley Secret Santa DB").
 * 2. Open Extensions → Apps Script.
 * 3. Delete any default code in Code.gs and paste this entire file.
 * 4. Click the "+" button next to Files → HTML, name it EXACTLY `Index`
 *    (Apps Script adds .html automatically), and paste the contents of
 *    `google-apps-script/Index.html` into it.
 * 5. Click Save (Ctrl+S / Cmd+S).
 * 6. Select `setupSheet` in the function dropdown and click Run.
 *    - Authorize the requested Google permissions (Sheets & MailApp).
 *    - This creates 4 formatted tabs: Settings, Members, YearlyEntries, AuthCodes.
 * 7. Click Deploy → New deployment:
 *    - Select type: Web app
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 8. Share the Web App URL (`https://script.google.com/macros/s/.../exec`)
 *    with your family — the entire app runs directly inside Google Apps Script!
 *
 * Admin privileges are locked exclusively to brittanyjreath@gmail.com.
 * Your Admin PIN is set securely inside the app on your first Admin sign-in
 * (stored as a salted SHA-256 hash — never in plain text).
 * ============================================================================
 */

var TABS = {
  SETTINGS: 'Settings',
  MEMBERS: 'Members',
  ENTRIES: 'YearlyEntries',
  AUTH_CODES: 'AuthCodes',
};

var SESSION_TTL_SECONDS = 6 * 60 * 60; // 6 hours
var CODE_TTL_MS = 10 * 60 * 1000;      // 10 minutes
var CODE_COOLDOWN_MS = 45 * 1000;      // 45 seconds between resends
var MAX_CODE_ATTEMPTS = 5;
var LOCKED_ADMIN_EMAIL = 'brittanyjreath@gmail.com';

var MEMBER_HEADERS = [
  'MemberId',
  'FirstName',
  'PrimaryEmail',
  'PreviousEmails',
  'IsActive',
  'CreatedAt',
  'UpdatedAt',
  'BirthMonthYear',
  'ApprovalStatus',
  'ParentMemberIds',
  'TopSize',
  'BottomSize',
  'ShoeSize',
];

// Pre-loaded mutual exclusion rule seeded into Settings -> ExclusionGroupsJson
// on initial setupSheet(). Editable or deletable anytime in Admin -> Exclusion Rules.
var DEFAULT_EXCLUSION_GROUPS = [
  {
    id: 'rule_default_family',
    label: 'Default Mutual Exclusion',
    groupA: ['m_jerry', 'm_debbie', 'm_chris'],
    groupB: ['m_james', 'm_shane'],
  },
];

// Pre-loaded family roster seeded into Members tab when running setupSheet()
// Blank birthMonthYear = Adult (19+). MM/YYYY calculates exact age at Draw Date (Thanksgiving).
var DEFAULT_FAMILY_ROSTER = [
  { name: 'Jerry', active: true, birthMonthYear: '', parentMemberIds: [] },
  { name: 'Debbie', active: true, birthMonthYear: '', parentMemberIds: [] },
  { name: 'Chris', active: true, birthMonthYear: '', parentMemberIds: [] },
  { name: 'Brittany', active: true, birthMonthYear: '', parentMemberIds: [], email: LOCKED_ADMIN_EMAIL },
  { name: 'Callahan', active: true, birthMonthYear: '08/2007', parentMemberIds: [] },
  { name: 'Samantha', active: true, birthMonthYear: '', parentMemberIds: [] },
  { name: 'Kyle', active: true, birthMonthYear: '', parentMemberIds: [] },
  { name: 'Emmett', active: true, birthMonthYear: '08/2026', parentMemberIds: ['m_samantha', 'm_kyle'] },
  { name: 'James', active: true, birthMonthYear: '', parentMemberIds: [] },
  { name: 'Shane', active: true, birthMonthYear: '', parentMemberIds: [] },
  { name: 'Issiac', active: true, birthMonthYear: '09/2012', parentMemberIds: ['m_james'] },
  // Optional (Inactive by default — toggle Active This Year in Admin panel)
  { name: 'Shelley', active: false, birthMonthYear: '', parentMemberIds: [] },
  { name: 'Clay', active: false, birthMonthYear: '', parentMemberIds: [] },
];

var ENTRY_HEADERS = [
  'EntryId',
  'Year',
  'MemberId',
  'Wish1',
  'Wish2',
  'Wish3',
  'ExcludedMemberIdsJson',
  'SubmittedAt',
  'UpdatedAt',
  'AssignedRecipientId',
  'PurchasedWishIndexesJson',
  'PurchasedCustomNote',
  'PurchasedAt',
  'ActualGiftReceived',
  'ExtraWishesJson',
  'WishClaimsJson',
];

var AUTH_HEADERS = [
  'Email',
  'CodeHash',
  'Salt',
  'ExpiresAt',
  'Attempts',
  'UsedAt',
  'CreatedAt',
];

/**
 * Run this once from the Apps Script Editor to create & format all 4 tabs.
 */
function setupSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. Settings Tab
  var settingsSheet = ensureTab_(ss, TABS.SETTINGS, ['Key', 'Value', 'Description']);
  var existingKeys = {};
  var sData = settingsSheet.getDataRange().getValues();
  for (var i = 1; i < sData.length; i++) {
    existingKeys[String(sData[i][0]).trim()] = true;
  }

  var currentYear = new Date().getFullYear();
  var defaults = [
    ['FamilyName', 'The Hat', 'Display name shown in header, title & emails'],
    ['ActiveYear', String(currentYear), 'Current Secret Santa exchange year'],
    ['MasterPriceLimit', '50', 'Active dollar limit displayed inside the crest medallion'],
    ['EntryCutoffDate', currentYear + '-11-25', 'Last date participants can edit wishes (YYYY-MM-DD)'],
    ['DrawDate', currentYear + '-11-26', 'Date when Secret Santa draw goes live (YYYY-MM-DD)'],
    ['DrawStatus', 'pre_draw', 'pre_draw (Phase 1) or drawn (Phase 2)'],
    ['AdminEmail', LOCKED_ADMIN_EMAIL, 'Locked email address allowed to unlock Admin Controls'],
    ['AdminPinHash', '', 'Salted SHA-256 hash of Admin PIN (auto-set from the app)'],
    ['GoogleClientId', '', 'Optional Google OAuth 2.0 Web Client ID for Google Sign-In'],
    ['ExclusionGroupsJson', JSON.stringify(DEFAULT_EXCLUSION_GROUPS), 'JSON array of mutual exclusion group rules'],
  ];

  defaults.forEach(function (row) {
    if (!existingKeys[row[0]]) {
      settingsSheet.appendRow(row);
    }
  });
  // Always ensure AdminEmail stays locked to brittanyjreath@gmail.com
  setSetting_('AdminEmail', LOCKED_ADMIN_EMAIL);
  // Sync ActiveYear, Cutoff, DrawDate, and DrawStatus to the automatic Oct 1 - Jan 15 calendar
  ensureCurrentSeason_();

  // 2. Members Tab — pre-populate the Shelley family roster if empty
  var membersSheet = ensureTab_(ss, TABS.MEMBERS, MEMBER_HEADERS);
  if (membersSheet.getLastRow() === 1) {
    var seedNow = new Date().toISOString();
    DEFAULT_FAMILY_ROSTER.forEach(function (entry) {
      var id = 'm_' + entry.name.toLowerCase().replace(/[^a-z0-9]/g, '');
      membersSheet.appendRow([
        id,
        entry.name,
        entry.email || '',
        '',
        entry.active ? 'true' : 'false',
        seedNow,
        seedNow,
        entry.birthMonthYear || '',
        'approved',
        (entry.parentMemberIds || []).join(','),
        '',
        '',
        '',
      ]);
    });
  }

  // 3. YearlyEntries Tab
  ensureTab_(ss, TABS.ENTRIES, ENTRY_HEADERS);

  // 4. AuthCodes Tab
  ensureTab_(ss, TABS.AUTH_CODES, AUTH_HEADERS);

  // Remove default empty "Sheet1" if untouched and we created our tabs
  var sheet1 = ss.getSheetByName('Sheet1');
  if (sheet1 && sheet1.getLastRow() === 0 && ss.getSheets().length > 1) {
    ss.deleteSheet(sheet1);
  }

  SpreadsheetApp.flush();
}

/**
 * OPTIONAL: Run this manually from the Apps Script Editor ONLY if you want
 * sample 2024 & 2025 history added to YearlyEntries to populate the
 * Past Christmases tab. It skips any year+member row that already exists.
 */
function seedSamplePastYears() {
  var sampleRows = [
    // 2024 (8 adults; honors [Jerry, Debbie, Chris] <-> [James, Shane])
    [2024, 'm_jerry', 'Carhartt knit beanie', 'Leather work gloves', 'BBQ rub gift sampler', 'm_debbie', [0], 'Hand-poured pine candle', 'Black Carhartt beanie & BBQ rub set'],
    [2024, 'm_debbie', 'Soy pine candle', 'Kitchen dish towel set', 'Hardcover crossword book', 'm_chris', [1, 2], '', 'Pine soy candle & cozy throw'],
    [2024, 'm_chris', 'Insulated camp mug', 'Stainless multi-tool', 'Beef jerky variety pack', 'm_brittany', [0], 'Holiday tea sampler', 'Multi-tool & jerky pack'],
    [2024, 'm_brittany', 'Glass tea infuser mug', 'Lavender hand cream set', 'Paperback mystery novel', 'm_james', [1], 'Cedarwood soap bar', 'Glass infuser mug & tea sampler'],
    [2024, 'm_james', 'Digital meat thermometer', 'Heavyweight flannel shirt (L)', 'Coffee grinder', 'm_shane', [0, 2], '', 'Digital meat thermometer'],
    [2024, 'm_shane', 'Scented diffuser oil set', 'Soft fleece throw blanket', 'Whole-bean espresso', 'm_samantha', [1], 'Hot cocoa bombs', 'Diffuser oils & espresso beans'],
    [2024, 'm_samantha', 'Ceramic baking dish', 'Cozy reading socks', 'Scented bath salts', 'm_kyle', [0], 'Specialty hot sauce bottle', 'Reading socks & cocoa bombs'],
    [2024, 'm_kyle', 'LED rechargeable flashlight', 'Hot sauce tasting pack', 'Yeti tumbler', 'm_jerry', [0, 2], '', 'Rechargeable flashlight & hot sauce'],
    // 2025 (zero repeats from 2024)
    [2025, 'm_jerry', 'Titleist golf balls', 'Magnetic parts tray', 'Dark roast coffee beans', 'm_chris', [0, 2], '', 'Dark roast coffee & parts tray'],
    [2025, 'm_debbie', 'Beeswax taper candles', 'Gardening pruning shears', 'Cream knit scarf', 'm_jerry', [0, 1], '', 'Pruning shears & cream scarf'],
    [2025, 'm_chris', 'Anker power bank', 'Retro card game', 'Darn Tough wool socks', 'm_samantha', [1], 'Vanilla lip balm trio', 'Anker power bank & wool socks'],
    [2025, 'm_james', 'Cast iron skillet (10-inch)', 'Wool hiking socks', 'Pour-over coffee carafe', 'm_brittany', [0, 2], 'Linen cookbook stand & peppermint bark tin', 'Lodge 10-inch cast iron skillet'],
    [2025, 'm_brittany', 'Hardcover bread cookbook', 'Ceramic matcha whisk bowl', 'Fuzzy house slippers', 'm_shane', [1], '', 'Bread cookbook & peppermint bark'],
    [2025, 'm_shane', 'Insulated water bottle', 'Artisan bar soap set', 'Cozy beanie', 'm_kyle', [0], 'Grill brush set', 'Artisan soap set'],
    [2025, 'm_samantha', 'Linen apron', 'Herb garden starter kit', 'Tea towel bundle', 'm_james', [0], '', 'Herb garden kit & tea towels'],
    [2025, 'm_kyle', 'Cast iron grill press', 'Leather wallet', 'Craft root beer pack', 'm_debbie', [1, 2], '', 'Cast iron grill press'],
  ];

  var existing = {};
  getAllEntries_().forEach(function (e) {
    existing[e.year + '_' + e.memberId] = true;
  });

  sampleRows.forEach(function (r) {
    var key = r[0] + '_' + r[1];
    if (existing[key]) return;
    upsertEntryRecord_(r[0], r[1], {
      wish1: r[2],
      wish2: r[3],
      wish3: r[4],
      assignedRecipientId: r[5],
      purchasedWishIndexes: r[6],
      purchasedCustomNote: r[7],
      purchasedAt: r[0] + '-12-10T12:00:00Z',
      actualGiftReceived: r[8],
    });
  });

  SpreadsheetApp.flush();
}

/**
 * OPTIONAL: Run this manually from the Apps Script Editor to seed the known
 * real 2026 Secret Santa entries into YearlyEntries:
 * - Brittany drew Samantha (wanted Diabetic socks); Brittany is getting Jeans & a Betty Boop shirt
 * - Callahan drew Kyle (wanted Deep fryer spiders); Callahan is getting an Airbrush compressor
 */
function seedReal2026Entries() {
  var year = Number(getSettingsMap_().ActiveYear) || 2026;
  var rows = [
    {
      memberId: 'm_brittany',
      patch: {
        wish1: 'Jeans',
        wish2: 'Betty Boop shirt',
        wish3: '',
        assignedRecipientId: 'm_samantha',
        actualGiftReceived: 'Jeans and a Betty Boop shirt',
      },
    },
    {
      memberId: 'm_callahan',
      patch: {
        wish1: 'Airbrush compressor',
        wish2: '',
        wish3: '',
        assignedRecipientId: 'm_kyle',
        actualGiftReceived: 'Airbrush compressor',
      },
    },
    {
      memberId: 'm_samantha',
      patch: {
        wish1: 'Diabetic socks',
        wish2: '',
        wish3: '',
      },
    },
    {
      memberId: 'm_kyle',
      patch: {
        wish1: 'Deep fryer spiders',
        wish2: '',
        wish3: '',
      },
    },
  ];

  rows.forEach(function (item) {
    upsertEntryRecord_(year, item.memberId, item.patch);
  });

  SpreadsheetApp.flush();
}

function ensureTab_(ss, name, headers) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    var headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setBackground('#1B6B63');
    headerRange.setFontColor('#FFFFFF');
    headerRange.setFontWeight('bold');
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, headers.length);
  } else if (sheet.getLastColumn() < headers.length) {
    // Non-destructively append any newly added schema columns to existing sheets
    var startCol = sheet.getLastColumn() + 1;
    var missing = headers.slice(startCol - 1);
    var missingRange = sheet.getRange(1, startCol, 1, missing.length);
    missingRange.setValues([missing]);
    missingRange.setBackground('#1B6B63');
    missingRange.setFontColor('#FFFFFF');
    missingRange.setFontWeight('bold');
  }
  return sheet;
}

// ============================================================================
// Web App Entry Points (HtmlService UI + google.script.run + JSON GET/POST)
// ============================================================================

function doGet(e) {
  try {
    var params = (e && e.parameter) || {};
    // Preserve JSON API when explicitly called with ?action=...
    if (params.action) {
      var action = String(params.action);
      if (action === 'ping' || action === 'getPublicState') {
        return jsonResponse_(handleGetPublicState_());
      }
      return jsonResponse_({ ok: false, error: 'Unknown GET action: ' + action });
    }

    // Serve the standalone Shelley Secret Santa web app directly from Apps Script
    var settings = {};
    try {
      settings = getSettingsMap_();
    } catch (ignoreErr) {
      settings = {};
    }
    var title = settings.FamilyName || 'The Hat';
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle(title)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (err) {
    return jsonResponse_({ ok: false, error: friendlyError_(err) });
  }
}

/**
 * Direct client-to-server RPC entry point used by `google.script.run.apiCall(body)`
 * when the app is hosted inside Google Apps Script.
 */
function apiCall(body) {
  return dispatchAction_(body || {});
}

function doPost(e) {
  try {
    var raw = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    var body = JSON.parse(raw);
    return jsonResponse_(dispatchAction_(body));
  } catch (err) {
    return jsonResponse_({ ok: false, error: friendlyError_(err) });
  }
}

function dispatchAction_(body) {
  var lock = LockService.getScriptLock();
  var gotLock = false;
  try {
    var payload = body && typeof body === 'object' ? body : {};
    var action = String(payload.action || '');

    // Read-only actions don't require script lock
    var readOnly = action === 'getPublicState' || action === 'getUserDashboard' || action === 'ping';
    if (!readOnly) {
      lock.waitLock(15000);
      gotLock = true;
    }

    var result;
    switch (action) {
      case 'ping':
      case 'getPublicState':
        result = handleGetPublicState_();
        break;
      case 'requestCode':
        result = handleRequestCode_(payload);
        break;
      case 'verifyCode':
        result = handleVerifyCode_(payload);
        break;
      case 'signInGoogle':
        result = handleSignInGoogle_(payload);
        break;
      case 'logout':
        result = handleLogout_(payload);
        break;
      case 'confirmProfile':
        result = handleConfirmProfile_(payload);
        break;
      case 'getUserDashboard':
        result = handleGetUserDashboard_(payload);
        break;
      case 'saveEntry':
        result = handleSaveEntry_(payload);
        break;
      case 'savePurchase':
        result = handleSavePurchase_(payload);
        break;
      case 'saveReceived':
        result = handleSaveReceived_(payload);
        break;
      case 'saveKidWishes':
        result = handleSaveKidWishes_(payload);
        break;
      case 'saveSizes':
        result = handleSaveSizes_(payload);
        break;
      case 'saveJammyChecklist':
        result = handleSaveJammyChecklist_(payload);
        break;
      case 'toggleKidWishClaim':
        result = handleToggleKidWishClaim_(payload);
        break;
      case 'claimOrVerifyAdmin':
        result = handleClaimOrVerifyAdmin_(payload);
        break;
      case 'getAdminData':
        result = handleGetAdminData_(payload);
        break;
      case 'saveAdminSettings':
        result = handleSaveAdminSettings_(payload);
        break;
      case 'upsertMember':
        result = handleUpsertMember_(payload);
        break;
      case 'deleteMember':
        result = handleDeleteMember_(payload);
        break;
      case 'saveExclusionGroup':
        result = handleSaveExclusionGroup_(payload);
        break;
      case 'deleteExclusionGroup':
        result = handleDeleteExclusionGroup_(payload);
        break;
      case 'runDraw':
        result = handleRunDraw_(payload);
        break;
      case 'resetDraw':
        result = handleResetDraw_(payload);
        break;
      case 'sendDrawNotifications':
        result = handleSendDrawNotifications_(payload);
        break;
      default:
        result = { ok: false, error: 'Unknown action: ' + action };
    }
    return result;
  } catch (err) {
    return { ok: false, error: friendlyError_(err) };
  } finally {
    if (gotLock) {
      try {
        lock.releaseLock();
      } catch (releaseErr) {
        // ignore
      }
    }
  }
}

function jsonResponse_(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload)).setMimeType(
    ContentService.MimeType.JSON
  );
}

function friendlyError_(err) {
  if (!err) return 'Unexpected server error.';
  return typeof err === 'string' ? err : err.message || String(err);
}

// ============================================================================
// Public State (NO emails, NO exclusions, NO wishes, NO assignments)
// ============================================================================

function handleGetPublicState_() {
  var season = ensureCurrentSeason_();
  var settings = getSettingsMap_();
  var activeYear = Number(settings.ActiveYear) || season.seasonYear;
  var drawDate = settings.DrawDate || '';
  var members = getAllMembers_()
    .filter(function (m) {
      return m.isActive && m.approvalStatus !== 'pending';
    })
    .map(function (m) {
      var age = computeAgeAtDraw_(m.birthMonthYear, drawDate, activeYear);
      return {
        memberId: m.memberId,
        fullName: m.fullName,
        isActive: m.isActive,
        birthMonthYear: m.birthMonthYear || '',
        age: age,
        isKid: age !== null && age <= 18,
        approvalStatus: m.approvalStatus || 'approved',
        parentMemberIds: m.parentMemberIds || [],
      };
    })
    .sort(function (a, b) {
      return a.fullName.localeCompare(b.fullName);
    });

  return {
    ok: true,
    settings: {
      familyName: settings.FamilyName || 'The Hat',
      activeYear: activeYear,
      masterPriceLimit: Number(settings.MasterPriceLimit) || 50,
      entryCutoffDate: settings.EntryCutoffDate || '',
      drawDate: settings.DrawDate || '',
      drawStatus: settings.DrawStatus === 'drawn' ? 'drawn' : 'pre_draw',
      googleClientId: settings.GoogleClientId || '',
      hasAdminPin: Boolean(settings.AdminPinHash),
      adminEmailConfigured: true,
      season: season,
    },
    roster: members,
  };
}

// ============================================================================
// Passwordless Email Auth (6-Digit Codes via MailApp)
// ============================================================================

function handleRequestCode_(body) {
  var email = normalizeEmail_(body.email);
  if (!isValidEmail_(email)) {
    return { ok: false, error: 'Please enter a valid email address.' };
  }
  var lockErr = checkSeasonLock_(email);
  if (lockErr) return lockErr;

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ensureTab_(ss, TABS.AUTH_CODES, AUTH_HEADERS);
  var rows = sheet.getDataRange().getValues();
  var now = Date.now();

  // Check resend cooldown for this email
  for (var i = rows.length - 1; i >= 1; i--) {
    var rowEmail = normalizeEmail_(rows[i][0]);
    var createdAt = Number(rows[i][6]) || 0;
    if (rowEmail === email && now - createdAt < CODE_COOLDOWN_MS) {
      var waitSec = Math.ceil((CODE_COOLDOWN_MS - (now - createdAt)) / 1000);
      return {
        ok: false,
        error: 'A code was just sent. Please wait ' + waitSec + ' seconds before requesting another.',
      };
    }
  }

  // Generate 6-digit code using UUID entropy + SHA-256 hash
  var code = generateSixDigitCode_();
  var salt = Utilities.getUuid().replace(/-/g, '').slice(0, 16);
  var codeHash = sha256Hex_(salt + ':' + email + ':' + code);
  var expiresAt = now + CODE_TTL_MS;

  sheet.appendRow([email, codeHash, salt, expiresAt, 0, '', now]);

  // Clean up very old auth codes (> 24 hours) lazily
  cleanupOldAuthCodes_(sheet, now);

  var settings = getSettingsMap_();
  var familyName = settings.FamilyName || 'The Hat';
  var subject = familyName + ' — Your 6-digit sign-in code: ' + code;
  var plainBody =
    'Merry Christmas!\n\n' +
    'Your one-time sign-in code for ' +
    familyName +
    ' is:\n\n' +
    '    ' +
    code +
    '\n\n' +
    'This code expires in 10 minutes. If you did not request it, you can ignore this email.';

  var htmlBody =
    '<div style="font-family: -apple-system, BlinkMacSystemFont, \'Segoe UI\', sans-serif; background:#EEF4F7; padding:28px; color:#1E293B; border:1px solid #D5E2E8; border-radius:16px; max-width:460px; margin:0 auto;">' +
    '<h2 style="font-family: Georgia, serif; color:#1B6B63; margin:0 0 8px 0; font-size:22px;">' + escapeHtml_(familyName) + '</h2>' +
    '<p style="margin:0 0 18px 0; font-size:15px; line-height:1.5; color:#475569;">Use this one-time 6-digit code to sign in. It expires in 10 minutes.</p>' +
    '<div style="background:#FFFFFF; border:2px dashed #1B6B63; border-radius:12px; padding:16px; text-align:center; font-family:monospace; font-size:32px; letter-spacing:8px; font-weight:bold; color:#C81D25;">' +
    code +
    '</div>' +
    '<p style="margin:18px 0 0 0; font-size:12px; color:#64748B;">If you did not request this code, you can safely ignore this message.</p>' +
    '</div>';

  MailApp.sendEmail({
    to: email,
    subject: subject,
    body: plainBody,
    htmlBody: htmlBody,
    name: familyName,
  });

  return { ok: true, message: 'A 6-digit verification code has been sent to ' + email + '.' };
}

function handleVerifyCode_(body) {
  var email = normalizeEmail_(body.email);
  var code = String(body.code || '').replace(/\D/g, '');
  if (!isValidEmail_(email)) {
    return { ok: false, error: 'Please enter a valid email address.' };
  }
  var lockErr = checkSeasonLock_(email);
  if (lockErr) return lockErr;
  if (!/^\d{6}$/.test(code)) {
    return { ok: false, error: 'Please enter the 6-digit code from your email.' };
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ensureTab_(ss, TABS.AUTH_CODES, AUTH_HEADERS);
  var rows = sheet.getDataRange().getValues();
  var now = Date.now();

  var targetRowIndex = -1;
  for (var i = rows.length - 1; i >= 1; i--) {
    if (normalizeEmail_(rows[i][0]) === email && !rows[i][5]) {
      targetRowIndex = i;
      break;
    }
  }

  if (targetRowIndex === -1) {
    return { ok: false, error: 'No active verification code found. Please request a new code.' };
  }

  var row = rows[targetRowIndex];
  var rowNum = targetRowIndex + 1;
  var storedHash = String(row[1]);
  var salt = String(row[2]);
  var expiresAt = Number(row[3]) || 0;
  var attempts = Number(row[4]) || 0;

  if (now > expiresAt) {
    sheet.getRange(rowNum, 6).setValue('EXPIRED');
    return { ok: false, error: 'That code has expired. Please request a new 6-digit code.' };
  }

  if (attempts >= MAX_CODE_ATTEMPTS) {
    sheet.getRange(rowNum, 6).setValue('LOCKED');
    return { ok: false, error: 'Too many incorrect attempts. Please request a new code.' };
  }

  var candidateHash = sha256Hex_(salt + ':' + email + ':' + code);
  if (!constantTimeEquals_(candidateHash, storedHash)) {
    sheet.getRange(rowNum, 5).setValue(attempts + 1);
    return { ok: false, error: 'That code did not match. Please double-check and try again.' };
  }

  // Mark code single-use
  sheet.getRange(rowNum, 6).setValue(new Date().toISOString());

  return createLoginSessionResponse_(email);
}

// ============================================================================
// Google Identity Services Verification
// ============================================================================

function handleSignInGoogle_(body) {
  var idToken = String(body.idToken || '').trim();
  if (!idToken) {
    return { ok: false, error: 'Missing Google sign-in token.' };
  }

  var settings = getSettingsMap_();
  var configuredClientId = String(settings.GoogleClientId || '').trim();

  var res = UrlFetchApp.fetch(
    'https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(idToken),
    { muteHttpExceptions: true }
  );
  if (res.getResponseCode() !== 200) {
    return { ok: false, error: 'Google sign-in token could not be verified.' };
  }

  var info = JSON.parse(res.getContentText());
  if (String(info.email_verified) !== 'true') {
    return { ok: false, error: 'Your Google email address must be verified to sign in.' };
  }
  if (configuredClientId && info.aud !== configuredClientId) {
    return { ok: false, error: 'Google Client ID mismatch. Please check the Settings tab.' };
  }

  var email = normalizeEmail_(info.email);
  if (!isValidEmail_(email)) {
    return { ok: false, error: 'Could not read a valid email from your Google account.' };
  }
  var lockErr = checkSeasonLock_(email);
  if (lockErr) return lockErr;

  var firstNameOnly = String(info.name || '').trim().split(/\s+/)[0] || '';
  return createLoginSessionResponse_(email, firstNameOnly);
}

function createLoginSessionResponse_(email, suggestedName) {
  var member = findMemberByEmail_(email);
  var sessionToken = issueSession_(email, member ? member.memberId : '');
  var adminEmail = normalizeEmail_(LOCKED_ADMIN_EMAIL);

  return {
    ok: true,
    sessionToken: sessionToken,
    email: email,
    suggestedName: suggestedName || '',
    needsProfileSetup: !member,
    member: member ? publicSelfMember_(member) : null,
    isAdminEmail: email === adminEmail,
  };
}

function handleLogout_(body) {
  var token = String(body.sessionToken || '');
  if (token) {
    CacheService.getScriptCache().remove('sess_' + sha256Hex_(token));
  }
  return { ok: true };
}

// ============================================================================
// Profile Confirmation & Smart Duplicate-Account Merging
// ============================================================================

function handleConfirmProfile_(body) {
  var session = requireSession_(body);
  var fullName = cleanText_(body.fullName, 80);
  var decision = String(body.mergeDecision || ''); // '', 'merge', 'create_new'
  var targetMemberId = String(body.targetMemberId || '').trim();
  var normBmy = body.birthMonthYear !== undefined ? normalizeBirthMonthYear_(body.birthMonthYear) : '';

  if (fullName.length < 2) {
    return { ok: false, error: 'Please enter your first name.' };
  }

  var members = getAllMembers_();
  var existingByEmail = findMemberByEmail_(session.email);
  if (existingByEmail) {
    var patchSelf = { fullName: fullName };
    if (body.birthMonthYear !== undefined) patchSelf.birthMonthYear = normBmy;
    updateMemberRecord_(existingByEmail.memberId, patchSelf);
    var updated = findMemberById_(existingByEmail.memberId);
    issueSession_(session.email, updated.memberId, body.sessionToken);
    return { ok: true, status: 'confirmed', member: publicSelfMember_(updated) };
  }

  // Find case-insensitive first name match with a different email (or pre-loaded blank email)
  var nameMatches = members.filter(function (m) {
    return (
      m.fullName.toLowerCase() === fullName.toLowerCase() &&
      normalizeEmail_(m.primaryEmail) !== session.email
    );
  });

  if (nameMatches.length > 0 && !decision) {
    var candidate = nameMatches[0];
    // If pre-loaded by Admin with NO email attached yet, claim it seamlessly!
    if (!candidate.primaryEmail) {
      var claimPatch = { primaryEmail: session.email };
      if (!candidate.birthMonthYear && normBmy) claimPatch.birthMonthYear = normBmy;
      updateMemberRecord_(candidate.memberId, claimPatch);
      var claimed = findMemberById_(candidate.memberId);
      issueSession_(session.email, claimed.memberId, body.sessionToken);
      return { ok: true, status: 'claimed', member: publicSelfMember_(claimed) };
    }
    return {
      ok: true,
      status: 'merge_candidate',
      candidate: {
        memberId: candidate.memberId,
        fullName: candidate.fullName,
        existingEmail: candidate.primaryEmail,
        maskedEmail: maskEmail_(candidate.primaryEmail),
      },
    };
  }

  if (decision === 'merge') {
    var toMerge =
      (targetMemberId && findMemberById_(targetMemberId)) ||
      (nameMatches.length > 0 ? nameMatches[0] : null);
    if (!toMerge) {
      return { ok: false, error: 'Could not find the matching profile to merge.' };
    }
    var prevList = toMerge.previousEmails ? toMerge.previousEmails.split(',').map(function (s) { return s.trim(); }).filter(Boolean) : [];
    if (toMerge.primaryEmail && prevList.indexOf(toMerge.primaryEmail) === -1) {
      prevList.push(toMerge.primaryEmail);
    }
    var mergePatch = {
      primaryEmail: session.email,
      previousEmails: prevList.join(', '),
      isActive: true,
    };
    if (!toMerge.birthMonthYear && normBmy) mergePatch.birthMonthYear = normBmy;
    updateMemberRecord_(toMerge.memberId, mergePatch);
    var merged = findMemberById_(toMerge.memberId);
    issueSession_(session.email, merged.memberId, body.sessionToken);
    return { ok: true, status: 'merged', member: publicSelfMember_(merged) };
  }

  // Otherwise create a brand new distinct profile pending Admin approval
  var newMember = createMemberRecord_(fullName, session.email, true, normBmy, 'pending', []);
  issueSession_(session.email, newMember.memberId, body.sessionToken);
  return { ok: true, status: 'created', member: publicSelfMember_(newMember) };
}

// ============================================================================
// Authenticated User Dashboard (Phase 1, Phase 2, Past Christmases)
// ============================================================================

function handleGetUserDashboard_(body) {
  var session = requireSession_(body);
  var lockErr = checkSeasonLock_(session.email);
  if (lockErr) return lockErr;
  var member = getSessionMember_(session);
  if (!member) {
    return { ok: false, error: 'Profile setup incomplete. Please confirm your name first.' };
  }

  var season = ensureCurrentSeason_();
  var settings = getSettingsMap_();
  var activeYear = Number(settings.ActiveYear) || season.seasonYear;
  var drawStatus = settings.DrawStatus === 'drawn' ? 'drawn' : 'pre_draw';
  var allMembers = getAllMembers_();
  var membersById = {};
  allMembers.forEach(function (m) {
    membersById[m.memberId] = m;
  });

  var allEntries = getAllEntries_();
  var myEntry = findEntry_(allEntries, activeYear, member.memberId);

  var currentAssignment = null;
  if (drawStatus === 'drawn' && myEntry && myEntry.assignedRecipientId) {
    var rec = membersById[myEntry.assignedRecipientId];
    var recEntry = findEntry_(allEntries, activeYear, myEntry.assignedRecipientId);
    if (rec) {
      currentAssignment = {
        recipientId: rec.memberId,
        recipientName: rec.fullName,
        recipientTopSize: rec.topSize || '',
        recipientBottomSize: rec.bottomSize || '',
        recipientShoeSize: rec.shoeSize || '',
        wishes: recEntry ? [recEntry.wish1, recEntry.wish2, recEntry.wish3] : ['', '', ''],
        purchasedWishIndexes: myEntry.purchasedWishIndexes,
        purchasedCustomNote: myEntry.purchasedCustomNote,
        purchasedAt: myEntry.purchasedAt,
      };
    }
  }

  // Build Multi-Year History ("Past Christmases")
  var myEntriesAllYears = allEntries
    .filter(function (e) {
      return e.memberId === member.memberId;
    })
    .sort(function (a, b) {
      return b.year - a.year;
    });

  var history = myEntriesAllYears.map(function (e) {
    var recipient = e.assignedRecipientId ? membersById[e.assignedRecipientId] : null;
    var recEntry = e.assignedRecipientId ? findEntry_(allEntries, e.year, e.assignedRecipientId) : null;
    return {
      year: e.year,
      myWishes: [e.wish1, e.wish2, e.wish3],
      actualGiftReceived: e.actualGiftReceived || '',
      shoppedFor:
        recipient && (e.year < activeYear || drawStatus === 'drawn')
          ? {
              recipientName: recipient.fullName,
              recipientWishes: recEntry ? [recEntry.wish1, recEntry.wish2, recEntry.wish3] : ['', '', ''],
              purchasedWishIndexes: e.purchasedWishIndexes,
              purchasedCustomNote: e.purchasedCustomNote,
            }
          : null,
    };
  });

  var drawDate = settings.DrawDate || '';
  var selfAge = computeAgeAtDraw_(member.birthMonthYear, drawDate, activeYear);
  var selfIsKid = selfAge !== null && selfAge <= 18;

  var kidsBoard = allMembers
    .filter(function (m) {
      return m.isActive && m.approvalStatus !== 'pending' && isKidMember_(m, drawDate, activeYear);
    })
    .map(function (m) {
      var e = findEntry_(allEntries, activeYear, m.memberId);
      var parentIds = m.parentMemberIds || [];
      var parentNames = parentIds
        .map(function (pid) { return membersById[pid] ? membersById[pid].fullName : ''; })
        .filter(Boolean);
      var item = {
        memberId: m.memberId,
        fullName: m.fullName,
        birthMonthYear: m.birthMonthYear || '',
        age: computeAgeAtDraw_(m.birthMonthYear, drawDate, activeYear) || 0,
        wishes: e ? combineEntryWishes_(e) : ['', '', ''],
        updatedAt: e ? e.updatedAt : '',
        parentMemberIds: parentIds,
        parentNames: parentNames,
        isLinkedParent: parentIds.indexOf(member.memberId) !== -1,
        topSize: m.topSize || '',
        bottomSize: m.bottomSize || '',
        shoeSize: m.shoeSize || '',
      };
      // Strictly omit gift claim info from kids' logins so surprises stay secret
      if (!selfIsKid) {
        item.claims = e && e.wishClaims ? e.wishClaims : {};
      }
      return item;
    })
    .sort(function (a, b) {
      return b.age - a.age;
    });

  var adminEmail = normalizeEmail_(LOCKED_ADMIN_EMAIL);
  var pub = handleGetPublicState_();
  var authedRoster = pub.roster.map(function (r) {
    var full = membersById[r.memberId];
    return {
      memberId: r.memberId,
      fullName: r.fullName,
      isActive: r.isActive,
      birthMonthYear: r.birthMonthYear || '',
      age: r.age,
      isKid: r.isKid,
      approvalStatus: r.approvalStatus,
      parentMemberIds: r.parentMemberIds || [],
      topSize: full ? (full.topSize || '') : '',
      bottomSize: full ? (full.bottomSize || '') : '',
      shoeSize: full ? (full.shoeSize || '') : '',
    };
  });
  var jammyMap = parseJsonSafe_(settings.JammyChecklistJson, {});
  var jammyCheckedIds = Array.isArray(jammyMap[String(activeYear)]) ? jammyMap[String(activeYear)] : [];
  var jammyOrderIds = Array.isArray(jammyMap._order) ? jammyMap._order : [];

  return {
    ok: true,
    settings: pub.settings,
    roster: authedRoster,
    kidsBoard: kidsBoard,
    member: {
      memberId: member.memberId,
      fullName: member.fullName,
      primaryEmail: member.primaryEmail,
      isActive: member.isActive,
      birthMonthYear: member.birthMonthYear || '',
      age: selfAge,
      isKid: selfIsKid,
      approvalStatus: member.approvalStatus || 'approved',
      parentMemberIds: member.parentMemberIds || [],
      topSize: member.topSize || '',
      bottomSize: member.bottomSize || '',
      shoeSize: member.shoeSize || '',
    },
    isAdminEmail: session.email === adminEmail,
    currentEntry: myEntry
      ? {
          year: myEntry.year,
          wishes: combineEntryWishes_(myEntry),
          excludedMemberIds: myEntry.excludedMemberIds,
          submittedAt: myEntry.submittedAt,
          updatedAt: myEntry.updatedAt,
          actualGiftReceived: myEntry.actualGiftReceived || '',
        }
      : null,
    currentAssignment: currentAssignment,
    history: history,
    jammyCheckedIds: jammyCheckedIds,
    jammyOrderIds: jammyOrderIds,
  };
}

function handleSaveJammyChecklist_(body) {
  var session = requireSession_(body);
  var lockErr = checkSeasonLock_(session.email);
  if (lockErr) return lockErr;
  var settings = getSettingsMap_();
  var activeYear = Number(settings.ActiveYear) || new Date().getFullYear();
  var yearKey = String(activeYear);
  var rawIds = Array.isArray(body.checkedIds) ? body.checkedIds : [];
  var validIds = {};
  getAllMembers_().forEach(function (m) {
    validIds[m.memberId] = true;
  });
  var seen = {};
  var cleaned = [];
  rawIds.forEach(function (id) {
    var s = String(id || '').trim();
    if (s && validIds[s] && !seen[s]) {
      seen[s] = true;
      cleaned.push(s);
    }
  });
  var map = parseJsonSafe_(settings.JammyChecklistJson, {});
  if (!map || typeof map !== 'object' || Array.isArray(map)) map = {};
  map[yearKey] = cleaned;
  if (Array.isArray(body.orderIds)) {
    var orderSeen = {};
    var cleanedOrder = [];
    body.orderIds.forEach(function (id) {
      var s = String(id || '').trim();
      if (s && validIds[s] && !orderSeen[s]) {
        orderSeen[s] = true;
        cleanedOrder.push(s);
      }
    });
    map._order = cleanedOrder;
  }
  setSetting_('JammyChecklistJson', JSON.stringify(map));
  return handleGetUserDashboard_(body);
}

function handleSaveKidWishes_(body) {
  var session = requireSession_(body);
  var lockErr = checkSeasonLock_(session.email);
  if (lockErr) return lockErr;
  var caller = getSessionMember_(session);
  if (!caller) return { ok: false, error: 'Profile setup incomplete.' };

  var settings = getSettingsMap_();
  var activeYear = Number(settings.ActiveYear) || new Date().getFullYear();
  var drawDate = settings.DrawDate || '';
  var kidMemberId = String(body.kidMemberId || '').trim();
  var target = findMemberById_(kidMemberId);
  if (!target || !isKidMember_(target, drawDate, activeYear)) {
    return { ok: false, error: 'That family member is not on the 18 & under Kids’ Board.' };
  }

  var adminEmail = normalizeEmail_(LOCKED_ADMIN_EMAIL);
  var isAdultCaller = !isKidMember_(caller, drawDate, activeYear);
  var isAdminCaller = session.email === adminEmail;
  var parentIds = target.parentMemberIds || [];
  var isLinkedParent = parentIds.indexOf(caller.memberId) !== -1;
  if (
    caller.memberId !== target.memberId &&
    !isLinkedParent &&
    !isAdminCaller &&
    !(parentIds.length === 0 && isAdultCaller)
  ) {
    return { ok: false, error: 'Only assigned wishlist managers, the child, or Admin can edit this wishlist.' };
  }

  var rawWishes = Array.isArray(body.wishes) ? body.wishes : [];
  var cleanedWishes = rawWishes
    .map(function (w) { return cleanText_(w || '', 200); })
    .slice(0, 50);

  if (body.topSize !== undefined || body.bottomSize !== undefined || body.shoeSize !== undefined) {
    var sizePatch = {};
    if (body.topSize !== undefined) sizePatch.topSize = cleanText_(body.topSize || '', 40);
    if (body.bottomSize !== undefined) sizePatch.bottomSize = cleanText_(body.bottomSize || '', 40);
    if (body.shoeSize !== undefined) sizePatch.shoeSize = cleanText_(body.shoeSize || '', 40);
    updateMemberRecord_(target.memberId, sizePatch);
  }

  upsertEntryRecord_(activeYear, target.memberId, {
    wish1: cleanedWishes[0] || '',
    wish2: cleanedWishes[1] || '',
    wish3: cleanedWishes[2] || '',
    extraWishes: cleanedWishes.slice(3),
  });

  return handleGetUserDashboard_(body);
}

function handleSaveSizes_(body) {
  var session = requireSession_(body);
  var lockErr = checkSeasonLock_(session.email);
  if (lockErr) return lockErr;
  var caller = getSessionMember_(session);
  if (!caller) return { ok: false, error: 'Profile setup incomplete.' };

  var settings = getSettingsMap_();
  var activeYear = Number(settings.ActiveYear) || new Date().getFullYear();
  var drawDate = settings.DrawDate || '';
  var targetId = String(body.targetMemberId || caller.memberId).trim();
  var target = findMemberById_(targetId);
  if (!target) return { ok: false, error: 'Profile not found.' };

  var adminEmail = normalizeEmail_(LOCKED_ADMIN_EMAIL);
  var isAdminCaller = session.email === adminEmail;
  var targetIsKid = isKidMember_(target, drawDate, activeYear);
  var isAdultCaller = !isKidMember_(caller, drawDate, activeYear);
  var isLinkedParent = (target.parentMemberIds || []).indexOf(caller.memberId) !== -1;

  if (
    caller.memberId !== target.memberId &&
    !isAdminCaller &&
    !(targetIsKid && (isLinkedParent || isAdultCaller))
  ) {
    return { ok: false, error: 'You can only update your own sizes or a child profile you manage.' };
  }

  updateMemberRecord_(target.memberId, {
    topSize: cleanText_(body.topSize || '', 40),
    bottomSize: cleanText_(body.bottomSize || '', 40),
    shoeSize: cleanText_(body.shoeSize || '', 40),
  });

  return handleGetUserDashboard_(body);
}

function handleToggleKidWishClaim_(body) {
  var session = requireSession_(body);
  var lockErr = checkSeasonLock_(session.email);
  if (lockErr) return lockErr;
  var caller = getSessionMember_(session);
  if (!caller) return { ok: false, error: 'Profile setup incomplete.' };

  var settings = getSettingsMap_();
  var activeYear = Number(settings.ActiveYear) || new Date().getFullYear();
  var drawDate = settings.DrawDate || '';

  if (isKidMember_(caller, drawDate, activeYear)) {
    return { ok: false, error: 'Gift claims are only available to adults.' };
  }

  var kidMemberId = String(body.kidMemberId || '').trim();
  var wishIndex = Number(body.wishIndex);
  var target = findMemberById_(kidMemberId);
  if (!target || !isKidMember_(target, drawDate, activeYear)) {
    return { ok: false, error: 'That family member is not on the Kids’ Board.' };
  }

  var allEntries = getAllEntries_();
  var entry = findEntry_(allEntries, activeYear, kidMemberId);
  if (!entry) return { ok: false, error: 'That child has not added wishes yet.' };

  var wishes = combineEntryWishes_(entry);
  if (isNaN(wishIndex) || wishIndex < 0 || wishIndex >= wishes.length || !String(wishes[wishIndex] || '').trim()) {
    return { ok: false, error: 'Invalid wish item.' };
  }

  var claims = entry.wishClaims ? JSON.parse(JSON.stringify(entry.wishClaims)) : {};
  var key = String(wishIndex);
  var existing = claims[key];
  var adminEmail = normalizeEmail_(LOCKED_ADMIN_EMAIL);
  var isAdminCaller = session.email === adminEmail;

  if (existing) {
    if (existing.byMemberId === caller.memberId || isAdminCaller) {
      delete claims[key];
    } else {
      return { ok: false, error: existing.byName + ' is already buying this gift.' };
    }
  } else {
    claims[key] = {
      byMemberId: caller.memberId,
      byName: caller.fullName,
      claimedAt: new Date().toISOString(),
    };
  }

  upsertEntryRecord_(activeYear, kidMemberId, {
    wishClaims: claims,
  });

  return handleGetUserDashboard_(body);
}

function handleSaveEntry_(body) {
  var session = requireSession_(body);
  var lockErr = checkSeasonLock_(session.email);
  if (lockErr) return lockErr;
  var member = getSessionMember_(session);
  if (!member) return { ok: false, error: 'Profile setup incomplete.' };

  var settings = getSettingsMap_();
  var activeYear = Number(settings.ActiveYear) || new Date().getFullYear();
  var drawDate = settings.DrawDate || '';
  var callerIsKid = isKidMember_(member, drawDate, activeYear);
  var cutoff = String(settings.EntryCutoffDate || '').trim();
  if (!callerIsKid && cutoff && isPastDate_(cutoff) && settings.DrawStatus === 'drawn') {
    return { ok: false, error: 'Entries are locked because the draw has already been completed.' };
  }
  if (!callerIsKid && cutoff && isPastDate_(cutoff)) {
    return { ok: false, error: 'The entry cutoff date (' + cutoff + ') has passed.' };
  }

  var rawWishes = Array.isArray(body.wishes) ? body.wishes : [];
  var cleanedWishes = rawWishes
    .map(function (w) { return cleanText_(w || '', 200); })
    .slice(0, callerIsKid ? 50 : 3);

  var hasAnyWish = cleanedWishes.some(function (w) { return Boolean(w); });
  if (!hasAnyWish) {
    return { ok: false, error: 'Please add at least one Christmas wish before submitting.' };
  }

  var excluded = [];
  if (!callerIsKid) {
    var excludedRaw = Array.isArray(body.excludedMemberIds) ? body.excludedMemberIds : [];
    var validMemberIds = {};
    var myNameNorm = String(member.fullName || '').trim().toLowerCase();
    getAllMembers_().forEach(function (m) {
      if (
        m.memberId !== member.memberId &&
        String(m.fullName || '').trim().toLowerCase() !== myNameNorm
      ) {
        validMemberIds[m.memberId] = true;
      }
    });
    excluded = excludedRaw
      .map(function (id) { return String(id); })
      .filter(function (id, idx, arr) {
        return validMemberIds[id] && arr.indexOf(id) === idx;
      })
      .slice(0, 100);
  }

  upsertEntryRecord_(activeYear, member.memberId, {
    wish1: cleanedWishes[0] || '',
    wish2: cleanedWishes[1] || '',
    wish3: cleanedWishes[2] || '',
    extraWishes: callerIsKid ? cleanedWishes.slice(3) : [],
    excludedMemberIds: excluded,
  });

  return handleGetUserDashboard_(body);
}

function handleSavePurchase_(body) {
  var session = requireSession_(body);
  var lockErr = checkSeasonLock_(session.email);
  if (lockErr) return lockErr;
  var member = getSessionMember_(session);
  if (!member) return { ok: false, error: 'Profile setup incomplete.' };

  var settings = getSettingsMap_();
  var activeYear = Number(settings.ActiveYear) || new Date().getFullYear();
  var indexes = Array.isArray(body.purchasedWishIndexes)
    ? body.purchasedWishIndexes
        .map(Number)
        .filter(function (n) { return n === 0 || n === 1 || n === 2; })
    : [];
  var customNote = cleanText_(body.purchasedCustomNote || '', 240);

  upsertEntryRecord_(activeYear, member.memberId, {
    purchasedWishIndexes: indexes,
    purchasedCustomNote: customNote,
    purchasedAt: new Date().toISOString(),
  });

  return handleGetUserDashboard_(body);
}

function handleSaveReceived_(body) {
  var session = requireSession_(body);
  var lockErr = checkSeasonLock_(session.email);
  if (lockErr) return lockErr;
  var member = getSessionMember_(session);
  if (!member) return { ok: false, error: 'Profile setup incomplete.' };

  var year = Number(body.year);
  if (!year || year < 2000 || year > 2100) {
    return { ok: false, error: 'Invalid year.' };
  }
  var note = cleanText_(body.actualGiftReceived || '', 240);

  upsertEntryRecord_(year, member.memberId, {
    actualGiftReceived: note,
  });

  return handleGetUserDashboard_(body);
}

// ============================================================================
// Admin Controls (Protected by Admin Email + Salted SHA-256 Admin PIN)
// ============================================================================

function handleClaimOrVerifyAdmin_(body) {
  var session = requireSession_(body);
  var pin = String(body.pin || '').trim();
  if (pin.length < 4 || pin.length > 32) {
    return { ok: false, error: 'Admin PIN must be 4 to 32 characters.' };
  }

  var settings = getSettingsMap_();
  var adminEmail = normalizeEmail_(LOCKED_ADMIN_EMAIL);
  var adminPinHash = String(settings.AdminPinHash || '');

  // Strictly enforce locked Admin email
  if (session.email !== adminEmail) {
    return { ok: false, error: 'Only ' + adminEmail + ' is authorized for Admin controls.' };
  }

  // First-run setup: set Admin PIN while keeping AdminEmail locked
  if (!adminPinHash) {
    var salt = Utilities.getUuid().replace(/-/g, '').slice(0, 16);
    var hash = sha256Hex_(salt + ':' + pin);
    setSetting_('AdminPinHash', salt + ':' + hash);
    setSetting_('AdminEmail', adminEmail);
    return { ok: true, adminToken: issueAdminToken_(session.email), claimed: true };
  }

  var parts = adminPinHash.split(':');
  if (parts.length !== 2) {
    return { ok: false, error: 'Admin PIN configuration is invalid. Clear AdminPinHash in Settings tab to reset.' };
  }
  var candidate = sha256Hex_(parts[0] + ':' + pin);
  if (!constantTimeEquals_(candidate, parts[1])) {
    return { ok: false, error: 'Incorrect Admin PIN.' };
  }

  return { ok: true, adminToken: issueAdminToken_(session.email) };
}

function handleGetAdminData_(body) {
  requireAdmin_(body);
  var season = ensureCurrentSeason_();
  var settings = getSettingsMap_();
  var activeYear = Number(settings.ActiveYear) || season.seasonYear;
  var members = getAllMembers_();
  var entries = getAllEntries_();
  var rules = parseJsonSafe_(settings.ExclusionGroupsJson, []);

  var entryByMember = {};
  entries.forEach(function (e) {
    if (e.year === activeYear) entryByMember[e.memberId] = e;
  });

  var drawDate = settings.DrawDate || '';
  var memberRows = members.map(function (m) {
    var e = entryByMember[m.memberId];
    var age = computeAgeAtDraw_(m.birthMonthYear, drawDate, activeYear);
    return {
      memberId: m.memberId,
      fullName: m.fullName,
      primaryEmail: m.primaryEmail,
      previousEmails: m.previousEmails,
      isActive: m.isActive,
      birthMonthYear: m.birthMonthYear || '',
      age: age,
      isKid: age !== null && age <= 18,
      approvalStatus: m.approvalStatus || 'approved',
      parentMemberIds: m.parentMemberIds || [],
      topSize: m.topSize || '',
      bottomSize: m.bottomSize || '',
      shoeSize: m.shoeSize || '',
      hasSubmittedEntry: Boolean(e && combineEntryWishes_(e).some(function (w) { return Boolean(String(w || '').trim()); })),
      exclusionCount: e ? e.excludedMemberIds.length : 0,
      assignedRecipientId: e ? e.assignedRecipientId : '',
    };
  });

  var membersById = {};
  members.forEach(function (m) { membersById[m.memberId] = m.fullName; });

  var assignments = entries
    .filter(function (e) { return e.year === activeYear && e.assignedRecipientId; })
    .map(function (e) {
      return {
        giverId: e.memberId,
        giverName: membersById[e.memberId] || e.memberId,
        recipientId: e.assignedRecipientId,
        recipientName: membersById[e.assignedRecipientId] || e.assignedRecipientId,
      };
    });

  return {
    ok: true,
    settings: {
      familyName: settings.FamilyName || 'The Hat',
      activeYear: activeYear,
      masterPriceLimit: Number(settings.MasterPriceLimit) || 50,
      entryCutoffDate: settings.EntryCutoffDate || '',
      drawDate: settings.DrawDate || '',
      drawStatus: settings.DrawStatus === 'drawn' ? 'drawn' : 'pre_draw',
      adminEmail: LOCKED_ADMIN_EMAIL,
      googleClientId: settings.GoogleClientId || '',
    },
    members: memberRows,
    exclusionGroups: rules,
    assignments: assignments,
  };
}

function handleSaveAdminSettings_(body) {
  requireAdmin_(body);
  if (body.familyName !== undefined) setSetting_('FamilyName', cleanText_(body.familyName, 60));
  if (body.activeYear !== undefined) {
    var y = Number(body.activeYear);
    if (y >= 2020 && y <= 2100) setSetting_('ActiveYear', String(y));
  }
  if (body.masterPriceLimit !== undefined) {
    var p = Number(body.masterPriceLimit);
    if (p > 0 && p <= 10000) setSetting_('MasterPriceLimit', String(Math.round(p)));
  }
  if (body.entryCutoffDate !== undefined) setSetting_('EntryCutoffDate', cleanText_(body.entryCutoffDate, 20));
  if (body.drawDate !== undefined) setSetting_('DrawDate', cleanText_(body.drawDate, 20));
  if (body.drawStatus === 'pre_draw' || body.drawStatus === 'drawn') {
    setSetting_('DrawStatus', body.drawStatus);
  }
  if (body.googleClientId !== undefined) setSetting_('GoogleClientId', cleanText_(body.googleClientId, 160));
  // Keep AdminEmail strictly locked to brittanyjreath@gmail.com
  setSetting_('AdminEmail', LOCKED_ADMIN_EMAIL);
  return handleGetAdminData_(body);
}

function handleUpsertMember_(body) {
  requireAdmin_(body);
  var memberId = String(body.memberId || '').trim();
  var fullName = cleanText_(body.fullName, 80);
  var primaryEmail = normalizeEmail_(body.primaryEmail || '');
  var isActive = body.isActive !== false;
  var approvalStatus = body.approvalStatus === 'pending' ? 'pending' : (body.approvalStatus === 'approved' ? 'approved' : undefined);
  var parentMemberIds = Array.isArray(body.parentMemberIds)
    ? body.parentMemberIds.map(String).filter(Boolean)
    : undefined;
  var rawBmy = body.birthMonthYear !== undefined ? String(body.birthMonthYear || '').trim() : undefined;
  var normBmy = undefined;

  if (rawBmy !== undefined) {
    if (rawBmy === '') {
      normBmy = '';
    } else {
      normBmy = normalizeBirthMonthYear_(rawBmy);
      if (!normBmy) return { ok: false, error: 'Birth Month/Year must be in MM/YYYY format (e.g., 09/2012).' };
    }
  }

  if (fullName.length < 2) return { ok: false, error: 'Name must be at least 2 characters.' };
  if (primaryEmail && !isValidEmail_(primaryEmail)) return { ok: false, error: 'Invalid email format.' };

  var topSize = body.topSize !== undefined ? cleanText_(body.topSize || '', 40) : undefined;
  var bottomSize = body.bottomSize !== undefined ? cleanText_(body.bottomSize || '', 40) : undefined;
  var shoeSize = body.shoeSize !== undefined ? cleanText_(body.shoeSize || '', 40) : undefined;

  if (memberId) {
    var patch = {
      fullName: fullName,
      primaryEmail: primaryEmail,
      isActive: isActive,
    };
    if (normBmy !== undefined) patch.birthMonthYear = normBmy;
    if (approvalStatus !== undefined) patch.approvalStatus = approvalStatus;
    if (parentMemberIds !== undefined) patch.parentMemberIds = parentMemberIds;
    if (topSize !== undefined) patch.topSize = topSize;
    if (bottomSize !== undefined) patch.bottomSize = bottomSize;
    if (shoeSize !== undefined) patch.shoeSize = shoeSize;
    updateMemberRecord_(memberId, patch);
  } else {
    createMemberRecord_(
      fullName,
      primaryEmail,
      isActive,
      normBmy || '',
      approvalStatus || 'approved',
      parentMemberIds || [],
      topSize || '',
      bottomSize || '',
      shoeSize || ''
    );
  }
  return handleGetAdminData_(body);
}

function handleDeleteMember_(body) {
  requireAdmin_(body);
  var memberId = String(body.memberId || '').trim();
  if (!memberId) return { ok: false, error: 'Missing memberId.' };

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ensureTab_(ss, TABS.MEMBERS, MEMBER_HEADERS);
  var rows = sheet.getDataRange().getValues();
  for (var i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][0]) === memberId) {
      sheet.deleteRow(i + 1);
      break;
    }
  }
  return handleGetAdminData_(body);
}

function handleSaveExclusionGroup_(body) {
  requireAdmin_(body);
  var settings = getSettingsMap_();
  var rules = parseJsonSafe_(settings.ExclusionGroupsJson, []);
  var rule = body.rule || {};
  var id = String(rule.id || ('rule_' + Utilities.getUuid().slice(0, 8)));
  var label = cleanText_(rule.label || 'Mutual Exclusion', 80);
  var groupA = Array.isArray(rule.groupA) ? rule.groupA.map(String) : [];
  var groupB = Array.isArray(rule.groupB) ? rule.groupB.map(String) : [];

  if (groupA.length === 0 || groupB.length === 0) {
    return { ok: false, error: 'Both Group A and Group B must have at least one family member.' };
  }

  var next = { id: id, label: label, groupA: groupA, groupB: groupB };
  var idx = rules.findIndex(function (r) { return r.id === id; });
  if (idx >= 0) rules[idx] = next;
  else rules.push(next);

  setSetting_('ExclusionGroupsJson', JSON.stringify(rules));
  return handleGetAdminData_(body);
}

function handleDeleteExclusionGroup_(body) {
  requireAdmin_(body);
  var ruleId = String(body.ruleId || '');
  var settings = getSettingsMap_();
  var rules = parseJsonSafe_(settings.ExclusionGroupsJson, []).filter(function (r) {
    return r.id !== ruleId;
  });
  setSetting_('ExclusionGroupsJson', JSON.stringify(rules));
  return handleGetAdminData_(body);
}

function handleResetDraw_(body) {
  requireAdmin_(body);
  var settings = getSettingsMap_();
  var activeYear = Number(settings.ActiveYear) || new Date().getFullYear();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ensureTab_(ss, TABS.ENTRIES, ENTRY_HEADERS);
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (Number(rows[i][1]) === activeYear) {
      sheet.getRange(i + 1, 10).setValue('');
    }
  }
  setSetting_('DrawStatus', 'pre_draw');
  return handleGetAdminData_(body);
}

// ============================================================================
// Backtracking Constraint-Satisfaction Draw Engine
// ============================================================================

function handleRunDraw_(body) {
  requireAdmin_(body);
  var avoidRepeats = body.avoidRepeats !== false;
  var settings = getSettingsMap_();
  var activeYear = Number(settings.ActiveYear) || new Date().getFullYear();
  var drawDate = settings.DrawDate || '';
  // Only active, approved Adults (19+ as of Draw Date) participate in the Secret Santa draw
  var members = getAllMembers_().filter(function (m) {
    return m.isActive && m.approvalStatus !== 'pending' && !isKidMember_(m, drawDate, activeYear);
  });

  if (members.length < 2) {
    return { ok: false, error: 'You need at least 2 active adult (19+) participants to run the Secret Santa draw.' };
  }

  var entries = getAllEntries_();
  var rules = parseJsonSafe_(settings.ExclusionGroupsJson, []);

  // Build forbidden adjacency map from hard rules + personal exclusions
  var ids = members.map(function (m) { return m.memberId; });
  var nameById = {};
  members.forEach(function (m) { nameById[m.memberId] = m.fullName; });

  var forbidden = {};
  ids.forEach(function (id) {
    forbidden[id] = {};
    forbidden[id][id] = true; // 1. No self-matching
  });
  // Also block matching identical first names in case an accidental duplicate row exists
  members.forEach(function (a) {
    members.forEach(function (b) {
      if (a.memberId !== b.memberId && a.fullName.trim().toLowerCase() === b.fullName.trim().toLowerCase()) {
        forbidden[a.memberId][b.memberId] = true;
      }
    });
  });

  // 2. Admin mutual exclusion rules (bidirectional Group A <-> Group B)
  // Editable or deletable anytime from Admin -> Exclusion Rules.
  rules.forEach(function (rule) {
    var gA = Array.isArray(rule.groupA) ? rule.groupA : [];
    var gB = Array.isArray(rule.groupB) ? rule.groupB : [];
    gA.forEach(function (a) {
      gB.forEach(function (b) {
        if (forbidden[a]) forbidden[a][b] = true;
        if (forbidden[b]) forbidden[b][a] = true;
      });
    });
  });

  // 3. Individual user "Prefer not to buy for" selections
  entries.forEach(function (e) {
    if (e.year === activeYear && forbidden[e.memberId]) {
      e.excludedMemberIds.forEach(function (exId) {
        forbidden[e.memberId][exId] = true;
      });
    }
  });

  // 4. Previous-year assignments (soft constraint with strict-first pass)
  var prevMap = {};
  entries.forEach(function (e) {
    if (e.year === activeYear - 1 && e.assignedRecipientId) {
      prevMap[e.memberId] = e.assignedRecipientId;
    }
  });

  // Try strict pass (no previous-year repeats)
  var assignment = null;
  var repeatsUsed = 0;

  if (avoidRepeats && Object.keys(prevMap).length > 0) {
    assignment = solveSecretSanta_(ids, forbidden, prevMap, true);
  }
  if (!assignment) {
    assignment = solveSecretSanta_(ids, forbidden, prevMap, false);
    if (assignment) {
      Object.keys(assignment).forEach(function (giver) {
        if (prevMap[giver] && prevMap[giver] === assignment[giver]) {
          repeatsUsed++;
        }
      });
    }
  }

  if (!assignment) {
    // Diagnose bottleneck for Admin
    var blocked = ids
      .map(function (id) {
        var allowed = ids.filter(function (cand) { return !forbidden[id][cand]; });
        return { name: nameById[id], count: allowed.length };
      })
      .sort(function (a, b) { return a.count - b.count; });
    var culprit = blocked[0];
    return {
      ok: false,
      error:
        'No valid Secret Santa match is possible with the current exclusions. ' +
        culprit.name +
        ' only has ' +
        culprit.count +
        ' allowed recipient(s). Try loosening a personal or group exclusion rule.',
    };
  }

  // Persist assignments into YearlyEntries for activeYear
  Object.keys(assignment).forEach(function (giverId) {
    upsertEntryRecord_(activeYear, giverId, {
      assignedRecipientId: assignment[giverId],
    });
  });

  setSetting_('DrawStatus', 'drawn');

  var adminData = handleGetAdminData_(body);
  adminData.drawMessage =
    repeatsUsed > 0
      ? 'Draw complete! Note: ' + repeatsUsed + ' repeat match(es) from last year were unavoidable due to exclusions.'
      : 'Draw complete! Every family member received a unique match honoring all rules and avoiding last year repeats.';
  adminData.repeatsUsed = repeatsUsed;
  return adminData;
}

function solveSecretSanta_(ids, forbidden, prevMap, forbidPrevYear) {
  var domains = {};
  ids.forEach(function (giver) {
    var allowed = ids.filter(function (rec) {
      if (forbidden[giver][rec]) return false;
      if (forbidPrevYear && prevMap[giver] === rec) return false;
      return true;
    });
    domains[giver] = shuffle_(allowed);
  });

  // Sort givers by MRV (fewest legal choices first)
  var order = ids.slice().sort(function (a, b) {
    return domains[a].length - domains[b].length;
  });

  var used = {};
  var result = {};
  var steps = 0;
  var MAX_STEPS = 250000;

  function backtrack(idx) {
    if (steps++ > MAX_STEPS) return false;
    if (idx === order.length) return true;

    var giver = order[idx];
    var candidates = domains[giver];
    // Prefer non-repeats first when soft-allowing repeats
    if (!forbidPrevYear && prevMap[giver]) {
      candidates = candidates.slice().sort(function (a, b) {
        var ar = a === prevMap[giver] ? 1 : 0;
        var br = b === prevMap[giver] ? 1 : 0;
        return ar - br;
      });
    }

    for (var i = 0; i < candidates.length; i++) {
      var rec = candidates[i];
      if (!used[rec]) {
        used[rec] = true;
        result[giver] = rec;
        if (backtrack(idx + 1)) return true;
        delete used[rec];
        delete result[giver];
      }
    }
    return false;
  }

  return backtrack(0) ? result : null;
}

function handleSendDrawNotifications_(body) {
  requireAdmin_(body);
  var settings = getSettingsMap_();
  var familyName = settings.FamilyName || 'The Hat';
  var priceLimit = settings.MasterPriceLimit || '50';
  var appUrl = cleanText_(body.appUrl || '', 240);
  if (!appUrl) {
    try {
      appUrl = ScriptApp.getService().getUrl() || '';
    } catch (urlErr) {
      appUrl = '';
    }
  }
  var activeYear = Number(settings.ActiveYear) || new Date().getFullYear();

  var members = getAllMembers_().filter(function (m) {
    return m.isActive && isValidEmail_(m.primaryEmail);
  });
  var sent = 0;
  members.forEach(function (m) {
    var html =
      '<div style="font-family: -apple-system, BlinkMacSystemFont, \'Segoe UI\', sans-serif; background:#EEF4F7; padding:28px; color:#1E293B; border:1px solid #D5E2E8; border-radius:16px; max-width:480px; margin:0 auto;">' +
      '<h2 style="font-family: Georgia, serif; color:#1B6B63; margin:0 0 8px 0;">' + escapeHtml_(familyName) + ' — ' + activeYear + '</h2>' +
      '<p style="font-size:15px; line-height:1.5; color:#334155;">Hi ' + escapeHtml_(m.fullName) + ', Secret Santas have been chosen! The budget limit is <strong>$' + escapeHtml_(String(priceLimit)) + '</strong>.</p>' +
      '<p style="font-size:15px; line-height:1.5; color:#334155;">Sign in to see who you drew, view their Christmas wishes, and track what you purchased.</p>' +
      (appUrl ? '<p style="margin-top:20px;"><a href="' + escapeHtml_(appUrl) + '" style="background:#C81D25; color:#FFFFFF; padding:12px 22px; text-decoration:none; border-radius:10px; font-weight:bold; display:inline-block;">Open Secret Santa</a></p>' : '') +
      '</div>';
    MailApp.sendEmail({
      to: m.primaryEmail,
      subject: familyName + ': Names have been drawn!',
      body: 'Hi ' + m.fullName + ', Secret Santas for ' + activeYear + ' have been drawn! Budget: $' + priceLimit + '. Open the app to see your match.' + (appUrl ? ' ' + appUrl : ''),
      htmlBody: html,
      name: familyName,
    });
    sent++;
  });

  return { ok: true, sentCount: sent };
}

// ============================================================================
// Data Access Helpers (Google Sheets)
// ============================================================================

function getSettingsMap_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ensureTab_(ss, TABS.SETTINGS, ['Key', 'Value', 'Description']);
  var rows = sheet.getDataRange().getValues();
  var map = {};
  for (var i = 1; i < rows.length; i++) {
    var k = String(rows[i][0] || '').trim();
    if (k) map[k] = String(rows[i][1] !== undefined && rows[i][1] !== null ? rows[i][1] : '').trim();
  }
  return map;
}

function setSetting_(key, value) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ensureTab_(ss, TABS.SETTINGS, ['Key', 'Value', 'Description']);
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === key) {
      sheet.getRange(i + 1, 2).setValue(sanitizeCell_(String(value)));
      return;
    }
  }
  sheet.appendRow([key, sanitizeCell_(String(value)), '']);
}

function getAllMembers_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ensureTab_(ss, TABS.MEMBERS, MEMBER_HEADERS);
  var rows = sheet.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    if (!r[0]) continue;
    var rawParents = String(r[9] || '').trim();
    out.push({
      rowNum: i + 1,
      memberId: String(r[0]),
      fullName: String(r[1] || '').trim(),
      primaryEmail: normalizeEmail_(r[2]),
      previousEmails: String(r[3] || '').trim(),
      isActive: String(r[4]).toLowerCase() !== 'false' && r[4] !== false,
      createdAt: String(r[5] || ''),
      updatedAt: String(r[6] || ''),
      birthMonthYear: normalizeBirthMonthYear_(r[7]),
      approvalStatus: String(r[8] || '').toLowerCase() === 'pending' ? 'pending' : 'approved',
      parentMemberIds: rawParents ? rawParents.split(',').map(function (s) { return s.trim(); }).filter(Boolean) : [],
      topSize: String(r[10] || '').trim(),
      bottomSize: String(r[11] || '').trim(),
      shoeSize: String(r[12] || '').trim(),
    });
  }
  return out;
}

function findMemberById_(memberId) {
  return getAllMembers_().filter(function (m) { return m.memberId === memberId; })[0] || null;
}

function findMemberByEmail_(email) {
  var norm = normalizeEmail_(email);
  if (!norm) return null;
  return getAllMembers_().filter(function (m) { return m.primaryEmail === norm; })[0] || null;
}

function createMemberRecord_(fullName, primaryEmail, isActive, birthMonthYear, approvalStatus, parentMemberIds, topSize, bottomSize, shoeSize) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ensureTab_(ss, TABS.MEMBERS, MEMBER_HEADERS);
  var now = new Date().toISOString();
  var memberId = 'm_' + Utilities.getUuid().slice(0, 8);
  var bmy = normalizeBirthMonthYear_(birthMonthYear);
  var status = approvalStatus === 'pending' ? 'pending' : 'approved';
  var parents = Array.isArray(parentMemberIds) ? parentMemberIds.map(String).filter(Boolean) : [];
  var tSize = cleanText_(topSize || '', 40);
  var bSize = cleanText_(bottomSize || '', 40);
  var sSize = cleanText_(shoeSize || '', 40);
  sheet.appendRow([
    memberId,
    sanitizeCell_(fullName),
    sanitizeCell_(normalizeEmail_(primaryEmail || '')),
    '',
    isActive !== false ? 'true' : 'false',
    now,
    now,
    bmy,
    status,
    parents.join(','),
    sanitizeCell_(tSize),
    sanitizeCell_(bSize),
    sanitizeCell_(sSize),
  ]);
  return {
    memberId: memberId,
    fullName: fullName,
    primaryEmail: normalizeEmail_(primaryEmail || ''),
    previousEmails: '',
    isActive: isActive !== false,
    createdAt: now,
    updatedAt: now,
    birthMonthYear: bmy,
    approvalStatus: status,
    parentMemberIds: parents,
    topSize: tSize,
    bottomSize: bSize,
    shoeSize: sSize,
  };
}

function updateMemberRecord_(memberId, patch) {
  var m = findMemberById_(memberId);
  if (!m) return;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ensureTab_(ss, TABS.MEMBERS, MEMBER_HEADERS);
  var now = new Date().toISOString();
  var nextParents = patch.parentMemberIds !== undefined
    ? (Array.isArray(patch.parentMemberIds) ? patch.parentMemberIds.map(String).filter(Boolean) : [])
    : (m.parentMemberIds || []);
  var next = [
    m.memberId,
    sanitizeCell_(patch.fullName !== undefined ? patch.fullName : m.fullName),
    sanitizeCell_(patch.primaryEmail !== undefined ? normalizeEmail_(patch.primaryEmail) : m.primaryEmail),
    sanitizeCell_(patch.previousEmails !== undefined ? patch.previousEmails : m.previousEmails),
    (patch.isActive !== undefined ? patch.isActive : m.isActive) ? 'true' : 'false',
    m.createdAt || now,
    now,
    patch.birthMonthYear !== undefined ? normalizeBirthMonthYear_(patch.birthMonthYear) : (m.birthMonthYear || ''),
    patch.approvalStatus !== undefined ? patch.approvalStatus : (m.approvalStatus || 'approved'),
    nextParents.join(','),
    sanitizeCell_(patch.topSize !== undefined ? cleanText_(patch.topSize, 40) : (m.topSize || '')),
    sanitizeCell_(patch.bottomSize !== undefined ? cleanText_(patch.bottomSize, 40) : (m.bottomSize || '')),
    sanitizeCell_(patch.shoeSize !== undefined ? cleanText_(patch.shoeSize, 40) : (m.shoeSize || '')),
  ];
  sheet.getRange(m.rowNum, 1, 1, MEMBER_HEADERS.length).setValues([next]);
}

function combineEntryWishes_(entry) {
  var base = [entry.wish1 || '', entry.wish2 || '', entry.wish3 || ''];
  var extra = Array.isArray(entry.extraWishes) ? entry.extraWishes : [];
  return base.concat(extra);
}

function getAllEntries_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ensureTab_(ss, TABS.ENTRIES, ENTRY_HEADERS);
  var rows = sheet.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    if (!r[0]) continue;
    out.push({
      rowNum: i + 1,
      entryId: String(r[0]),
      year: Number(r[1]) || 0,
      memberId: String(r[2] || ''),
      wish1: String(r[3] || ''),
      wish2: String(r[4] || ''),
      wish3: String(r[5] || ''),
      excludedMemberIds: parseJsonSafe_(r[6], []),
      submittedAt: String(r[7] || ''),
      updatedAt: String(r[8] || ''),
      assignedRecipientId: String(r[9] || ''),
      purchasedWishIndexes: parseJsonSafe_(r[10], []),
      purchasedCustomNote: String(r[11] || ''),
      purchasedAt: String(r[12] || ''),
      actualGiftReceived: String(r[13] || ''),
      extraWishes: parseJsonSafe_(r[14], []),
      wishClaims: parseJsonSafe_(r[15], {}),
    });
  }
  return out;
}

function findEntry_(allEntries, year, memberId) {
  return allEntries.filter(function (e) {
    return e.year === Number(year) && e.memberId === memberId;
  })[0] || null;
}

function upsertEntryRecord_(year, memberId, patch) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ensureTab_(ss, TABS.ENTRIES, ENTRY_HEADERS);
  var all = getAllEntries_();
  var existing = findEntry_(all, year, memberId);
  var now = new Date().toISOString();

  if (existing) {
    var rowVals = [
      existing.entryId,
      Number(year),
      memberId,
      sanitizeCell_(patch.wish1 !== undefined ? patch.wish1 : existing.wish1),
      sanitizeCell_(patch.wish2 !== undefined ? patch.wish2 : existing.wish2),
      sanitizeCell_(patch.wish3 !== undefined ? patch.wish3 : existing.wish3),
      JSON.stringify(patch.excludedMemberIds !== undefined ? patch.excludedMemberIds : existing.excludedMemberIds),
      existing.submittedAt || now,
      now,
      patch.assignedRecipientId !== undefined ? patch.assignedRecipientId : existing.assignedRecipientId,
      JSON.stringify(patch.purchasedWishIndexes !== undefined ? patch.purchasedWishIndexes : existing.purchasedWishIndexes),
      sanitizeCell_(patch.purchasedCustomNote !== undefined ? patch.purchasedCustomNote : existing.purchasedCustomNote),
      patch.purchasedAt !== undefined ? patch.purchasedAt : existing.purchasedAt,
      sanitizeCell_(patch.actualGiftReceived !== undefined ? patch.actualGiftReceived : existing.actualGiftReceived),
      JSON.stringify(patch.extraWishes !== undefined ? patch.extraWishes : (existing.extraWishes || [])),
      JSON.stringify(patch.wishClaims !== undefined ? patch.wishClaims : (existing.wishClaims || {})),
    ];
    sheet.getRange(existing.rowNum, 1, 1, ENTRY_HEADERS.length).setValues([rowVals]);
  } else {
    var entryId = year + '_' + memberId;
    var newVals = [
      entryId,
      Number(year),
      memberId,
      sanitizeCell_(patch.wish1 || ''),
      sanitizeCell_(patch.wish2 || ''),
      sanitizeCell_(patch.wish3 || ''),
      JSON.stringify(patch.excludedMemberIds || []),
      now,
      now,
      patch.assignedRecipientId || '',
      JSON.stringify(patch.purchasedWishIndexes || []),
      sanitizeCell_(patch.purchasedCustomNote || ''),
      patch.purchasedAt || '',
      sanitizeCell_(patch.actualGiftReceived || ''),
      JSON.stringify(patch.extraWishes || []),
      JSON.stringify(patch.wishClaims || {}),
    ];
    sheet.appendRow(newVals);
  }
}

// ============================================================================
// Security, Session & Utility Helpers
// ============================================================================

function issueSession_(email, memberId, existingToken) {
  var token = existingToken || (Utilities.getUuid() + '-' + Utilities.getUuid());
  var cacheKey = 'sess_' + sha256Hex_(token);
  var payload = { email: normalizeEmail_(email), memberId: memberId || '', issuedAt: Date.now() };
  CacheService.getScriptCache().put(cacheKey, JSON.stringify(payload), SESSION_TTL_SECONDS);
  return token;
}

function requireSession_(body) {
  var token = String(body.sessionToken || '').trim();
  if (!token) throw new Error('Please sign in to continue.');
  var raw = CacheService.getScriptCache().get('sess_' + sha256Hex_(token));
  if (!raw) throw new Error('Your session expired. Please sign in again.');
  return JSON.parse(raw);
}

function getSessionMember_(session) {
  if (session.memberId) {
    var byId = findMemberById_(session.memberId);
    if (byId) return byId;
  }
  return findMemberByEmail_(session.email);
}

function issueAdminToken_(email) {
  var token = Utilities.getUuid() + '-adm-' + Utilities.getUuid();
  CacheService.getScriptCache().put(
    'adm_' + sha256Hex_(token),
    JSON.stringify({ email: normalizeEmail_(email), issuedAt: Date.now() }),
    SESSION_TTL_SECONDS
  );
  return token;
}

function requireAdmin_(body) {
  var session = requireSession_(body);
  var adminToken = String(body.adminToken || '').trim();
  if (!adminToken) throw new Error('Admin verification required.');
  var raw = CacheService.getScriptCache().get('adm_' + sha256Hex_(adminToken));
  if (!raw) throw new Error('Admin session expired. Please enter your Admin PIN again.');
  var data = JSON.parse(raw);
  if (data.email !== session.email) throw new Error('Admin session mismatch.');
  var adminEmail = normalizeEmail_(LOCKED_ADMIN_EMAIL);
  if (data.email !== adminEmail) throw new Error('Unauthorized admin email.');
  return data;
}

function publicSelfMember_(m) {
  return {
    memberId: m.memberId,
    fullName: m.fullName,
    primaryEmail: m.primaryEmail,
    isActive: m.isActive,
    birthMonthYear: m.birthMonthYear || '',
    approvalStatus: m.approvalStatus || 'approved',
    parentMemberIds: m.parentMemberIds || [],
    topSize: m.topSize || '',
    bottomSize: m.bottomSize || '',
    shoeSize: m.shoeSize || '',
  };
}

function normalizeBirthMonthYear_(raw) {
  var s = String(raw || '').trim();
  if (!s) return '';
  var match = s.match(/^(\d{1,2})\/(\d{4})$/);
  if (!match) return '';
  var mm = Number(match[1]);
  var yyyy = Number(match[2]);
  if (mm < 1 || mm > 12 || yyyy < 1900 || yyyy > 2100) return '';
  return (mm < 10 ? '0' + mm : String(mm)) + '/' + yyyy;
}

function computeAgeAtDraw_(birthMonthYear, drawDate, fallbackYear) {
  var norm = normalizeBirthMonthYear_(birthMonthYear);
  if (!norm) return null; // Unspecified = Adult (19+)
  var parts = norm.split('/');
  var bMonth = Number(parts[0]);
  var bYear = Number(parts[1]);
  var refYear = Number(fallbackYear) || new Date().getFullYear();
  var refMonth = 11;
  if (drawDate && /^\d{4}-\d{2}-\d{2}$/.test(String(drawDate))) {
    refYear = Number(String(drawDate).slice(0, 4));
    refMonth = Number(String(drawDate).slice(5, 7));
  }
  var age = refYear - bYear;
  if (refMonth < bMonth) age -= 1;
  return age < 0 ? 0 : age;
}

function isKidMember_(member, drawDate, fallbackYear) {
  var age = computeAgeAtDraw_(member.birthMonthYear, drawDate, fallbackYear);
  return age !== null && age <= 18;
}

function normalizeEmail_(v) {
  return String(v || '').trim().toLowerCase();
}

function isValidEmail_(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email) && email.length <= 160;
}

function maskEmail_(email) {
  var parts = String(email || '').split('@');
  if (parts.length !== 2) return email;
  var local = parts[0];
  var visible = local.length <= 2 ? local.slice(0, 1) : local.slice(0, 2);
  return visible + '***@' + parts[1];
}

function cleanText_(val, maxLen) {
  return String(val || '')
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
    .trim()
    .slice(0, maxLen || 200);
}

function sanitizeCell_(val) {
  var s = String(val || '');
  if (/^[=+\-@\t\r]/.test(s)) {
    return "'" + s;
  }
  return s;
}

function escapeHtml_(s) {
  return String(s || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function generateSixDigitCode_() {
  var digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    Utilities.getUuid() + ':' + Date.now() + ':' + Math.random()
  );
  var num =
    ((digest[0] & 0xff) << 24) |
    ((digest[1] & 0xff) << 16) |
    ((digest[2] & 0xff) << 8) |
    (digest[3] & 0xff);
  num = Math.abs(num) % 900000 + 100000;
  return String(num);
}

function sha256Hex_(input) {
  var bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    input,
    Utilities.Charset.UTF_8
  );
  return bytes
    .map(function (b) {
      var v = (b < 0 ? b + 256 : b).toString(16);
      return v.length === 1 ? '0' + v : v;
    })
    .join('');
}

function constantTimeEquals_(a, b) {
  if (typeof a !== 'string' || typeof b !== 'string' || a.length !== b.length) return false;
  var diff = 0;
  for (var i = 0; i < a.length; i++) {
    diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  }
  return diff === 0;
}

function parseJsonSafe_(raw, fallback) {
  try {
    return raw ? JSON.parse(String(raw)) : fallback;
  } catch (e) {
    return fallback;
  }
}

var SEASON_LOCKED_MESSAGE = 'Christmas is packed up for now! The Hat will reopen on October 1st for a whole new Christmas season.';

function pad2_(n) {
  return n < 10 ? '0' + n : String(n);
}

/**
 * Computes US Thanksgiving (4th Thursday of November) as YYYY-MM-DD.
 */
function getThanksgivingDateStr_(year) {
  var nov1 = new Date(Date.UTC(year, 10, 1));
  var dow = nov1.getUTCDay();
  var firstThursday = 1 + ((4 - dow + 7) % 7);
  var fourthThursday = firstThursday + 21;
  return year + '-11-' + pad2_(fourthThursday);
}

function subtractDaysDateStr_(isoDate, days) {
  var parts = isoDate.split('-').map(Number);
  var dt = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2] - days));
  return dt.getUTCFullYear() + '-' + pad2_(dt.getUTCMonth() + 1) + '-' + pad2_(dt.getUTCDate());
}

/**
 * Automatic season window (evaluated in script/sheet timezone):
 *   Open:   October 1 (year) through January 15 (year + 1) -> seasonYear = year
 *   Locked: January 16 through September 30 -> packed up until October 1 (year)
 */
function getSeasonState_(now) {
  var tz = Session.getScriptTimeZone() || 'America/Chicago';
  var todayStr = Utilities.formatDate(now || new Date(), tz, 'yyyy-MM-dd');
  var parts = todayStr.split('-').map(Number);
  var year = parts[0];
  var month = parts[1];
  var day = parts[2];

  var isOpen = month >= 10 || (month === 1 && day <= 15);
  var seasonYear = month >= 10 ? year : year - 1;
  var reopenYear = month >= 10 ? year + 1 : year;
  var reopensDate = reopenYear + '-10-01';
  var closesDate = reopenYear + '-01-15';

  var todayUtc = Date.UTC(year, month - 1, day);
  var reopenUtc = Date.UTC(reopenYear, 9, 1);
  var daysUntilReopen = Math.max(0, Math.round((reopenUtc - todayUtc) / 86400000));

  return {
    isOpen: isOpen,
    seasonYear: seasonYear,
    reopensDate: reopensDate,
    closesDate: closesDate,
    daysUntilReopen: daysUntilReopen,
  };
}

/**
 * Automatically rolls ActiveYear, Thanksgiving EntryCutoffDate / DrawDate, and
 * DrawStatus forward every October 1st — zero manual updates or triggers needed.
 * All previous years stay safely archived in YearlyEntries and JammyChecklistJson.
 */
function ensureCurrentSeason_() {
  var season = getSeasonState_();
  var settings = getSettingsMap_();
  var storedYear = Number(settings.ActiveYear) || 0;

  if (season.isOpen && season.seasonYear > storedYear) {
    var drawDate = getThanksgivingDateStr_(season.seasonYear);
    var cutoffDate = subtractDaysDateStr_(drawDate, 1);
    setSetting_('ActiveYear', String(season.seasonYear));
    setSetting_('EntryCutoffDate', cutoffDate);
    setSetting_('DrawDate', drawDate);
    setSetting_('DrawStatus', 'pre_draw');
  }
  return season;
}

/**
 * Enforces the Jan 16 - Sep 30 lock server-side for non-admin accounts.
 * Brittany (LOCKED_ADMIN_EMAIL) can still sign in anytime to manage the roster or settings.
 */
function checkSeasonLock_(email) {
  var season = ensureCurrentSeason_();
  if (season.isOpen) return null;
  if (normalizeEmail_(email) === normalizeEmail_(LOCKED_ADMIN_EMAIL)) return null;
  return {
    ok: false,
    seasonLocked: true,
    error: SEASON_LOCKED_MESSAGE,
  };
}

function isPastDate_(isoDate) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(isoDate)) return false;
  var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return today > isoDate;
}

function cleanupOldAuthCodes_(sheet, nowMs) {
  var rows = sheet.getDataRange().getValues();
  var dayMs = 24 * 60 * 60 * 1000;
  for (var i = rows.length - 1; i >= 1; i--) {
    var created = Number(rows[i][6]) || 0;
    if (created && nowMs - created > dayMs) {
      sheet.deleteRow(i + 1);
    }
  }
}

function shuffle_(arr) {
  var copy = arr.slice();
  for (var i = copy.length - 1; i > 0; i--) {
    var j = Math.floor(Math.random() * (i + 1));
    var tmp = copy[i];
    copy[i] = copy[j];
    copy[j] = tmp;
  }
  return copy;
}
