/**
 * Mobile Add Expense Web App — Home Expenses
 *
 * Standalone GAS web app (separate from the HomeExpenses script).
 * Accesses the Home Expenses spreadsheet via its ID, stored in Script Properties.
 *
 * Setup (one-time):
 *   1. In the Apps Script editor for THIS project, go to
 *      Project Settings → Script Properties and add:
 *        SPREADSHEET_ID = <the ID from the Home Expenses spreadsheet URL>
 *   2. Deploy as Web App:
 *        Execute as: Me (owner)
 *        Who has access: Anyone with Google Account
 *
 * Settings page: append ?page=settings to the web app URL.
 */

// ============================================================================
// Constants
// ============================================================================

var SPREADSHEET_NAME_PREFIX = 'Home Expenses'; // used when searching by name
var AUTO_SWITCH_TRIGGER_HANDLER = 'autoSwitchToNewYearFile';

// ============================================================================
// Helpers
// ============================================================================

function _getSpreadsheetId() {
    var id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
    if (!id) throw new Error('SPREADSHEET_ID is not set. Open the Settings page to configure it.');
    return id;
}

function _getSpreadsheet() {
    return SpreadsheetApp.openById(_getSpreadsheetId());
}

function _monthName(monthNum) {
    var months = [
        'January', 'February', 'March', 'April', 'May', 'June',
        'July', 'August', 'September', 'October', 'November', 'December'
    ];
    return months[monthNum - 1] || String(monthNum);
}

/** Extract a spreadsheet ID from a Google Sheets URL, or return as-is if already an ID. */
// Adds `amount` to a cell while preserving each individual value as a formula:
// 10 + 5 -> =10+5 ; =10+5 + 7 -> =10+5+7. Empty/zero/non-numeric cells just get the amount.
function _appendAmountToCell(range, amount) {
    var term = (amount < 0 ? '-' : '+') + parseFloat(Math.abs(amount).toFixed(2));
    var formula = range.getFormula();
    if (formula && formula.charAt(0) === '=') {
        range.setFormula(formula + term);
        return;
    }
    var current = parseFloat(range.getValue());
    if (!current) {
        range.setValue(amount);
        return;
    }
    range.setFormula('=' + parseFloat(current.toFixed(2)) + term);
}

function _extractId(input) {
    input = input.trim();
    // Match /d/<id>/ or /spreadsheets/d/<id>
    var m = input.match(/\/d\/([a-zA-Z0-9_-]{25,})/);
    if (m) return m[1];
    // Looks like a raw ID (no slashes)
    if (/^[a-zA-Z0-9_-]{25,}$/.test(input)) return input;
    return null;
}

/** Find the most recent "Home Expenses {year}" file in Drive and return {id, name}. */
function _findFileByName(name) {
    var files = DriveApp.getFilesByName(name);
    if (files.hasNext()) {
        var f = files.next();
        return { id: f.getId(), name: f.getName() };
    }
    return null;
}

/** Check whether the yearly auto-switch trigger is installed. */
function _autoSwitchTriggerInstalled() {
    var triggers = ScriptApp.getProjectTriggers();
    for (var i = 0; i < triggers.length; i++) {
        if (triggers[i].getHandlerFunction() === AUTO_SWITCH_TRIGGER_HANDLER) return true;
    }
    return false;
}

/** 
 * Generate a dynamic PWA manifest and encode it as Base64 to inject into HTML directly.
 * This bypasses Google Apps Script's cross-domain web app iframe restrictions.
 */
function _getBase64Manifest() {
    var manifest = {
        "short_name": "HE",
        "name": "HomeExpenses",
        "icons": [
            {
                "src": "https://lh3.googleusercontent.com/d/1GyoYGc2ldx_mCHklAEjFVDG0wrMeQODD",
                "type": "image/png",
                "sizes": "192x192",
                "purpose": "any maskable"
            },
            {
                "src": "https://lh3.googleusercontent.com/d/1GyoYGc2ldx_mCHklAEjFVDG0wrMeQODD",
                "type": "image/png",
                "sizes": "512x512",
                "purpose": "any maskable"
            }
        ],
        "start_url": ScriptApp.getService().getUrl(),
        "display": "standalone",
        "theme_color": "#667eea",
        "background_color": "#f8f9fc"
    };
    return Utilities.base64Encode(JSON.stringify(manifest));
}

// ============================================================================
// Web App entry point
// ============================================================================

function doGet(e) {
    var page = (e && e.parameter && e.parameter.page) || 'main';

    if (page === 'settings') {
        return _serveSettings();
    }
    if (page === 'privacy') {
        return HtmlService.createHtmlOutputFromFile('ui/PrivacyPolicy')
            .setTitle('Privacy Policy · Home Expenses')
            .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, shrink-to-fit=no');
    }
    return _serveMain();
}

function _serveMain() {
    var myNumbers = new staticNumbers();
    var ss;

    try {
        ss = _getSpreadsheet();
    } catch (err) {
        // Spreadsheet not configured yet — redirect to settings
        var errTemplate = HtmlService.createTemplateFromFile('ui/MobileAddExpense');
        errTemplate.expenseNames = [];
        errTemplate.expenseTypes = [];
        errTemplate.expensePeriods = [];
        errTemplate.spouseNames = [];
        errTemplate.configError = err.message;
        errTemplate.spreadsheetName = '';
        errTemplate.currentDateStr = '';
        errTemplate.nameCategoryMap = {};
        errTemplate.manifestBase64 = _getBase64Manifest();
        errTemplate.appName = myNumbers.appName;
        errTemplate.appVersion = myNumbers.appVersion;
        errTemplate.appDeveloper = myNumbers.appDeveloper;
        errTemplate.supportEmail = myNumbers.supportEmail;
        errTemplate.privacyPolicyUrl = myNumbers.privacyPolicyUrl;
        return errTemplate
            .evaluate()
            .setTitle('Home Expenses')
            .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, shrink-to-fit=no')
            .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }

    var sheets = ss.getSheets();
    var expenseNames = new Set();
    var expenseTypes = new Set();
    var expensePeriods = new Set();
    var nameCategoryMap = {};

    var currentMonthIdx = new Date().getMonth() + 1;
    var numRows = myNumbers.expenseLastRow - myNumbers.expenseFirstRow + 1;
    var descrIdx = myNumbers.expenseDescrColumn - 1;
    var typeIdx = myNumbers.expenseTypeColumn - 1;
    var periodIdx = myNumbers.expencePeriodColumn - 1;

    function _scanSheetForRefData(sheet, collectNames) {
        if (!sheet) return;
        var values = sheet
            .getRange(myNumbers.expenseFirstRow, 1, numRows, myNumbers.expensePAPColumn)
            .getValues();
        for (var r = 0; r < values.length; r++) {
            var row = values[r];
            var n = row[descrIdx];
            var t = row[typeIdx];
            var p = row[periodIdx];

            if (n && collectNames) {
                var nStr = n.toString().trim();
                expenseNames.add(nStr);
                var tStr = t ? t.toString().trim() : '';
                if (tStr && !nameCategoryMap[nStr.toLowerCase()]) {
                    nameCategoryMap[nStr.toLowerCase()] = tStr;
                }
            }
            if (t) expenseTypes.add(t.toString().trim());
            if (p) expensePeriods.add(p.toString().trim());
        }
    }

    // Read only the current month sheet for autocomplete data — saves ~11 Sheets API
    // round-trips vs. scanning all 12 months. Names/categories come from the current
    // month; types/periods are typically reused so a single-month scan is sufficient.
    _scanSheetForRefData(sheets[currentMonthIdx], true);

    // Early-month fallback: if the current sheet hasn't been populated yet, pull
    // category/period suggestions from the previous month so dropdowns aren't empty.
    if (expenseTypes.size < 3 && currentMonthIdx > 1) {
        _scanSheetForRefData(sheets[currentMonthIdx - 1], false);
    }

    var dashboard = sheets[0];
    var spouse1 = dashboard.getRange(myNumbers.dashNamesRow, myNumbers.dashSpouse1NameColumn).getValue();
    var spouse2 = dashboard.getRange(myNumbers.dashNamesRow, myNumbers.dashSpouse2NameColumn).getValue();

    var template = HtmlService.createTemplateFromFile('ui/MobileAddExpense');
    template.expenseNames = Array.from(expenseNames).sort(function (a, b) {
        return a.toLowerCase().localeCompare(b.toLowerCase());
    });
    template.expenseTypes = Array.from(expenseTypes).sort(function (a, b) {
        return a.toLowerCase().localeCompare(b.toLowerCase());
    });
    template.expensePeriods = Array.from(expensePeriods).sort();
    template.nameCategoryMap = nameCategoryMap;
    template.spouseNames = [spouse1, spouse2].filter(Boolean);
    var now = new Date();
    template.currentDateStr = Utilities.formatDate(now, Session.getScriptTimeZone(), "MMMM dd, yyyy");
    template.configError = null;
    template.spreadsheetName = ss.getName();
    template.manifestBase64 = _getBase64Manifest();
    template.appName = myNumbers.appName;
    template.appVersion = myNumbers.appVersion;
    template.appDeveloper = myNumbers.appDeveloper;
    template.supportEmail = myNumbers.supportEmail;
    template.privacyPolicyUrl = myNumbers.privacyPolicyUrl;

    return template
        .evaluate()
        .setTitle('Home Expenses')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, shrink-to-fit=no')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function _serveSettings() {
    var props = PropertiesService.getScriptProperties();
    var currentId = props.getProperty('SPREADSHEET_ID') || '';
    var currentName = '';

    if (currentId) {
        try {
            currentName = SpreadsheetApp.openById(currentId).getName();
        } catch (e) {
            currentName = '(file not accessible — ID may be stale)';
        }
    }

    var myNumbers = new staticNumbers();
    var template = HtmlService.createTemplateFromFile('ui/Settings');
    var useAIToggleStr = props.getProperty('USE_AI_TOGGLE');
    template.useAIToggle = useAIToggleStr === null ? true : (useAIToggleStr === 'true');
    template.currentId = currentId;
    template.currentName = currentName;
    template.geminiApiKey = props.getProperty('GEMINI_API_KEY') || '';
    template.agentModel = props.getProperty(myNumbers.agentModelProp || 'GEMINI_MODEL') || myNumbers.agentModel;
    template.agentModels = (myNumbers.agentModels && myNumbers.agentModels.length) ? myNumbers.agentModels : [myNumbers.agentModel];
    template.autoSwitchInstalled = _autoSwitchTriggerInstalled();
    template.nextYear = new Date().getFullYear() + 1;
    template.manifestBase64 = _getBase64Manifest();

    return template
        .evaluate()
        .setTitle('Settings · Home Expenses')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, shrink-to-fit=no')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ============================================================================
// Settings actions (called from Settings page via google.script.run)
// ============================================================================

/**
 * Save spreadsheet configuration.
 * @param {string} input  Google Sheets URL, spreadsheet ID, or Drive file name
 * @returns {{success: boolean, message: string, name: string}}
 */
function saveSpreadsheetConfig(input) {
    try {
        input = (input || '').trim();
        if (!input) return { success: false, message: 'Please enter a URL, ID, or file name.' };

        var id = _extractId(input);
        var name = '';

        if (id) {
            // URL or raw ID
            try {
                name = SpreadsheetApp.openById(id).getName();
            } catch (e) {
                return { success: false, message: 'Could not open spreadsheet. Check the URL/ID and make sure it is shared with this script\'s owner account.' };
            }
        } else {
            // Treat as a file name — search Drive
            var found = _findFileByName(input);
            if (!found) {
                return { success: false, message: 'File "' + input + '" not found in Google Drive. Make sure the name matches exactly.' };
            }
            id = found.id;
            name = found.name;
        }

        PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', id);
        return { success: true, message: 'Connected to "' + name + '".', name: name };

    } catch (err) {
        Logger.log(err);
        return { success: false, message: 'Unexpected error: ' + err.toString() };
    }
}

/**
 * Install or remove the January 1st auto-switch trigger.
 * @param {boolean} install  true = install, false = remove
 * @returns {{success: boolean, message: string, installed: boolean}}
 */
function setAutoSwitchTrigger(install) {
    try {
        // Remove existing trigger first (avoid duplicates)
        ScriptApp.getProjectTriggers().forEach(function (t) {
            if (t.getHandlerFunction() === AUTO_SWITCH_TRIGGER_HANDLER) ScriptApp.deleteTrigger(t);
        });

        if (install) {
            var triggerBuilder = ScriptApp.newTrigger(AUTO_SWITCH_TRIGGER_HANDLER).timeBased();

            triggerBuilder
                .onMonthDay(1)
                .atHour(6)   // Runs on the 1st of every month at 6 AM
                .create();
            return { success: true, installed: true, message: 'Auto-switch enabled.' };
        } else {
            return { success: true, installed: false, message: 'Auto-switch disabled.' };
        }
    } catch (err) {
        Logger.log(err);
        return { success: false, installed: _autoSwitchTriggerInstalled(), message: 'Error: ' + err.toString() };
    }
}

/**
 * Get current settings (called on page load to refresh state without reload).
 * @returns {{id: string, name: string, autoSwitchInstalled: boolean}}
 */
function getSettings() {
    var myNumbers = new staticNumbers();
    var props = PropertiesService.getScriptProperties();
    var id = props.getProperty('SPREADSHEET_ID') || '';
    var name = '';
    if (id) {
        try { name = SpreadsheetApp.openById(id).getName(); } catch (e) { name = '(not accessible)'; }
    }
    var useAIToggleStr = props.getProperty('USE_AI_TOGGLE');
    var useAIToggle = useAIToggleStr === null ? true : (useAIToggleStr === 'true');
    return {
        id: id,
        name: name,
        autoSwitchInstalled: _autoSwitchTriggerInstalled(),
        geminiApiKey: props.getProperty('GEMINI_API_KEY') || '',
        agentModel: props.getProperty(myNumbers.agentModelProp || 'GEMINI_MODEL') || myNumbers.agentModel,
        agentModels: (myNumbers.agentModels && myNumbers.agentModels.length) ? myNumbers.agentModels : [myNumbers.agentModel],
        useAIToggle: useAIToggle
    };
}

/**
 * Save Gemini API Key configuration.
 * @param {string} key API Key
 * @returns {{success: boolean, message: string}}
 */
function saveGeminiApiKey(key) {
    try {
        key = (key || '').trim();
        PropertiesService.getScriptProperties().setProperty('GEMINI_API_KEY', key);
        return { success: true, message: 'Gemini API key saved successfully.' };
    } catch (err) {
        Logger.log(err);
        return { success: false, message: 'Unexpected error: ' + err.toString() };
    }
}

/**
 * Save Gemini API Key and Agent Model together.
 * @param {string} key API Key
 * @param {string} model Agent Model ID
 * @returns {{success: boolean, message: string}}
 */
function saveAISettings(key, model) {
    try {
        var myNumbers = new staticNumbers();
        var props = PropertiesService.getScriptProperties();
        key = (key || '').trim();
        model = (model || '').trim() || myNumbers.agentModel;

        props.setProperty(myNumbers.agentApiKey || 'GEMINI_API_KEY', key);
        props.setProperty(myNumbers.agentModelProp || 'GEMINI_MODEL', model);
        return { success: true, message: 'AI settings saved.' };
    } catch (err) {
        Logger.log(err);
        return { success: false, message: 'Unexpected error: ' + err.toString() };
    }
}

/**
 * Fetch available Gemini models supporting generateContent from the Gemini API,
 * falling back to the curated list in StaticNumbers if no key is set or fetch fails.
 * @returns {{models: string[], source: string}}
 */
function getAvailableGeminiModels() {
    var myNumbers = new staticNumbers();
    var fallback = (myNumbers.agentModels && myNumbers.agentModels.length)
        ? myNumbers.agentModels.slice()
        : [myNumbers.agentModel];
    var apiKey = PropertiesService.getScriptProperties().getProperty(myNumbers.agentApiKey || 'GEMINI_API_KEY');

    if (!apiKey) {
        return { models: fallback, source: 'default' };
    }

    try {
        var response = UrlFetchApp.fetch(
            'https://generativelanguage.googleapis.com/v1beta/models?key=' + apiKey,
            { method: 'get', muteHttpExceptions: true }
        );
        if (response.getResponseCode() !== 200) {
            return { models: fallback, source: 'default' };
        }

        var json = JSON.parse(response.getContentText());
        var excluded = /embedding|robotics|tts|image|aqa|bisect/i;
        var apiModels = (json.models || [])
            .filter(function (m) {
                return Array.isArray(m.supportedGenerationMethods) &&
                    m.supportedGenerationMethods.indexOf('generateContent') !== -1 &&
                    typeof m.name === 'string' &&
                    m.name.indexOf('models/gemini-') === 0 &&
                    !excluded.test(m.name);
            })
            .map(function (m) { return m.name.replace(/^models\//, ''); });

        if (apiModels.length === 0) {
            return { models: fallback, source: 'default' };
        }

        var ordered = [];
        fallback.forEach(function (m) {
            if (apiModels.indexOf(m) !== -1 && ordered.indexOf(m) === -1) ordered.push(m);
        });
        apiModels.reverse().forEach(function (m) {
            if (ordered.indexOf(m) === -1) ordered.push(m);
        });

        return { models: ordered, source: 'api' };
    } catch (err) {
        Logger.log('getAvailableGeminiModels error: ' + err);
        return { models: fallback, source: 'default' };
    }
}

/**
 * Toggle AI Insights on/off.
 * @param {boolean} enabled 
 * @returns {{success: boolean, message: string}}
 */
function setUseAIToggle(enabled) {
    try {
        PropertiesService.getScriptProperties().setProperty('USE_AI_TOGGLE', enabled ? 'true' : 'false');
        return { success: true, enabled: enabled, message: enabled ? 'AI Insights enabled.' : 'AI Insights disabled.' };
    } catch (err) {
        Logger.log(err);
        return { success: false, message: 'Unexpected error: ' + err.toString() };
    }
}

// ============================================================================
// Auto year-switch (triggered on Jan 1)
// ============================================================================

/**
 * Time-based trigger handler: runs on January 1st each year.
 * Searches Google Drive for "Home Expenses {currentYear}" and updates SPREADSHEET_ID.
 */
function autoSwitchToNewYearFile() {
    var now = new Date();
    // Only proceed if it is January (getMonth() returns 0 for January)
    if (now.getMonth() !== 0) return;

    var year = now.getFullYear();
    var targetName = SPREADSHEET_NAME_PREFIX + ' ' + year;

    Logger.log('Auto year-switch: looking for "' + targetName + '"');

    var found = _findFileByName(targetName);
    if (!found) {
        Logger.log('Auto year-switch: file not found — "' + targetName + '"');
        return;
    }

    PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', found.id);
    Logger.log('Auto year-switch: switched to "' + found.name + '" (' + found.id + ')');
}

// ============================================================================
// Current month expense reference (called from client)
// ============================================================================

/**
 * Returns capacity info for the current month's expense range.
 * Used to display "X rows left" and block submission when the sheet is full.
 * @returns {{success: boolean, totalSlots: number, usedSlots: number, emptySlots: number, isFull: boolean}}
 */
function getMonthCapacity() {
    try {
        var myNumbers = new staticNumbers();
        var ss = _getSpreadsheet();
        var currentMonth = new Date().getMonth() + 1; // 1-based
        var sheet = ss.getSheets()[currentMonth];
        var numRows = myNumbers.expenseLastRow - myNumbers.expenseFirstRow + 1;
        var values = sheet
            .getRange(myNumbers.expenseFirstRow, 1, numRows, myNumbers.expenseAmountColumn)
            .getValues();

        var descrIdx = myNumbers.expenseDescrColumn - 1;
        var amtIdx = myNumbers.expenseAmountColumn - 1;

        var usedSlots = 0;
        var emptySlots = 0;

        values.forEach(function (row) {
            var hasDescr = row[descrIdx] !== '' && row[descrIdx] != null;
            var hasAmt = row[amtIdx] !== '' && row[amtIdx] != null;
            if (hasDescr || hasAmt) {
                usedSlots++;
            } else {
                emptySlots++;
            }
        });

        return {
            success: true,
            totalSlots: numRows,
            usedSlots: usedSlots,
            emptySlots: emptySlots,
            isFull: emptySlots === 0
        };
    } catch (err) {
        Logger.log(err);
        return { success: false, totalSlots: 0, usedSlots: 0, emptySlots: 0, isFull: false };
    }
}

/**
 * Returns all expenses for the current month.
 * @returns {{success: boolean, expenses: Array<{name:string, type:string, amount:string}>, month: string}}
 * @param {number} [monthIndex] Optional 1-based month index (1 = Jan .. 12 = Dec). Defaults to current month.
 * @returns {{success: boolean, expenses: Array, month: string, monthIndex: number}}
 */
function getCurrentMonthExpenses(monthIndex) {
    try {
        var myNumbers = new staticNumbers();
        var ss = _getSpreadsheet();
        var date = new Date();
        var parsedMonth = parseInt(monthIndex, 10);
        var targetMonth = (!isNaN(parsedMonth) && parsedMonth >= 1 && parsedMonth <= 12)
            ? parsedMonth
            : (date.getMonth() + 1); // 1-based
        var sheet = ss.getSheets()[targetMonth]; // sheets[1] = January, etc.
        if (!sheet) {
            return { success: false, expenses: [], month: _monthName(targetMonth), monthIndex: targetMonth, message: 'Sheet not found for ' + _monthName(targetMonth) };
        }
        var numRows = myNumbers.expenseLastRow - myNumbers.expenseFirstRow + 1;
        var values = sheet
            .getRange(myNumbers.expenseFirstRow, 1, numRows, myNumbers.expensePAPColumn)
            .getValues();

        var expenses = [];
        values.forEach(function (row) {
            var name = (row[myNumbers.expenseDescrColumn - 1] || '').toString().trim();
            var type = (row[myNumbers.expenseTypeColumn - 1] || '').toString().trim();
            var amount = row[myNumbers.expenseAmountColumn - 1];
            var split = (row[myNumbers.expenceSplitColumn - 1] || '').toString().trim() === 'Y';
            var pap = (row[myNumbers.expensePAPColumn - 1] || '').toString().trim() === 'PAP';
            if (name) {
                var amtStr = (amount !== '' && amount !== null && !isNaN(parseFloat(amount)))
                    ? '$' + parseFloat(amount).toFixed(2)
                    : '—';
                expenses.push({ name: name, type: type, amount: amtStr, split: split, pap: pap });
            }
        });

        // Sort by type, then name
        expenses.sort(function (a, b) {
            var t = a.type.localeCompare(b.type);
            return t !== 0 ? t : a.name.localeCompare(b.name);
        });

        return { success: true, expenses: expenses, month: _monthName(targetMonth), monthIndex: targetMonth };
    } catch (err) {
        Logger.log(err);
        return { success: false, expenses: [], month: '', monthIndex: 0, message: err.toString() };
    }
}

// ============================================================================
// Expense form submission (mobile-safe — no getUi() calls)
// ============================================================================

/**
 * Called from the client via google.script.run.mobileProcessForm(...)
 *
 * @param {string}  newExpenseItem  Expense description / name
 * @param {string}  newExpenseType  Category / type
 * @param {string}  expenseAmount   Dollar amount as string; empty = unpopulated
 * @param {boolean} pap             Pre-authorized payment flag
 * @param {string}  expensePeriod   Billing period (e.g. "Monthly")
 * @param {string}  mode            'ot' = one-time this month | 'rm' = recurrent from this month onward
 * @param {boolean} split           Split between spouses flag
 * @param {boolean} paid            Paid flag
 * @param {string}  paidByName      Display name of paying spouse
 * @param {number}  paidByIndex     0 = not specified, 1 = spouse2 pays, 2 = spouse1 pays
 * @returns {{success: boolean, message: string}}
 */
function mobileProcessForm(
    newExpenseItem,
    newExpenseType,
    expenseAmount,
    pap,
    expensePeriod,
    mode,
    split,
    paid,
    paidByName,
    paidByIndex,
    actionType
) {
    try {
        var myNumbers = new staticNumbers();

        if (!newExpenseItem) return { success: false, message: 'Expense Name is required.' };
        if (!newExpenseType) return { success: false, message: 'Category is required.' };

        var amount;
        if (expenseAmount !== '' && expenseAmount !== null && expenseAmount !== undefined) {
            amount = parseFloat(expenseAmount);
            if (isNaN(amount)) {
                return { success: false, message: 'Amount must be a valid number.' };
            }
            amount = parseFloat(amount.toFixed(2));
        } else {
            amount = -1;
        }

        var date = new Date();
        var currentMonth = date.getMonth() + 1;
        var mStart = currentMonth;
        var mEnd = (mode === 'rm') ? 12 : currentMonth;

        var ss = _getSpreadsheet();
        var numOfRows = myNumbers.expenseLastRow - myNumbers.expenseFirstRow + 1;
        var amountColIdx = myNumbers.expenseAmountColumn - 1;

        for (var i = mStart; i <= mEnd; i++) {
            var sheet = ss.getSheets()[i];
            var descriptions = sheet
                .getRange(myNumbers.expenseFirstRow, myNumbers.expenseDescrColumn, numOfRows)
                .getValues()
                .flat();

            var types = sheet
                .getRange(myNumbers.expenseFirstRow, myNumbers.expenseTypeColumn, numOfRows)
                .getValues()
                .flat();

            var existingIndex = -1;
            var isUpdateSimilar = actionType && actionType.indexOf('_update_similar|') === 0;
            var isAddToExisting = (actionType === '_add_to_existing');
            var targetNameForUpdate = isUpdateSimilar ? actionType.split('|')[1] : null;

            if (actionType !== '_add_new') {
                if (actionType === '_update' || isAddToExisting) {
                    // 1. Exact name + type match
                    for (var k = 0; k < descriptions.length; k++) {
                        var dStr = (descriptions[k] || '').toString().trim().toLowerCase();
                        var tStr = (types[k] || '').toString().trim().toLowerCase();
                        if (dStr === newExpenseItem.toLowerCase().trim() && tStr === newExpenseType.toLowerCase().trim()) {
                            existingIndex = k;
                            break;
                        }
                    }
                    // 2. Name-only match (capacity-full fallback)
                    if (existingIndex === -1 && isAddToExisting) {
                        for (var k = 0; k < descriptions.length; k++) {
                            var dStr = (descriptions[k] || '').toString().trim().toLowerCase();
                            if (dStr === newExpenseItem.toLowerCase().trim()) {
                                existingIndex = k;
                                break;
                            }
                        }
                    }
                    // 3. Type-only match (capacity-full fallback)
                    if (existingIndex === -1 && isAddToExisting) {
                        for (var k = 0; k < descriptions.length; k++) {
                            var tStr = (types[k] || '').toString().trim().toLowerCase();
                            if (tStr === newExpenseType.toLowerCase().trim()) {
                                existingIndex = k;
                                break;
                            }
                        }
                    }
                    // 4. Last occupied row (capacity-full last resort)
                    if (existingIndex === -1 && isAddToExisting) {
                        for (var k = descriptions.length - 1; k >= 0; k--) {
                            if ((descriptions[k] || '').toString().trim() !== '') {
                                existingIndex = k;
                                break;
                            }
                        }
                    }
                } else if (isUpdateSimilar) {
                    for (var k = 0; k < descriptions.length; k++) {
                        var dStr = (descriptions[k] || '').toString().trim().toLowerCase();
                        var tStr = (types[k] || '').toString().trim().toLowerCase();
                        if (dStr === targetNameForUpdate.toLowerCase().trim() && tStr === newExpenseType.toLowerCase().trim()) {
                            existingIndex = k;
                            break;
                        }
                    }
                } else {
                    for (var k = 0; k < descriptions.length; k++) {
                        var dStr = (descriptions[k] || '').toString().trim().toLowerCase();
                        if (dStr === newExpenseItem.toLowerCase().trim()) {
                            existingIndex = k;
                            break;
                        }
                    }
                }
            }

            if (existingIndex !== -1) {
                var row = existingIndex + myNumbers.expenseFirstRow;

                if (actionType === '_update' || isUpdateSimilar || isAddToExisting) {
                    // Accumulate amount
                    if (amount !== -1) {
                        _appendAmountToCell(sheet.getRange(row, myNumbers.expenseAmountColumn), amount);
                    }

                    if (isUpdateSimilar) {
                        var currentName = sheet.getRange(row, myNumbers.expenseDescrColumn).getValue();
                        sheet.getRange(row, myNumbers.expenseDescrColumn).setValue(currentName + ', ' + newExpenseItem);
                    }

                    // Accumulate who-pays columns
                    if (amount !== -1) {
                        if (paidByIndex == 1) {
                            var p1 = sheet.getRange(row, myNumbers.expenseSecondPayColumn).getValue();
                            sheet.getRange(row, myNumbers.expenseSecondPayColumn).setValue((parseFloat(p1) || 0) + amount);
                        } else if (paidByIndex == 2) {
                            var p2 = sheet.getRange(row, myNumbers.expenseFirstPayColumn).getValue();
                            sheet.getRange(row, myNumbers.expenseFirstPayColumn).setValue((parseFloat(p2) || 0) + amount);
                        }
                    }

                    sheet.getRange(row, myNumbers.expensePAPColumn).setValue(pap ? 'PAP' : '');
                    sheet.getRange(row, myNumbers.expencePeriodColumn).setValue(expensePeriod);
                    sheet.getRange(row, myNumbers.expenceSplitColumn).setValue(split ? 'Y' : 'N');
                    sheet.getRange(row, myNumbers.expensePaidColumn).setValue(paid ? 'Y' : '');
                    sheet.getRange(row, myNumbers.expenseDateColumn).setValue(new Date());

                } else {
                    sheet.getRange(row, myNumbers.expenseFirstPayColumn, 1, 2).clearContent();

                    if (amount !== -1) {
                        sheet.getRange(row, myNumbers.expenseAmountColumn).setValue(amount);
                        if (paidByIndex == 1) sheet.getRange(row, myNumbers.expenseSecondPayColumn).setValue(amount);
                        if (paidByIndex == 2) sheet.getRange(row, myNumbers.expenseFirstPayColumn).setValue(amount);
                    }

                    sheet.getRange(row, myNumbers.expenseTypeColumn).setValue(newExpenseType);
                    sheet.getRange(row, myNumbers.expensePAPColumn).setValue(pap ? 'PAP' : '');
                    sheet.getRange(row, myNumbers.expencePeriodColumn).setValue(expensePeriod);
                    sheet.getRange(row, myNumbers.expenceSplitColumn).setValue(split ? 'Y' : 'N');
                    sheet.getRange(row, myNumbers.expensePaidColumn).setValue(paid ? 'Y' : '');
                    sheet.getRange(row, myNumbers.expenseDateColumn).setValue(new Date());
                }

            } else {
                var expenseData = sheet
                    .getRange(myNumbers.expenseFirstRow, 1, numOfRows, myNumbers.expenseAmountColumn)
                    .getValues();
                var inserted = false;

                for (var j = 0; j < numOfRows; j++) {
                    var rowData = expenseData[j];
                    if ((rowData[0] === '' || rowData[0] == null) &&
                        (rowData[amountColIdx] === '' || rowData[amountColIdx] == null)) {
                        var newRow = j + myNumbers.expenseFirstRow;

                        sheet.getRange(newRow, myNumbers.expenseDescrColumn).setValue(newExpenseItem);
                        sheet.getRange(newRow, myNumbers.expenseTypeColumn).setValue(newExpenseType);

                        if (amount !== -1) {
                            sheet.getRange(newRow, myNumbers.expenseAmountColumn).setValue(amount);
                            if (paidByIndex == 1) sheet.getRange(newRow, myNumbers.expenseSecondPayColumn).setValue(amount);
                            if (paidByIndex == 2) sheet.getRange(newRow, myNumbers.expenseFirstPayColumn).setValue(amount);
                        }

                        sheet.getRange(newRow, myNumbers.expensePAPColumn).setValue(pap ? 'PAP' : '');
                        sheet.getRange(newRow, myNumbers.expencePeriodColumn).setValue(expensePeriod);
                        sheet.getRange(newRow, myNumbers.expenceSplitColumn).setValue(split ? 'Y' : 'N');
                        sheet.getRange(newRow, myNumbers.expensePaidColumn).setValue(paid ? 'Y' : '');
                        sheet.getRange(newRow, myNumbers.expenseDateColumn).setValue(new Date());

                        inserted = true;
                        break;
                    }
                }

                if (!inserted) {
                    return { success: false, message: 'No space to add expense in ' + _monthName(i) + '.' };
                }
            }
        }

        var label = mode === 'rm'
            ? 'from ' + _monthName(mStart) + ' through December'
            : 'in ' + _monthName(mStart);
        return { success: true, message: '"' + newExpenseItem + '" added ' + label + '.' };

    } catch (err) {
        Logger.log(err);
        return { success: false, message: 'Error: ' + err.toString() };
    }
}

// ============================================================================
// My Home — Dashboard config read/write
// ============================================================================

/**
 * Reads household configuration from the Dashboard sheet (sheet index 0).
 * @returns {{success:boolean, address:string, sp1Name:string, sp2Name:string,
 *            sp1Email:string, sp2Email:string,
 *            sp1Balance:number, sp2Balance:number,
 *            sp1Split:number, sp2Split:number}}
 */
function getHomeConfig() {
    try {
        var n = new staticNumbers();
        var dash = _getSpreadsheet().getSheets()[0];

        var address = dash.getRange(n.dashAddressRow, n.dashAddressColumn).getValue();
        var sp1Name = dash.getRange(n.dashNamesRow, n.dashSpouse1NameColumn).getValue();
        var sp2Name = dash.getRange(n.dashNamesRow, n.dashSpouse2NameColumn).getValue();
        var sp1Email = dash.getRange(n.dashEmailsRow, n.dashSpouse1NameColumn).getValue();
        var sp2Email = dash.getRange(n.dashEmailsRow, n.dashSpouse2NameColumn).getValue();
        var sp1Balance = dash.getRange(n.dashBalancesRow, n.dashSpouse1NameColumn).getValue();
        var sp2Balance = dash.getRange(n.dashBalancesRow, n.dashSpouse2NameColumn).getValue();
        var sp1Split = dash.getRange(n.dashSplitRow, n.dashSp1SplitColumn).getValue();
        var sp2Split = dash.getRange(n.dashSplitRow, n.dashSp2SplitColumn).getValue();

        return {
            success: true,
            address: address ? address.toString() : '',
            sp1Name: sp1Name ? sp1Name.toString() : '',
            sp2Name: sp2Name ? sp2Name.toString() : '',
            sp1Email: sp1Email ? sp1Email.toString() : '',
            sp2Email: sp2Email ? sp2Email.toString() : '',
            sp1Balance: parseFloat(sp1Balance) || 0,
            sp2Balance: parseFloat(sp2Balance) || 0,
            sp1Split: parseFloat(sp1Split) * 100 || 0,
            sp2Split: parseFloat(sp2Split) * 100 || 0
        };
    } catch (err) {
        Logger.log(err);
        return { success: false, message: err.toString() };
    }
}

/**
 * Writes household configuration back to the Dashboard sheet.
 * @param {{address, sp1Name, sp2Name, sp1Email, sp2Email,
 *          sp1Balance, sp2Balance, sp1Split, sp2Split}} data
 * @returns {{success:boolean, message:string}}
 */
function saveHomeConfig(data) {
    try {
        var n = new staticNumbers();
        var dash = _getSpreadsheet().getSheets()[0];

        // Validate splits
        var s1 = parseFloat(data.sp1Split);
        var s2 = parseFloat(data.sp2Split);
        if (isNaN(s1) || isNaN(s2) || Math.abs(s1 + s2 - 100) > 0.01) {
            return { success: false, message: 'Split percentages must sum to exactly 100%.' };
        }

        dash.getRange(n.dashAddressRow, n.dashAddressColumn).setValue(data.address || '');
        dash.getRange(n.dashNamesRow, n.dashSpouse1NameColumn).setValue(data.sp1Name || '');
        dash.getRange(n.dashNamesRow, n.dashSpouse2NameColumn).setValue(data.sp2Name || '');
        dash.getRange(n.dashEmailsRow, n.dashSpouse1NameColumn).setValue(data.sp1Email || '');
        dash.getRange(n.dashEmailsRow, n.dashSpouse2NameColumn).setValue(data.sp2Email || '');
        dash.getRange(n.dashBalancesRow, n.dashSpouse1NameColumn).setValue(parseFloat(data.sp1Balance) || 0);
        dash.getRange(n.dashBalancesRow, n.dashSpouse2NameColumn).setValue(parseFloat(data.sp2Balance) || 0);
        dash.getRange(n.dashSplitRow, n.dashSp1SplitColumn).setValue(s1 / 100);
        dash.getRange(n.dashSplitRow, n.dashSp2SplitColumn).setValue(s2 / 100);

        // Propagate to monthly config rows from current month forward
        var sheets = _getSpreadsheet().getSheets();
        var currentMonthIndex = new Date().getMonth() + 1; // 1 = January = sheet index 1
        for (var i = currentMonthIndex; i <= 12; i++) {
            var monthSheet = sheets[i];
            if (monthSheet) {
                monthSheet.getRange(n.monthSplitConfigRow, n.expenceSplit1Column).setValue(s1 / 100);
                monthSheet.getRange(n.monthSplitConfigRow, n.expenceSplit2Column).setValue(s2 / 100);
            }
        }

        return { success: true, message: 'Home configuration saved.' };
    } catch (err) {
        Logger.log(err);
        return { success: false, message: 'Error saving: ' + err.toString() };
    }
}
