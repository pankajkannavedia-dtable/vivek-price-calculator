/**
 * ============================================================================
 *  PRICE CALCULATOR — Backend (Code.gs)
 *  Reads directly from PRICE_CALCULATOR_BACKEND_SHEET
 * ============================================================================
 */

// ADMIN_EMAILS retired — admin status now comes from AUTH_USER_ACCESS + AUTH_ROLES
// (a role whose AUTH_ROLES.IS_SYSTEM_ADMIN = TRUE, e.g. PRICE_CALC_ADMIN).
function _isAdminEmail(email) {
    if (!email) return false;
    const emailLc = String(email).toLowerCase().trim();
    const access = _authSheetRows('AUTH_USER_ACCESS');
    const roles = _authSheetRows('AUTH_ROLES');
    const adminRoleIds = roles
        .filter(r => String(r.SYSTEM_ID || '').trim().toUpperCase() === AUTH_SYSTEM_ID && r.IS_SYSTEM_ADMIN === true)
        .map(r => String(r.ROLE_ID || '').trim());
    return access.some(a =>
        String(a.EMAIL || '').toLowerCase().trim() === emailLc
        && String(a.SYSTEM_ID || '').trim().toUpperCase() === AUTH_SYSTEM_ID
        && String(a.STATUS || '').toUpperCase() === 'ACTIVE'
        && adminRoleIds.includes(String(a.ROLE_ID || '').trim())
    );
}

// ═══════════════════════════════════════════════════════════════════════════
//  LOGIN / SSO — identity source only. Role/permission logic below
//  (ADMIN_EMAILS, STAFF_PERMISSIONS) is unchanged.
// ═══════════════════════════════════════════════════════════════════════════
const AUTH_SHEET_ID = '1i6HBTqGBdfNYPJUTQdYXxwOYnpq-9rNzzTR-bSHo2Kk';
const AUTH_SYSTEM_ID = 'PRICE_CALC';
const SESSION_TTL_SECONDS = 21600; // 6 hours — CacheService's max

let _AUTH_SS_CACHE = null;
function _authSS() {
    if (_AUTH_SS_CACHE === null) {
        try { _AUTH_SS_CACHE = SpreadsheetApp.openById(AUTH_SHEET_ID); }
        catch (e) { _AUTH_SS_CACHE = false; }
    }
    return _AUTH_SS_CACHE || null;
}

function _authSheetRows(name) {
    const ss = _authSS();
    if (!ss) return [];
    const sh = ss.getSheetByName(name);
    if (!sh) return [];
    const data = sh.getDataRange().getValues();
    if (data.length < 2) return [];
    const headers = data.shift().map(h => String(h).trim());
    return data.filter(r => r.some(c => c !== '' && c !== null)).map(r => {
        const obj = {};
        headers.forEach((h, i) => { obj[h] = r[i]; });
        return obj;
    });
}

function _authLog(email, action, detail, result) {
    try {
        const ss = _authSS();
        if (!ss) return;
        const sh = ss.getSheetByName('AUTH_LOG');
        if (!sh) return;
        sh.appendRow([new Date(), email || '', AUTH_SYSTEM_ID, action, detail || '', result]);
    } catch (e) { /* logging must never break login */ }
}

function _newSessionToken(email) {
    const token = Utilities.getUuid();
    CacheService.getScriptCache().put('pc_session_' + token, email, SESSION_TTL_SECONDS);
    return token;
}

// Resolves the logged-in email from a session token; falls back to the Google
// account identity if none is supplied, so any missed call site degrades safely.
function _resolveEmail(sessionToken) {
    if (sessionToken) {
        const cached = CacheService.getScriptCache().get('pc_session_' + sessionToken);
        if (cached) return cached;
    }
    return (Session.getActiveUser().getEmail() || '').toLowerCase().trim();
}

// Client calls this right after page load if a Hub SSO token (?token=...) is present.
function loginWithSsoToken(ssoToken) {
    if (!ssoToken) return { ok: false, error: 'No token provided.' };
    const rows = _authSheetRows('AUTH_SSO_TOKENS');
    const now = new Date();
    const row = rows.find(r => String(r.TOKEN || '').trim() === String(ssoToken).trim()
        && String(r.SYSTEM_ID || '').trim().toUpperCase() === AUTH_SYSTEM_ID
        && r.USED !== true);
    if (!row) { _authLog('', 'SSO_LOGIN', 'Token not found or already used', 'FAIL'); return { ok: false, error: 'This login link is invalid or has already been used.' }; }
    const expires = row.EXPIRES_AT instanceof Date ? row.EXPIRES_AT : new Date(row.EXPIRES_AT);
    if (expires && now > expires) { _authLog(row.EMAIL, 'SSO_LOGIN', 'Token expired', 'FAIL'); return { ok: false, error: 'This login link has expired. Please go back to the Hub and try again.' }; }
    try {
        const ss = _authSS();
        const sh = ss.getSheetByName('AUTH_SSO_TOKENS');
        const data = sh.getDataRange().getValues();
        const headers = data[0].map(h => String(h).trim());
        const tokenCol = headers.indexOf('TOKEN');
        const usedCol = headers.indexOf('USED');
        for (let i = 1; i < data.length; i++) {
            if (String(data[i][tokenCol] || '').trim() === String(ssoToken).trim()) {
                sh.getRange(i + 1, usedCol + 1).setValue(true);
                break;
            }
        }
    } catch (e) { /* non-fatal */ }
    const email = String(row.EMAIL || '').toLowerCase().trim();
    const sessionToken = _newSessionToken(email);
    _authLog(email, 'SSO_LOGIN', 'Via Hub handoff', 'OK');
    return { ok: true, sessionToken: sessionToken, email: email };
}

// Client calls this from the manual login form (direct access, no Hub token).
function loginWithCredentials(identifier, password) {
    const idNorm = String(identifier || '').trim().toLowerCase();
    if (!idNorm || !password) return { ok: false, error: 'Please enter your email/User ID and password.' };
    const users = _authSheetRows('AUTH_USERS');
    const user = users.find(u =>
        (String(u.EMAIL || '').toLowerCase().trim() === idNorm || String(u.USER_ID || '').toLowerCase().trim() === idNorm)
        && String(u.STATUS || '').toUpperCase() === 'ACTIVE'
    );
    if (!user || String(user.PASSWORD || '') !== String(password)) {
        _authLog(idNorm, 'LOGIN', 'Invalid credentials', 'FAIL');
        return { ok: false, error: 'Incorrect email/User ID or password.' };
    }
    const access = _authSheetRows('AUTH_USER_ACCESS');
    const hasAccess = access.some(a =>
        String(a.USER_ID || '').trim() === String(user.USER_ID || '').trim()
        && String(a.SYSTEM_ID || '').trim().toUpperCase() === AUTH_SYSTEM_ID
        && String(a.STATUS || '').toUpperCase() === 'ACTIVE'
    );
    if (!hasAccess) {
        _authLog(user.EMAIL, 'LOGIN', 'No PRICE_CALC access grant', 'FAIL');
        return { ok: false, error: 'Your account does not have access to Price Calculator. Contact an administrator.' };
    }
    const email = String(user.EMAIL || '').toLowerCase().trim();
    const sessionToken = _newSessionToken(email);
    _authLog(email, 'LOGIN', 'Direct login', 'OK');
    return { ok: true, sessionToken: sessionToken, email: email };
}

// Client calls this on page load if a session token is already stored locally.
function validateSession(sessionToken) {
    if (!sessionToken) return { ok: false };
    const email = CacheService.getScriptCache().get('pc_session_' + sessionToken);
    if (!email) return { ok: false };
    return { ok: true, email: email };
}

function logout(sessionToken) {
    if (sessionToken) { try { CacheService.getScriptCache().remove('pc_session_' + sessionToken); } catch (e) { } }
    return { ok: true };
}

const QUOTATION_FOLDER_ID = "1bGHDO2yOWrsn31hiSioRoSnsMOLWXrcH";
const QUOTATION_SHEET_NAME = "QUOTATIONS";
const PERMISSIONS_SHEET = 'STAFF_PERMISSIONS';

const SHEETS = {
    INVENTORY: 'INVENTORY_CURRENT_STOCK',
    CLIENTS: 'MASTER_CLIENTS',
    SALES: 'SALES_ORDERS',
    PURCHASES: 'PURCHASE_ORDERS',
    FREQ_BOUGHT: 'FREQUENTLY_BOUGHT_ITEMS',
    FREQ_PURCHASED: 'FREQUENTLY_PURCHASED_ITEMS',
    HISTORICAL: 'HISTORICAL_ORDERS',
    TALLY: 'TALLY_DESCRIPTION'
};

const CATEGORY_MAP = {
    'LDPE STRETCH FILM ROLLS': { sheet: 'STRETCH_FILM', handler: 'stretchFilm' },
    'MULTILAYER': { sheet: 'MULTILAYER', handler: 'multilayer' },
    'HM': { sheet: 'HM', handler: 'hm' },
    'PP': { sheet: 'PP', handler: 'pp' },
    'PVC SHRINK': { sheet: 'PVC_SHRINK', handler: 'pvcShrink' },
    'PVC_SHRINK': { sheet: 'PVC_SHRINK', handler: 'pvcShrink' },
    'PP WOVEN FABRIC': { sheet: 'PP_WOVEN_FABRICS', handler: 'ppWovenFabric' },
    'PP WOVEN FABRICS': { sheet: 'PP_WOVEN_FABRICS', handler: 'ppWovenFabric' },
    'PP_WOVEN_FABRICS': { sheet: 'PP_WOVEN_FABRICS', handler: 'ppWovenFabric' },
    'GARBAGE BAGS': { sheet: 'GARBAGE_BAGS', handler: 'garbageBags' },
    'GARBAGE_BAGS': { sheet: 'GARBAGE_BAGS', handler: 'garbageBags' },
    'GARBAGE BAGS ON ROLLS': { sheet: 'GARBAGE_BAGS_TEAR_OFF_ROLLS', handler: 'garbageBagsTearOffRolls' },
    'GARBAGE_BAGS_ON_ROLLS': { sheet: 'GARBAGE_BAGS_TEAR_OFF_ROLLS', handler: 'garbageBagsTearOffRolls' },
    'BALE PATTI': { sheet: 'PP_STRAPPING_ROLLS', handler: 'ppStrappingRolls' },
    'CARRY BAG': { sheet: 'BIOCOMPOSTABLE_CARRY_BAG', handler: 'biocompostableCarryBag' },
    'LD_LDPE': { sheet: 'LD_LDPE', handler: 'hm' },
    'LD/LDPE': { sheet: 'LD_LDPE', handler: 'hm' },
    'LD / LDPE': { sheet: 'LD_LDPE', handler: 'hm' },
    'LDPE': { sheet: 'LD_LDPE', handler: 'hm' },
    'PP STRAPPING ROLLS': { sheet: 'PP_STRAPPING_ROLLS', handler: 'ppStrappingRolls' },
    'PP_STRAPPING_ROLLS': { sheet: 'PP_STRAPPING_ROLLS', handler: 'ppStrappingRolls' },
    'CORRUGATED BOXES': { sheet: 'CORRUGATED_BOXES', handler: 'corrugatedBoxes' },
    'CORRUGATED_BOXES': { sheet: 'CORRUGATED_BOXES', handler: 'corrugatedBoxes' },
    'EPE FOAM': { sheet: 'EPE_FOAM', handler: 'epeFoam' },
    'EPE_FOAM': { sheet: 'EPE_FOAM', handler: 'epeFoam' },
    'EPE LAMINATED': { sheet: 'EPE_LAMINATED', handler: 'epeLaminated' },
    'EPE_LAMINATED': { sheet: 'EPE_LAMINATED', handler: 'epeLaminated' },
    'MACHINES': { sheet: 'MACHINES', handler: 'machines' },
    'AIR BUBBLE': { sheet: 'AIR_BUBBLE', handler: 'airBubble' },
    'AIR_BUBBLE': { sheet: 'AIR_BUBBLE', handler: 'airBubble' },
    'BOPP CELLO TAPE': { sheet: '10 CARTONS', handler: 'boppCelloTape' },
    'BOPP_CELLO_TAPE': { sheet: '10 CARTONS', handler: 'boppCelloTape' }
};

const CATEGORY_EXTRA_INPUTS = {
    'MULTILAYER': [
        { key: 'incomingRate', label: 'Incoming Rate', required: true, hint: '' },
        { key: 'cylinderCost', label: 'Cylinder Cost', required: false, hint: '(one-time cost)' }
    ],
    'HM': [
        { key: 'incomingRate', label: 'Incoming Rate', required: true, hint: '' },
        {
            key: 'hasBaseColor', label: 'Has Base Color?',
            type: 'toggle', options: ['Yes', 'No'], defaultValue: 'Yes',
            required: true, hint: '',
            showWhenVariantPrinted: true
        },
        {
            key: 'numColors', label: 'Number of Colors',
            type: 'select', options: ['1', '2', '3', '4', '5', '6'],
            required: true, hint: '',
            info: 'How to count colors:<br>• Material with 2 colors in front and 2 colors at back → <b>4 color printing</b><br>• Material with 2 different colors in front only → <b>2 color printing</b><br>• Material with same color front and back → <b>2 color printing</b>',
            showWhenVariantPrinted: true
        },
        {
            key: 'dyeCost', label: 'Dye Cost', required: false, hint: '(one-time cost)',
            showWhenVariantPrinted: true
        }
    ]
};

['LD_LDPE', 'LD/LDPE', 'LD / LDPE', 'LDPE'].forEach(function (k) {
    CATEGORY_EXTRA_INPUTS[k] = CATEGORY_EXTRA_INPUTS['HM'];
});

CATEGORY_EXTRA_INPUTS['PP'] = [
    { key: 'incomingRate', label: 'Incoming Rate', required: true, hint: '' },
    {
        key: 'hasBaseColor', label: 'Has Base Color?',
        type: 'toggle', options: ['Yes', 'No'], defaultValue: 'Yes',
        required: true, hint: '',
        showWhenVariantPrinted: true
    },
    {
        key: 'numColors', label: 'Number of Colors',
        type: 'select', options: ['1', '2', '3', '4', '5', '6'],
        required: true, hint: '',
        info: 'How to count colors:<br>• Material with 2 colors in front and 2 colors at back → <b>4 color printing</b><br>• Material with 2 different colors in front only → <b>2 color printing</b><br>• Material with same color front and back → <b>2 color printing</b>',
        showWhenVariantPrinted: true
    },
    {
        key: 'dyeCost', label: 'Dye Cost', required: false, hint: '(one-time cost)',
        showWhenVariantPrinted: true
    }
];

const PVC_EXTRAS = [
    { key: 'incomingRate', label: 'Incoming Rate', required: true, hint: '' },
    {
        key: 'dyeCost', label: 'Dye Cost', required: false, hint: '(one-time cost)',
        showWhenVariantPrinted: true
    }
];
CATEGORY_EXTRA_INPUTS['PVC SHRINK'] = PVC_EXTRAS;
CATEGORY_EXTRA_INPUTS['PVC_SHRINK'] = PVC_EXTRAS;

['PP WOVEN FABRIC', 'PP WOVEN FABRICS', 'PP_WOVEN_FABRICS'].forEach(function (k) {
    CATEGORY_EXTRA_INPUTS[k] = PVC_EXTRAS;
});

const BIOCOMPOSTABLE_PRINTED_BRACKETS = ['50 KG', '100 KG', '150 KG', '200 KG', '300 KG', '400 KG+'];
CATEGORY_EXTRA_INPUTS['BIOCOMPOSTABLE_CARRY_BAG'] = [
    {
        key: 'hasBaseColor', label: 'Has Base Color?',
        type: 'toggle', options: ['Yes', 'No'], defaultValue: 'Yes',
        required: true, hint: '',
        showWhenVariantPrinted: true
    },
    {
        key: 'numColors', label: 'Number of Colors',
        type: 'select', options: ['1', '2', '3', '4', '5', '6'],
        required: true, hint: '',
        info: 'How to count colors:<br>• Material with 2 colors in front and 2 colors at back → <b>4 color printing</b><br>• Material with 2 different colors in front only → <b>2 color printing</b><br>• Material with same color front and back → <b>2 color printing</b>',
        showWhenVariantPrinted: true
    },
    // FIX: removed qtyBracket — auto-derived from top qty in handler
    {
        key: 'dyeCost', label: 'Dye Cost', required: false, hint: '(one-time cost)',
        showWhenVariantPrinted: true
    }
];

const PLASTIC_PRINTED_BRACKETS = ['50 KG', '100 KG', '200 KG', '500 KG', '1000 KG+'];

function getExtraInputs(sku) {
    const products = getProducts();
    const product = products.find(p => p.sku === sku);
    if (!product) return [];
    const cat = String(product.categoryMain || '').trim().toUpperCase();
    const variant = String(product.variantType || '').trim().toUpperCase();

    if (cat === 'GARBAGE BAGS' || cat === 'GARBAGE_BAGS') {
        if (_norm(product.categorySub) === 'garbage bags on rolls' ||
            _norm(product.categorySub) === 'garbage bag on rolls') {
            return [];
        }
        // COLORED/PLAIN maps to the Master sheet's "PLAIN / COLORED" column, whose
        // INCOMING is staff-entered (MANUAL) — always require the field for this variant.
        if (variant === 'COLORED' || variant === 'COLOURED' || variant.indexOf('PLAIN') !== -1) {
            return [{
                key: 'incomingRate', label: 'Incoming Rate', required: true,
                hint: '(enter incoming rate ₹/KG for this item)'
            }];
        }
        // BLACK now reads its real INCOMING from the size-mapped Master column
        // (35 X 45 (BLACK) / 38 X 45 (BLACK)) — never manual, so no input needed.
        if (variant === 'BLACK') return [];
        const skuUpper = String(product.sku || '').toUpperCase().trim();
        const sheetName = 'GARBAGE_BAGS';
        const found = _findGarbageBagSellingPrice(sheetName, variant, skuUpper) != null;
        if (found) return [];
        return [{
            key: 'incomingRate', label: 'Incoming Rate', required: true,
            hint: '(enter incoming rate ₹/KG for this item)'
        }];
    }

    if (cat === 'PP STRAPPING ROLLS' || cat === 'PP_STRAPPING_ROLLS' || cat === 'BALE PATTI') {
        // FIX: removed qtyRolls duplicate — use top qty input. MOQ enforced in handler.
        return [];
    }

    if (cat === 'GARBAGE BAGS ON ROLLS' || cat === 'GARBAGE_BAGS_ON_ROLLS') {
        return []; // no extras needed — size comes from categorySub
    }

    if (cat === 'BOPP CELLO TAPE' || cat === 'BOPP_CELLO_TAPE') {
        const detectedRaw = String(product.variantType || product.categorySub || '').trim();
        const detected = _boppNormalizeVariant(detectedRaw) || detectedRaw;
        const termsInfo = detected ? _boppTermsReadAll(detected) : { error: true };
        const cylinderApplies = !termsInfo.error && termsInfo.cylinderManual;

        const fields = [
            {
                key: 'boppDetectedVariant', label: 'Tape Variant (auto-detected)',
                type: 'readonly_display',
                value: detected || '(not detected — check inventory)',
                hint: 'Read from inventory. Update Variant_Type if wrong.'
            },
            {
                key: 'boppWidth', label: 'Width',
                type: 'select',
                options: ['1" / 24mm', '1.5" / 36mm', '2" / 48mm', '2.5" / 60mm', '3" / 72mm', '4" / 96mm'],
                required: true, hint: ''
            },
            {
                key: 'boppLength', label: 'Length (metres)',
                type: 'number',
                required: true,
                hint: 'e.g. 60 for 60 metres'
            },
            {
                key: 'boppMicron', label: 'Micron',
                type: 'select',
                options: ['40', '41', '42', '43', '45', '46', '48', '50'],
                required: false, defaultValue: '45',
                hint: 'Leave unset (qty 0) to see the full rate chart for every micron'
            },
            {
                key: 'customerRatePct', label: 'Customer Rate %',
                type: 'number',
                required: false,
                hint: 'e.g. 40 → Automated Rate ₹100 becomes ₹140. Leave blank for no markup.'
            }
        ];

        if (cylinderApplies) {
            fields.push({
                key: 'cylinderCost', label: 'Cylinder Cost (one-time, optional)',
                type: 'number',
                required: false,
                hint: '(leave blank if no cylinder charge this order)'
            });
        }

        return fields;
    }

    if (cat === 'EPE FOAM' || cat === 'EPE_FOAM') {
        // Master column is "ROLL FORM" / "SHEET FORM", matched from Category_Sub.
        const formE = _epeForm(product);
        if (!formE) return [];
        const colNameE = formE.colName;
        const mIncE = _masterGetValue('EPE_FOAM', 'INCOMING', colNameE);
        const sheetHasIncoming = mIncE.ok && !isNaN(Number(mIncE.value)) && Number(mIncE.value) > 0;
        if (sheetHasIncoming) return [];
        return [
            {
                key: 'incomingRate', label: 'Incoming Rate', required: true,
                hint: '(sheet INCOMING is MANUAL — please type)'
            }
        ];
    }

    if (cat === 'CARRY BAG') {
        const sub = _norm(product.categorySub);
        let subKey = null;
        if (sub.indexOf('bio') === 0 || sub.indexOf('compostable') >= 0 ||
            sub.indexOf('biodegradable') >= 0) {
            subKey = 'BIOCOMPOSTABLE_CARRY_BAG';
        } else if (sub === 'plastic carry bag' || sub.indexOf('plastic') >= 0) {
            const v = _normTight(variant);
            if (v === 'printed') {
                // FIX: always lock from inventory — blank/NO → 'No', YES → 'Yes'
                const _bcVal = (_normTight(product.baseColor) === 'yes') ? 'Yes' : 'No';
                const hasBaseField = { key: 'hasBaseColor', label: 'Has Base Color (from inventory)', type: 'readonly_display', value: _bcVal, defaultValue: _bcVal };
                const numColorsField = product.numberOfColors > 0
                    ? { key: 'numColors', label: 'Number of Colors (auto from inventory)', type: 'readonly_display', value: String(product.numberOfColors), defaultValue: String(product.numberOfColors) }
                    : { key: 'numColors', label: 'Number of Colors', type: 'select', options: ['1', '2', '3', '4', '5', '6'], required: true, hint: '', info: 'How to count colors:<br>• Material with 2 colors in front and 2 colors at back → <b>4 color printing</b><br>• Material with 2 different colors in front only → <b>2 color printing</b><br>• Material with same color front and back → <b>2 color printing</b>' };
                return [hasBaseField, numColorsField,
                    // FIX: removed qtyBracket — auto-derived from top qty in handler
                    { key: 'dyeCost', label: 'Dye Cost', required: false, hint: '(one-time cost)' }
                ];
            }
            if (v === 'garmentbag') {
                return [{ key: 'incomingRate', label: 'Incoming Rate', required: true, hint: '' }];
            }
            return [];
        }
        if (!subKey) return [];

        const list = (CATEGORY_EXTRA_INPUTS[subKey] || []).filter(x => {
            if (x.showWhenVariantPrinted) return variant === 'PRINTED';
            if (x.showWhenVariantPlain) return variant === 'PLAIN';
            return true;
        });
        return list.map(x => {
            if (x.key === 'numColors' && product.numberOfColors > 0) {
                return { key: 'numColors', label: 'Number of Colors (auto from inventory)', type: 'readonly_display', value: String(product.numberOfColors), defaultValue: String(product.numberOfColors) };
            }
            if (x.key === 'hasBaseColor') {
                const val = (_normTight(product.baseColor) === 'yes') ? 'Yes' : 'No'; // always lock
                return { key: 'hasBaseColor', label: 'Has Base Color (auto from inventory)', type: 'readonly_display', value: val, defaultValue: val };
            }
            return x;
        });
    }

    const all = CATEGORY_EXTRA_INPUTS[cat] || [];
    // For HM / LD_LDPE aliases only: a PRINTED item flagged isNewProduct skips
    // quantity, so base/additional colour inputs aren't collected either — the
    // chart excludes that cost and shows it as a note instead (see calculatePrice).
    const HM_LIKE_CATS = ['HM', 'LD_LDPE', 'LD/LDPE', 'LD / LDPE', 'LDPE'];
    const skipColorFields = (variant === 'PRINTED' && product.isNewProduct && HM_LIKE_CATS.indexOf(cat) !== -1);
    const filtered = all.filter(x => {
        if (skipColorFields && (x.key === 'hasBaseColor' || x.key === 'numColors')) return false;
        if (x.showWhenVariantPrinted) return variant === 'PRINTED';
        if (x.showWhenVariantPlain) return variant === 'PLAIN';
        return true;
    });

    return filtered.map(x => {
        if (x.key === 'numColors' && product.numberOfColors > 0) {
            return {
                key: 'numColors', label: 'Number of Colors (auto from inventory)',
                type: 'readonly_display',
                value: String(product.numberOfColors),
                defaultValue: String(product.numberOfColors)
            };
        }
        if (x.key === 'hasBaseColor' && product.baseColor !== '') {
            const val = _normTight(product.baseColor) === 'no' ? 'No' : 'Yes';
            return {
                key: 'hasBaseColor', label: 'Has Base Color (auto from inventory)',
                type: 'readonly_display',
                value: val,
                defaultValue: val
            };
        }
        return x;
    });
}

// ─── WEB APP ENTRY ────────────────────────────────────────────────────────────

function doGet(e) {
    // Capture the incoming ?sso=... token here, server-side, before Apps Script's
    // own OAuth-consent redirect can strip it from the URL the browser ends up on.
    const ssoTokenFromUrl = (e && e.parameter && e.parameter.sso) ? String(e.parameter.sso) : '';
    const tmpl = HtmlService.createTemplateFromFile('Index');
    tmpl.initialSsoToken = ssoTokenFromUrl;
    return tmpl.evaluate()
        .setTitle('Price Calculator')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
        .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(filename) {
    return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ─── ROLE / IDENTITY ──────────────────────────────────────────────────────────

function getCurrentUser(sessionToken) {
    const email = _resolveEmail(sessionToken);
    const isAdmin = _isAdminEmail(email);
    return {
        email: email || 'unknown',
        role: isAdmin ? 'admin' : 'staff',
        isAdmin: isAdmin,
        permissions: _getUserPermissions(email)
    };
}

// ─── STAFF PERMISSIONS ────────────────────────────────────────────────────────

const PERMISSION_FEATURES = [
    { key: 'current_stock', label: 'Current Stock value' },
    { key: 'last_3_sales', label: 'Last 3 Sales of this SKU' },
    { key: 'last_3_sales_to_party', label: 'Last 3 Sales (filtered to party)' },
    { key: 'last_3_purchases', label: 'Last 3 Purchases of this SKU' },
    { key: 'rate_buildup', label: 'Rate Build-Up panel (right side)' },
    { key: 'incoming_rate', label: 'Incoming Rate row in Build-Up' },
    { key: 'so_po_tally', label: 'SO Description / PO Description / Tally Alias' },
    { key: 'photos', label: 'Product photos in center' },
    { key: 'packing_identity', label: 'Packing / Identity 1 / Identity 2' },
    { key: 'category_variant', label: 'Category / Sub / Variant in left panel' },
    { key: 'one_time_card', label: 'Cylinder Cost one-time card' },
    { key: 'payment_terms_change', label: 'Can change Payment Terms (else PROFORMA only)' },
    { key: 'rate_override', label: 'Can override the calculated rate' },
    { key: 'qty_change_after_gen', label: 'Can change Qty after generating' },
    { key: 'party_history_section', label: 'Party History details card' }
];


function _getUserPermissions(email) {
    const all = {};
    PERMISSION_FEATURES.forEach(f => { all[f.key] = true; });
    const emailLc = String(email || '').toLowerCase().trim();
    if (_isAdminEmail(emailLc)) {
        return all;
    }
    try {
        const ss = _ss();
        let sheet = ss.getSheetByName(PERMISSIONS_SHEET);
        if (!sheet) { _setupPermissionsSheet(); return all; }
        const data = sheet.getDataRange().getValues();
        if (!data || data.length < 2) return all;
        const headers = data[0].map(h => String(h || '').toLowerCase().trim());
        let userCol = -1;
        for (let c = 2; c < headers.length; c++) {
            if (headers[c] === emailLc) { userCol = c; break; }
        }
        if (userCol === -1) return all;
        const result = {};
        PERMISSION_FEATURES.forEach(f => { result[f.key] = true; });
        for (let r = 1; r < data.length; r++) {
            const featureKey = String(data[r][0] || '').trim();
            if (!featureKey) continue;
            const cell = data[r][userCol];
            let allow = true;
            if (cell === false) allow = false;
            else if (cell === 0) allow = false;
            else {
                const s = String(cell || '').toLowerCase().trim();
                if (s === 'false' || s === 'no' || s === '0') allow = false;
            }
            result[featureKey] = allow;
        }
        return result;
    } catch (e) { return all; }
}

function _setupPermissionsSheet() {
    const ss = _ss();
    let sheet = ss.getSheetByName(PERMISSIONS_SHEET);
    if (sheet) return;
    sheet = ss.insertSheet(PERMISSIONS_SHEET);
    // Admin emails now come from AUTH_USER_ACCESS/AUTH_ROLES rather than a hardcoded list;
    // this sheet's admin columns are seeded from whoever currently holds an admin role.
    const access = _authSheetRows('AUTH_USER_ACCESS');
    const roles = _authSheetRows('AUTH_ROLES');
    const adminRoleIds = roles
        .filter(r => String(r.SYSTEM_ID || '').trim().toUpperCase() === AUTH_SYSTEM_ID && r.IS_SYSTEM_ADMIN === true)
        .map(r => String(r.ROLE_ID || '').trim());
    const currentAdminEmails = [...new Set(access
        .filter(a => String(a.SYSTEM_ID || '').trim().toUpperCase() === AUTH_SYSTEM_ID
            && String(a.STATUS || '').toUpperCase() === 'ACTIVE'
            && adminRoleIds.includes(String(a.ROLE_ID || '').trim()))
        .map(a => String(a.EMAIL || '').toLowerCase().trim())
        .filter(Boolean))];
    const headers = ['Feature Key', 'Description'].concat(currentAdminEmails);
    const rows = [headers];
    PERMISSION_FEATURES.forEach(f => {
        const row = [f.key, f.label];
        currentAdminEmails.forEach(_ => row.push(true));
        rows.push(row);
    });
    sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
    sheet.getRange(1, 1, 1, headers.length)
        .setFontWeight('bold').setBackground('#567c8e').setFontColor('#ffffff');
    sheet.setColumnWidth(1, 200); sheet.setColumnWidth(2, 360);
    for (let c = 3; c <= headers.length; c++) sheet.setColumnWidth(c, 220);
    sheet.setFrozenRows(1); sheet.setFrozenColumns(2);
    const noteRow = rows.length + 2;
    sheet.getRange(noteRow, 1).setValue(
        'INSTRUCTIONS: Add staff emails as new columns to the right (col C onward). ' +
        'Set each feature cell to TRUE (allowed) or FALSE (hidden). Blank = allowed by default. ' +
        'Admin access is now managed in AUTH_USER_ACCESS / AUTH_ROLES (Doer_ID_Password sheet), not this file — ' +
        'anyone with a PRICE_CALC role where AUTH_ROLES.IS_SYSTEM_ADMIN = TRUE always sees everything regardless of this sheet.'
    );
    sheet.getRange(noteRow, 1).setFontStyle('italic').setFontColor('#3d5d6e')
        .setBackground('#eaf1f5').setWrap(true);
    sheet.setRowHeight(noteRow, 60);
}

function setupPermissionsSheet() {
    const ss = _ss();
    let sheet = ss.getSheetByName(PERMISSIONS_SHEET);
    if (!sheet) {
        _setupPermissionsSheet();
        return 'Created STAFF_PERMISSIONS sheet with ' + PERMISSION_FEATURES.length + ' features.';
    }
    const data = sheet.getDataRange().getValues();
    const looksBroken = !data || data.length === 0 || !data[0] || data[0].length === 0 ||
        String(data[0][0] || '').trim().toLowerCase() !== 'feature key';
    if (looksBroken) {
        ss.deleteSheet(sheet);
        _setupPermissionsSheet();
        return 'Found broken STAFF_PERMISSIONS sheet — rebuilt from scratch.';
    }
    const existingKeys = new Set();
    for (let r = 1; r < data.length; r++) {
        const k = String(data[r][0] || '').trim();
        if (k) existingKeys.add(k);
    }
    const missing = PERMISSION_FEATURES.filter(f => !existingKeys.has(f.key));
    if (missing.length === 0) return 'Sheet already up to date — no new features to add.';
    const numCols = data[0].length;
    const newRows = missing.map(f => {
        const row = [f.key, f.label];
        for (let c = 2; c < numCols; c++) row.push(true);
        return row;
    });
    sheet.getRange(data.length + 1, 1, newRows.length, numCols).setValues(newRows);
    return 'Added ' + missing.length + ' new feature row(s) to STAFF_PERMISSIONS.';
}

// ─── GENERIC SHEET READER ─────────────────────────────────────────────────────


let _SS_CACHE = null;
function _ss() {
    if (!_SS_CACHE) {
        _SS_CACHE = SpreadsheetApp.getActiveSpreadsheet();
    }
    return _SS_CACHE;
}

const _SHEET_CACHE = {};
function _readSheet(name) {
    if (_SHEET_CACHE[name]) return _SHEET_CACHE[name];
    const sh = _getSheet(name);
    if (!sh) { _SHEET_CACHE[name] = { headers: [], rows: [] }; return _SHEET_CACHE[name]; }
    const data = sh.getDataRange().getValues();
    if (data.length < 2) { _SHEET_CACHE[name] = { headers: data[0] || [], rows: [] }; return _SHEET_CACHE[name]; }
    const headers = data.shift().map(h => String(h).trim());
    const rows = data
        .filter(r => r.some(c => c !== '' && c !== null))
        .map(r => {
            const obj = {};
            headers.forEach((h, i) => { obj[h] = r[i]; });
            return obj;
        });
    _SHEET_CACHE[name] = { headers, rows };
    return _SHEET_CACHE[name];
}

function _norm(s) {
    return String(s == null ? '' : s).replace(/\s+/g, ' ').trim().toLowerCase();
}

function _normTight(s) {
    return String(s == null ? '' : s).replace(/\s+/g, '').toLowerCase();
}

function _round2(n) {
    return Math.round(Number(n || 0) * 100) / 100;
}

function _drivePhoto(url) {
    if (!url) return '';
    const s = String(url).trim();
    if (!s) return '';
    let m = s.match(/\/file\/d\/([^\/\?]+)/);
    if (m) return 'https://drive.google.com/thumbnail?id=' + m[1] + '&sz=w800';
    m = s.match(/[?&]id=([^&]+)/);
    if (m) return 'https://drive.google.com/thumbnail?id=' + m[1] + '&sz=w800';
    return s;
}

// ─── BOOTSTRAP ────────────────────────────────────────────────────────────────

function bootstrap(sessionToken) {
    // Kept for compatibility, but the client now calls the three pieces separately
    // to avoid oversized single-response payloads.
    return { user: getCurrentUser(sessionToken) };
}

// ─── PRODUCTS ─────────────────────────────────────────────────────────────────

function getProducts() {
    if (this && this.__productsCache) return this.__productsCache;
    const cache = CacheService.getUserCache();
    const cached = cache.get('products_v2');
    if (cached) {
        try {
            const parsed = JSON.parse(cached);
            if (this) this.__productsCache = parsed;
            return parsed;
        } catch (e) { }
    }
    const result = _readProductsFresh();
    try {
        const json = JSON.stringify(result);
        if (json.length < 95000) cache.put('products_v2', json, 600);
    } catch (e) { }
    if (this) this.__productsCache = result;
    return result;
}

function _readProductsFresh() {
    const inv = _readSheet(SHEETS.INVENTORY).rows;
    // FIX: tallyMap / soDesc / poDesc / tallyAlias removed from the bulk list —
    // these are large free-text fields (one alone can run 300+ chars) and were
    // pushing the ~2000-row payload past ~1MB, which this deployment's
    // google.script.run channel appears to silently drop (returns null to client).
    // Fetched lazily per-SKU via getProductTallyInfo(sku) once a product is selected.
    return inv.map(r => {
        const sku = String(r['SKU'] || '').trim();
        if (!sku) return null;
        // FIX: skip a stray literal "SKU" row (likely a duplicated header row
        // accidentally embedded in the data, found at index ~994 with null numeric fields)
        if (sku.toUpperCase() === 'SKU') return null;
        const name = String(r['Product_Name'] || '').trim();
        return {
            sku: sku,
            name: name,
            categoryMain: String(r['Category_Main'] || '').trim(),
            categorySub: String(r['Category_Sub'] || '').trim(),
            variantType: String(r['Variant_Type'] || '').trim(),
            uom: String(r['UOM_Sales'] || '').trim(),
            currentStock: Number(r['current_stock'] || 0),
            packing: String(r['PACKING'] || '').trim(),
            identity1: String(r['IDENTITY_NAME_1'] || '').trim(),
            identity2: String(r['IDENTITY_NAME_2'] || '').trim(),
            reorderPoint: Number(r['reorder_point'] || r['REORDER_POINT'] || r['Reorder_Point'] || 0),
            numberOfColors: Number(r['NUMBER_OF_COLORS'] || r['Number_of_Colors'] || r['numberOfColors'] || 0),
            baseColor: String(r['BASE_COLOR'] || r['Base_Color'] || r['baseColor'] || '').trim(),
            weight: Number(r['WEIGHT'] || r['Weight'] || r['weight'] || 0),
            isNewProduct: _norm(r['NEW Product'] || r['NEW_PRODUCT'] || r['New Product'] || r['new product'] || '') === 'new',
            hsnSac: String(r['HSN/SAC'] || r['HSN_SAC'] || r['HSN'] || '').trim(),
            size: String(r['Size'] || r['SIZE'] || r['size'] || '').trim()
        };
    }).filter(Boolean);
}

// FIX: lazy photo fetch — called only when a product is selected, not for the whole list
function getProductPhotos(sku) {
    try {
        const sh = _getSheet(SHEETS.INVENTORY);
        if (!sh) return { photo1: '', photo2: '', photo3: '' };
        const data = sh.getDataRange().getValues();
        const headers = data[0].map(h => String(h).trim());
        const skuCol = headers.indexOf('SKU');
        const p1Col = headers.indexOf('PHOTO_1');
        const p2Col = headers.indexOf('PHOTO_2');
        const p3Col = headers.indexOf('PHOTO_3');
        if (skuCol === -1) return { photo1: '', photo2: '', photo3: '' };
        const wanted = String(sku || '').trim();
        for (let i = 1; i < data.length; i++) {
            if (String(data[i][skuCol] || '').trim() === wanted) {
                return {
                    photo1: p1Col >= 0 ? _drivePhoto(data[i][p1Col]) : '',
                    photo2: p2Col >= 0 ? _drivePhoto(data[i][p2Col]) : '',
                    photo3: p3Col >= 0 ? _drivePhoto(data[i][p3Col]) : ''
                };
            }
        }
        return { photo1: '', photo2: '', photo3: '' };
    } catch (e) {
        return { photo1: '', photo2: '', photo3: '', error: e.message };
    }
}

// FIX: lazy tally-info fetch — called only when a product is selected
function getProductTallyInfo(sku) {
    try {
        const inv = _readSheet(SHEETS.INVENTORY).rows;
        const row = inv.find(r => String(r['SKU'] || '').trim() === String(sku || '').trim());
        if (!row) return { soDesc: '', poDesc: '', tallyAlias: '', tallyNotes: '', tallyDesc: '' };
        const name = String(row['Product_Name'] || '').trim();
        const tallyMap = _buildTallyMap();
        const tally = tallyMap[_norm(name)] || { so: '', po: '', alias: '', notes: '', desc: '' };
        return { soDesc: tally.so, poDesc: tally.po, tallyAlias: tally.alias, tallyNotes: tally.notes, tallyDesc: tally.desc };
    } catch (e) {
        return { soDesc: '', poDesc: '', tallyAlias: '', error: e.message };
    }
}

// FIX: chunked product fetch — google.script.run on this deployment fails silently
// (returns null) for the full ~2000-item array, even without photos/tally fields.
// Client calls this in a loop with increasing offset until it gets fewer than `limit` items.
function getProductsChunk(offset, limit) {
    offset = Number(offset) || 0;
    limit = Number(limit) || 300;
    const all = getProducts();
    return all.slice(offset, offset + limit);
}

function getProductsCount() {
    return getProducts().length;
}

function _buildTallyMap() {
    const rows = _readSheet(SHEETS.TALLY).rows;
    const map = {};
    rows.forEach(r => {
        const name = _norm(
            r['PRODUCT NAME'] || r['Product Name'] || r['product_name'] || r['PRODUCT'] || ''
        );
        if (!name) return;
        map[name] = {
            so: String(r['SO DESCRIPTION'] || r['SO Description'] || r['so_description'] || '').trim(),
            po: String(r['PO DESCRIPTION'] || r['PO Description'] || r['po_description'] || '').trim(),
            alias: String(r['TALLY ALIAS'] || r['Tally Alias'] || r['tally_alias'] || '').trim(),
            notes: String(r['TALLY NOTES'] || r['Tally Notes'] || r['TALLY_NOTES'] || '').trim(),
            desc: String(r['TALLY DISCRIPTION'] || r['TALLY DESCRIPTION'] || r['TALLY_DESCRIPTION'] || r['Tally Description'] || '').trim()
        };
    });
    return map;
}

// ─── PARTIES ──────────────────────────────────────────────────────────────────

function getParties() {
    if (this && this.__partiesCache) return this.__partiesCache;
    const cache = CacheService.getUserCache();
    const cached = cache.get('parties_v3');
    if (cached) {
        try {
            const parsed = JSON.parse(cached);
            if (this) this.__partiesCache = parsed;
            return parsed;
        } catch (e) { }
    }
    const result = _readPartiesFresh();
    try {
        const json = JSON.stringify(result);
        if (json.length < 95000) cache.put('parties_v3', json, 600);
    } catch (e) { }
    if (this) this.__partiesCache = result;
    return result;
}

function _readPartiesFresh() {
    const rows = _readSheet(SHEETS.CLIENTS).rows;
    return rows.map(r => {
        const name = String(r['PARTY NAME'] || r['PARTY_NAME'] || '').trim();
        if (!name) return null;
        // Some rows hold a GSTIN in the email column — keep it out of the email field.
        const rawEmail = String(r['EMAIL_ADDRESS'] || r['EMAIL'] || '').trim();
        const gstinInEmail = /^\d{2}[A-Z]{5}\d{4}[A-Z][A-Z\d]{3}$/i.test(rawEmail) ? rawEmail : '';
        return {
            name: name,
            mobile: String(r['CONTACT NUMBER'] || r['CONTACT_NUMBER'] || r['MOBILE'] || '').trim(),
            payment: String(r['PAYMENT TERMS'] || r['PAYMENT_TERMS'] || '').trim(),
            transport: String(r['TRANSPORTATION TERMS'] || r['TRANSPORTATION_TERMS'] || '').trim(),
            remarks: String(r['REMARKS'] || '').trim(),
            redDays: String(r['RED_DAYS'] || r['RED DAYS'] || '').trim(),
            email: rawEmail.indexOf('@') > -1 ? rawEmail : '',
            address: String(r['ADDRESS'] || '').trim(),
            gstin: String(r['GSTIN'] || '').trim() || gstinInEmail,
            stateName: String(r['STATE_NAME'] || '').trim(),
            stateCode: String(r['STATE_CODE'] || '').trim()
        };
    }).filter(Boolean);
}

// ─── LAST 3 PURCHASES ─────────────────────────────────────────────────────────

function getLastPurchases(sku, sessionToken) {
    const user = getCurrentUser(sessionToken);
    if (!user.isAdmin) return { allowed: false, rows: [] };
    const wanted = _norm(sku);
    const seen = new Set();
    const out = [];
    const prodsP = getProducts();
    const prodP = prodsP.find(p => _norm(p.sku) === wanted);
    const wantedNameP = prodP ? _norm(prodP.name) : '';

    function dedup(rec) {
        if (!rec.price || rec.price <= 0) return;
        const k = _norm(rec.vendor || '') + '|' + (rec.date || '') + '|' + Math.round((rec.price || 0) / 10);
        if (seen.has(k)) return;
        seen.add(k);
        out.push(rec);
    }

    _readSheet(SHEETS.PURCHASES).rows.forEach(function (r) {
        const skuInSheet = _norm(r['SKU'] || r['ITEM'] || r['PRODUCT'] || r['ITEM CODE'] || r['SKU CODE'] || '');
        if (skuInSheet !== wanted && !(wantedNameP && skuInSheet === wantedNameP)) return;
        const status = String(r['STATUS'] || '').toUpperCase();
        if (status === 'CANCELLED') return;
        const price = Number(r['RATE'] || r['PURCHASE RATE'] || r['PRICE'] || 0);
        const qty = Number(r['QTY_ORDERED'] || r['QTY ORDERED'] || r['QTY'] || 0);
        dedup({
            vendor: String(r['VENDOR'] || r['VENDOR NAME'] || r['SUPPLIER'] || '').trim(),
            date: _formatDate(r['DATE'] || r['PURCHASE DATE'] || r['ORDER DATE'] || ''),
            price: price, qty: qty
        });
    });

    _readSheet(SHEETS.FREQ_PURCHASED).rows.forEach(function (r) {
        const colBNorm = _norm(r['SKU'] || '');
        if (colBNorm !== wanted && !(wantedNameP && colBNorm === wantedNameP)) return;
        [['PRICE', 'QTY', 'DATE'], ['PRICE_1', 'QTY_1', 'DATE_1'], ['PRICE_2', 'QTY_2', 'DATE_2']].forEach(function (cols) {
            const pr = r[cols[0]];
            const qty = Number(r[cols[1]] || 0);
            const dt = _formatDate(r[cols[2]] || r['DATE'] || '');
            if (pr == null || pr === '') return;
            if (!dt || qty <= 0) return;
            dedup({
                vendor: String(r['VENDOR_NAME'] || r['VENDOR NAME'] || r['VENDOR'] || '').trim(),
                date: dt, price: Number(pr), qty: qty
            });
        });
    });

    out.sort(function (a, b) {
        if (!a.date && !b.date) return 0;
        if (!a.date) return 1;
        if (!b.date) return -1;
        const toD = function (s) { const p = s.split('/'); return new Date(+p[2], +p[1] - 1, +p[0]); };
        return toD(b.date) - toD(a.date);
    });
    return { allowed: true, rows: out.slice(0, 3) };
}

// ─── LAST 3 SALES ─────────────────────────────────────────────────────────────

function getLastSales(sku, partyName) {
    const wanted = _norm(sku);
    const wantedParty = _norm(partyName || '');
    const seen = new Set();
    const out = [];

    const prods = getProducts();
    const prod = prods.find(p => _norm(p.sku) === wanted);
    const wantedName = prod ? _norm(prod.name) : '';

    function dedup(rec) {
        if (!rec.price || rec.price <= 0) return;
        const k = _norm(rec.party || '') + '|' + (rec.date || '') + '|' + Math.round((rec.price || 0) / 10);
        if (seen.has(k)) return;
        seen.add(k);
        out.push(rec);
    }

    // SALES_ORDERS — match by SKU code OR product name, multiple column fallbacks
    _readSheet(SHEETS.SALES).rows.forEach(function (r) {
        const skuInSheet = _norm(r['SKU'] || r['ITEM'] || r['PRODUCT'] || r['ITEM CODE'] || r['SKU CODE'] || '');
        if (skuInSheet !== wanted && !(wantedName && skuInSheet === wantedName)) return;
        const status = String(r['STATUS'] || '').toUpperCase();
        if (status === 'CANCELLED') return;
        const party = String(r['CUSTOMER'] || r['CUSTOMER NAME'] || r['PARTY NAME'] || r['PARTY'] || '').trim();
        if (wantedParty && _norm(party) !== wantedParty) return;
        const price = Number(r['RATE'] || r['SELLING RATE'] || r['PRICE'] || r['SALE RATE'] || 0);
        const qty = Number(r['QTY_DISPATCHED'] || r['QTY DISPATCHED'] || r['QTY_ORDERED'] || r['QTY'] || 0);
        dedup({ party: party, date: _formatDate(r['DATE'] || r['INVOICE DATE'] || r['ORDER DATE'] || ''), price: price, qty: qty });
    });

    // FREQ_BOUGHT — col B stores product name (not SKU code), matches both
    _readSheet(SHEETS.FREQ_BOUGHT).rows.forEach(function (r) {
        const colBNorm = _norm(r['SKU'] || '');
        const matchesSku = colBNorm === wanted;
        const matchesName = wantedName && colBNorm === wantedName;
        if (!matchesSku && !matchesName) return;
        const party = String(r['PARTY NAME.'] || r['PARTY NAME'] || r['PARTY_NAME'] || r['CUSTOMER'] || '').trim();
        if (wantedParty && _norm(party) !== wantedParty) return;
        [['PRICE', 'QTY', 'DATE'], ['PRICE_1', 'QTY_1', 'DATE_1'], ['PRICE_2', 'QTY_2', 'DATE_2']].forEach(function (cols) {
            const pr = r[cols[0]];
            const qty = Number(r[cols[1]] || 0);
            const dt = _formatDate(r[cols[2]] || '');
            if (pr == null || pr === '') return;
            if (!dt || qty <= 0) return;
            dedup({ party: party, date: dt, price: Number(pr), qty: qty });
        });
    });

    out.sort(function (a, b) {
        if (!a.date && !b.date) return 0;
        if (!a.date) return 1;
        if (!b.date) return -1;
        const toD = function (s) { const p = s.split('/'); return new Date(+p[2], +p[1] - 1, +p[0]); };
        return toD(b.date) - toD(a.date);
    });
    return out.slice(0, 3);
}

// ─── PARTY STATS ──────────────────────────────────────────────────────────────

function getPartyStats(partyName, fromISO, toISO) {
    if (!partyName) return null;
    const from = fromISO ? new Date(fromISO) : new Date('2025-04-01');
    const to = toISO ? new Date(toISO) : new Date();
    to.setHours(23, 59, 59, 999);
    const wanted = _norm(partyName);
    const so = _readSheet(SHEETS.SALES).rows;
    const hist = _readSheet(SHEETS.HISTORICAL).rows;
    let totalValue = 0;
    let count = 0;
    let lastDate = null;
    const seenDates = {};
    so.forEach(r => {
        if (_norm(r['CUSTOMER']) !== wanted) return;
        const status = String(r['STATUS'] || '').toUpperCase();
        if (status.indexOf('DISPATCHED') === -1) return;
        const d = r['DATE'] ? new Date(r['DATE']) : null;
        if (!d || d < from || d > to) return;
        const qty = Number(r['QTY_DISPATCHED'] || 0);
        const rate = Number(r['RATE'] || 0);
        const bill = qty * rate * 1.18;
        totalValue += bill;
        const dKey = d.toISOString().slice(0, 10);
        if (!seenDates[dKey]) { count++; seenDates[dKey] = 1; }
        if (!lastDate || d > lastDate) lastDate = d;
    });
    hist.forEach(r => {
        const cn = String(r['CUSTOMER_NAME'] || r['CUSTOMER NAME'] || '').trim();
        if (_norm(cn) !== wanted) return;
        const d = r['DATE'] ? new Date(r['DATE']) : null;
        if (!d || d < from || d > to) return;
        const v = Number(r['INVOICE_VALUE'] || r['INVOICE VALUE'] || 0);
        totalValue += v;
        count++;
        if (!lastDate || d > lastDate) lastDate = d;
    });
    const days = Math.max(1, Math.round((to - from) / 86400000));
    const avgOrderSize = count > 0 ? totalValue / count : 0;
    const frequency = count / days;
    const avgDays = frequency > 0 ? Math.round(1 / frequency) : 0;
    return {
        avgOrderSize: _round2(avgOrderSize),
        orderCount: count,
        frequencyText: count > 0 ? (avgDays > 0 ? 'Every ' + avgDays + ' days' : '< 1 day') : '—',
        lastOrderDate: _formatDate(lastDate),
        fromISO: from.toISOString().slice(0, 10),
        toISO: to.toISOString().slice(0, 10)
    };
}

function _resolveCategoryMap(product) {
    const catUpper = String(product.categoryMain).trim().toUpperCase();
    let map = CATEGORY_MAP[catUpper];

    if (map && (catUpper === 'GARBAGE BAGS' || catUpper === 'GARBAGE_BAGS')) {
        if (_norm(product.categorySub) === 'garbage bags on rolls' ||
            _norm(product.categorySub) === 'garbage bag on rolls') {
            map = { sheet: 'GARBAGE_BAGS_TEAR_OFF_ROLLS', handler: 'garbageBagsTearOffRolls' };
        }
    }

    if (catUpper === 'GARBAGE BAGS ON ROLLS') {
        const subNorm = _normTight(product.categorySub || '');
        if (subNorm === 'inner' || subNorm === 'outer') {
            map = { sheet: 'CORRUGATED_BOXES', handler: 'corrugatedBoxes' };
        }
    }

    if (catUpper === 'CARRY BAG') {
        const sub = _norm(product.categorySub);
        if (sub.indexOf('bio') === 0 || sub.indexOf('compostable') >= 0 || sub.indexOf('biodegradable') >= 0) {
            map = { sheet: 'BIOCOMPOSTABLE_CARRY_BAG', handler: 'biocompostableCarryBag' };
        } else if (sub.indexOf('plastic') >= 0 || sub === 'plastic carry bag') {
            map = { sheet: 'PLASTIC_CARRY_BAG', handler: 'plasticCarryBag' };
        }
    }

    return map;
}

function _photoSheetForProduct(product, map) {
    if (!map) return null;
    if (map.handler === 'boppCelloTape') return 'BOPPCELLOTAPE_TERMS';
    return map.sheet;
}

// ─── CALCULATE PRICE ──────────────────────────────────────────────────────────

function calculatePrice(payload) {
    const sku = payload.sku;
    const partyName = payload.partyName || '';
    const qty = Number(payload.quantity || 0);
    let paymentTerm = (payload.paymentTerm || 'PAYMENT ON PROFORMA').toString().trim();
    const extras = payload.extras || {};
    const sessionToken = payload.sessionToken;

    const products = getProducts();
    const product = products.find(p => p.sku === sku);
    if (!product) return { error: 'Item not found: ' + sku };

    let termSource = 'product';
    let termNote = '';
    if (payload.usePartyTerm && partyName) {
        const resolved = resolvePartyTerm(sku, partyName);
        if (!resolved.ok) return { error: resolved.error };
        paymentTerm = resolved.term;
        termSource = 'party';
        if (!resolved.exact) {
            termNote = 'Party term matched to "' + resolved.term + '".';
        }
    }

    const user = getCurrentUser(sessionToken);
    const sales = getLastSales(sku, partyName);
    const purchasesPkt = getLastPurchases(sku, sessionToken);
    const partyStats = partyName ? getPartyStats(partyName) : null;
    const partyInfo = partyName ? getParties().find(p => _norm(p.name) === _norm(partyName)) : null;

    let pricing;
    let map = _resolveCategoryMap(product);

    if (!map) {
        pricing = {
            configured: false,
            message: 'Pricing logic for category "' + product.categoryMain + '" not yet configured.',
            finalRate: null, pieceRate: null, boxRate: null, breakdown: []
        };
    } else if (!qty || qty <= 0) {
        try {
            let matrix = null;
            let rawChart = null;
            let matrixNote = '';
            let matrixGroup = null;
            let matrixTitle = '';
            const variantUpper = String(product.variantType || '').trim().toUpperCase();
            const manualIncoming = Number((extras && extras.incomingRate)) || 0;
            if (map.handler === 'stretchFilm') {
                matrixGroup = _buildStretchFilmBothCoreCharts(product, map.sheet);
            } else if (map.handler === 'garbageBagsTearOffRolls') {
                matrix = _buildTearOffRollsChart(product, map.sheet);
                if (matrix) matrixTitle = 'GARBAGE BAGS TEAR OFF ROLLS ' + matrix.sizeLabel;
            } else if (map.handler === 'ppStrappingRolls') {
                matrix = _buildPpStrappingChart(product, map.sheet);
                if (matrix) matrixTitle = 'PP STRAPPING ROLLS ' + matrix.colName;
            } else if (map.handler === 'epeFoam') {
                matrix = _buildEpeFoamChart(product, map.sheet);
                if (matrix) matrixTitle = 'EPE FOAM ' + matrix.colName;
            } else if (map.handler === 'epeLaminated') {
                matrix = _buildEpeLaminatedChart(product, map.sheet);
                if (matrix) matrixTitle = 'EPE LAMINATED ' + matrix.colName;
            } else if (map.handler === 'airBubble') {
                rawChart = _airBubbleComputedChart(map.sheet);
            } else if (map.handler === 'biocompostableCarryBag' &&
                variantUpper === 'PRINTED' && product.isNewProduct) {
                matrix = _buildBiocompPrintedChart(product, map.sheet);
                if (matrix) {
                    const dyeVal = Number((extras && extras.dyeCost)) || 0;
                    const dyeLine = dyeVal
                        ? 'Below 100 KG, Dye Charges Extra : ₹' + Math.round(dyeVal) + ' + GST @ 18%'
                        : 'Below 100 KG, Dye Cost will be applicable';
                    matrixNote = _biocompPrintedColorNote(map.sheet, 'PRINTED') + '||' + dyeLine;
                }
            } else if (map.handler === 'hm' &&
                variantUpper === 'PRINTED' && product.isNewProduct && manualIncoming > 0) {
                matrix = _buildPrintedChartManualIncoming(product, map.sheet, manualIncoming,
                    { marginLabel: 'MARGIN ON INCOMING', includeFirstColor: true, qtyDiscountApplies: true });
                if (matrix) {
                    const dyeNote = _oneTimeChargeNote(extras, 'dyeCost', 'Dye');
                    matrixNote = _printedColorNote(map.sheet, 'PRINTED') + (dyeNote ? '||' + dyeNote : '');
                }
            } else if (map.handler === 'pvcShrink' &&
                variantUpper === 'PRINTED' && product.isNewProduct && manualIncoming > 0) {
                matrix = _buildPrintedChartManualIncoming(product, map.sheet, manualIncoming,
                    { marginLabel: 'MARGIN', includeFirstColor: false, qtyDiscountApplies: true });
                if (matrix) matrixNote = _oneTimeChargeNote(extras, 'dyeCost', 'Dye');
            } else if (map.handler === 'ppWovenFabric' &&
                variantUpper === 'PRINTED' && product.isNewProduct && manualIncoming > 0) {
                matrix = _buildPrintedChartManualIncoming(product, map.sheet, manualIncoming,
                    { marginLabel: 'MARGIN', includeFirstColor: false, qtyDiscountApplies: false });
                if (matrix) matrixNote = _oneTimeChargeNote(extras, 'dyeCost', 'Dye');
            } else if (map.handler === 'pp' &&
                variantUpper === 'PRINTED' && product.isNewProduct && manualIncoming > 0) {
                matrix = _buildPpPrintedChart(product, map.sheet, manualIncoming);
                if (matrix) {
                    const dyeNote = _oneTimeChargeNote(extras, 'dyeCost', 'Dye');
                    matrixNote = _printedColorNote(map.sheet, 'PRINTED') + (dyeNote ? '||' + dyeNote : '');
                }
            } else if (map.handler === 'garbageBags' &&
                variantUpper === 'BLACK') {
                matrix = _buildGarbageBagsChart(product, map.sheet, manualIncoming);
                if (matrix) matrixTitle = 'GARBAGE BAGS ' + matrix.colName;
            } else if (map.handler === 'garbageBags' &&
                (variantUpper === 'COLORED' || variantUpper === 'COLOURED' || variantUpper.indexOf('PLAIN') !== -1 || variantUpper === 'PRINTED') &&
                product.isNewProduct && manualIncoming > 0) {
                matrix = _buildGarbageBagsChart(product, map.sheet, manualIncoming);
                if (matrix) matrixTitle = 'GARBAGE BAGS ' + matrix.colName;
            } else if (map.handler === 'boppCelloTape') {
                const boppWidthSel = String((extras && extras.boppWidth) || '').trim();
                const boppLengthInp = Number((extras && extras.boppLength) || 0);
                if (boppWidthSel && boppLengthInp > 0) {
                    const boppDetectedRaw = String(product.variantType || product.categorySub || '').trim();
                    const boppVariant = _boppNormalizeVariant(boppDetectedRaw);
                    if (boppVariant) {
                        const widthInchesQ0 = _boppWidthCol(boppWidthSel);
                        const customerRatePctQ0 = Number((extras && extras.customerRatePct) || 0);
                        if (widthInchesQ0 !== -1) {
                            rawChart = _buildBoppRawChart(boppVariant, boppLengthInp, widthInchesQ0, customerRatePctQ0);
                            if (rawChart) {
                                matrixTitle = 'BOPP CELLO TAPE — ' + boppVariant;
                                const boppTermsQ0 = _boppTermsReadAll(boppVariant);
                                if (!boppTermsQ0.error && boppTermsQ0.cylinderManual) {
                                    matrixNote = _oneTimeChargeNote(extras, 'cylinderCost', 'Cylinder');
                                }
                            }
                        }
                    }
                }
            }
            let probeFailMsg = null;
            // MULTILAYER's handler doesn't check Variant_Type at all (it only reads
            // the sheet by name), so it would "succeed" for any variant text. Since
            // the Master sheet now only defines a PRINTED column, a product whose
            // inventory Variant_Type isn't PRINTED must not get a chart.
            if (map.handler === 'multilayer' && variantUpper !== 'PRINTED') {
                probeFailMsg = 'Variant_Type for SKU ' + product.sku + ' must be "PRINTED" for MULTILAYER. Currently: "' + (product.variantType || 'blank') + '".';
            }
            if (!probeFailMsg && !rawChart && !matrix && !matrixGroup) {
                // Probe the real handler first (qty=1) — if the product's variant/data
                // isn't recognized for this category, no chart should be built at all,
                // for any category, rather than silently showing a blank/garbage table.
                let probe;
                try { probe = _PRICING_HANDLERS[map.handler](product, 1, 'PAYMENT ON PROFORMA', map.sheet, extras); }
                catch (e) { probe = { error: e.message }; }
                if (probe && probe.error) {
                    probeFailMsg = probe.error;
                } else {
                    matrix = _buildRateMatrix(product, map, extras, _PRICING_HANDLERS[map.handler]);
                    let catU = String(product.categoryMain || '').trim().toUpperCase();
                    // CARRY BAG's real identity is in categorySub (PLASTIC CARRY BAG /
                    // BIOCOMPOSTABLE CARRY BAG) — categoryMain alone is just "CARRY BAG".
                    if (catU === 'CARRY BAG' && product.categorySub) {
                        catU = String(product.categorySub).trim().toUpperCase();
                    }
                    const variantU = String(product.variantType || '').trim().toUpperCase();
                    matrixTitle = variantU ? (catU + ' ' + variantU) : catU;
                    // PLASTIC CARRY BAG PRINTED: show the colour add-on note (PRINTED only,
                    // not the stacked PLAIN variant charts).
                    if (map.handler === 'plasticCarryBag' && variantU === 'PRINTED') {
                        matrixNote = _printedColorNote(map.sheet, 'PRINTED');
                    }
                    // Any category where Dye Cost or Cylinder Cost was entered:
                    // show the exact amount entered, as a charges-extra note.
                    const dyeNoteGeneric = _oneTimeChargeNote(extras, 'dyeCost', 'Dye');
                    if (dyeNoteGeneric) matrixNote = matrixNote ? (matrixNote + '||' + dyeNoteGeneric) : dyeNoteGeneric;
                    const cylNote = _oneTimeChargeNote(extras, 'cylinderCost', 'Cylinder');
                    if (cylNote) matrixNote = matrixNote ? (matrixNote + '||' + cylNote) : cylNote;
                }
            }
            if (probeFailMsg) {
                pricing = {
                    configured: false,
                    message: probeFailMsg,
                    finalRate: null, pieceRate: null, boxRate: null, breakdown: []
                };
            } else {
                pricing = {
                    configured: true, error: null, matrixMode: true,
                    matrix: matrix, rawChart: rawChart, matrixNote: matrixNote, matrixGroup: matrixGroup, matrixTitle: matrixTitle,
                    uom: (matrix && matrix.uom) || (matrixGroup && matrixGroup[0] && matrixGroup[0].matrix.uom) || product.uom || '',
                    finalRate: null, pieceRate: null, boxRate: null, total: null,
                    breakdown: [], warnings: [], flags: []
                };
            }
        } catch (err) {
            pricing = {
                configured: false,
                message: 'Rate matrix error: ' + err.message,
                finalRate: null, pieceRate: null, boxRate: null, breakdown: []
            };
        }
    } else {
        try {
            pricing = _PRICING_HANDLERS[map.handler](product, qty, paymentTerm, map.sheet, extras);
        } catch (err) {
            pricing = {
                configured: false,
                message: 'Pricing error: ' + err.message,
                finalRate: null, pieceRate: null, boxRate: null, breakdown: []
            };
        }
    }

    return {
        user: user, product: product, party: partyInfo, partyStats: partyStats,
        quantity: qty, paymentTerm: paymentTerm, pricing: pricing,
        termSource: termSource, termNote: termNote,
        lastSales: sales, lastPurchases: purchasesPkt,
        timestamp: new Date().toISOString()
    };
}

// Lightweight sibling of calculatePrice() for cart adds and re-pricing.
// Skips getLastSales / getLastPurchases / getPartyStats — the cart needs
// only the rate itself, and those three scans dominate the response time.
function calculateRateOnly(payload) {
    const sku = payload.sku;
    const partyName = payload.partyName || '';
    const qty = Number(payload.quantity || 0);
    let paymentTerm = (payload.paymentTerm || 'PAYMENT ON PROFORMA').toString().trim();
    const extras = payload.extras || {};

    const product = getProducts().find(p => p.sku === sku);
    if (!product) return { error: 'Item not found: ' + sku };

    if (!qty || qty <= 0) {
        return { error: 'Enter a quantity above 0 to add this product to a quotation.' };
    }

    let termSource = 'product';
    let termNote = '';
    if (payload.usePartyTerm && partyName) {
        const resolved = resolvePartyTerm(sku, partyName);
        if (!resolved.ok) return { error: resolved.error };
        paymentTerm = resolved.term;
        termSource = 'party';
        if (!resolved.exact) termNote = 'Party term matched to "' + resolved.term + '".';
    }

    let map = _resolveCategoryMap(product);
    if (!map) {
        return { error: 'Pricing logic for category "' + product.categoryMain + '" is not configured.' };
    }

    let pricing;
    try {
        pricing = _PRICING_HANDLERS[map.handler](product, qty, paymentTerm, map.sheet, extras);
    } catch (err) {
        return { error: 'Pricing error: ' + err.message };
    }
    if (pricing && pricing.error) return { error: pricing.error };
    if (!pricing || pricing.finalRate == null) {
        return { error: (pricing && pricing.message) || 'Could not calculate a rate.' };
    }

    return {
        product: product,
        quantity: qty,
        paymentTerm: paymentTerm,
        termSource: termSource,
        termNote: termNote,
        pricing: pricing
    };
}

// ─── GET PAYMENT TERMS ── FIXED: Garbage Bags + flexible header matching ──────

function getPaymentTerms(sku) {
    const cache = CacheService.getUserCache();
    const cacheKey = 'pt_v4_' + sku;
    try {
        const cached = cache.get(cacheKey);
        if (cached) return JSON.parse(cached);
    } catch (e) { }

    const products = getProducts();
    const product = products.find(p => p.sku === sku);
    if (!product) return [];
    const cat = String(product.categoryMain || '').trim().toUpperCase();
    let map = CATEGORY_MAP[cat];
    if (!map) return [];

    // AIR BUBBLE — uses row-based structure, hardcode the 4 terms
    if (cat === 'AIR BUBBLE' || cat === 'AIR_BUBBLE') {
        const result = ['PAYMENT ON PROFORMA', '7 - 15 DAYS', '16 - 30 DAYS', '31 - 90 DAYS'];
        try { cache.put(cacheKey, JSON.stringify(result), 600); } catch (e) { }
        return result;
    }

    // STRETCH FILM — Payment Terms differ by core size, same as the pricing handler.
    // MASTER-FIRST, keyed by the actual core size (1"/3" CORE), not a single shared column.
    if (cat === 'LDPE STRETCH FILM ROLLS') {
        const subS = String(product.categorySub || '').trim().toUpperCase();
        let coreSuffix = null;
        if (subS.indexOf('1"') === 0 || subS === '1" CORE') coreSuffix = '1" CORE';
        else if (subS.indexOf('3"') === 0 || subS === '3" CORE') coreSuffix = '3" CORE';
        if (coreSuffix) {
            const mTerms = _masterGetCreditTerms(map.sheet, coreSuffix);
            if (mTerms) {
                const result = Object.keys(mTerms);
                try { cache.put(cacheKey, JSON.stringify(result), 600); } catch (e) { }
                return result;
            }
        }
        // Only reaches here if Master didn't have it — try the old sheet, but don't crash if it's gone.
        try {
            const result = Object.keys(_readCreditTerms(map.sheet));
            try { cache.put(cacheKey, JSON.stringify(result), 600); } catch (e) { }
            return result;
        } catch (e) {
            return [];
        }
    }

    // Sub-route: GARBAGE BAGS ON ROLLS (categoryMain = 'GARBAGE BAGS ON ROLLS')
    if (cat === 'GARBAGE BAGS ON ROLLS' || cat === 'GARBAGE_BAGS_ON_ROLLS') {
        const subNorm = _normTight(product.categorySub || '');
        if (subNorm === 'inner' || subNorm === 'outer') return ['PAYMENT ON PROFORMA'];
        // size from categorySub or variantType
        let sizeCol = _tearOffSizeCol(product.variantType || '');
        if (sizeCol === -1) sizeCol = _tearOffSizeCol(product.categorySub || '');
        const sizeLabel = sizeCol === 3 ? 'SMALL' : sizeCol === 4 ? 'MEDIUM' : sizeCol === 5 ? 'LARGE' : 'EXTRA LARGE';
        const result = Object.keys(_readTearOffRollsCreditTerms('GARBAGE_BAGS_TEAR_OFF_ROLLS', sizeLabel));
        try { cache.put(cacheKey, JSON.stringify(result), 600); } catch (e) { }
        return result;
    }

    // Legacy fallback: BALE PATTI as top-level category (older inventory rows, if any)
    if (cat === 'BALE PATTI') {
        const result = Object.keys(_readStrapCreditTerms('PP_STRAPPING_ROLLS', product.categorySub || product.categoryMain, product.variantType || product.categorySub));
        try { cache.put(cacheKey, JSON.stringify(result), 600); } catch (e) { }
        return result;
    }

    // Sub-route: GARBAGE BAGS ON ROLLS (sub-category of GARBAGE BAGS)
    if ((cat === 'GARBAGE BAGS' || cat === 'GARBAGE_BAGS') &&
        (_norm(product.categorySub) === 'garbage bags on rolls' ||
            _norm(product.categorySub) === 'garbage bag on rolls')) {
        return Object.keys(_readTearOffRollsCreditTerms('GARBAGE_BAGS_TEAR_OFF_ROLLS', product.variantType));
    }

    // GARBAGE BAGS (regular) — Master workbook only, size-mapped for BLACK
    if (cat === 'GARBAGE BAGS' || cat === 'GARBAGE_BAGS') {
        const variant = String(product.variantType || '').trim().toUpperCase();
        const isPlainColored = (variant.indexOf('PLAIN') !== -1 && variant.indexOf('COLOR') !== -1) || variant === 'PLAIN / COLORED' || variant === 'PLAIN/COLORED';
        let colName;
        if (isPlainColored) {
            colName = 'PLAIN / COLORED';
        } else {
            const sizeNorm = _garbageBagsSizeNorm(product.size);
            colName = (sizeNorm === '35X45') ? '35 X 45 (BLACK)' : (sizeNorm === '38X45') ? '38 X 45 (BLACK)' : null;
        }
        if (!colName) return [];
        const terms = _masterGetCreditTerms(map.sheet, colName);
        const result = terms ? Object.keys(terms) : [];
        try { cache.put(cacheKey, JSON.stringify(result), 600); } catch (e) { }
        return result;
    }

    // Sub-route: CARRY BAG
    if (cat === 'CARRY BAG') {
        const sub = _norm(product.categorySub);
        if (sub.indexOf('bio') === 0 || sub.indexOf('compostable') >= 0 || sub.indexOf('biodegradable') >= 0) {
            const variant = String(product.variantType || 'PLAIN').trim().toUpperCase();
            return Object.keys(_readCreditTermsVariant('BIOCOMPOSTABLE_CARRY_BAG', variant));
        }
        if (sub.indexOf('plastic') >= 0 || sub === 'plastic carry bag') {
            return Object.keys(_readPlasticCreditTerms('PLASTIC_CARRY_BAG', product.variantType));
        }
    }

    // PP STRAPPING ROLLS — Master workbook column matches Variant_Type exactly
    // now (COLORED/WHITE/SPECIAL GRADE/NEXT TO VIRGIN/PURE VIRGIN); only fall back
    // to the old legacy sheet logic if that exact column isn't found in Master.
    if (cat === 'PP STRAPPING ROLLS' || cat === 'PP_STRAPPING_ROLLS') {
        const colName = String(product.variantType || '').trim().toUpperCase();
        const mTerms = _masterGetCreditTerms('PP_STRAPPING_ROLLS', colName);
        if (mTerms) return Object.keys(mTerms);
        try {
            return Object.keys(_readStrapCreditTerms('PP_STRAPPING_ROLLS', product.categorySub, product.variantType));
        } catch (e) {
            return [];
        }
    }

    // CORRUGATED BOXES
    if (cat === 'CORRUGATED BOXES' || cat === 'CORRUGATED_BOXES') {
        return ['PAYMENT ON PROFORMA'];
    }

    // EPE FOAM — Master workbook, column is "ROLL FORM" / "SHEET FORM" (from Category_Sub)
    if (cat === 'EPE FOAM' || cat === 'EPE_FOAM') {
        const formE = _epeForm(product);
        if (!formE) return [];
        const mTerms = _masterGetCreditTerms('EPE_FOAM', formE.colName);
        return mTerms ? Object.keys(mTerms) : [];
    }

    // EPE LAMINATED — master column "<Category_Sub> - <Variant_Type>"
    if (cat === 'EPE LAMINATED' || cat === 'EPE_LAMINATED') {
        const lam = _epeLamCol(product);
        if (!lam) return [];
        const mT = _masterGetCreditTerms('EPE_LAMINATED', lam.colName);
        return mT ? Object.keys(mT) : [];
    }

    // MACHINES
    if (cat === 'MACHINES') {
        return Object.keys(_readMachineCreditTerms('MACHINES', product.variantType));
    }

    // BOPP CELLO TAPE
    if (cat === 'BOPP CELLO TAPE' || cat === 'BOPP_CELLO_TAPE') {
        const detectedRaw = String(product.variantType || product.categorySub || '').trim();
        const variant = _boppNormalizeVariant(detectedRaw) || detectedRaw;
        return _boppReadCreditTerms(variant);
    }

    // Two-column variant sheets — HM, LD/LDPE, PP, PVC, PP WOVEN
    const variant = String(product.variantType || 'PLAIN').trim().toUpperCase();
    const VARIANT_CATS = ['HM', 'LD/LDPE', 'LDPE', 'LD_LDPE', 'LD / LDPE', 'PP',
        'PVC SHRINK', 'PVC_SHRINK', 'PP WOVEN FABRIC', 'PP WOVEN FABRICS', 'PP_WOVEN_FABRICS'];
    let terms;
    if (VARIANT_CATS.indexOf(cat) !== -1) {
        terms = _readCreditTermsVariant(map.sheet, variant);
    } else {
        // MULTILAYER, STRETCH FILM, others
        terms = _readCreditTerms(map.sheet);
    }
    const result = Object.keys(terms);
    try { cache.put(cacheKey, JSON.stringify(result), 600); } catch (e) { }
    return result;
}

// ─── PARTY PAYMENT TERM RESOLUTION ────────────────────────────────────────────

function _isProformaLike(s) {
    const t = _normTight(s);
    return t.indexOf('proforma') >= 0 || t.indexOf('advance') >= 0 ||
        t === 'cash' || t.indexOf('immediate') >= 0;
}

function _matchPaymentTerm(sku, desiredTerm) {
    const list = getPaymentTerms(sku) || [];
    if (!list.length) {
        return { ok: false, error: 'No payment terms are configured for this product.' };
    }
    const raw = String(desiredTerm || '').trim();
    if (!raw) {
        return { ok: false, error: 'This party has no Payment Term set in MASTER_CLIENTS.' };
    }

    const want = _normTight(raw);

    // 1. Exact (normalised) match
    for (let i = 0; i < list.length; i++) {
        if (_normTight(list[i]) === want) return { ok: true, term: list[i], exact: true };
    }

    // 2. Proforma / advance / cash family
    if (_isProformaLike(raw)) {
        for (let i = 0; i < list.length; i++) {
            if (_isProformaLike(list[i])) return { ok: true, term: list[i], exact: false };
        }
    }

    // 3. Numeric day match — party "30 DAYS" lands inside sheet "16 - 30 DAYS"
    const wantNums = raw.match(/\d+/g);
    if (wantNums && wantNums.length) {
        const wantDays = Math.max.apply(null, wantNums.map(Number));
        for (let i = 0; i < list.length; i++) {
            const tn = String(list[i]).match(/\d+/g);
            if (!tn) continue;
            const nums = tn.map(Number);
            const lo = Math.min.apply(null, nums);
            const hi = Math.max.apply(null, nums);
            if (wantDays >= lo && wantDays <= hi) return { ok: true, term: list[i], exact: false };
        }
    }

    return {
        ok: false,
        error: 'Party payment term "' + raw + '" is not available for this product. ' +
            'Configured terms: ' + list.join(' | ')
    };
}

function resolvePartyTerm(sku, partyName) {
    const party = getParties().find(function (p) { return _norm(p.name) === _norm(partyName); });
    if (!party) return { ok: false, error: 'Party not found: ' + partyName };
    return _matchPaymentTerm(sku, party.payment);
}

// ═══════════════════════════════════════════════════════════════════════════
//  MASTER TAB — admin-only sheet editor (read/write the Master spreadsheet grid)
// ═══════════════════════════════════════════════════════════════════════════
function _requireAdmin(sessionToken) {
    const user = getCurrentUser(sessionToken);
    if (!user.isAdmin) throw new Error('Admin access required.');
    return user;
}

// Working / legacy tabs that are not rate charts — kept out of the Manage Master dropdown.
// Add a tab's name here (UPPERCASE) to hide it; remove it to show it again.
const MASTER_EDITOR_HIDDEN_SHEETS = [
    'ONLINE LISTING 16.1.25',
    'BOPP TAPE WORKING',
    'TOTAL_INCOMING',
    '10 CARTONS',
    'NEW 5 CARTONS 11/01/2024',
    'OLD 5 CARTONS 10/01/2024'
];

function getMasterSheetNames(sessionToken) {
    _requireAdmin(sessionToken);
    const ss = _masterSS();
    if (!ss) return [];
    return ss.getSheets().map(function (s) { return s.getName(); }).filter(function (n) {
        return MASTER_EDITOR_HIDDEN_SHEETS.indexOf(String(n).trim().toUpperCase()) === -1;
    });
}

function getMasterSheetGrid(sheetName, sessionToken) {
    _requireAdmin(sessionToken);
    const ss = _masterSS();
    if (!ss) return { error: 'Master spreadsheet not accessible.' };
    const sh = ss.getSheetByName(sheetName);
    if (!sh) return { error: 'Sheet "' + sheetName + '" not found in Master spreadsheet.' };
    const values = sh.getDataRange().getValues();
    // Trim empty trailing rows/columns so the editor isn't full of blank cells
    while (values.length && values[values.length - 1].every(function (c) { return c === '' || c === null; })) {
        values.pop();
    }
    let maxCol = 2;
    values.forEach(function (r) {
        for (let c = r.length - 1; c >= 0; c--) {
            if (r[c] !== '' && r[c] !== null) { if (c + 1 > maxCol) maxCol = c + 1; break; }
        }
    });
    const trimmed = values.map(function (r) { return r.slice(0, maxCol); });
    return { sheetName: sheetName, grid: trimmed };
}

function saveMasterSheetGrid(sheetName, grid, sessionToken) {
    _requireAdmin(sessionToken);
    if (!sheetName || !grid || !grid.length) return { ok: false, error: 'Nothing to save.' };
    const ss = _masterSS();
    if (!ss) return { ok: false, error: 'Master spreadsheet not accessible.' };
    const sh = ss.getSheetByName(sheetName);
    if (!sh) return { ok: false, error: 'Sheet "' + sheetName + '" not found in Master spreadsheet.' };

    const numRows = grid.length;
    const numCols = grid.reduce(function (m, r) { return Math.max(m, r.length); }, 1);
    const normalized = grid.map(function (r) {
        const row = r.slice(0, numCols);
        while (row.length < numCols) row.push('');
        return row;
    });

    try {
        sh.clearContents();
        sh.getRange(1, 1, numRows, numCols).setValues(normalized);
        sh.getRange(1, 1, 1, numCols).setFontWeight('bold');
        delete _MASTER_RAW_CACHE[sheetName]; // so pricing calcs pick up the change immediately
        return { ok: true, rows: numRows, cols: numCols };
    } catch (e) {
        return { ok: false, error: e.message };
    }
}

// ═══════════════════════════════════════════════════════════════════════════
//  MASTER PRICE CALCULATOR SHEET — fallback-aware reads
//  Tries this spreadsheet first; if a sheet/row/column isn't there, every
//  caller below falls back to the old backend-sheet logic unchanged.
// ═══════════════════════════════════════════════════════════════════════════
const MASTER_SHEET_ID = '1kOYyyiX6tbew9yTsovCgSrZpTzDyeg6d4RoL2H4vvSU';

let _MASTER_SS_CACHE = null;
function _masterSS() {
    if (_MASTER_SS_CACHE === null) {
        try { _MASTER_SS_CACHE = SpreadsheetApp.openById(MASTER_SHEET_ID); }
        catch (e) { _MASTER_SS_CACHE = false; }
    }
    return _MASTER_SS_CACHE || null;
}

const _MASTER_RAW_CACHE = {};
function _readMasterRaw(sheetName) {
    if (sheetName in _MASTER_RAW_CACHE) return _MASTER_RAW_CACHE[sheetName];
    const ss = _masterSS();
    if (!ss) { _MASTER_RAW_CACHE[sheetName] = null; return null; }
    const sh = ss.getSheetByName(sheetName);
    if (!sh) { _MASTER_RAW_CACHE[sheetName] = null; return null; }
    _MASTER_RAW_CACHE[sheetName] = sh.getDataRange().getValues();
    return _MASTER_RAW_CACHE[sheetName];
}

// Master layout is always: col A = Category, col B = HEAD, col C+ = one column per variant (named in row 1).
function _masterVariantColIndex(data, variant) {
    if (!data || !data.length) return -1;
    const header = data[0];
    if (variant == null || variant === '') {
        // single-variant sheets (e.g. MULTILAYER) — exactly one data column at index 2
        return header.length === 3 ? 2 : -1;
    }
    const want = _normTight(variant);
    for (let c = 2; c < header.length; c++) {
        if (_normTight(String(header[c] || '')) === want) return c;
    }
    return -1;
}

function _masterFindRow(data, headLabel) {
    if (!data) return -1;
    const want = _norm(headLabel);
    for (let i = 1; i < data.length; i++) {
        if (_norm(String(data[i][1] || '')) === want) return i;
    }
    return -1;
}

// Single-cell lookup. Returns {ok:false} if the Master sheet/row/column isn't usable —
// callers should fall back to their existing old-sheet logic in that case.
function _masterGetValue(sheetName, headLabel, variant) {
    const data = _readMasterRaw(sheetName);
    if (!data) return { ok: false };
    const row = _masterFindRow(data, headLabel);
    if (row === -1) return { ok: false };
    const col = _masterVariantColIndex(data, variant);
    if (col === -1) return { ok: false };
    const val = data[row][col];
    if (val === '' || val === null || val === undefined) return { ok: false };
    return { ok: true, value: val };
}

// All "Payment Term" rows for one variant column. Returns null (→ fall back) if unusable.
function _masterGetCreditTerms(sheetName, variant) {
    const data = _readMasterRaw(sheetName);
    if (!data) return null;
    const col = _masterVariantColIndex(data, variant);
    if (col === -1) return null;
    const out = {};
    for (let i = 1; i < data.length; i++) {
        if (_norm(String(data[i][0] || '')) !== 'payment term') continue;
        const label = String(data[i][1] || '').trim();
        if (!label) continue;
        const _rawVal = data[i][col];
        const s = (_rawVal === null || _rawVal === undefined) ? '' : String(_rawVal).trim();
        if (s.endsWith('%')) out[label] = parseFloat(s) / 100;
        else if (s !== '' && !isNaN(Number(s))) out[label] = Number(s);
    }
    return Object.keys(out).length ? out : null;
}

// All "Discount" rows that parse as a quantity range, for one variant column.
// Returns null (→ fall back) if unusable.
function _masterGetQtyTable(sheetName, variant) {
    const data = _readMasterRaw(sheetName);
    if (!data) return null;
    const col = _masterVariantColIndex(data, variant);
    if (col === -1) return null;
    const out = [];
    for (let i = 1; i < data.length; i++) {
        if (_norm(String(data[i][0] || '')) !== 'discount') continue;
        const label = String(data[i][1] || '').trim();
        const range = _parseQtyRange(label); // naturally skips the "Unit" marker row
        if (!range) continue;
        const _rawVal = data[i][col];
        const s = (_rawVal === null || _rawVal === undefined) ? '' : String(_rawVal).trim();
        let discount;
        if (s.endsWith('%')) discount = parseFloat(s) / 100;
        else if (s !== '' && !isNaN(Number(s))) discount = Number(s);
        else continue;
        out.push({ label: label, min: range.min, max: range.max, discount: discount });
    }
    return out.length ? out : null;
}

// Reads the one shared "Photos" row from a Master category sheet: Category = Photos,
// HEAD column holds every product's photo link for that sheet, comma-separated.
// Same row applies to every variant/chart generated from that sheet (not per-column).
function _masterGetPhotoLinks(sheetName) {
    const data = _readMasterRaw(sheetName);
    if (!data) return [];
    for (let i = 1; i < data.length; i++) {
        if (_norm(String(data[i][0] || '')) !== 'photos') continue;
        const raw = String(data[i][1] || '').trim();
        if (!raw) return [];
        return raw.split(',').map(function (s) { return _drivePhoto(s.trim()); }).filter(Boolean);
    }
    return [];
}

// ═══════════════════════════════════════════════════════════════════════════
//  PRICING SHEET HELPERS
// ═══════════════════════════════════════════════════════════════════════════

const _RAW_CACHE = {};
const _SHEET_OBJ_CACHE = {};

function _readRaw(sheetName) {
    if (_RAW_CACHE[sheetName]) return _RAW_CACHE[sheetName];
    const sh = _getSheet(sheetName);
    if (!sh) throw new Error('Pricing sheet not found: ' + sheetName);
    _RAW_CACHE[sheetName] = sh.getDataRange().getValues();
    return _RAW_CACHE[sheetName];
}

function _getSheet(sheetName) {
    if (!_SHEET_OBJ_CACHE[sheetName]) {
        _SHEET_OBJ_CACHE[sheetName] = _ss().getSheetByName(sheetName);
    }
    return _SHEET_OBJ_CACHE[sheetName];
}

function _findValueByLabel(sheetName, label, columnIndexForLabel, columnIndexForValue) {
    const data = _readRaw(sheetName);
    const target = _norm(label);

    // Explicit columns: use them
    if (columnIndexForLabel != null && columnIndexForValue != null) {
        for (let i = 0; i < data.length; i++) {
            if (_norm(data[i][columnIndexForLabel]) === target) return data[i][columnIndexForValue];
        }
        return null;
    }

    // Auto-detect: find label in any column, return next column
    // ONLY return if adjacent value is numeric (skip header rows where adjacent is another text label)
    for (let i = 0; i < data.length; i++) {
        for (let c = 0; c < data[i].length; c++) {
            if (_norm(String(data[i][c] || '')) === target) {
                if (c + 1 < data[i].length) {
                    const val = data[i][c + 1];
                    const s = String(val || '').trim();
                    if (s && !isNaN(Number(s))) return val; // numeric → return
                    // else: text value (header row) → keep searching
                }
            }
        }
    }
    return null;
}

function _findVariantValue(sheetName, label, variant) {
    // MASTER-FIRST
    const _m = _masterGetValue(sheetName, label, variant);
    if (_m.ok) return _m.value;
    let data;
    try { data = _readRaw(sheetName); } catch (e) { return null; }
    const v = String(variant || '').trim().toUpperCase();
    const isPrinted = (v === 'PRINTED');
    const target = _norm(label);
    for (let i = 0; i < data.length; i++) {
        for (let c = 0; c < data[i].length; c++) {
            if (_norm(String(data[i][c] || '')) === target) {
                const primaryOff = isPrinted ? 2 : 1;
                const fallbackOff = isPrinted ? 1 : 2;
                for (const off of [primaryOff, fallbackOff]) {
                    const vc = c + off;
                    if (vc < data[i].length) {
                        const val = data[i][vc];
                        if (val !== '' && val != null && !isNaN(Number(val))) return val;
                    }
                }
                break;
            }
        }
    }
    return null;
}

// ── FIXED: Flexible header matching for 'credit terms' variations ─────────────
function _readCreditTermsAgnostic(sheetName, valueCol) {
    const data = _readRaw(sheetName);
    const out = {};
    let started = false;
    let labelCol = -1;
    for (let i = 0; i < data.length; i++) {
        if (!started) {
            for (let c = 0; c < data[i].length; c++) {
                const n = _norm(String(data[i][c] || ''));
                // Flexible: matches 'credit terms', 'credit terms (per cb)', 'credit term', etc.
                if (n.indexOf('credit term') === 0) {
                    started = true; labelCol = c;
                    // FIXED: auto-detect value column if not explicitly provided
                    if (valueCol == null) valueCol = labelCol + 1;
                    break;
                }
            }
            continue;
        }
        const cell = _norm(String(data[i][labelCol] || ''));
        if (!cell) { if (Object.keys(out).length > 0) break; continue; }
        if (cell.indexOf('quantity') === 0 || cell.indexOf('discount') === 0) break;
        if (cell.indexOf('added value') === 0 || cell.indexOf('added discount') === 0) continue;
        if (cell === 'plain' || cell === 'printed' || cell === 'colored' || cell === 'colour' ||
            cell.indexOf('bale') === 0 || cell.indexOf('bail') === 0 ||
            cell.indexOf('fully') === 0 || cell.indexOf('fuly') === 0 ||
            cell.indexOf('semi') === 0) continue;
        const val = data[i][valueCol];
        const sValC = (val === null || val === undefined) ? '' : String(val).trim();
        let parsedValC;
        if (sValC.endsWith('%')) {
            parsedValC = parseFloat(sValC) / 100; // e.g. "5%" → 0.05
        } else if (val !== '' && val != null && !isNaN(Number(val))) {
            parsedValC = Number(val) || 0;
        } else { continue; }
        out[String(data[i][labelCol]).trim()] = parsedValC;
    }
    return out;
}

// ── FIXED: Flexible header matching for quantity table ────────────────────────
function _readQtyTableAgnostic(sheetName, valueCol) {
    const data = _readRaw(sheetName);
    const out = [];
    let started = false;
    let labelCol = -1;
    for (let i = 0; i < data.length; i++) {
        if (!started) {
            for (let c = 0; c < data[i].length; c++) {
                const n = _norm(String(data[i][c] || ''));
                if ((n.indexOf('quan') === 0 || n.indexOf('discount in rs') === 0) && n.indexOf('credit') === -1) { // 'quan' matches 'quantity' AND typo 'quanitiy'
                    started = true; labelCol = c;
                    // FIXED: auto-detect value column if not explicitly provided
                    if (valueCol == null) valueCol = labelCol + 1;
                    break;
                }
            }
            continue;
        }
        const cell = _norm(String(data[i][labelCol] || ''));
        if (!cell) { if (out.length > 0) break; continue; }
        if (cell.indexOf('added discount') === 0 || cell.indexOf('discount in rs') === 0) continue;
        if (cell.indexOf('transportation') === 0 || cell.indexOf('dye') === 0 ||
            cell.indexOf('cylinder') === 0 || cell.indexOf('credit') === 0) break;
        const val = data[i][valueCol];
        const sValQ = (val === null || val === undefined) ? '' : String(val).trim();
        let parsedValQ;
        if (sValQ.endsWith('%')) {
            parsedValQ = parseFloat(sValQ) / 100; // e.g. "5%" → 0.05
        } else if (val !== '' && val != null && !isNaN(Number(val))) {
            parsedValQ = Number(val) || 0;
        } else { continue; }
        const range = _parseQtyRange(String(data[i][labelCol]));
        if (range) {
            out.push({ label: String(data[i][labelCol]).trim(), min: range.min, max: range.max, discount: parsedValQ });
        }
    }
    return out;
}

function _readCreditTermsVariant(sheetName, variant) {
    // MASTER-FIRST
    const _m = _masterGetCreditTerms(sheetName, variant);
    if (_m) return _m;
    const v = String(variant || '').trim().toUpperCase();
    const valueCol = (v === 'PRINTED') ? 4 : 3;
    return _readCreditTermsAgnostic(sheetName, valueCol);
}

function _readQuantityTableVariant(sheetName, variant) {
    // MASTER-FIRST
    const _m = _masterGetQtyTable(sheetName, variant);
    if (_m) return _m;
    const v = String(variant || '').trim().toUpperCase();
    const valueCol = (v === 'PRINTED') ? 4 : 3;
    return _readQtyTableAgnostic(sheetName, valueCol);
}

function _readCreditTerms(sheetName, columnIndexForLabel, columnIndexForValue) {
    // MASTER-FIRST (single-variant sheets like MULTILAYER)
    const _m = _masterGetCreditTerms(sheetName, null);
    if (_m) return _m;
    // FIXED: pass null to let agnostic auto-detect (labelCol+1)
    // This handles MULTILAYER (label col C, value col D) AND STRETCH_FILM (label col D, value col E)
    return _readCreditTermsAgnostic(sheetName, columnIndexForValue == null ? null : columnIndexForValue);
}

function _readQuantityTable(sheetName, columnIndexForLabel, columnIndexForValue) {
    // MASTER-FIRST (single-variant sheets like MULTILAYER)
    const _m = _masterGetQtyTable(sheetName, null);
    if (_m) return _m;
    // FIXED: same auto-detection
    return _readQtyTableAgnostic(sheetName, columnIndexForValue == null ? null : columnIndexForValue);
}

function _readPlasticCreditTerms(sheetName, variant) {
    // MASTER-FIRST
    const _m = _masterGetCreditTerms(sheetName, variant);
    if (_m) return _m;
    const col = _plasticVariantCol(variant);
    if (col === -1) return {};
    try {
        return _readCreditTermsAgnostic(sheetName, col);
    } catch (e) {
        return {};
    }
}

// MASTER-FIRST — Master stores PLAIN brackets as simple discrete rows (50 KG, 100 KG, ...),
// same shape as PRINTED. Converted here into cumulative ranges (1-50, 51-100, ...) to match
// what _findQtyDiscount expects.
function _plasticMasterQtyTable(sheetName, variant) {
    const data = _readMasterRaw(sheetName);
    if (!data) return null;
    const col = _masterVariantColIndex(data, variant);
    if (col === -1) return null;
    const rows = [];
    for (let i = 1; i < data.length; i++) {
        if (_norm(String(data[i][0] || '')) !== 'discount') continue;
        const label = String(data[i][1] || '').trim();
        const num = Number(label.replace(/[^\d.]/g, ''));
        if (!num) continue; // skips the "Unit" marker row
        const val = data[i][col];
        if (val === '' || val == null || isNaN(Number(val))) continue;
        rows.push({ label: label, threshold: num, discount: Number(val) });
    }
    if (!rows.length) return null;
    rows.sort(function (a, b) { return a.threshold - b.threshold; });
    const out = [];
    let prevTh = 0;
    for (let i = 0; i < rows.length; i++) {
        const isLast = (i === rows.length - 1);
        out.push({ label: rows[i].label, min: (i === 0) ? 1 : (prevTh + 1), max: isLast ? Infinity : rows[i].threshold, discount: rows[i].discount });
        prevTh = rows[i].threshold;
    }
    return out;
}

function _readPlasticQtyTable(sheetName, variant) {
    // MASTER-FIRST
    const _m = _plasticMasterQtyTable(sheetName, variant);
    if (_m) return _m;
    const col = _plasticVariantCol(variant);
    if (col === -1) return [];
    let data;
    try { data = _readRaw(sheetName); } catch (e) { return []; }
    const rows = [];
    let started = false;
    let labelCol = -1;
    for (let i = 0; i < data.length; i++) {
        if (!started) {
            for (let c = 0; c < data[i].length; c++) {
                const n = _norm(String(data[i][c] || ''));
                if (n.indexOf('discount in rs') === 0 || n.indexOf('quantity') === 0) {
                    started = true; labelCol = c; break;
                }
            }
            continue;
        }
        const cell = _norm(String(data[i][labelCol] || ''));
        if (!cell) { if (rows.length > 0) break; continue; }
        if (cell.indexOf('dye') === 0 || cell.indexOf('cylinder') === 0 ||
            cell.indexOf('added discount') === 0) break;
        const label = String(data[i][labelCol]).trim();
        const num = Number(label.replace(/[^\d.]/g, ''));
        if (!num) continue;
        const val = data[i][col];
        if (val === '' || val == null) continue;
        rows.push({ label: label, threshold: num, discount: Number(val) || 0 });
    }
    rows.sort(function (a, b) { return a.threshold - b.threshold; });
    const out = [];
    let prevTh = 0;
    for (let i = 0; i < rows.length; i++) {
        const isLast = (i === rows.length - 1);
        out.push({ label: rows[i].label + ' KG', min: (i === 0) ? 1 : (prevTh + 1), max: isLast ? Infinity : rows[i].threshold, discount: rows[i].discount });
        prevTh = rows[i].threshold;
    }
    return out;
}

// Translates the old Category_Sub + Variant_Type combo into the Master sheet's
// exact column header text for PP_STRAPPING_ROLLS.
function _strapMasterVariantName(sub, variant) {
    const s = _normTight(sub);
    const v = _normTight(variant);
    if (s === 'bailpatti' || s === 'balepatti') {
        if (v === 'colored' || v === 'coloured') return 'BAIL PATTI COLORED';
        if (v === 'white' || v === 'plain' || v === 'printed' || v === 'bailpatti' || v === 'balepatti' || v === '') return 'BAIL PATTI COLORED';
        return null;
    }
    if (s === 'handtieingpatticolored' || s === 'handtieingpatti' ||
        s === 'handtyingpatticolored' || s === 'handtyingpatti') return 'HAND TIEING PATTI COLORED';
    if (s === 'specialgrade' || s === 'specialgradeplain') return 'SPECIAL GRADE';
    if (s === 'nexttovirgin' || s === 'nexttovirginplain') return 'NEXT TO VIRGIN';
    if (s === 'purevirgin' || s === 'purevirginplain') return 'PURE VIRGIN';
    return null;
}

function _strapCellMaster(sheetName, label, sub, variant, col) {
    const mv = _strapMasterVariantName(sub, variant);
    if (mv) {
        const m = _masterGetValue(sheetName, label, mv);
        if (m.ok) return m.value;
    }
    return _readStrapCellByCol(sheetName, label, col);
}

function _readStrapCreditTerms(sheetName, sub, variant) {
    // MASTER-FIRST
    const mv = _strapMasterVariantName(sub, variant);
    if (mv) { const m = _masterGetCreditTerms(sheetName, mv); if (m) return m; }
    const col = _strapColForSubVariant(sub, variant);
    if (col === -1) return {};
    return _readCreditTermsAgnostic(sheetName, col);
}

function _readStrapQtyTable(sheetName, sub, variant) {
    // MASTER-FIRST
    const mv = _strapMasterVariantName(sub, variant);
    if (mv) { const m = _masterGetQtyTable(sheetName, mv); if (m) return m; }
    const col = _strapColForSubVariant(sub, variant);
    if (col === -1) return [];
    return _readQtyTableAgnostic(sheetName, col);
}

// Translates the old ROLL FORM/SHEET FORM variant into the Master sheet's ROLLS/SHEETS header.
function _epeMasterVariantName(variant) {
    const v = _normTight(variant);
    if (v === 'rollform' || v === 'rolls' || v === 'roll') return 'ROLL FORM';
    if (v === 'sheetform' || v === 'sheets' || v === 'sheet') return 'SHEET FORM';
    return null;
}

function _readEpeCreditTerms(sheetName, variant) {
    // MASTER-FIRST
    const mv = _epeMasterVariantName(variant);
    if (mv) { const m = _masterGetCreditTerms(sheetName, mv); if (m) return m; }
    const col = _epeVariantCol(variant);
    if (col === -1) return {};
    return _readCreditTermsAgnostic(sheetName, col);
}

function _readEpeRollsQtyTable(sheetName) {
    // MASTER-FIRST
    const _m = _masterGetQtyTable(sheetName, 'ROLL FORM');
    if (_m) return _m;
    const data = _readRaw(sheetName);
    const out = [];
    let started = false;
    let labelCol = -1;
    for (let i = 0; i < data.length; i++) {
        if (!started) {
            for (let c = 0; c < data[i].length; c++) {
                const n = _norm(String(data[i][c] || ''));
                if (n.indexOf('quantity') === 0) { started = true; labelCol = c; break; }
            }
            continue;
        }
        const cell = _norm(String(data[i][labelCol] || ''));
        if (!cell) { if (out.length > 0) break; continue; }
        if (cell.indexOf('added discount') === 0) continue;
        const val = data[i][4];
        if (val === '' || val == null) continue;
        const range = _parseQtyRange(String(data[i][labelCol]));
        if (range) out.push({ label: String(data[i][labelCol]).trim(), min: range.min, max: range.max, discount: parsedValQ });
    }
    return out;
}

// Translates the old machine variant string into the Master sheet's exact column header.
function _machineMasterVariantName(variant) {
    let v = _normTight(variant);
    if (v.indexOf('machine', v.length - 7) !== -1) v = v.substring(0, v.length - 7);
    if (v === 'balepatti' || v === 'bailpatti') return 'BALE PATTI';
    if (v === 'fullyautomatic' || v === 'fulyautomatic' || v === 'fullyauto' || v === 'fulyauto' || v === 'fully' || v === 'fuly') return 'FULLY AUTOMATIC';
    if (v === 'semiautomatic' || v === 'semiauto' || v === 'semi') return 'SEMI AUTOMATIC';
    return null;
}

function _machineCellMaster(sheetName, label, variant, col) {
    const mv = _machineMasterVariantName(variant);
    if (mv) {
        const m = _masterGetValue(sheetName, label, mv);
        if (m.ok) return m.value;
    }
    return _readMachineCellByCol(sheetName, label, col);
}

function _readMachineCreditTerms(sheetName, variant) {
    // MASTER-FIRST
    const mv = _machineMasterVariantName(variant);
    if (mv) { const m = _masterGetCreditTerms(sheetName, mv); if (m) return m; }
    const col = _machineVariantCol(variant);
    if (col === -1) return {};
    return _readCreditTermsAgnostic(sheetName, col);
}

function _readTearOffRollsCreditTerms(sheetName, variant) {
    // MASTER-FIRST
    const m = _masterGetCreditTerms(sheetName, variant);
    if (m) return m;
    const col = _tearOffSizeCol(variant);
    if (col === -1) return {};
    return _readCreditTermsAgnostic(sheetName, col);
}

function _readTearOffRollsQtyTable(sheetName, variant) {
    // MASTER-FIRST
    const m = _masterGetQtyTable(sheetName, variant);
    if (m) return m;
    const col = _tearOffSizeCol(variant);
    if (col === -1) return [];
    return _readQtyTableAgnostic(sheetName, col);
}

function _readGarbageBagsCreditTerms(sheetName, variantNorm) {
    const isColored = (variantNorm === 'COLORED');
    const valueCol = isColored ? 5 : 4;
    return _readCreditTermsAgnostic(sheetName, valueCol);
}

function _readGarbageBagsQtyTable(sheetName, variantNorm) {
    const isColored = (variantNorm === 'COLORED');
    const valueCol = isColored ? 5 : 4;
    return _readQtyTableAgnostic(sheetName, valueCol);
}

function _parseQtyRange(label) {
    const s = String(label).trim();
    let m = s.match(/^(\d+)\s*\+/);
    if (m) return { min: Number(m[1]), max: Infinity };
    m = s.match(/^(\d+)\s*-\s*(\d+)/);
    if (m) return { min: Number(m[1]), max: Number(m[2]) };
    m = s.match(/^(\d+)/);
    if (m) return { min: Number(m[1]), max: Number(m[1]) };
    return null;
}

function _findQtyDiscount(table, qty) {
    for (let i = 0; i < table.length; i++) {
        const r = table[i];
        if (qty >= r.min && qty <= r.max) return { discount: r.discount, label: r.label };
    }
    return { discount: 0, label: null };
}

// ─── RATE MATRIX (qty = 0) ────────────────────────────────────────────────────

function _qtyBracketsFor(product, map) {
    const cat = String(product.categoryMain || '').trim().toUpperCase();
    const variant = String(product.variantType || '').trim().toUpperCase();
    const sub = _norm(product.categorySub);
    const ANY = [{ label: 'Any Qty', min: 1, max: Infinity }];

    try {
        if (cat === 'AIR BUBBLE' || cat === 'AIR_BUBBLE') {
            return [
                { label: '1-19 ROLLS', min: 1, max: 19 },
                { label: '20-29 ROLLS', min: 20, max: 29 },
                { label: '30-49 ROLLS', min: 30, max: 49 },
                { label: '50-99 ROLLS', min: 50, max: 99 },
                { label: '100+ ROLLS', min: 100, max: Infinity }
            ];
        }

        if (cat === 'CORRUGATED BOXES' || cat === 'CORRUGATED_BOXES' || cat === 'MACHINES') return ANY;

        if (cat === 'GARBAGE BAGS ON ROLLS' || cat === 'GARBAGE_BAGS_ON_ROLLS') {
            const subN = _normTight(product.categorySub || '');
            if (subN === 'inner' || subN === 'outer') return ANY;
            let col = _tearOffSizeCol(product.variantType || '');
            if (col === -1) col = _tearOffSizeCol(product.categorySub || '');
            const sizeLabel = col === 3 ? 'SMALL' : col === 4 ? 'MEDIUM' : col === 5 ? 'LARGE' : 'EXTRA LARGE';
            return _readTearOffRollsQtyTable('GARBAGE_BAGS_TEAR_OFF_ROLLS', sizeLabel);
        }

        if (cat === 'GARBAGE BAGS' || cat === 'GARBAGE_BAGS') {
            if (sub === 'garbage bags on rolls' || sub === 'garbage bag on rolls') {
                return _readTearOffRollsQtyTable('GARBAGE_BAGS_TEAR_OFF_ROLLS', product.variantType);
            }
            // PRINTED (and PLAIN/COLORED) all price off the single "PLAIN / COLORED"
            // Master column — read its Discount brackets directly instead of falling
            // through to the old BLACK-only reader, which returns nothing useful here.
            const isPlainColoredVariant = (variant.indexOf('PLAIN') !== -1 && variant.indexOf('COLOR') !== -1)
                || variant === 'PLAIN / COLORED' || variant === 'PLAIN/COLORED'
                || variant === 'PRINTED' || variant === 'COLORED' || variant === 'COLOURED';
            if (isPlainColoredVariant) {
                const mQty = _masterGetQtyTable('GARBAGE_BAGS', 'PLAIN / COLORED');
                if (mQty) return mQty;
            }
            const vN = (variant === 'COLOURED' || variant === 'COLORED') ? 'COLORED' : 'BLACK';
            return _readGarbageBagsQtyTable('GARBAGE_BAGS', vN);
        }

        if (cat === 'PP STRAPPING ROLLS' || cat === 'PP_STRAPPING_ROLLS' || cat === 'BALE PATTI') {
            return _readStrapQtyTable('PP_STRAPPING_ROLLS', product.categorySub, product.variantType);
        }

        if (cat === 'EPE LAMINATED' || cat === 'EPE_LAMINATED') {
            const lamQ = _epeLamCol(product);
            if (lamQ && lamQ.isBig) return _masterGetQtyTable('EPE_LAMINATED', lamQ.colName) || ANY;
            return ANY;
        }

        if (cat === 'EPE FOAM' || cat === 'EPE_FOAM') {
            const formQ = _epeForm(product);
            if (formQ && formQ.isRoll) return _readEpeRollsQtyTable('EPE_FOAM');
            return ANY;
        }

        if (cat === 'CARRY BAG') {
            if (sub.indexOf('bio') === 0 || sub.indexOf('compostable') >= 0 || sub.indexOf('biodegradable') >= 0) {
                if (variant === 'PRINTED') {
                    return BIOCOMPOSTABLE_PRINTED_BRACKETS.map(function (b) {
                        const n = Number(String(b).replace(/[^\d.]/g, ''));
                        // The "50 KG" bracket is the below-minimum-order surcharge tier — it applies
                        // to qty < 50, so sample it below the boundary, not exactly at it.
                        if (b === '50 KG') return { label: b, min: 1, max: 49 };
                        return { label: b, min: n, max: n };
                    });
                }
                return _readQuantityTableVariant('BIOCOMPOSTABLE_CARRY_BAG', variant);
            }
            if (sub.indexOf('plastic') >= 0) {
                if (_normTight(variant) === 'printed') {
                    return PLASTIC_PRINTED_BRACKETS.map(function (b) {
                        const n = Number(String(b).replace(/[^\d.]/g, ''));
                        return { label: b, min: n, max: n };
                    });
                }
                return _readPlasticQtyTable('PLASTIC_CARRY_BAG', product.variantType);
            }
            return ANY;
        }

        if (cat === 'BOPP CELLO TAPE' || cat === 'BOPP_CELLO_TAPE') return ANY;

        // STRETCH FILM — Discount brackets differ by core size (1"/3" CORE are separate
        // Master columns), same as the actual calculation. Fall back to ANY if unresolved.
        if (cat === 'LDPE STRETCH FILM ROLLS') {
            let coreSuffix = null;
            if (sub.indexOf('1"') === 0 || sub === '1" core') coreSuffix = '1" CORE';
            else if (sub.indexOf('3"') === 0 || sub === '3" core') coreSuffix = '3" CORE';
            if (coreSuffix) {
                const mQty = _masterGetQtyTable(map.sheet, coreSuffix);
                if (mQty) return mQty;
            }
            return _readQuantityTable(map.sheet);
        }

        const VARIANT_CATS = ['HM', 'LD/LDPE', 'LDPE', 'LD_LDPE', 'LD / LDPE', 'PP',
            'PVC SHRINK', 'PVC_SHRINK', 'PP WOVEN FABRIC', 'PP WOVEN FABRICS', 'PP_WOVEN_FABRICS'];
        if (VARIANT_CATS.indexOf(cat) !== -1) {
            return _readQuantityTableVariant(map.sheet, variant);
        }
        return _readQuantityTable(map.sheet);
    } catch (e) {
        return ANY;
    }
}

function _buildRateMatrix(product, map, extras, handlerFn) {
    const terms = getPaymentTerms(product.sku);
    const termList = (terms && terms.length) ? terms : ['PAYMENT ON PROFORMA'];
    let brackets = _qtyBracketsFor(product, map) || [];
    if (!brackets.length) brackets = [{ label: 'Any Qty', min: 1, max: Infinity }];

    const rows = [];
    let uom = product.uom || '';
    let isDual = false;

    brackets.forEach(function (b) {
        // For open-ended "+" brackets, sample one unit above the boundary (e.g. 301, not 300)
        // so the preview doesn't collide with the previous bracket's inclusive upper limit.
        const isOpenEnded = (b.max === Infinity || b.max == null);
        const repQty = (b.min && isFinite(b.min)) ? (isOpenEnded ? b.min + 1 : b.min) : 1;
        const cells = termList.map(function (t) {
            try {
                const res = handlerFn(product, repQty, t, map.sheet, extras);
                if (!res || res.error || res.finalRate == null) {
                    return { rate: null, error: (res && res.error) ? res.error : 'n/a' };
                }
                if (res.uom) uom = res.uom;
                if (res.boxRate != null && res.pieceRate != null) {
                    isDual = true;
                    return { rate: res.pieceRate, boxRate: res.boxRate };
                }
                return { rate: res.finalRate };
            } catch (err) {
                return { rate: null, error: err.message };
            }
        });
        const rowLabel = (b.label === 'Any Qty') ? String(product.categoryMain || 'Any Qty').toUpperCase() : b.label;
        rows.push({ label: rowLabel, min: b.min, max: (b.max === Infinity ? null : b.max), cells: cells });
    });

    return { terms: termList, rows: rows, uom: uom, dual: isDual };
}

// UNIVERSAL RULE: qty discount ONLY on PROFORMA. PROFORMA is NEVER credit.
// FIX: bracket auto-derivation — qty entered at top, bracket derived here

// ─── PARSE PERCENT OR FLAT VALUE ─────────────────────────────────────────────
// "29.32%" → 0.2932 | "58" → 58 | "" → 0
function _parsePctValue(v) {
    const s = String(v || '').trim();
    if (s.endsWith('%')) return parseFloat(s) / 100;
    return Number(s) || 0;
}

function _deriveBiocompPrintedBracket(qty) {
    // Mapping from PLAIN qty ranges to PRINTED brackets (per sheet structure)
    if (qty <= 0) return '50 KG';
    if (qty < 50) return '50 KG';
    if (qty <= 100) return '100 KG';
    if (qty <= 150) return '150 KG';
    if (qty <= 200) return '200 KG';
    if (qty <= 300) return '300 KG';
    return '400 KG+';
}

function _derivePlasticPrintedBracket(qty) {
    // Plastic Printed brackets in sheet: 50, 100, 200, 500, 1000
    if (qty <= 50) return '50 KG';
    if (qty <= 100) return '100 KG';
    if (qty <= 200) return '200 KG';
    if (qty <= 500) return '500 KG';
    return '1000 KG+';
}

function _shouldApplyQtyDiscount(paymentTerm, creditMap) {
    // SHEET-DRIVEN: qty discount applies when chosen payment term has 0 credit.
    // This works regardless of how the term is named in the sheet (PROFORMA, ADVANCE, CASH, etc.)
    if (creditMap !== undefined && creditMap !== null) {
        const v = creditMap[paymentTerm];
        if (v == null) return true;
        return Number(v) === 0;
    }
    // Legacy fallback (still used when no credit map is passed)
    const t = _norm(paymentTerm);
    return t === 'payment on proforma' || t === 'proforma' || t === 'advance' || t === 'cash';
}

// ═══════════════════════════════════════════════════════════════════════════
//  CATEGORY HANDLERS
// ═══════════════════════════════════════════════════════════════════════════

const _PRICING_HANDLERS = {

    stretchFilm: function (product, qty, paymentTerm, sheetName, extras) {
        const sub = String(product.categorySub || '').trim().toUpperCase();
        let coreSuffix;
        if (sub.indexOf('1"') === 0 || sub === '1" CORE') coreSuffix = '1" CORE';
        else if (sub.indexOf('3"') === 0 || sub === '3" CORE') coreSuffix = '3" CORE';
        else {
            return { configured: true, error: 'Core size not set in inventory. Please update Category_Sub for SKU ' + product.sku + ' to either "1\\" CORE" or "3\\" CORE".', finalRate: null, breakdown: [] };
        }
        // MASTER-FIRST
        const _mInc = _masterGetValue(sheetName, 'INCOMING', coreSuffix);
        const _mMar = _masterGetValue(sheetName, 'MARGIN', coreSuffix);
        const incoming = Number((_mInc.ok ? _mInc.value : _findValueByLabel(sheetName, 'INCOMING ' + coreSuffix)) || 0);
        const margin = Number((_mMar.ok ? _mMar.value : _findValueByLabel(sheetName, 'MARGIN ' + coreSuffix)) || 0);
        if (!incoming) {
            return { configured: true, error: 'Could not read "INCOMING ' + coreSuffix + '" from STRETCH_FILM sheet.', finalRate: null, breakdown: [] };
        }
        const sellingPrice = incoming + margin;
        // MASTER-FIRST — read the correct core-size column directly (3" CORE / 1" CORE
        // are separate columns in Master, so the generic single-column check can't see them)
        const credit = _masterGetCreditTerms(sheetName, coreSuffix) || _readCreditTerms(sheetName);
        // Credit Term and Quantity Discount now always combine (no longer mutually exclusive)
        const creditAdd = (credit[paymentTerm] !== undefined) ? credit[paymentTerm] : 0;
        const qtyTable = _masterGetQtyTable(sheetName, coreSuffix) || _readQuantityTable(sheetName);
        const qtyMatch = _findQtyDiscount(qtyTable, qty);
        const raw = sellingPrice + creditAdd - qtyMatch.discount;
        const finalRate = Math.round(raw);
        const flags = [];
        if (qty >= 1000) flags.push({ type: 'paid_delivery', text: '🚚 Paid delivery available for this order (1000+ KG eligible)' });
        return {
            configured: true, error: null, coreSize: sub, finalRate: finalRate,
            pieceRate: null, boxRate: null, total: Math.round(finalRate * qty), uom: product.uom || 'KG',
            breakdown: [
                { label: 'Incoming (' + coreSuffix + ', from sheet)', value: incoming, sign: '=' },
                { label: 'Margin (' + coreSuffix + ')', value: margin, sign: '+' },
                { label: 'Selling Price', value: sellingPrice, sign: '=', subtotal: true },
                { label: 'Credit Term: ' + paymentTerm, value: creditAdd, sign: creditAdd >= 0 ? '+' : '−' },
                { label: 'Qty Discount' + (qtyMatch.label ? ' (' + qtyMatch.label + ')' : '') + (qtyMatch.blocked ? ' — NOT APPLIED (credit term in use)' : ''), value: qtyMatch.discount, sign: '−', blocked: !!qtyMatch.blocked },
                { label: 'Final Rate (rounded)', value: finalRate, sign: '=', highlight: true }
            ],
            flags: flags
        };
    },

    multilayer: function (product, qty, paymentTerm, sheetName, extras) {
        const incoming = Number((extras && extras.incomingRate) || 0);
        const cylinder = Number((extras && extras.cylinderCost) || 0);
        if (!incoming || incoming <= 0) {
            return { configured: true, error: 'Please enter the Incoming Rate (₹/Kg) for this multilayer item.', finalRate: null, breakdown: [] };
        }
        // MASTER-FIRST
        const _mMar = _masterGetValue(sheetName, 'MARGIN', null);
        const margin = Number((_mMar.ok ? _mMar.value : _findValueByLabel(sheetName, 'MARGIN')) || 0);
        const credit = _readCreditTerms(sheetName);
        // Credit Term and Quantity Discount now always combine (no longer mutually exclusive)
        const creditAdd = (credit[paymentTerm] !== undefined) ? credit[paymentTerm] : 0;
        const qtyTable = _readQuantityTable(sheetName);
        const qtyMatch = _findQtyDiscount(qtyTable, qty);
        const sellingPrice = incoming + margin;
        const raw = sellingPrice + creditAdd - qtyMatch.discount;
        const finalRate = Math.round(raw);
        const warnings = [];
        if (!cylinder) warnings.push('Cylinder Cost was not entered. Treating it as ₹ 0.');
        return {
            configured: true, error: null, finalRate: finalRate, pieceRate: null, boxRate: null,
            total: Math.round(finalRate * qty), uom: product.uom || 'KG',
            oneTime: cylinder > 0 ? { label: 'Cylinder Cost (one-time)', value: cylinder } : null,
            breakdown: [
                { label: 'Incoming Rate (entered by staff)', value: incoming, sign: '=' },
                { label: 'Margin', value: margin, sign: '+' },
                { label: 'Selling Price', value: sellingPrice, sign: '=', subtotal: true },
                { label: 'Credit Term: ' + paymentTerm, value: creditAdd, sign: creditAdd >= 0 ? '+' : '−' },
                { label: 'Qty Discount' + (qtyMatch.label ? ' (' + qtyMatch.label + ')' : '') + (qtyMatch.blocked ? ' — NOT APPLIED (credit term in use)' : ''), value: qtyMatch.discount, sign: '−', blocked: !!qtyMatch.blocked },
                { label: 'Final Rate per KG (rounded)', value: finalRate, sign: '=', highlight: true }
            ],
            warnings: warnings, flags: []
        };
    },

    hm: function (product, qty, paymentTerm, sheetName, extras) {
        const variant = String(product.variantType || '').trim().toUpperCase();
        if (variant !== 'PLAIN' && variant !== 'PRINTED') {
            return { configured: true, error: 'Variant_Type for SKU ' + product.sku + ' must be "PLAIN" or "PRINTED". Currently: "' + (product.variantType || 'blank') + '".', finalRate: null, breakdown: [] };
        }
        const incoming = Number((extras && extras.incomingRate) || 0);
        const dye = Number((extras && extras.dyeCost) || 0);
        if (!incoming || incoming <= 0) {
            return { configured: true, error: 'Please enter the Incoming Rate (₹/Kg) for this HM item.', finalRate: null, breakdown: [] };
        }
        const margin = Number(_findVariantValue(sheetName, 'MARGIN ON INCOMING', variant) || 0);
        const credit = _readCreditTermsVariant(sheetName, variant);
        // Credit Term and Quantity Discount now always combine (no longer mutually exclusive)
        const creditAdd = (credit[paymentTerm] !== undefined) ? credit[paymentTerm] : 0;
        const qtyTable = _readQuantityTableVariant(sheetName, variant);
        const qtyMatch = _findQtyDiscount(qtyTable, qty);
        const breakdown = [];
        breakdown.push({ label: 'Incoming Rate (entered)', value: incoming, sign: '=' });
        breakdown.push({ label: 'Margin on Incoming', value: margin, sign: '+' });
        let sellingPrice = incoming + margin;
        let colorTotalAdd = 0;
        if (variant === 'PRINTED') {
            const nColors = Number((extras && extras.numColors) || product.numberOfColors || 0);
            if (!nColors || nColors < 1 || nColors > 6) {
                return { configured: true, error: 'Please pick the Number of Colors (1–6) for this PRINTED item.', finalRate: null, breakdown: [] };
            }
            // FIX: fallback to product.baseColor from inventory if extras missing
            const _defaultHasBase = (_normTight(product.baseColor) === 'yes') ? true : false;
            const hasBase = (extras && extras.hasBaseColor != null) ? (_norm(extras.hasBaseColor) === 'yes') : _defaultHasBase;
            if (hasBase) {
                const baseColor = Number(_findVariantValue(sheetName, 'BASE COLOR INCOMING', variant) || 0);
                const baseColorMargin = Number(_findVariantValue(sheetName, 'BASE COLOR MARGIN', variant) || 0);
                breakdown.push({ label: 'Base Color', value: baseColor, sign: '+' });
                breakdown.push({ label: 'Base Color Margin', value: baseColorMargin, sign: '+' });
                colorTotalAdd += baseColor + baseColorMargin;
            } else {
                breakdown.push({ label: 'Base Color', value: 0, sign: '+', subtle: 'Not applicable (toggled off)' });
            }
            // Master prices colors as FIRST COLOR + one flat EVERY ADDITIONAL COLOR rate
            // (not a rate per ordinal color slot, which the old sheet used).
            const firstCv = Number(_findVariantValue(sheetName, 'FIRST COLOR INCOMING', variant) || 0);
            const firstCmg = Number(_findVariantValue(sheetName, 'FIRST COLOR MARGIN', variant) || 0);
            breakdown.push({ label: '1st Color', value: firstCv, sign: '+' });
            breakdown.push({ label: '1st Color Margin', value: firstCmg, sign: '+' });
            colorTotalAdd += firstCv + firstCmg;
            if (nColors > 1) {
                const extraCount = nColors - 1;
                const addCv = Number(_findVariantValue(sheetName, 'EVERY ADDITIONAL COLOR INCOMING', variant) || 0);
                const addCmg = Number(_findVariantValue(sheetName, 'EVERY ADDITIONAL COLOR MARGIN', variant) || 0);
                breakdown.push({ label: 'Additional Colors (' + extraCount + ' × Every Additional rate)', value: addCv * extraCount, sign: '+' });
                breakdown.push({ label: 'Additional Colors Margin (' + extraCount + ' × rate)', value: addCmg * extraCount, sign: '+' });
                colorTotalAdd += (addCv + addCmg) * extraCount;
            }
            sellingPrice += colorTotalAdd;
        }
        breakdown.push({ label: 'Selling Price', value: sellingPrice, sign: '=', subtotal: true });
        const raw = sellingPrice + creditAdd - qtyMatch.discount;
        const finalRate = Math.round(raw);
        breakdown.push({ label: 'Credit Term: ' + paymentTerm, value: creditAdd, sign: creditAdd >= 0 ? '+' : '−' });
        breakdown.push({ label: 'Qty Discount' + (qtyMatch.label ? ' (' + qtyMatch.label + ')' : '') + (qtyMatch.blocked ? ' — NOT APPLIED (credit term in use)' : ''), value: qtyMatch.discount, sign: '−', blocked: !!qtyMatch.blocked });
        breakdown.push({ label: 'Final Rate per KG (rounded)', value: finalRate, sign: '=', highlight: true });
        const warnings = [];
        if (variant === 'PRINTED' && !dye) warnings.push('Dye Cost was not entered. Treating it as ₹ 0.');
        return {
            configured: true, error: null, variant: variant, finalRate: finalRate,
            pieceRate: null, boxRate: null, total: Math.round(finalRate * qty), uom: product.uom || 'KG',
            oneTime: (variant === 'PRINTED' && dye > 0) ? { label: 'Dye Cost (one-time)', value: dye } : null,
            breakdown: breakdown, warnings: warnings, flags: []
        };
    },

    pp: function (product, qty, paymentTerm, sheetName, extras) {
        const variant = String(product.variantType || '').trim().toUpperCase();
        if (variant !== 'PLAIN' && variant !== 'PRINTED') {
            return { configured: true, error: 'Variant_Type must be "PLAIN" or "PRINTED". Currently: "' + (product.variantType || 'blank') + '".', finalRate: null, breakdown: [] };
        }
        const credit = _readCreditTermsVariant(sheetName, variant);
        // Credit Term and Quantity Discount now always combine (no longer mutually exclusive)
        const creditAdd = (credit[paymentTerm] !== undefined) ? credit[paymentTerm] : 0;
        const qtyTable = _readQuantityTableVariant(sheetName, variant);
        const qtyMatch = _findQtyDiscount(qtyTable, qty);
        const breakdown = [];
        let sellingPrice;
        if (variant === 'PLAIN') {
            const incoming = Number(_findVariantValue(sheetName, 'INCOMING', variant) || 0);
            const margin = Number(_findVariantValue(sheetName, 'MARGIN ON INCOMING', variant) || 0);
            if (!incoming) return { configured: true, error: 'Could not read "INCOMING" PLAIN value from PP sheet.', finalRate: null, breakdown: [] };
            sellingPrice = incoming + margin;
            breakdown.push({ label: 'Incoming (from sheet)', value: incoming, sign: '=' });
            breakdown.push({ label: 'Margin on Incoming', value: margin, sign: '+' });
            breakdown.push({ label: 'Selling Price', value: sellingPrice, sign: '=', subtotal: true });
        } else {
            const dye = Number((extras && extras.dyeCost) || 0);
            // FIX: fallback to product.numberOfColors if extras not provided (race condition guard)
            const nColors = Number((extras && extras.numColors) || product.numberOfColors || 0);
            if (!nColors || nColors < 1 || nColors > 6) return { configured: true, error: 'Please pick the Number of Colors (1–6). (Got: ' + (extras && extras.numColors) + ')', finalRate: null, breakdown: [] };
            const incoming = Number(_findVariantValue(sheetName, 'INCOMING', variant) || 0);
            const margin = Number(_findVariantValue(sheetName, 'MARGIN ON INCOMING', variant) || 0);
            if (!incoming) return { configured: true, error: 'Could not read "INCOMING" PRINTED value from PP sheet.', finalRate: null, breakdown: [] };
            breakdown.push({ label: 'Incoming (from sheet)', value: incoming, sign: '=' });
            breakdown.push({ label: 'Margin on Incoming', value: margin, sign: '+' });
            // FIX: fallback to product.baseColor from inventory if extras missing
            const _defaultHasBase = (_normTight(product.baseColor) === 'yes') ? true : false;
            const hasBase = (extras && extras.hasBaseColor != null) ? (_norm(extras.hasBaseColor) === 'yes') : _defaultHasBase;
            let colorTotalAdd = 0;
            if (hasBase) {
                const baseColor = Number(_findVariantValue(sheetName, 'BASE COLOR INCOMING', variant) || 0);
                const baseColorMargin = Number(_findVariantValue(sheetName, 'BASE COLOR MARGIN', variant) || 0);
                breakdown.push({ label: 'Base Color', value: baseColor, sign: '+' });
                breakdown.push({ label: 'Base Color Margin', value: baseColorMargin, sign: '+' });
                colorTotalAdd = baseColor + baseColorMargin;
            } else {
                breakdown.push({ label: 'Base Color', value: 0, sign: '+', subtle: 'Not applicable' });
            }
            // Master prices colors as FIRST COLOR + one flat EVERY ADDITIONAL COLOR rate
            // (not a rate per ordinal color slot, which the old sheet used).
            const firstCv = Number(_findVariantValue(sheetName, 'FIRST COLOR INCOMING', variant) || 0);
            const firstCmg = Number(_findVariantValue(sheetName, 'FIRST COLOR MARGIN', variant) || 0);
            breakdown.push({ label: '1st Color', value: firstCv, sign: '+' });
            breakdown.push({ label: '1st Color Margin', value: firstCmg, sign: '+' });
            colorTotalAdd += firstCv + firstCmg;
            if (nColors > 1) {
                const extraCount = nColors - 1;
                const addCv = Number(_findVariantValue(sheetName, 'EVERY ADDITIONAL COLOR INCOMING', variant) || 0);
                const addCmg = Number(_findVariantValue(sheetName, 'EVERY ADDITIONAL COLOR MARGIN', variant) || 0);
                breakdown.push({ label: 'Additional Colors (' + extraCount + ' × Every Additional rate)', value: addCv * extraCount, sign: '+' });
                breakdown.push({ label: 'Additional Colors Margin (' + extraCount + ' × rate)', value: addCmg * extraCount, sign: '+' });
                colorTotalAdd += (addCv + addCmg) * extraCount;
            }
            sellingPrice = incoming + margin + colorTotalAdd;
            breakdown.push({ label: 'Selling Price', value: sellingPrice, sign: '=', subtotal: true });
        }
        const raw = sellingPrice + creditAdd - qtyMatch.discount;
        const finalRate = Math.round(raw);
        breakdown.push({ label: 'Credit Term: ' + paymentTerm, value: creditAdd, sign: creditAdd >= 0 ? '+' : '−' });
        breakdown.push({ label: 'Qty Discount' + (qtyMatch.label ? ' (' + qtyMatch.label + ')' : '') + (qtyMatch.blocked ? ' — NOT APPLIED (credit term in use)' : ''), value: qtyMatch.discount, sign: '−', blocked: !!qtyMatch.blocked });
        breakdown.push({ label: 'Final Rate per KG (rounded)', value: finalRate, sign: '=', highlight: true });
        const warnings = [];
        const dye = Number((extras && extras.dyeCost) || 0);
        if (variant === 'PRINTED' && !dye) warnings.push('Dye Cost was not entered. Treating it as ₹ 0.');
        return {
            configured: true, error: null, variant: variant, finalRate: finalRate,
            pieceRate: null, boxRate: null, total: Math.round(finalRate * qty), uom: product.uom || 'KG',
            oneTime: (variant === 'PRINTED' && dye > 0) ? { label: 'Dye Cost (one-time)', value: dye } : null,
            breakdown: breakdown, warnings: warnings, flags: []
        };
    },

    pvcShrink: function (product, qty, paymentTerm, sheetName, extras) {
        const variant = String(product.variantType || '').trim().toUpperCase();
        if (variant !== 'PLAIN' && variant !== 'PRINTED') {
            return { configured: true, error: 'Variant_Type must be "PLAIN" or "PRINTED". Currently: "' + (product.variantType || 'blank') + '".', finalRate: null, breakdown: [] };
        }
        const incoming = Number((extras && extras.incomingRate) || 0);
        const dye = Number((extras && extras.dyeCost) || 0);
        if (!incoming || incoming <= 0) {
            return { configured: true, error: 'Please enter the Incoming Rate (₹/Kg) for this PVC item.', finalRate: null, breakdown: [] };
        }
        const margin = Number(_findVariantValue(sheetName, 'MARGIN', variant) || 0);
        const credit = _readCreditTermsVariant(sheetName, variant);
        // Credit Term and Quantity Discount now always combine (no longer mutually exclusive)
        const creditAdd = (credit[paymentTerm] !== undefined) ? credit[paymentTerm] : 0;
        const qtyTable = _readQuantityTableVariant(sheetName, variant);
        const qtyMatch = _findQtyDiscount(qtyTable, qty);
        const sellingPrice = incoming + margin;
        const raw = sellingPrice + creditAdd - qtyMatch.discount;
        const finalRate = Math.round(raw);
        const warnings = [];
        if (variant === 'PRINTED' && !dye) warnings.push('Dye Cost was not entered. Treating it as ₹ 0.');
        return {
            configured: true, error: null, variant: variant, finalRate: finalRate,
            pieceRate: null, boxRate: null, total: Math.round(finalRate * qty), uom: product.uom || 'KG',
            oneTime: (variant === 'PRINTED' && dye > 0) ? { label: 'Dye Cost (one-time)', value: dye } : null,
            breakdown: [
                { label: 'Incoming Rate (entered)', value: incoming, sign: '=' },
                { label: 'Margin', value: margin, sign: '+' },
                { label: 'Selling Price', value: sellingPrice, sign: '=', subtotal: true },
                { label: 'Credit Term: ' + paymentTerm, value: creditAdd, sign: creditAdd >= 0 ? '+' : '−' },
                { label: 'Qty Discount' + (qtyMatch.label ? ' (' + qtyMatch.label + ')' : ''), value: qtyMatch.discount, sign: '−' },
                { label: 'Final Rate per KG (rounded)', value: finalRate, sign: '=', highlight: true }
            ],
            warnings: warnings, flags: []
        };
    },

    ppWovenFabric: function (product, qty, paymentTerm, sheetName, extras) {
        const variant = String(product.variantType || '').trim().toUpperCase();
        if (variant !== 'PLAIN' && variant !== 'PRINTED') {
            return { configured: true, error: 'Variant_Type must be "PLAIN" or "PRINTED". Currently: "' + (product.variantType || 'blank') + '".', finalRate: null, breakdown: [] };
        }
        const incoming = Number((extras && extras.incomingRate) || 0);
        const dye = Number((extras && extras.dyeCost) || 0);
        if (!incoming || incoming <= 0) {
            return { configured: true, error: 'Please enter the Incoming Rate (₹/Kg) for this PP Woven Fabric item.', finalRate: null, breakdown: [] };
        }
        const margin = Number(_findVariantValue(sheetName, 'MARGIN', variant) || 0);
        const credit = _readCreditTermsVariant(sheetName, variant);
        // Credit Term and Quantity Discount now always combine (no longer mutually exclusive)
        const creditAdd = (credit[paymentTerm] !== undefined) ? credit[paymentTerm] : 0;
        let qtyDiscount = 0;
        let qtyLabel = null;
        if (variant === 'PLAIN') {
            const qtyTable = _readQuantityTableVariant(sheetName, variant);
            const qtyMatch = _findQtyDiscount(qtyTable, qty);
            qtyLabel = qtyMatch.label;
            qtyDiscount = qtyMatch.discount;
        }
        const sellingPrice = incoming + margin;
        const raw = sellingPrice + creditAdd - qtyDiscount;
        const finalRate = Math.round(raw);
        const breakdown = [
            { label: 'Incoming Rate (entered)', value: incoming, sign: '=' },
            { label: 'Margin', value: margin, sign: '+' },
            { label: 'Selling Price', value: sellingPrice, sign: '=', subtotal: true },
            { label: 'Credit Term: ' + paymentTerm, value: creditAdd, sign: creditAdd >= 0 ? '+' : '−' }
        ];
        if (variant === 'PLAIN') {
            breakdown.push({ label: 'Qty Discount' + (qtyLabel ? ' (' + qtyLabel + ')' : ''), value: qtyDiscount, sign: '−' });
        } else {
            breakdown.push({ label: 'Qty Discount (NOT APPLICABLE for PRINTED)', value: 0, sign: '−', blocked: true });
        }
        breakdown.push({ label: 'Final Rate per KG (rounded)', value: finalRate, sign: '=', highlight: true });
        const warnings = [];
        if (variant === 'PRINTED' && !dye) warnings.push('Dye Cost was not entered. Treating it as ₹ 0.');
        return {
            configured: true, error: null, variant: variant, finalRate: finalRate,
            pieceRate: null, boxRate: null, total: Math.round(finalRate * qty), uom: product.uom || 'KG',
            oneTime: (variant === 'PRINTED' && dye > 0) ? { label: 'Dye Cost (one-time)', value: dye } : null,
            breakdown: breakdown, warnings: warnings, flags: []
        };
    },

    garbageBags: function (product, qty, paymentTerm, sheetName, extras) {
        const variant = String(product.variantType || '').trim().toUpperCase();
        // PRINTED garbage bags price off the same "PLAIN / COLORED" column (manual
        // incoming) and must NEVER require a Size — only BLACK garbage bags need
        // the 35X45/38X45 size to pick their Master column.
        const isPlainColored = (variant.indexOf('PLAIN') !== -1 && variant.indexOf('COLOR') !== -1)
            || variant === 'PLAIN / COLORED' || variant === 'PLAIN/COLORED'
            || variant === 'PRINTED';

        // Master workbook is the ONLY source now: BLACK maps to a size-specific
        // column (35 X 45 (BLACK) / 38 X 45 (BLACK)); PLAIN/COLORED maps to the
        // single "PLAIN / COLORED" column, whose INCOMING is staff-entered.
        let colName;
        if (isPlainColored) {
            colName = 'PLAIN / COLORED';
        } else {
            const sizeNorm = _garbageBagsSizeNorm(product.size);
            if (sizeNorm === '35X45') colName = '35 X 45 (BLACK)';
            else if (sizeNorm === '38X45') colName = '38 X 45 (BLACK)';
            else return { configured: true, error: 'Size for SKU ' + product.sku + ' must be "35X45" or "38X45" to price this BLACK garbage bag. Current Size: "' + (product.size || 'blank') + '".', finalRate: null, breakdown: [] };
        }

        const mInc = _masterGetValue(sheetName, 'INCOMING', colName);
        const sheetIncoming = (mInc.ok && !isNaN(Number(mInc.value))) ? Number(mInc.value) : 0;
        const breakdown = [];
        let sellingPrice;
        let incoming;

        if (sheetIncoming > 0) {
            incoming = sheetIncoming;
            breakdown.push({ label: 'Incoming (' + colName + ', from sheet)', value: incoming, sign: '=' });
        } else {
            incoming = Number((extras && extras.incomingRate) || 0);
            if (!incoming || incoming <= 0) {
                return { configured: true, error: 'Please enter the Incoming Rate (₹/Kg) for this garbage bag item.', finalRate: null, breakdown: [] };
            }
            breakdown.push({ label: 'Incoming Rate (entered)', value: incoming, sign: '=' });
        }

        const mMar = _masterGetValue(sheetName, 'MARGIN ON INCOMING', colName);
        const margin = mMar.ok ? Number(mMar.value) || 0 : 0;
        sellingPrice = incoming + margin;
        if (margin) breakdown.push({ label: 'Margin on Incoming', value: margin, sign: '+' });
        breakdown.push({ label: 'Selling Price', value: sellingPrice, sign: '=', subtotal: true });

        const credit = _masterGetCreditTerms(sheetName, colName) || {};
        const creditAdd = (credit[paymentTerm] !== undefined) ? Number(credit[paymentTerm]) : 0;
        let qtyTable = _masterGetQtyTable(sheetName, colName) || [];
        if (!qtyTable.length && colName === 'PLAIN / COLORED') {
            qtyTable = _masterGetQtyTable(sheetName, '35 X 45 (BLACK)') || _masterGetQtyTable(sheetName, '38 X 45 (BLACK)') || [];
        }
        const qtyMatch = _findQtyDiscount(qtyTable, qty);

        const raw = sellingPrice + creditAdd - qtyMatch.discount;
        const finalRate = Math.round(raw);
        breakdown.push({ label: 'Credit Term: ' + paymentTerm, value: creditAdd, sign: creditAdd >= 0 ? '+' : '−' });
        breakdown.push({ label: 'Qty Discount' + (qtyMatch.label ? ' (' + qtyMatch.label + ')' : ''), value: qtyMatch.discount, sign: '−' });
        breakdown.push({ label: 'Final Rate per KG (rounded)', value: finalRate, sign: '=', highlight: true });

        return {
            configured: true, error: null, variant: colName, finalRate: finalRate,
            pieceRate: null, boxRate: null, total: Math.round(finalRate * qty), uom: product.uom || 'KG',
            oneTime: null, breakdown: breakdown, warnings: [], flags: []
        };
    },

    garbageBagsTearOffRolls: function (product, qty, paymentTerm, sheetName, extras) {
        const variant = String(product.variantType || '').trim();
        const sub = String(product.categorySub || '').trim();
        // FIX: variantType is often "NO'S" (UOM) not the size — try categorySub too
        let col = _tearOffSizeCol(variant);
        if (col === -1) col = _tearOffSizeCol(sub);
        if (col === -1) {
            return { configured: true, error: 'Size not recognized for "' + (variant || sub) + '". Expected SMALL, MEDIUM, LARGE, or EXTRA LARGE in Variant_Type or Sub_Category.', finalRate: null, breakdown: [] };
        }
        const sizeLabel = col === 3 ? 'SMALL' : col === 4 ? 'MEDIUM' : col === 5 ? 'LARGE' : 'EXTRA LARGE';
        const baseRate = _readTearOffSellingRateBasic(sheetName, sizeLabel);
        if (!baseRate) {
            return { configured: true, error: 'Could not read SELLING RATE BASIC for "' + sizeLabel + '" from GARBAGE_BAGS_TEAR_OFF_ROLLS sheet.', finalRate: null, breakdown: [] };
        }
        const credit = _readTearOffRollsCreditTerms(sheetName, sizeLabel);
        const creditPct = (credit[paymentTerm] !== undefined) ? Number(credit[paymentTerm]) : 0;
        const qtyTable = _readTearOffRollsQtyTable(sheetName, sizeLabel);
        const qtyMatch = _findQtyDiscount(qtyTable, qty);
        const qtyPct = qtyMatch.discount;
        // Credit Term and Quantity Discount now always combine (no longer mutually exclusive)
        const afterCredit = baseRate * (1 + creditPct);
        const finalRate = afterCredit * (1 - qtyPct);
        const fmtPct = function (p) { return (p * 100).toFixed(0) + '%'; };
        const breakdown = [
            { label: 'Selling Rate Basic (' + variant + ', from sheet)', value: baseRate, sign: '=' },
            { label: 'Credit Term: ' + paymentTerm + ' (' + fmtPct(creditPct) + ')', value: afterCredit - baseRate, sign: '+' },
            { label: 'Qty Discount' + (qtyMatch.label ? ' (' + qtyMatch.label + ' = ' + fmtPct(qtyPct) + ')' : ''), value: afterCredit * qtyPct, sign: '−' }
        ];
        breakdown.push({ label: 'Final Rate per ' + (product.uom || 'PCS'), value: finalRate, sign: '=', highlight: true });
        return {
            configured: true, error: null, variant: variant, finalRate: finalRate,
            pieceRate: null, boxRate: null, total: finalRate * qty, uom: product.uom || 'PCS',
            oneTime: null, breakdown: breakdown, warnings: [], flags: []
        };
    },

    biocompostableCarryBag: function (product, qty, paymentTerm, sheetName, extras) {
        const variant = String(product.variantType || '').trim().toUpperCase();
        if (variant !== 'PLAIN' && variant !== 'PRINTED') {
            return { configured: true, error: 'Variant_Type must be "PLAIN" or "PRINTED". Currently: "' + (product.variantType || 'blank') + '".', finalRate: null, breakdown: [] };
        }
        const incoming = Number(_findVariantValue(sheetName, 'INCOMING', variant) || 0);
        const margin = Number(_findVariantValue(sheetName, 'MARGIN ON INCOMING', variant) || 0);
        if (!incoming) {
            return { configured: true, error: 'Could not read "INCOMING" ' + variant + ' value from BIOCOMPOSTABLE_CARRY_BAG sheet.', finalRate: null, breakdown: [] };
        }
        const credit = _readCreditTermsVariant(sheetName, variant);
        // FIX: PROFORMA never adds credit
        const creditAdd = _shouldApplyQtyDiscount(paymentTerm, credit) ? 0 : (credit[paymentTerm] !== undefined ? credit[paymentTerm] : 0);
        const breakdown = [
            { label: 'Incoming (from sheet)', value: incoming, sign: '=' },
            { label: 'Margin on Incoming', value: margin, sign: '+' }
        ];
        let sellingPrice = incoming + margin;
        if (variant === 'PRINTED') {
            // FIX: fallback to product.numberOfColors if extras not provided (race condition guard)
            const nColors = Number((extras && extras.numColors) || product.numberOfColors || 0);
            if (!nColors || nColors < 1 || nColors > 6) return { configured: true, error: 'Please pick the Number of Colors (1–6). (Got: ' + (extras && extras.numColors) + ')', finalRate: null, breakdown: [] };
            // FIX: auto-derive bracket from top qty (no duplicate field)
            const qtyBracket = _deriveBiocompPrintedBracket(qty);
            // FIX: fallback to product.baseColor from inventory if extras missing
            const _defaultHasBase = (_normTight(product.baseColor) === 'yes') ? true : false;
            const hasBase = (extras && extras.hasBaseColor != null) ? (_norm(extras.hasBaseColor) === 'yes') : _defaultHasBase;
            let colorTotalAdd = 0;
            if (hasBase) {
                const baseColor = Number(_findVariantValue(sheetName, 'BASE COLOR INCOMING', variant) || 0);
                const baseColorMargin = Number(_findVariantValue(sheetName, 'BASE COLOR MARGIN', variant) || 0);
                breakdown.push({ label: 'Base Color', value: baseColor, sign: '+' });
                breakdown.push({ label: 'Base Color Margin', value: baseColorMargin, sign: '+' });
                colorTotalAdd += baseColor + baseColorMargin;
            } else {
                breakdown.push({ label: 'Base Color', value: 0, sign: '+', subtle: 'Not applicable' });
            }
            // Master prices colors as FIRST COLOR + one flat EVERY ADDITIONAL COLOR rate
            // (not a rate per ordinal color slot, which the old sheet used).
            const firstCv = Number(_findVariantValue(sheetName, 'FIRST COLOR INCOMING', variant) || 0);
            const firstCmg = Number(_findVariantValue(sheetName, 'FIRST COLOR MARGIN', variant) || 0);
            breakdown.push({ label: '1st Color', value: firstCv, sign: '+' });
            breakdown.push({ label: '1st Color Margin', value: firstCmg, sign: '+' });
            colorTotalAdd += firstCv + firstCmg;
            if (nColors > 1) {
                const extraCount = nColors - 1;
                const addCv = Number(_findVariantValue(sheetName, 'EVERY ADDITIONAL COLOR INCOMING', variant) || 0);
                const addCmg = Number(_findVariantValue(sheetName, 'EVERY ADDITIONAL COLOR MARGIN', variant) || 0);
                breakdown.push({ label: 'Additional Colors (' + extraCount + ' × Every Additional rate)', value: addCv * extraCount, sign: '+' });
                breakdown.push({ label: 'Additional Colors Margin (' + extraCount + ' × rate)', value: addCmg * extraCount, sign: '+' });
                colorTotalAdd += (addCv + addCmg) * extraCount;
            }
            sellingPrice += colorTotalAdd;
            breakdown.push({ label: 'Selling Price', value: sellingPrice, sign: '=', subtotal: true });
            breakdown.push({ label: 'Credit Term: ' + paymentTerm, value: creditAdd, sign: creditAdd >= 0 ? '+' : '−' });
            const is50kg = (qtyBracket === '50 KG' || _normTight(qtyBracket) === '50kg');
            // Credit Term and Quantity Discount now always combine (no longer mutually exclusive)
            const bracketAdj = _bioPrintedBracketAdjustment(qtyBracket);
            if (is50kg) {
                breakdown.push({ label: 'Bracket: 50 KG (below MOQ — premium)', value: bracketAdj, sign: '+' });
            } else {
                breakdown.push({ label: 'Bracket: ' + qtyBracket, value: bracketAdj, sign: '−' });
            }
            const raw = is50kg ? sellingPrice + creditAdd + bracketAdj : sellingPrice + creditAdd - bracketAdj;
            const finalRate = Math.round(raw);
            breakdown.push({ label: 'Final Rate per KG (rounded)', value: finalRate, sign: '=', highlight: true });
            const dye = Number((extras && extras.dyeCost) || 0);
            const warnings = [];
            if (!dye) warnings.push('Dye Cost was not entered. Treating it as ₹ 0.');
            return {
                configured: true, error: null, variant: variant, finalRate: finalRate,
                pieceRate: null, boxRate: null, total: Math.round(finalRate * qty), uom: product.uom || 'KG',
                oneTime: dye > 0 ? { label: 'Dye Cost (one-time)', value: dye } : null,
                breakdown: breakdown, warnings: warnings, flags: []
            };
        }
        breakdown.push({ label: 'Selling Price', value: sellingPrice, sign: '=', subtotal: true });
        const qtyTable = _readQuantityTableVariant(sheetName, variant);
        const qtyMatch = _findQtyDiscount(qtyTable, qty);
        const raw = sellingPrice + creditAdd - qtyMatch.discount;
        const finalRate = Math.round(raw);
        breakdown.push({ label: 'Credit Term: ' + paymentTerm, value: creditAdd, sign: creditAdd >= 0 ? '+' : '−' });
        breakdown.push({ label: 'Qty Discount' + (qtyMatch.label ? ' (' + qtyMatch.label + ')' : ''), value: qtyMatch.discount, sign: '−' });
        breakdown.push({ label: 'Final Rate per KG (rounded)', value: finalRate, sign: '=', highlight: true });
        return {
            configured: true, error: null, variant: variant, finalRate: finalRate,
            pieceRate: null, boxRate: null, total: Math.round(finalRate * qty), uom: product.uom || 'KG',
            oneTime: null, breakdown: breakdown, warnings: [], flags: []
        };
    },

    plasticCarryBag: function (product, qty, paymentTerm, sheetName, extras) {
        const variant = String(product.variantType || '').trim();
        const col = _plasticVariantCol(variant);
        if (col === -1) {
            return { configured: true, error: 'Variant_Type must be "PRINTED", "PLAIN 20 MIC", "PLAIN 120 MIC", "GARMENT BAG", or "PLAIN 10 MIC". Currently: "' + (product.variantType || 'blank') + '".', finalRate: null, breakdown: [] };
        }
        const variantNorm = _normTight(variant);
        const isPrinted = (variantNorm === 'printed');
        const isGarmentBag = (variantNorm === 'garmentbag');
        const breakdown = [];
        let sellingPrice = 0;
        let incoming;
        let margin = Number(_plasticCellMaster(sheetName, 'MARGIN ON INCOMING', variant, col) || 0);
        if (isGarmentBag) {
            incoming = Number((extras && extras.incomingRate) || 0);
            if (!incoming || incoming <= 0) return { configured: true, error: 'Please enter the Incoming Rate for this Garment Bag item.', finalRate: null, breakdown: [] };
            breakdown.push({ label: 'Incoming Rate (entered)', value: incoming, sign: '=' });
            breakdown.push({ label: 'Margin on Incoming', value: margin, sign: '+' });
            sellingPrice = incoming + margin;
        } else {
            incoming = Number(_plasticCellMaster(sheetName, 'INCOMING', variant, col) || 0);
            if (!incoming) return { configured: true, error: 'Could not read "INCOMING" for "' + variant + '" from PLASTIC_CARRY_BAG sheet.', finalRate: null, breakdown: [] };
            breakdown.push({ label: 'Incoming (' + variant + ', from sheet)', value: incoming, sign: '=' });
            breakdown.push({ label: 'Margin on Incoming', value: margin, sign: '+' });
            sellingPrice = incoming + margin;
        }
        if (isPrinted) {
            // FIX: fallback to product.numberOfColors if extras not provided (race condition guard)
            const nColors = Number((extras && extras.numColors) || product.numberOfColors || 0);
            if (!nColors || nColors < 1 || nColors > 6) return { configured: true, error: 'Please pick the Number of Colors (1–6). (Got: ' + (extras && extras.numColors) + ')', finalRate: null, breakdown: [] };
            // FIX: fallback to product.baseColor from inventory if extras missing
            const _defaultHasBase = (_normTight(product.baseColor) === 'yes') ? true : false;
            const hasBase = (extras && extras.hasBaseColor != null) ? (_norm(extras.hasBaseColor) === 'yes') : _defaultHasBase;
            let colorTotalAdd = 0;
            if (hasBase) {
                const baseColor = Number(_plasticCellMaster(sheetName, 'BASE COLOR INCOMING', variant, col) || 0);
                const baseColorMargin = Number(_plasticCellMaster(sheetName, 'BASE COLOR MARGIN', variant, col) || 0);
                breakdown.push({ label: 'Base Color', value: baseColor, sign: '+' });
                breakdown.push({ label: 'Base Color Margin', value: baseColorMargin, sign: '+' });
                colorTotalAdd += baseColor + baseColorMargin;
            } else {
                breakdown.push({ label: 'Base Color', value: 0, sign: '+', subtle: 'Not applicable' });
            }
            // Master prices colors as FIRST COLOR + one flat EVERY ADDITIONAL COLOR rate
            // (not a rate per ordinal color slot).
            const firstCv = Number(_plasticCellMaster(sheetName, 'FIRST COLOR INCOMING', variant, col) || 0);
            const firstCmg = Number(_plasticCellMaster(sheetName, 'FIRST COLOR MARGIN', variant, col) || 0);
            breakdown.push({ label: '1st Color', value: firstCv, sign: '+' });
            breakdown.push({ label: '1st Color Margin', value: firstCmg, sign: '+' });
            colorTotalAdd += firstCv + firstCmg;
            if (nColors > 1) {
                const extraCount = nColors - 1;
                const addCv = Number(_plasticCellMaster(sheetName, 'EVERY ADDITIONAL COLOR INCOMING', variant, col) || 0);
                const addCmg = Number(_plasticCellMaster(sheetName, 'EVERY ADDITIONAL COLOR MARGIN', variant, col) || 0);
                breakdown.push({ label: 'Additional Colors (' + extraCount + ' × Every Additional rate)', value: addCv * extraCount, sign: '+' });
                breakdown.push({ label: 'Additional Colors Margin (' + extraCount + ' × rate)', value: addCmg * extraCount, sign: '+' });
                colorTotalAdd += (addCv + addCmg) * extraCount;
            }
            // FIX: this line was missing/lost — color cost must actually be added to the price used for the final rate
            sellingPrice += colorTotalAdd;
        }
        breakdown.push({ label: 'Selling Price', value: sellingPrice, sign: '=', subtotal: true }); 
        const credit = _readPlasticCreditTerms(sheetName, variant);
        // Credit Term and Quantity Discount now always combine (no longer mutually exclusive)
        const creditAdd = (credit[paymentTerm] !== undefined) ? credit[paymentTerm] : 0;
        breakdown.push({ label: 'Credit Term: ' + paymentTerm, value: creditAdd, sign: creditAdd >= 0 ? '+' : '−' });
        let qtyDiscount = 0;
        let qtyLabel = null;
        if (isPrinted) {
            // FIX: auto-derive bracket from top qty (no duplicate field)
            const qtyBracket = _derivePlasticPrintedBracket(qty);
            // MASTER-FIRST
            const _mBracket = _plasticMasterBracketDisc(sheetName, qtyBracket, variant);
            qtyDiscount = _mBracket != null ? _mBracket : _readPlasticBracketDisc(sheetName, qtyBracket, col);
            qtyLabel = qtyBracket;
        } else {
            const qtyTable = _readPlasticQtyTable(sheetName, variant);
            const qtyMatch = _findPlasticQtyDisc(qtyTable, qty);
            qtyDiscount = qtyMatch.discount;
            qtyLabel = qtyMatch.label;
        }
        breakdown.push({ label: 'Qty Discount' + (qtyLabel ? ' (' + qtyLabel + ')' : ''), value: qtyDiscount, sign: '−' });
        const raw = sellingPrice + creditAdd - qtyDiscount;
        const finalRate = Math.round(raw);
        breakdown.push({ label: 'Final Rate per KG (rounded)', value: finalRate, sign: '=', highlight: true });
        const dye = Number((extras && extras.dyeCost) || 0);
        const warnings = [];
        if (isPrinted && !dye) warnings.push('Dye Cost was not entered. Treating it as ₹ 0.');
        return {
            configured: true, error: null, variant: variant, finalRate: finalRate,
            pieceRate: null, boxRate: null, total: Math.round(finalRate * qty), uom: product.uom || 'KG',
            oneTime: (isPrinted && dye > 0) ? { label: 'Dye Cost (one-time)', value: dye } : null,
            breakdown: breakdown, warnings: warnings, flags: []
        };
    },

    ppStrappingRolls: function (product, qty, paymentTerm, sheetName, extras) {
        // Inventory now uses: Category_Main='PP STRAPPING ROLLS' (routing only),
        // Category_Sub = product type (BALE PATTI/SPECIAL GRADE/NEXT TO VIRGIN/PURE VIRGIN),
        // Variant_Type = color/finish (COLORED/PLAIN/PRINTED)
        let sub = String(product.categorySub || '').trim();
        let variant = String(product.variantType || '').trim();
        let col = _strapColForSubVariant(sub, variant);
        // Backward-compat: older rows may still have type in categoryMain
        if (col === -1) {
            const altSub = String(product.categoryMain || '').trim();
            const altCol = _strapColForSubVariant(altSub, sub || variant);
            if (altCol !== -1) { col = altCol; sub = altSub; variant = sub === altSub ? variant : (variant || sub); }
        }
        if (col === -1) {
            return { configured: true, error: 'Could not match Category_Sub "' + sub + '" + Variant_Type "' + variant + '" to a PP_STRAPPING_ROLLS sheet column.', finalRate: null, breakdown: [] };
        }
        const variantNorm = _normTight(variant);
        const isPrinted = (variantNorm === 'printed');
        const weight = Number(product.weight || 0);
        if (!weight || weight <= 0) {
            return { configured: true, error: 'Weight not set for this SKU. Please fill in the WEIGHT column (col T) in INVENTORY_CURRENT_STOCK sheet.', finalRate: null, breakdown: [] };
        }
        if (isPrinted && weight !== Math.round(weight)) {
            return { configured: true, error: 'PRINTED strapping rolls require a whole-number weight. Current weight: ' + weight + ' KG.', finalRate: null, breakdown: [] };
        }
        let effectiveQty = qty;
        if (isPrinted) {
            if (!effectiveQty || effectiveQty <= 0) return { configured: true, error: 'Please enter a valid quantity (number of rolls).', finalRate: null, breakdown: [] };
            // Only enforce MINIMUM — no step restriction (any qty >= MOQ is valid)
            const moqInfo = _strapPrintedMoq(sub);
            if (moqInfo && effectiveQty < moqInfo.start) {
                return { configured: true, error: 'PRINTED ' + sub + ' minimum order is ' + moqInfo.start + ' rolls.', finalRate: null, breakdown: [] };
            }
        } else {
            if (!effectiveQty || effectiveQty <= 0) return { configured: true, error: 'Please enter a valid quantity (number of rolls).', finalRate: null, breakdown: [] };
        }
        const incoming = Number(_strapCellMaster(sheetName, 'INCOMING PER KG', sub, variant, col) || 0);
        const marginPct = _parsePctValue(_strapCellMaster(sheetName, 'MARGIN PER KG', sub, variant, col));
        const printedInc = Number(_strapCellMaster(sheetName, 'PRINTED INCOMING', sub, variant, col) || 0);
        const marginOnPrt = Number(_strapCellMaster(sheetName, 'MARGIN ON PRINTING', sub, variant, col) || 0);
        if (!incoming) {
            return { configured: true, error: 'Could not read INCOMING PER KG for "' + sub + ' / ' + variant + '" from PP_STRAPPING_ROLLS sheet.', finalRate: null, breakdown: [] };
        }
        const breakdown = [];
        breakdown.push({ label: 'Incoming/KG (' + sub + ', from sheet)', value: incoming, sign: '=' });
        breakdown.push({ label: 'Margin/KG (' + (marginPct * 100).toFixed(2) + '%)', value: incoming * marginPct, sign: '+' });
        let perKg = incoming * (1 + marginPct);
        breakdown.push({ label: 'Selling Price per KG', value: perKg, sign: '=', subtotal: true });
        if (isPrinted) {
            perKg += printedInc + marginOnPrt;
            breakdown.push({ label: 'Printed Incoming', value: printedInc, sign: '+' });
            breakdown.push({ label: 'Margin on Printing', value: marginOnPrt, sign: '+' });
            breakdown.push({ label: 'Selling Price per KG (Printed)', value: perKg, sign: '=', subtotal: true });
        }
        const credit = _readStrapCreditTerms(sheetName, sub, variant);
        const creditPct = (credit[paymentTerm] !== undefined) ? Number(credit[paymentTerm]) : 0;
        const qtyTable = _readStrapQtyTable(sheetName, sub, variant);
        const qtyMatch = _findQtyDiscount(qtyTable, effectiveQty);
        const qtyPct = qtyMatch.discount;
        const fmtPct = function (p) { return (p * 100).toFixed(0) + '%'; };
        // Credit Term and Quantity Discount now always combine (no longer mutually exclusive)
        const perKgAfterCredit = perKg * (1 + creditPct);
        const perKgFinal = perKgAfterCredit * (1 - qtyPct);
        breakdown.push({ label: 'Credit Term: ' + paymentTerm + ' (' + fmtPct(creditPct) + ')', value: perKgAfterCredit - perKg, sign: '+' });
        breakdown.push({ label: 'Qty Discount' + (qtyMatch.label ? ' (' + qtyMatch.label + ' = ' + fmtPct(qtyPct) + ')' : ''), value: perKgAfterCredit * qtyPct, sign: '−' });
        breakdown.push({ label: 'Adjusted Rate per KG', value: perKgFinal, sign: '=', subtotal: true });
        const rollRateRaw = perKgFinal * weight;
        const finalRate = Math.round(rollRateRaw);
        breakdown.push({ label: 'Weight per Roll (from inventory)', value: weight, sign: '×', note: weight + ' KG' });
        breakdown.push({ label: 'Final Rate per Roll (rounded)', value: finalRate, sign: '=', highlight: true });
        return {
            configured: true, error: null, variant: variant, finalRate: finalRate,
            pieceRate: null, boxRate: null, total: finalRate * effectiveQty, uom: product.uom || "NO'S",
            oneTime: null, breakdown: breakdown, warnings: [], flags: [],
            effectiveQty: effectiveQty, weightKg: weight
        };
    },

    corrugatedBoxes: function (product, qty, paymentTerm, sheetName, extras) {
        // Variant is read from Variant_Type in INVENTORY_CURRENT_STOCK and matched against
        // the CORRUGATED_BOXES master column headers. No match -> no price / no chart.
        const productName = String(product.variantType || '').trim();
        if (!productName) return { configured: true, error: 'Variant_Type is empty for SKU ' + product.sku + '. Please set it to a CORRUGATED_BOXES variant.', finalRate: null, breakdown: [] };
        const match = _corrugatedMasterMatch(sheetName, productName);
        if (!match) {
            return { configured: true, error: 'Variant_Type "' + productName + '" not found in CORRUGATED_BOXES sheet.', finalRate: null, breakdown: [] };
        }
        const incoming = Number(match.incoming || 0);
        const margin = Number(match.margin || 0);
        if (!incoming) return { configured: true, error: 'Could not read INCOMING value for "' + productName + '" from CORRUGATED_BOXES sheet.', finalRate: null, breakdown: [] };
        const sellingPrice = incoming + margin;
        const finalRate = Math.round(sellingPrice);
        const warnings = [];
        if (margin < 0) warnings.push('Note: This item has a negative margin — it is sold below cost to the vendor.');
        return {
            configured: true, error: null, finalRate: finalRate, pieceRate: null, boxRate: null,
            total: Math.round(finalRate * qty), uom: product.uom || "NO'S",
            oneTime: null,
            breakdown: [
                { label: 'Incoming (from sheet)', value: incoming, sign: '=' },
                { label: 'Margin on Incoming', value: margin, sign: margin >= 0 ? '+' : '−' },
                { label: 'Selling Price', value: sellingPrice, sign: '=', subtotal: true },
                { label: 'Final Rate (rounded)', value: finalRate, sign: '=', highlight: true }
            ],
            warnings: warnings, flags: []
        };
    },

    epeFoam: function (product, qty, paymentTerm, sheetName, extras) {
        // Inventory now stores form (ROLL FORM/SHEET FORM) in Category_Sub,
        // and thickness (1MM, 2MM...) in Variant_Type — check categorySub first
        let variantRaw = String(product.categorySub || '').trim();
        let col = _epeVariantCol(variantRaw);
        if (col === -1) {
            // Backward-compat: older rows may have form directly in variantType
            variantRaw = String(product.variantType || '').trim();
            col = _epeVariantCol(variantRaw);
        }
        if (col === -1) {
            return { configured: true, error: 'Form must be "ROLL FORM" or "SHEET FORM". Currently: Sub="' + (product.categorySub || 'blank') + '", Variant="' + (product.variantType || 'blank') + '".', finalRate: null, breakdown: [] };
        }
        const v = _normTight(variantRaw);
        const isRolls = (v === 'rollform' || v === 'rolls' || v === 'roll');
        const mv = _epeMasterVariantName(variantRaw);
        const _mI = mv ? _masterGetValue(sheetName, 'INCOMING', mv) : { ok: false };
        const sheetIncoming = _mI.ok ? _mI.value : _readEpeCellByCol(sheetName, 'INCOMING', col);
        let incoming;
        let incomingSource;
        if (sheetIncoming !== null && sheetIncoming !== '' && !isNaN(Number(sheetIncoming)) && Number(sheetIncoming) > 0) {
            incoming = Number(sheetIncoming);
            incomingSource = 'sheet';
        } else {
            incoming = Number((extras && extras.incomingRate) || 0);
            if (!incoming || incoming <= 0) return { configured: true, error: 'Please enter the Incoming Rate for this EPE Foam item.', finalRate: null, breakdown: [] };
            incomingSource = 'staff';
        }
        let sellingPrice;
        const breakdown = [];
        breakdown.push({ label: 'Incoming' + (incomingSource === 'sheet' ? ' (from sheet)' : ' (entered by staff)'), value: incoming, sign: '=' });
        if (isRolls) {
            const _mM = mv ? _masterGetValue(sheetName, 'MARGIN', mv) : { ok: false };
            const margin = Number((_mM.ok ? _mM.value : _readEpeCellByCol(sheetName, 'MARGIN', col)) || 0);
            if (!margin) return { configured: true, error: 'Could not read MARGIN for ROLLS from EPE_FOAM sheet.', finalRate: null, breakdown: [] };
            sellingPrice = incoming + margin;
            breakdown.push({ label: 'Margin (flat ₹)', value: margin, sign: '+' });
        } else {
            const _mP = mv ? _masterGetValue(sheetName, 'MARGIN', mv) : { ok: false };
            const marginPct = _mP.ok ? _parsePctValue(_mP.value) : Number(_readEpeCellByCol(sheetName, 'MARGIN', col) || 0);
            if (!marginPct) return { configured: true, error: 'Could not read MARGIN for SHEETS from EPE_FOAM sheet.', finalRate: null, breakdown: [] };
            sellingPrice = incoming * (1 + marginPct);
            breakdown.push({ label: 'Margin (' + (marginPct * 100).toFixed(0) + '%)', value: incoming * marginPct, sign: '+' });
        }
        breakdown.push({ label: 'Selling Price', value: sellingPrice, sign: '=', subtotal: true });
        const credit = _readEpeCreditTerms(sheetName, variantRaw);
        const creditAdj = (credit[paymentTerm] !== undefined) ? Number(credit[paymentTerm]) : 0;
        const fmtPct = function (p) { return (p * 100).toFixed(0) + '%'; };
        let finalRate;
        if (isRolls) {
            // Credit Term and Quantity Discount now always combine (no longer mutually exclusive)
            const qtyTable = _readEpeRollsQtyTable(sheetName);
            const qtyMatch = _findQtyDiscount(qtyTable, qty);
            finalRate = sellingPrice + creditAdj - qtyMatch.discount;
            breakdown.push({ label: 'Credit Term: ' + paymentTerm + ' (₹' + creditAdj + ')', value: creditAdj, sign: '+' });
            breakdown.push({ label: 'Qty Discount' + (qtyMatch.label ? ' (' + qtyMatch.label + ')' : ''), value: qtyMatch.discount, sign: '−' });
        } else {
            finalRate = sellingPrice * (1 + creditAdj);
            breakdown.push({ label: 'Credit Term: ' + paymentTerm + ' (' + fmtPct(creditAdj) + ')', value: sellingPrice * creditAdj, sign: '+' });
            breakdown.push({ label: 'Qty Discount — NOT APPLICABLE for SHEETS', value: 0, sign: '−', blocked: true });
        }
        finalRate = Math.round(finalRate);
        breakdown.push({ label: 'Final Rate per ' + (product.uom || "NO'S") + ' (rounded)', value: finalRate, sign: '=', highlight: true });
        return {
            configured: true, error: null, variant: variantRaw, finalRate: finalRate,
            pieceRate: null, boxRate: null, total: Math.round(finalRate * qty), uom: product.uom || "NO'S",
            oneTime: null, breakdown: breakdown, warnings: [], flags: []
        };
    },

    // EPE LAMINATED — column "<Category_Sub> - <Variant_Type>" e.g. "BIG ROLLS - 2MM".
    // BIG ROLLS: flat-₹ margin, flat-₹ payment term (add), flat-₹ qty discount (subtract).
    // SMALL ROLLS: % margin, % payment term, no quantity discount.
    epeLaminated: function (product, qty, paymentTerm, sheetName, extras) {
        const lam = _epeLamCol(product);
        if (!lam) {
            return { configured: true, error: 'Category_Sub must be "BIG ROLLS" or "SMALL ROLLS" and Variant_Type a thickness (e.g. 2MM). Currently: Sub="' + (product.categorySub || 'blank') + '", Variant="' + (product.variantType || 'blank') + '".', finalRate: null, breakdown: [] };
        }
        const mInc = _masterGetValue(sheetName, 'INCOMING', lam.colName);
        if (!mInc.ok || isNaN(Number(mInc.value)) || Number(mInc.value) <= 0) {
            return { configured: true, error: 'Column "' + lam.colName + '" or its INCOMING value was not found in EPE_LAMINATED sheet.', finalRate: null, breakdown: [] };
        }
        const incoming = Number(mInc.value);
        const mMar = _masterGetValue(sheetName, 'MARGIN', lam.colName);
        if (!mMar.ok) return { configured: true, error: 'Could not read MARGIN for "' + lam.colName + '" from EPE_LAMINATED sheet.', finalRate: null, breakdown: [] };
        const credit = _masterGetCreditTerms(sheetName, lam.colName) || {};
        const creditAdj = (credit[paymentTerm] !== undefined) ? Number(credit[paymentTerm]) : 0;
        const fmtPct = function (p) { return (p * 100).toFixed(0) + '%'; };
        const breakdown = [{ label: 'Incoming (' + lam.colName + ', from sheet)', value: incoming, sign: '=' }];
        let sellingPrice, finalRate;
        if (lam.isBig) {
            const margin = _parseRupeeValue(mMar.value);
            sellingPrice = incoming + margin;
            breakdown.push({ label: 'Margin (flat ₹)', value: margin, sign: '+' });
            breakdown.push({ label: 'Selling Price', value: sellingPrice, sign: '=', subtotal: true });
            const qtyMatch = _findQtyDiscount(_masterGetQtyTable(sheetName, lam.colName) || [], qty);
            finalRate = sellingPrice + creditAdj - qtyMatch.discount;
            breakdown.push({ label: 'Credit Term: ' + paymentTerm + ' (₹' + creditAdj + ')', value: creditAdj, sign: '+' });
            breakdown.push({ label: 'Qty Discount' + (qtyMatch.label ? ' (' + qtyMatch.label + ')' : ''), value: qtyMatch.discount, sign: '−' });
        } else {
            const marginPct = _epeLamPct(mMar.value);
            sellingPrice = incoming * (1 + marginPct);
            breakdown.push({ label: 'Margin (' + fmtPct(marginPct) + ')', value: incoming * marginPct, sign: '+' });
            breakdown.push({ label: 'Selling Price', value: sellingPrice, sign: '=', subtotal: true });
            finalRate = sellingPrice * (1 + creditAdj);
            breakdown.push({ label: 'Credit Term: ' + paymentTerm + ' (' + fmtPct(creditAdj) + ')', value: sellingPrice * creditAdj, sign: '+' });
            breakdown.push({ label: 'Qty Discount — NOT APPLICABLE for SMALL ROLLS', value: 0, sign: '−', blocked: true });
        }
        finalRate = Math.round(finalRate);
        breakdown.push({ label: 'Final Rate per ' + (product.uom || 'KG') + ' (rounded)', value: finalRate, sign: '=', highlight: true });
        return {
            configured: true, error: null, variant: lam.colName, finalRate: finalRate,
            pieceRate: null, boxRate: null, total: Math.round(finalRate * qty), uom: product.uom || 'KG',
            oneTime: null, breakdown: breakdown, warnings: [], flags: []
        };
    },

    machines: function (product, qty, paymentTerm, sheetName, extras) {
        const variant = String(product.variantType || '').trim();
        const col = _machineVariantCol(variant);
        if (col === -1) {
            return { configured: true, error: 'Variant_Type must be "BALE PATTI", "FULLY AUTOMATIC", or "SEMI AUTOMATIC". Currently: "' + (variant || 'blank') + '".', finalRate: null, breakdown: [] };
        }
        const incoming = Number(_machineCellMaster(sheetName, 'INCOMING', variant, col) || 0);
        const margin = Number(_machineCellMaster(sheetName, 'MARGIN', variant, col) || 0);
        if (!incoming) return { configured: true, error: 'Could not read INCOMING for "' + variant + '" from MACHINES sheet.', finalRate: null, breakdown: [] };
        const sellingPrice = incoming + margin;
        const credit = _readMachineCreditTerms(sheetName, variant);
        // FIX: PROFORMA never adds credit
        const creditAdd = _shouldApplyQtyDiscount(paymentTerm, credit) ? 0 : ((credit[paymentTerm] !== undefined) ? Number(credit[paymentTerm]) : 0);
        const finalRate = Math.round(sellingPrice + creditAdd);
        return {
            configured: true, error: null, variant: variant, finalRate: finalRate,
            pieceRate: null, boxRate: null, total: Math.round(finalRate * qty), uom: product.uom || "NO'S",
            oneTime: null,
            breakdown: [
                { label: 'Incoming (' + variant + ', from sheet)', value: incoming, sign: '=' },
                { label: 'Margin', value: margin, sign: '+' },
                { label: 'Selling Price', value: sellingPrice, sign: '=', subtotal: true },
                { label: 'Credit Term: ' + paymentTerm, value: creditAdd, sign: creditAdd >= 0 ? '+' : '−' },
                { label: 'Qty Discount — NOT APPLICABLE for MACHINES', value: 0, sign: '−', blocked: true },
                { label: 'Final Rate per ' + (product.uom || "NO'S") + ' (rounded)', value: finalRate, sign: '=', highlight: true }
            ],
            warnings: [], flags: []
        };
    },

    // ── AIR BUBBLE — FIXED: shows KG × KG_RATE — actual values ──────────────────
    airBubble: function (product, qty, paymentTerm, sheetName, extras) {
        const sub = _norm(product.categorySub);
        if (sub === 'air bubble pouch') {
            return { configured: true, error: 'AIR BUBBLE POUCH SKUs are not supported yet. Please quote manually.', finalRate: null, breakdown: [] };
        }
        const code = String(product.variantType || '').trim();
        if (!code) return { configured: true, error: 'Variant_Type for SKU ' + product.sku + ' is empty. Please set it to the air bubble code.', finalRate: null, breakdown: [] };
        // MASTER-FIRST
        const _masterRow = _airBubbleMasterRow(sheetName, code);
        const row = _masterRow || _findAirBubbleRow(sheetName, code);
        if (!row) return { configured: true, error: 'Code "' + code + '" not found in AIR_BUBBLE sheet.', finalRate: null, breakdown: [] };
        const incoming = Number(row.incoming || 0);
        const marginPct = _parsePctValue(row.marginPct);
        if (!incoming) return { configured: true, error: 'Could not read INCOMING RATE for code "' + code + '" from AIR_BUBBLE sheet.', finalRate: null, breakdown: [] };
        const sellingPrice = incoming * (1 + marginPct);
        const ptNorm = _normTight(paymentTerm);
        let creditPct = 0;
        if (ptNorm.indexOf('proforma') !== -1 || ptNorm === '') {
            creditPct = 0;
        } else if (ptNorm.indexOf('7') !== -1 && ptNorm.indexOf('15') !== -1) {
            creditPct = _parsePctValue(row.credit_7_15);
        } else if (ptNorm.indexOf('16') !== -1) {
            creditPct = _parsePctValue(row.credit_16_30);
        } else if (ptNorm.indexOf('31') !== -1) {
            creditPct = _parsePctValue(row.credit_31_90);
        }
        let qtyPct = 0;
        let qtyLabel = '';
        if (qty >= 1 && qty <= 19) { qtyPct = _parsePctValue(row.qty_1_19); qtyLabel = '1-19 ROLLS'; }
        else if (qty <= 29) { qtyPct = _parsePctValue(row.qty_20_29); qtyLabel = '20-29 ROLLS'; }
        else if (qty <= 49) { qtyPct = _parsePctValue(row.qty_30_49); qtyLabel = '30-49 ROLLS'; }
        else if (qty <= 99) { qtyPct = _parsePctValue(row.qty_50_99); qtyLabel = '50-99 ROLLS'; }
        else if (qty >= 100) { qtyPct = _parsePctValue(row.qty_100p); qtyLabel = '100+ ROLLS'; }
        const fmtPct = function (p) { return (p * 100).toFixed(0) + '%'; };
        let finalRate;

        // Build breakdown with actual KG × KG_RATE values
        const kgPerRoll = row.kgPerRoll || 0;
        const kgRate = _masterRow ? (kgPerRoll > 0 ? _round2(row.incoming / kgPerRoll) : 0) : _getAirBubbleKgRate(sheetName);
        const incomingLabel = kgPerRoll && kgRate
            ? 'Incoming Rate (KG × KG_RATE — ' + kgPerRoll + ' × ' + kgRate + ')'
            : 'Incoming Rate (KG × KG_RATE)';

        const breakdown = [
            { label: 'Variant Code', value: 0, sign: '', note: code },
            { label: incomingLabel, value: incoming, sign: '=' },
            { label: 'Margin (' + fmtPct(marginPct) + ')', value: incoming * marginPct, sign: '+' },
            { label: 'Selling Price', value: sellingPrice, sign: '=', subtotal: true }
        ];
        // Credit % and Qty Discount % both apply to the base Selling Price independently
        // and combine additively (not compounded) — verified exactly against the sheet's
        // manual reference table for code 1030.
        const creditRupees = sellingPrice * creditPct;
        const qtyRupees = sellingPrice * qtyPct;
        finalRate = sellingPrice + creditRupees - qtyRupees;
        breakdown.push({ label: 'Credit Term: ' + paymentTerm + ' (' + fmtPct(creditPct) + ')', value: creditRupees, sign: '+' });
        breakdown.push({ label: 'Qty Discount (' + qtyLabel + ' = ' + fmtPct(qtyPct) + ')', value: qtyRupees, sign: '−' });
        finalRate = Math.round(finalRate);
        breakdown.push({ label: 'Final Rate per Roll (rounded)', value: finalRate, sign: '=', highlight: true });
        return {
            configured: true, error: null, variant: code, finalRate: finalRate,
            pieceRate: null, boxRate: null, total: Math.round(finalRate * qty), uom: product.uom || "NO'S",
            oneTime: null, breakdown: breakdown, warnings: [], flags: []
        };
    },

    // ── BOPP CELLO TAPE — INCOMING now AUTOMATED from 10 CARTONS; Margin/Payment
    // Term/Discount/Cylinder from BOPPCELLOTAPE_TERMS. NEW/OLD 5 CARTONS retired.
    boppCelloTape: function (product, qty, paymentTerm, _defaultSheet, extras) {
        const _err = function (msg) {
            return {
                configured: false, error: msg, message: msg,
                finalRate: null, pieceRate: null, boxRate: null, breakdown: []
            };
        };
        const widthSel = String((extras && extras.boppWidth) || '').trim();
        const lengthInp = String((extras && extras.boppLength) || '').trim();
        const micronInp = String((extras && extras.boppMicron) || '').trim();
        const cylCostInp = String((extras && extras.cylinderCost) || '').trim();
        const cbInp = String(qty || '').trim(); // quantity entered is now CARTON BOXES, not rolls

        if (!widthSel) return _err('Please select a width.');
        if (!lengthInp) return _err('Please enter a length in metres.');
        if (!micronInp) return _err('Please select a micron.');
        if (!cbInp || Number(cbInp) <= 0) return _err('Please enter quantity (number of carton boxes) in the Quantity field.');

        const detectedRaw = String(product.variantType || product.categorySub || '').trim();
        const variant = _boppNormalizeVariant(detectedRaw);
        if (!variant) return _err('Could not detect tape variant from inventory.');

        const length = Number(lengthInp);
        if (isNaN(length) || length <= 0) return _err('Length must be a positive number.');
        const micron = Number(micronInp);
        if (isNaN(micron) || _boppMicronCol(micron) === -1) return _err('Invalid micron.');
        const cbCount = Number(cbInp);
        if (isNaN(cbCount) || cbCount <= 0) return _err('Carton boxes must be a positive number.');
        const widthInches = _boppWidthCol(widthSel);
        if (widthInches === -1) return _err('Invalid width selection.');
        const customerRatePct = Number((extras && extras.customerRatePct) || 0);

        const resolved = _boppResolveIncomingNew(variant, length, widthInches, micron, customerRatePct);
        if (resolved.error) return _err(resolved.error);

        const rollsPerBox = Number(resolved.rollsPerBox);
        if (!rollsPerBox || rollsPerBox <= 0) return _err('Could not determine rolls per box for ' + widthSel + ' × ' + length + 'm.');
        const totalRolls = cbCount * rollsPerBox;

        const terms = _boppTermsReadAll(variant);
        if (terms.error) return _err(terms.error);
        const marginPct = terms.margin;
        if (terms.creditTerms[paymentTerm] === undefined) return _err('Credit term "' + paymentTerm + '" not found in BOPPCELLOTAPE_TERMS sheet.');
        const creditPct = terms.creditTerms[paymentTerm];
        const discMatch = _boppFindCbDiscount(terms.discountBrackets, cbCount);
        const qtyDiscPct = discMatch.discount;

        const incomingBoxRate = Number(resolved.incomingBoxRate);
        const afterMargin = incomingBoxRate * (1 + marginPct);
        const afterCredit = afterMargin * (1 + creditPct);
        const afterQty = afterCredit * (1 - qtyDiscPct);
        const pieceRateFinal = afterQty / rollsPerBox;
        const boxRateFinal = afterQty;
        const total = boxRateFinal * cbCount;

        const breakdown = [];
        breakdown.push({ label: 'Variant (from inventory)', value: 0, sign: '', note: variant });
        breakdown.push({ label: 'Length × Width × Micron', value: 0, sign: '', note: length + 'm × ' + widthSel + ' × ' + micron + ' microns' });
        breakdown.push({ label: 'Rolls per Carton Box', value: 0, sign: '', note: String(rollsPerBox) });
        breakdown.push({ label: 'Tubes per Roll', value: 0, sign: '', note: String(resolved.tubes) });
        breakdown.push({ label: 'Sheet Piece Rate (reference, before margin/terms)', value: 0, sign: '', note: '₹ ' + _round2(resolved.pieceRateSheet) });
        breakdown.push({ label: 'Quantity (Carton Boxes entered)', value: 0, sign: '', note: String(cbCount) });
        breakdown.push({ label: 'Total Rolls (CB × Rolls/Box)', value: 0, sign: '', note: String(totalRolls) });
        breakdown.push({ label: 'Automated Box Rate (from sheet)', value: Math.round(resolved.incomingBoxRateBase), sign: '=' });
        if (customerRatePct) {
            breakdown.push({ label: 'Customer Rate % (+' + customerRatePct + '%)', value: incomingBoxRate - resolved.incomingBoxRateBase, sign: '+' });
        }
        breakdown.push({ label: 'Incoming Box Rate (after Customer Rate %, per CB)', value: Math.round(incomingBoxRate), sign: '=', subtotal: true });
        breakdown.push({ label: 'Margin (' + (marginPct * 100).toFixed(0) + '%)', value: afterMargin - incomingBoxRate, sign: '+' });
        breakdown.push({ label: 'Credit Term: ' + paymentTerm + ' (' + (creditPct * 100).toFixed(2) + '%)', value: afterCredit - afterMargin, sign: creditPct >= 0 ? '+' : '-' });
        breakdown.push({ label: 'Qty Discount (CB ' + cbCount + (discMatch.label ? ' → ' + discMatch.label : '') + ' = ' + (qtyDiscPct * 100).toFixed(0) + '%)', value: afterCredit - afterQty, sign: '-' });
        breakdown.push({ label: 'Box Rate (final, per Carton Box)', value: boxRateFinal, sign: '=', highlight: true });
        breakdown.push({ label: 'Piece Rate (per roll, reference)', value: pieceRateFinal, sign: '=', subtotal: true });

        const cylNoteQtyGt0 = terms.cylinderManual ? _oneTimeChargeNote(extras, 'cylinderCost', 'Cylinder') : '';
        const result = {
            configured: true, error: null,
            sellingPrice: boxRateFinal, finalRate: boxRateFinal,
            boxRate: boxRateFinal, pieceRate: pieceRateFinal,
            uom: 'CB', qty: cbCount, total: total,
            breakdown: breakdown, warnings: [], flags: ['bopp_dual_rate'],
            rawChart: _buildBoppRawChart(variant, length, widthInches, customerRatePct),
            matrixNote: cylNoteQtyGt0
        };
        if (cylCostInp && terms.cylinderManual) {
            const cylCost = Number(cylCostInp);
            if (!isNaN(cylCost) && cylCost > 0) {
                result.oneTime = { label: 'Cylinder Cost (one-time)', value: Math.round(cylCost) };
            }
        }
        return result;
    },
};

// ─── PLASTIC CARRY BAG HELPERS ────────────────────────────────────────────────

function _plasticVariantCol(variant) {
    const v = _normTight(variant);
    if (v === 'printed') return 3;
    if (v === 'plain20mic') return 4;
    if (v === 'plain120mic') return 5;
    if (v === 'garmentbag') return 6;
    if (v === 'plain10mic') return 7;
    // MAHASTRONG = 120 MIC grade → PLAIN 120 MIC pricing
    if (v === 'mahastrong') return 5;
    // PLAIN LD CARRY BAG → PLAIN 20 MIC pricing
    if (v === 'plainldcarrybag' || v === 'ldplain') return 4;
    return -1;
}

// MASTER-FIRST wrapper — used by plasticCarryBag's INCOMING/MARGIN/color cell reads
function _plasticCellMaster(sheetName, label, variantRaw, col) {
    const m = _masterGetValue(sheetName, label, variantRaw);
    if (m.ok) return m.value;
    return _readPlasticCellByVariant(sheetName, label, col);
}

function _readPlasticCellByVariant(sheetName, label, col) {
    let data;
    try { data = _readRaw(sheetName); } catch (e) { return null; }
    const target = _norm(label);
    for (let i = 0; i < data.length; i++) {
        if (_norm(data[i][2]) === target) {
            const val = data[i][col];
            const s = String(val || '').trim();
            // Skip if value is not numeric — it's a header row, not actual data
            if (s && s !== '-' && !isNaN(Number(s))) return val;
        }
    }
    return null;
}

function _findPlasticQtyDisc(table, qty) {
    for (let i = 0; i < table.length; i++) {
        const r = table[i];
        if (qty >= r.min && qty <= r.max) return { discount: r.discount, label: r.label };
    }
    return { discount: 0, label: null };
}

// MASTER-FIRST for PRINTED brackets (exact label match, tolerating a trailing "+")
function _plasticMasterBracketDisc(sheetName, bracketLabel, variant) {
    const data = _readMasterRaw(sheetName);
    if (!data) return null;
    const col = _masterVariantColIndex(data, variant);
    if (col === -1) return null;
    const want = _normTight(bracketLabel).replace(/\+$/, '');
    for (let i = 1; i < data.length; i++) {
        if (_norm(String(data[i][0] || '')) !== 'discount') continue;
        if (_normTight(String(data[i][1] || '')).replace(/\+$/, '') === want) {
            const val = data[i][col];
            if (val !== '' && val != null && !isNaN(Number(val))) return Number(val);
        }
    }
    return null;
}

function _readPlasticBracketDisc(sheetName, bracketLabel, col) {
    const k = _normTight(bracketLabel);
    const num = Number(k.replace(/[^\d.]/g, ''));
    if (!num) return 0;
    let data;
    try { data = _readRaw(sheetName); } catch (e) { return 0; }
    let started = false;
    for (let i = 0; i < data.length; i++) {
        const cell = _norm(data[i][2]);
        if (!started) {
            if (cell.indexOf('discount in rs') === 0 || cell.indexOf('quantity') === 0 ||
                cell === 'discount in rs. quantity ( in kgs)') { started = true; }
            continue;
        }
        if (!cell) continue;
        if (cell.indexOf('dye') === 0 || cell.indexOf('cylinder') === 0) break;
        const label = String(data[i][2]).trim();
        const thr = Number(label.replace(/[^\d.]/g, ''));
        if (thr === num) { const val = data[i][col]; return Number(val) || 0; }
    }
    return 0;
}

function _bioPrintedBracketAdjustment(bracket) {
    const k = _normTight(bracket);
    // Hardcoded: 50 KG = below-MOQ surcharge (not stored as a plain number in either sheet)
    if (k === '50kg') return 15;
    // MASTER-FIRST — bracket rows are named "100KG","150KG", etc. in Master (no spaces),
    // matched loosely against the caller's "100 KG" style label.
    const mData = _readMasterRaw('BIOCOMPOSTABLE_CARRY_BAG');
    if (mData) {
        for (let i = 1; i < mData.length; i++) {
            if (_norm(String(mData[i][0] || '')) !== 'discount') continue;
            if (_normTight(String(mData[i][1] || '')) === k) {
                const val = mData[i][3]; // PRINTED is column D (index 3)
                if (val !== '' && val != null && !isNaN(Number(val))) return Number(val);
            }
        }
    }
    // Fallback: old sheet
    const data = _readRaw('BIOCOMPOSTABLE_CARRY_BAG');
    let inSection = false;
    for (let i = 0; i < data.length; i++) {
        const col2 = _norm(String(data[i][2] || ''));
        const col5 = _normTight(String(data[i][5] || ''));
        // Find the qty section
        if (!inSection) {
            if (col2.startsWith('quan') || col2.startsWith('discount in rs')) inSection = true;
            continue;
        }
        if (col2.startsWith('dye') || col2.startsWith('transport')) break;
        // Match PRINTED bracket label in col 5
        if (col5 && col5 === k) {
            const val = data[i][4]; // col 4 = discount value
            return Number(String(val || '').replace(/[^\d.]/g, '')) || 0;
        }
    }
    return 0;
}

// Builds the qty=0 chart for BIOCOMPOSTABLE_CARRY_BAG PRINTED products flagged as
// a new product (quantity not mandatory). Color costs are intentionally excluded
// from the chart math — they're shown as a separate note instead, since numColors/
// base-color aren't collected for this case. Returns null if INCOMING is missing,
// so the caller can fall back to the normal (quantity-required) flow.
function _buildBiocompPrintedChart(product, sheetName) {
    const variant = 'PRINTED';
    const incoming = Number(_findVariantValue(sheetName, 'INCOMING', variant) || 0);
    if (!incoming) return null;
    const margin = Number(_findVariantValue(sheetName, 'MARGIN ON INCOMING', variant) || 0);
    // Every PRINTED item has at least one colour, so the 1st-colour cost is mandatory
    // and stays in the price. Only BASE COLOR and EVERY ADDITIONAL COLOR are excluded
    // (shown as a note instead), since those vary per order and aren't collected here.
    const firstColorInc = Number(_findVariantValue(sheetName, 'FIRST COLOR INCOMING', variant) || 0);
    const firstColorMg = Number(_findVariantValue(sheetName, 'FIRST COLOR MARGIN', variant) || 0);
    const sellingPrice = incoming + margin + firstColorInc + firstColorMg;
    const credit = _readCreditTermsVariant(sheetName, variant);
    const terms = getPaymentTerms(product.sku);
    const termList = (terms && terms.length) ? terms : ['PAYMENT ON PROFORMA'];

    const rows = BIOCOMPOSTABLE_PRINTED_BRACKETS.map(function (bracketLabel) {
        const is50kg = (_normTight(bracketLabel) === '50kg');
        const bracketAdj = _bioPrintedBracketAdjustment(bracketLabel);
        const cells = termList.map(function (t) {
            const creditAdd = (credit[t] !== undefined) ? credit[t] : 0;
            const raw = is50kg ? sellingPrice + creditAdd + bracketAdj : sellingPrice + creditAdd - bracketAdj;
            return { rate: Math.round(raw) };
        });
        return { label: bracketLabel, min: null, max: null, cells: cells };
    });

    return { terms: termList, rows: rows, uom: product.uom || 'KG', dual: false };
}

// Builds the qty=0 chart for PP PRINTED products flagged as a new product
// (quantity not mandatory). Incoming is sheet-based (like BIOCOMPOSTABLE_CARRY_BAG),
// so no manual entry needed. 1st-colour cost stays mandatory in the price; base
// colour and additional colours are excluded (shown as a note instead).
function _buildPpPrintedChart(product, sheetName, manualIncoming) {
    const variant = 'PRINTED';
    const incoming = Number(manualIncoming) || 0;
    if (!incoming) return null;
    const margin = Number(_findVariantValue(sheetName, 'MARGIN ON INCOMING', variant) || 0);
    const firstColorInc = Number(_findVariantValue(sheetName, 'FIRST COLOR INCOMING', variant) || 0);
    const firstColorMg = Number(_findVariantValue(sheetName, 'FIRST COLOR MARGIN', variant) || 0);
    const sellingPrice = incoming + margin + firstColorInc + firstColorMg;
    const credit = _readCreditTermsVariant(sheetName, variant);
    const terms = getPaymentTerms(product.sku);
    const termList = (terms && terms.length) ? terms : ['PAYMENT ON PROFORMA'];
    // PP's real handler applies quantity discount for BOTH variants (unlike
    // PP_WOVEN_FABRICS, which is PLAIN-only), so the chart must use the real brackets.
    const qtyTable = _readQuantityTableVariant(sheetName, variant);
    const brackets = (qtyTable && qtyTable.length) ? qtyTable : [{ label: 'Any Qty', min: 1, max: Infinity, discount: 0 }];
    const rows = brackets.map(function (b) {
        const cells = termList.map(function (t) {
            const creditAdd = (credit[t] !== undefined) ? credit[t] : 0;
            const raw = sellingPrice + creditAdd - (b.discount || 0);
            return { rate: Math.round(raw) };
        });
        return { label: b.label, min: b.min, max: (b.max === Infinity ? null : b.max), cells: cells };
    });
    return { terms: termList, rows: rows, uom: product.uom || 'KG', dual: false };
}

// Builds BOTH core-size charts for STRETCH_FILM (1" CORE and 3" CORE) regardless of
// which one the selected product resolves to, so the qty=0 view always shows the
// complete rate card for the category rather than just the selected variant.
function _buildStretchFilmBothCoreCharts(product, sheetName) {
    const coreOrder = ['1" CORE', '3" CORE'];
    const out = [];
    coreOrder.forEach(function (coreSuffix) {
        const _mInc = _masterGetValue(sheetName, 'INCOMING', coreSuffix);
        const _mMar = _masterGetValue(sheetName, 'MARGIN', coreSuffix);
        const incoming = Number((_mInc.ok ? _mInc.value : _findValueByLabel(sheetName, 'INCOMING ' + coreSuffix)) || 0);
        const margin = Number((_mMar.ok ? _mMar.value : _findValueByLabel(sheetName, 'MARGIN ' + coreSuffix)) || 0);
        if (!incoming) return;
        const sellingPrice = incoming + margin;
        const credit = _masterGetCreditTerms(sheetName, coreSuffix) || _readCreditTerms(sheetName);
        const qtyTable = _masterGetQtyTable(sheetName, coreSuffix) || _readQuantityTable(sheetName);
        const terms = getPaymentTerms(product.sku);
        const termList = (terms && terms.length) ? terms : ['PAYMENT ON PROFORMA'];
        const brackets = (qtyTable && qtyTable.length) ? qtyTable : [{ label: 'Any Qty', min: 1, max: Infinity, discount: 0 }];

        const rows = brackets.map(function (b) {
            const cells = termList.map(function (t) {
                const creditAdd = (credit[t] !== undefined) ? credit[t] : 0;
                const raw = sellingPrice + creditAdd - (b.discount || 0);
                return { rate: Math.round(raw) };
            });
            return { label: b.label, min: b.min, max: (b.max === Infinity ? null : b.max), cells: cells };
        });

        out.push({ coreLabel: coreSuffix, matrix: { terms: termList, rows: rows, uom: product.uom || 'KG', dual: false } });
    });
    return out.length ? out : null;
}

// Builds ALL THREE plain-variant charts for PLASTIC_CARRY_BAG (20 MIC, 120 MIC,
// 10 MIC) regardless of which one the selected product resolves to, so the qty=0
// view always shows the complete plain rate card, not just the selected variant.
function _buildPlasticCarryBagAllPlainCharts(product, sheetName) {
    const variants = ['PLAIN 20 MIC', 'PLAIN 120 MIC', 'PLAIN 10 MIC'];
    const out = [];
    variants.forEach(function (variantName) {
        const col = _plasticVariantCol(variantName);
        if (col === -1) return;
        const incoming = Number(_plasticCellMaster(sheetName, 'INCOMING', variantName, col) || 0);
        if (!incoming) return;
        const margin = Number(_plasticCellMaster(sheetName, 'MARGIN ON INCOMING', variantName, col) || 0);
        const sellingPrice = incoming + margin;
        const credit = _readPlasticCreditTerms(sheetName, variantName);
        const termList = Object.keys(credit).length ? Object.keys(credit) : ['PAYMENT ON PROFORMA'];
        const qtyTable = _readPlasticQtyTable(sheetName, variantName);
        const brackets = (qtyTable && qtyTable.length) ? qtyTable : [{ label: 'Any Qty', min: 1, max: Infinity, discount: 0 }];
        const rows = brackets.map(function (b) {
            const cells = termList.map(function (t) {
                const creditAdd = (credit[t] !== undefined) ? credit[t] : 0;
                const raw = sellingPrice + creditAdd - (b.discount || 0);
                return { rate: Math.round(raw) };
            });
            return { label: b.label, min: b.min, max: (b.max === Infinity ? null : b.max), cells: cells };
        });
        out.push({ coreLabel: variantName, matrix: { terms: termList, rows: rows, uom: product.uom || 'KG', dual: false } });
    });
    return out.length ? out : null;
}

// GARBAGE_BAGS chart: BLACK maps to a size-specific Master column ("35 X 45
// (BLACK)" / "38 X 45 (BLACK)") read straight from the sheet; COLORED/PLAIN maps
// to the single "PLAIN / COLORED" column, whose INCOMING is staff-entered.
function _garbageBagsSizeNorm(size) {
    return String(size || '').replace(/\s+/g, '').toUpperCase();
}

function _buildGarbageBagsChart(product, sheetName, manualIncoming) {
    const variantU = String(product.variantType || '').trim().toUpperCase();
    let colName = null;
    if (variantU === 'BLACK') {
        const sizeNorm = _garbageBagsSizeNorm(product.size);
        if (sizeNorm === '35X45') colName = '35 X 45 (BLACK)';
        else if (sizeNorm === '38X45') colName = '38 X 45 (BLACK)';
        else return null;
    } else if (variantU === 'COLORED' || variantU === 'COLOURED' || variantU.indexOf('PLAIN') !== -1 || variantU === 'PRINTED') {
        colName = 'PLAIN / COLORED';
    } else {
        return null;
    }

    const mInc = _masterGetValue(sheetName, 'INCOMING', colName);
    let incoming = (mInc.ok && !isNaN(Number(mInc.value))) ? Number(mInc.value) : (Number(manualIncoming) || 0);
    if (!incoming) return null;

    const mMar = _masterGetValue(sheetName, 'MARGIN ON INCOMING', colName);
    const margin = mMar.ok ? Number(mMar.value) || 0 : 0;
    const sellingPrice = incoming + margin;

    const credit = _masterGetCreditTerms(sheetName, colName) || {};
    const termList = Object.keys(credit).length ? Object.keys(credit) : ['PAYMENT ON PROFORMA'];
    // "PLAIN / COLORED" (and PRINTED, which maps to the same column) has no
    // Discount rows of its own in Master — the qty brackets are structurally the
    // same across all columns, so borrow the bracket labels/percentages from a
    // BLACK column when the column's own table is empty.
    let qtyTable = _masterGetQtyTable(sheetName, colName) || [];
    if (!qtyTable.length && colName === 'PLAIN / COLORED') {
        qtyTable = _masterGetQtyTable(sheetName, '35 X 45 (BLACK)') || _masterGetQtyTable(sheetName, '38 X 45 (BLACK)') || [];
    }
    const brackets = qtyTable.length ? qtyTable : [{ label: 'Any Qty', min: 1, max: Infinity, discount: 0 }];

    const rows = brackets.map(function (b) {
        const cells = termList.map(function (t) {
            const creditAdd = (credit[t] !== undefined) ? credit[t] : 0;
            const raw = sellingPrice + creditAdd - (b.discount || 0);
            return { rate: Math.round(raw) };
        });
        const rowLabel = (b.label === 'Any Qty') ? String(product.categoryMain || 'Any Qty').toUpperCase() : b.label;
        return { label: rowLabel, min: b.min, max: (b.max === Infinity ? null : b.max), cells: cells };
    });

    return { terms: termList, rows: rows, uom: product.uom || 'KG', dual: false, colName: colName };
}

// GARBAGE_BAGS_TEAR_OFF_ROLLS chart: single column matching the product's own
// size (SMALL/MEDIUM/LARGE/EXTRA LARGE), showing only the MRP (incl. GST) price
// row plus every Payment Term / Discount row from that one column — exactly as
// stored in Master, no calculation. Returns null for any other/unmatched size.
// Builds a standard bracket x term chart (same style as BIOCOMPOSTABLE_CARRY_BAG /
// HM / PP etc.) for GARBAGE_BAGS_TEAR_OFF_ROLLS, using only the MRP (incl. GST)
// row as the base price — never the Selling Rate Basic used by the real handler.
// Payment Term / Discount rows in this sheet are percentages of that price.
function _buildTearOffRollsChart(product, sheetName) {
    let col = _tearOffSizeCol(product.variantType || '');
    if (col === -1) col = _tearOffSizeCol(product.categorySub || '');
    if (col === -1) return null;
    const sizeLabel = col === 3 ? 'SMALL' : col === 4 ? 'MEDIUM' : col === 5 ? 'LARGE' : 'EXTRA LARGE';

    const mrp = _masterGetValue(sheetName, 'MRP (incl. GST)', sizeLabel);
    if (!mrp.ok || isNaN(Number(mrp.value))) return null;
    const basePrice = Number(mrp.value);

    const credit = _masterGetCreditTerms(sheetName, sizeLabel) || {};
    const termList = Object.keys(credit).length ? Object.keys(credit) : ['PAYMENT ON PROFORMA'];
    const qtyTable = _masterGetQtyTable(sheetName, sizeLabel) || [];
    const brackets = qtyTable.length ? qtyTable : [{ label: 'Any Qty', min: 1, max: Infinity, discount: 0 }];

    const rows = brackets.map(function (b) {
        const cells = termList.map(function (t) {
            const creditPct = (credit[t] !== undefined) ? credit[t] : 0;
            const raw = basePrice * (1 - (b.discount || 0) + creditPct);
            return { rate: Math.round(raw) };
        });
        const rowLabel = (b.label === 'Any Qty') ? 'GARBAGE BAGS TEAR OFF ROLLS' : b.label;
        return { label: rowLabel, min: b.min, max: (b.max === Infinity ? null : b.max), cells: cells };
    });

    return { terms: termList, rows: rows, uom: product.uom || "NO'S", dual: false, sizeLabel: sizeLabel };
}

// PP_STRAPPING_ROLLS chart: column matches the product's own Variant_Type exactly
// (COLORED / WHITE / SPECIAL GRADE / NEXT TO VIRGIN / PURE VIRGIN). Uses standard
// Master Category/HEAD rows — INCOMING PER KG + MARGIN per KG gives the selling
// price; Payment Term / Discount are percentages applied against it.
function _buildPpStrappingChart(product, sheetName) {
    const colName = String(product.variantType || '').trim().toUpperCase();
    if (!colName) return null;

    const mInc = _masterGetValue(sheetName, 'INCOMING PER KG', colName);
    if (!mInc.ok || isNaN(Number(mInc.value))) return null;
    const incoming = Number(mInc.value);

    const mMar = _masterGetValue(sheetName, 'MARGIN per KG', colName);
    const marginPct = mMar.ok ? _parsePctValue(mMar.value) : 0;
    const sellingPrice = incoming * (1 + marginPct);

    const credit = _masterGetCreditTerms(sheetName, colName) || {};
    const termList = Object.keys(credit).length ? Object.keys(credit) : ['PAYMENT ON PROFORMA'];
    const qtyTable = _masterGetQtyTable(sheetName, colName) || [];
    const brackets = qtyTable.length ? qtyTable : [{ label: 'Any Qty', min: 1, max: Infinity, discount: 0 }];

    const rows = brackets.map(function (b) {
        const cells = termList.map(function (t) {
            const creditPct = (credit[t] !== undefined) ? credit[t] : 0;
            const raw = sellingPrice * (1 - (b.discount || 0) + creditPct);
            return { rate: Math.round(raw) };
        });
        const rowLabel = (b.label === 'Any Qty') ? 'PP STRAPPING ROLLS ' + colName : b.label;
        return { label: rowLabel, min: b.min, max: (b.max === Infinity ? null : b.max), cells: cells };
    });

    return { terms: termList, rows: rows, uom: product.uom || 'KG', dual: false, colName: colName };
}

// EPE_FOAM chart: column name is built from the product's own Category_Sub
// (ROLL FORM -> "ROLLS", SHEET FORM -> "SHEETS") + Variant_Type (thickness, e.g.
// "8MM") -> "ROLLS - 8MM" / "SHEETS - 8MM". ROLLS uses flat-₹ INCOMING/MARGIN,
// flat-₹ Payment Term (add) and flat-₹ Discount (subtract) with real brackets.
// SHEETS uses flat-₹ INCOMING but PERCENT MARGIN, PERCENT Payment Term, and no
// quantity discount at all (cells read "NO QUANTITY DISCOUNT", not a number) —
// so SHEETS charts show a single flat row with no bracket section.
function _buildEpeFoamChart(product, sheetName) {
    const form = _epeForm(product);
    if (!form) return null;
    const isRoll = form.isRoll;
    const isSheet = !form.isRoll;
    const colName = form.colName;

    const mInc = _masterGetValue(sheetName, 'INCOMING', colName);
    if (!mInc.ok || isNaN(Number(mInc.value))) return null;
    const incoming = Number(mInc.value);

    const mMar = _masterGetValue(sheetName, 'MARGIN', colName);
    let sellingPrice;
    if (isRoll) {
        const margin = mMar.ok && !isNaN(Number(mMar.value)) ? Number(mMar.value) : 0;
        sellingPrice = incoming + margin;
    } else {
        const marginPct = mMar.ok ? _parsePctValue(mMar.value) : 0;
        sellingPrice = incoming * (1 + marginPct);
    }

    // Credit terms: ROLLS flat-₹, SHEETS percent — both read via _masterGetCreditTerms,
    // which already auto-detects % vs plain number per cell.
    const credit = _masterGetCreditTerms(sheetName, colName) || {};
    const termList = Object.keys(credit).length ? Object.keys(credit) : ['PAYMENT ON PROFORMA'];

    if (isSheet) {
        // No quantity discount for SHEETS — single flat row, credit values combine
        // the same way regardless of whether they were stored as flat ₹ or %.
        const sampleVal = Object.values(credit)[0];
        const creditIsPct = (typeof sampleVal === 'number' && sampleVal < 1 && sampleVal > 0) || mMar.ok;
        const cells = termList.map(function (t) {
            const c = (credit[t] !== undefined) ? credit[t] : 0;
            const raw = creditIsPct ? sellingPrice * (1 + c) : sellingPrice + c;
            return { rate: Math.round(raw) };
        });
        const rows = [{ label: 'EPE FOAM ' + colName, min: null, max: null, cells: cells }];
        return { terms: termList, rows: rows, uom: product.uom || "NO'S", dual: false, colName: colName };
    }

    // ROLLS: real quantity brackets, flat-₹ discount subtracted.
    const qtyTable = _masterGetQtyTable(sheetName, colName) || [];
    const brackets = qtyTable.length ? qtyTable : [{ label: 'Any Qty', min: 1, max: Infinity, discount: 0 }];
    const rows = brackets.map(function (b) {
        const cells = termList.map(function (t) {
            const creditAdd = (credit[t] !== undefined) ? credit[t] : 0;
            const raw = sellingPrice + creditAdd - (b.discount || 0);
            return { rate: Math.round(raw) };
        });
        const rowLabel = (b.label === 'Any Qty') ? 'EPE FOAM ' + colName : b.label;
        return { label: rowLabel, min: b.min, max: (b.max === Infinity ? null : b.max), cells: cells };
    });
    return { terms: termList, rows: rows, uom: product.uom || "NO'S", dual: false, colName: colName };
}

// Real ₹/KG add-ons for an additional colour and a base colour, read straight from
// Master — shown as a note under the chart since the chart itself excludes color cost.
function _biocompPrintedColorNote(sheetName, variant) {
    const addInc = Number(_findVariantValue(sheetName, 'EVERY ADDITIONAL COLOR INCOMING', variant) || 0);
    const addMg = Number(_findVariantValue(sheetName, 'EVERY ADDITIONAL COLOR MARGIN', variant) || 0);
    const baseInc = Number(_findVariantValue(sheetName, 'BASE COLOR INCOMING', variant) || 0);
    const baseMg = Number(_findVariantValue(sheetName, 'BASE COLOR MARGIN', variant) || 0);
    const addTotal = Math.round(addInc + addMg);
    const baseTotal = Math.round(baseInc + baseMg);
    return 'Each additional colour: +₹' + addTotal + '/KG | Base colour: +₹' + baseTotal + '/KG';
}

// Generic qty=0 chart builder for PRINTED categories where Incoming Rate is
// STAFF-ENTERED (HM / LD_LDPE aliases / PVC_SHRINK / PP_WOVEN_FABRICS), used only
// when isNewProduct is true (quantity not mandatory). Uses the already-entered
// incomingRate extra exactly as the real order calc would. Base/additional colour
// are excluded from the price (shown as a note instead, when applicable) — only
// the mandatory 1st-colour cost (if any) stays in the chart rate.
function _buildPrintedChartManualIncoming(product, sheetName, incoming, opts) {
    const variant = 'PRINTED';
    const margin = Number(_findVariantValue(sheetName, opts.marginLabel, variant) || 0);
    let sellingPrice = incoming + margin;
    if (opts.includeFirstColor) {
        const firstInc = Number(_findVariantValue(sheetName, 'FIRST COLOR INCOMING', variant) || 0);
        const firstMg = Number(_findVariantValue(sheetName, 'FIRST COLOR MARGIN', variant) || 0);
        sellingPrice += firstInc + firstMg;
    }
    const credit = _readCreditTermsVariant(sheetName, variant);
    const terms = getPaymentTerms(product.sku);
    const termList = (terms && terms.length) ? terms : ['PAYMENT ON PROFORMA'];
    const qtyTable = opts.qtyDiscountApplies ? _readQuantityTableVariant(sheetName, variant) : [];
    const brackets = (qtyTable && qtyTable.length) ? qtyTable : [{ label: 'Any Qty', min: 1, max: Infinity, discount: 0 }];

        const rows = brackets.map(function (b) {
        const cells = termList.map(function (t) {
            const creditAdd = (credit[t] !== undefined) ? credit[t] : 0;
            const raw = sellingPrice + creditAdd - (b.discount || 0);
            return { rate: Math.round(raw) };
        });
        const rowLabel = (b.label === 'Any Qty') ? String(product.categoryMain || 'Any Qty').toUpperCase() : b.label;
        return { label: rowLabel, min: b.min, max: (b.max === Infinity ? null : b.max), cells: cells };
    });

    return { terms: termList, rows: rows, uom: product.uom || 'KG', dual: false };
}

// Real ₹/KG add-ons for an additional colour and a base colour, for the generic
// manual-incoming categories — same purpose as _biocompPrintedColorNote.
function _printedColorNote(sheetName, variant) {
    const addInc = Number(_findVariantValue(sheetName, 'EVERY ADDITIONAL COLOR INCOMING', variant) || 0);
    const addMg = Number(_findVariantValue(sheetName, 'EVERY ADDITIONAL COLOR MARGIN', variant) || 0);
    const baseInc = Number(_findVariantValue(sheetName, 'BASE COLOR INCOMING', variant) || 0);
    const baseMg = Number(_findVariantValue(sheetName, 'BASE COLOR MARGIN', variant) || 0);
    const addTotal = Math.round(addInc + addMg);
    const baseTotal = Math.round(baseInc + baseMg);
    return 'Each additional colour: +₹' + addTotal + '/KG | Base colour: +₹' + baseTotal + '/KG';
}

// Shows the exact Dye Cost / Cylinder Cost the staff has already entered in the
// extras box, as a charges-extra note. Returns '' if that field is empty/zero,
// so no fake ₹0 line ever appears.
function _oneTimeChargeNote(extras, key, label) {
    const val = Number((extras && extras[key])) || 0;
    if (!val) return '';
    return label + ' Cost Extra : ₹' + Math.round(val) + ' + GST @ 18%';
}

// ─── PP STRAPPING ROLLS HELPERS ───────────────────────────────────────────────

function _strapColForSubVariant(sub, variant) {
    const s = _normTight(sub);
    const v = _normTight(variant);
    if (s === 'bailpatti' || s === 'balepatti') {
        if (v === 'colored' || v === 'coloured') return 3;
        if (v === 'white' || v === 'plain' || v === 'printed') return 4;
        // Data-entry edge case: Variant_Type left blank or duplicated as "BALE PATTI" itself → default to COLORED
        if (v === 'bailpatti' || v === 'balepatti' || v === '') return 3;
        return -1;
    }
    if (s === 'handtieingpatticolored' || s === 'handtieingpatti' ||
        s === 'handtyingpatticolored' || s === 'handtyingpatti') return 5;
    if (s === 'specialgrade' || s === 'specialgradeplain') return 6;
    if (s === 'nexttovirgin' || s === 'nexttovirginplain') return 7;
    if (s === 'purevirgin' || s === 'purevirginplain') return 8;
    return -1;
}

function _readStrapCellByCol(sheetName, label, col) {
    const data = _readRaw(sheetName);
    const target = _norm(label);
    for (let i = 0; i < data.length; i++) {
        if (_norm(data[i][2]) === target) {
            const val = data[i][col];
            const s = String(val || '').trim();
            // Skip non-data values (header text / empty / dashes)
            if (!s || s === '-') continue;
            // Accept: numbers ("58.00") OR percentages ("29.32%")
            const isNumeric = !isNaN(Number(s));
            const isPct = s.endsWith('%') && !isNaN(parseFloat(s));
            if (isNumeric || isPct) return val;
            // else: text header row → keep searching
        }
    }
    return null;
}

function _strapPrintedMoq(sub) {
    const s = _normTight(sub);
    if (s === 'bailpatti' || s === 'balepatti') return { start: 30, step: 10 };
    if (s.indexOf('handtieing') === 0 || s.indexOf('handtying') === 0) return { start: 5, step: 10 };
    if (s === 'specialgrade' || s === 'specialgradeplain') return { start: 30, step: 10 };
    if (s === 'nexttovirgin' || s === 'nexttovirginplain') return { start: 30, step: 10 };
    if (s === 'purevirgin' || s === 'purevirginplain') return { start: 54, step: 6 };
    return null;
}

// ─── CORRUGATED BOXES HELPERS ─────────────────────────────────────────────────

// Strips a ₹ currency prefix (Master sheet stores CORRUGATED_BOXES values this way),
// keeping the sign for negative margins like "-₹8.00".
function _parseRupeeValue(v) {
    if (v == null) return 0;
    const s = String(v).trim();
    if (!s) return 0;
    const cleaned = s.replace(/₹/g, '').replace(/,/g, '').trim();
    const n = Number(cleaned);
    return isNaN(n) ? 0 : n;
}

// MASTER-FIRST — matches the product name against the Master sheet's column headers
// (e.g. "Tape Box – Vivaan Printed", "Small 1×1 Inner") instead of searching sheet text.
function _corrugatedMasterMatch(sheetName, productName) {
    const data = _readMasterRaw(sheetName);
    if (!data || !data.length) return null;
    const header = data[0];
    const want = _normTight(productName);
    for (let c = 2; c < header.length; c++) {
        if (_normTight(String(header[c] || '')) === want) {
            const incRow = _masterFindRow(data, 'INCOMING');
            if (incRow === -1) return null;
            const incoming = _parseRupeeValue(data[incRow][c]);
            if (!incoming) return null;
            const marRow = _masterFindRow(data, 'MARGIN ON INCOMING');
            const margin = marRow !== -1 ? _parseRupeeValue(data[marRow][c]) : 0;
            return { incoming: incoming, margin: margin };
        }
    }
    return null;
}

function _findCorrugatedRow(sheetName, productName) {
    const data = _readRaw(sheetName);
    const target = _norm(productName);
    for (let i = 0; i < data.length; i++) {
        const nameCell = _norm(data[i][2]);
        if (!nameCell) continue;
        if (nameCell !== target) continue;
        let incoming = null;
        let margin = null;
        const labelD = _norm(data[i][3]);
        const valE = data[i][4];
        if (labelD === 'incoming' || labelD.indexOf('incoming') === 0) incoming = Number(valE);
        if (i + 1 < data.length) {
            const labelD2 = _norm(data[i + 1][3]);
            const valE2 = data[i + 1][4];
            if (labelD2 === 'margin on incoming' || labelD2.indexOf('margin on incoming') === 0) margin = Number(valE2);
        }
        if (incoming != null && !isNaN(incoming)) return { incoming: incoming, margin: margin || 0 };
    }
    return null;
}

// ─── EPE LAMINATED HELPERS ────────────────────────────────────────────────────

// Master column = "<Category_Sub> - <Variant_Type>" (e.g. "BIG ROLLS - 2MM").
// Returns { colName, isBig } or null if Category_Sub isn't BIG/SMALL ROLLS or no thickness.
function _epeLamCol(product) {
    const sub = _normTight(String(product.categorySub || ''));
    const thickness = String(product.variantType || '').trim().toUpperCase();
    if (!thickness) return null;
    if (sub === 'bigrolls' || sub === 'bigroll') return { colName: 'BIG ROLLS - ' + thickness, isBig: true };
    if (sub === 'smallrolls' || sub === 'smallroll') return { colName: 'SMALL ROLLS - ' + thickness, isBig: false };
    return null;
}

// Percent from a cell: "25%" or 0.25 (Sheets percent-format) -> 0.25; plain 25 -> 0.25.
function _epeLamPct(v) {
    const s = String(v == null ? '' : v).trim();
    if (s.endsWith('%')) return parseFloat(s) / 100;
    const n = Number(s);
    if (isNaN(n)) return 0;
    return n >= 1 ? n / 100 : n;
}

function _buildEpeLaminatedChart(product, sheetName) {
    const lam = _epeLamCol(product);
    if (!lam) return null;
    const colName = lam.colName;
    const mInc = _masterGetValue(sheetName, 'INCOMING', colName);
    if (!mInc.ok || isNaN(Number(mInc.value)) || Number(mInc.value) <= 0) return null;
    const incoming = Number(mInc.value);
    const mMar = _masterGetValue(sheetName, 'MARGIN', colName);
    if (!mMar.ok) return null;
    const credit = _masterGetCreditTerms(sheetName, colName) || {};
    const termList = Object.keys(credit).length ? Object.keys(credit) : ['PAYMENT ON PROFORMA'];

    if (!lam.isBig) {
        const sellingPrice = incoming * (1 + _epeLamPct(mMar.value));
        const cells = termList.map(function (t) {
            return { rate: Math.round(sellingPrice * (1 + (credit[t] || 0))) };
        });
        return { terms: termList, rows: [{ label: 'EPE LAMINATED ' + colName, min: null, max: null, cells: cells }], uom: product.uom || 'KG', dual: false, colName: colName };
    }

    const sellingPrice = incoming + _parseRupeeValue(mMar.value);
    const qtyTable = _masterGetQtyTable(sheetName, colName) || [];
    const brackets = qtyTable.length ? qtyTable : [{ label: 'Any Qty', min: 1, max: Infinity, discount: 0 }];
    const rows = brackets.map(function (b) {
        const cells = termList.map(function (t) {
            return { rate: Math.round(sellingPrice + (credit[t] || 0) - (b.discount || 0)) };
        });
        const rowLabel = (b.label === 'Any Qty') ? 'EPE LAMINATED ' + colName : b.label;
        return { label: rowLabel, min: b.min, max: (b.max === Infinity ? null : b.max), cells: cells };
    });
    return { terms: termList, rows: rows, uom: product.uom || 'KG', dual: false, colName: colName };
}

// ─── EPE FOAM HELPERS ─────────────────────────────────────────────────────────

// EPE_FOAM master columns are now just "ROLL FORM" / "SHEET FORM" (no thickness).
// Matched against Category_Sub in INVENTORY_CURRENT_STOCK (Variant_Type as fallback).
// Returns { colName, isRoll } or null.
function _epeForm(product) {
    const cands = [product && product.categorySub, product && product.variantType];
    for (let i = 0; i < cands.length; i++) {
        const v = _normTight(String(cands[i] || ''));
        if (v === 'rollform' || v === 'rolls' || v === 'roll') return { colName: 'ROLL FORM', isRoll: true };
        if (v === 'sheetform' || v === 'sheets' || v === 'sheet') return { colName: 'SHEET FORM', isRoll: false };
    }
    return null;
}

function _epeVariantCol(variant) {
    const v = _normTight(variant);
    if (v === 'rollform' || v === 'rolls' || v === 'roll') return 4;
    if (v === 'sheetform' || v === 'sheets' || v === 'sheet') return 5;
    return -1;
}

function _readEpeCellByCol(sheetName, label, col) {
    const data = _readRaw(sheetName);
    const target = _norm(label);
    for (let i = 0; i < data.length; i++) {
        if (_norm(data[i][3]) === target) {
            const v = data[i][col];
            if (v === '' || v == null) return null;
            if (typeof v === 'string' && _norm(v) === 'manual') return null;
            return v;
        }
    }
    return null;
}

// ─── MACHINES HELPERS ─────────────────────────────────────────────────────────

function _machineVariantCol(variant) {
    let v = _normTight(variant);
    if (v.indexOf('machine', v.length - 7) !== -1) v = v.substring(0, v.length - 7);
    if (v === 'balepatti' || v === 'bailpatti') return 3;
    if (v === 'fullyautomatic' || v === 'fulyautomatic' ||
        v === 'fullyauto' || v === 'fulyauto' ||
        v === 'fully' || v === 'fuly') return 4;
    if (v === 'semiautomatic' || v === 'semiauto' || v === 'semi') return 5;
    return -1;
}

function _readMachineCellByCol(sheetName, label, col) {
    const data = _readRaw(sheetName);
    const target = _norm(label);
    for (let i = 0; i < data.length; i++) {
        if (_norm(data[i][2]) === target) return data[i][col];
    }
    return null;
}

// ─── AIR BUBBLE HELPERS — FIXED: returns kgPerRoll ────────────────────────────

// NEW: Read KG_RATE from cell C2 of AIR_BUBBLE sheet
function _getAirBubbleKgRate(sheetName) {
    try {
        const data = _readRaw(sheetName);
        if (data.length > 1) {
            const v = data[1][2]; // row 2 (index 1), col C (index 2) = $C$2
            if (v !== '' && v != null && !isNaN(Number(v)) && Number(v) > 0) return Number(v);
        }
        return 0;
    } catch (e) { return 0; }
}

// FIXED: also returns kgPerRoll from col F of INCOMING block
// MASTER-FIRST — codes are column headers here, same shape as every other Master sheet.
// Returns the exact same {incoming, kgPerRoll, marginPct, credit_*, qty_*} shape as
// _findAirBubbleRow so the handler below doesn't need to change at all.
function _airBubbleMasterRow(sheetName, code) {
    const data = _readMasterRaw(sheetName);
    if (!data) return null;
    const col = _masterVariantColIndex(data, code);
    if (col === -1) return null;
    function head(label) {
        const row = _masterFindRow(data, label);
        return row === -1 ? null : data[row][col];
    }
    const incomingRaw = head('INCOMING');
    const marginRaw = head('MARGIN');
    if (incomingRaw == null || incomingRaw === '' || marginRaw == null || marginRaw === '') return null;
    return {
        incoming: Number(incomingRaw) || 0,
        kgPerRoll: Number(head('KG')) || 0,
        marginPct: _parsePctValue(marginRaw),
        credit_7_15: _parsePctValue(head('7 - 15 DAYS')),
        credit_16_30: _parsePctValue(head('16 - 30 DAYS')),
        credit_31_90: _parsePctValue(head('31 - 90 DAYS')),
        qty_1_19: _parsePctValue(head('1 - 19 ROLLS')),
        qty_20_29: _parsePctValue(head('20 - 29 ROLLS')),
        qty_30_49: _parsePctValue(head('30 - 49 ROLLS')),
        qty_50_99: _parsePctValue(head('50 - 99 ROLLS')),
        qty_100p: _parsePctValue(head('100+ ROLLS'))
    };
}

function _findAirBubbleRow(sheetName, code) {
    const data = _readRaw(sheetName);
    const codeNum = Number(String(code).replace(/[^\d.]/g, ''));
    if (!codeNum) return null;
    let block = null;
    let result = {
        incoming: null, kgPerRoll: 0,
        marginPct: null,
        credit_7_15: null, credit_16_30: null, credit_31_90: null,
        qty_1_19: null, qty_20_29: null, qty_30_49: null,
        qty_50_99: null, qty_100p: null
    };
    for (let i = 0; i < data.length; i++) {
        const labelC = _norm(data[i][2]);
        if (labelC === 'incoming') block = 'incoming';
        else if (labelC === 'margin') block = 'margin';
        const cellD = data[i][3];
        if (cellD === '' || cellD == null) continue;
        const rowCodeNum = Number(String(cellD).replace(/[^\d.]/g, ''));
        if (!rowCodeNum || rowCodeNum !== codeNum) continue;
        if (block === 'incoming') {
            const incomingVal = data[i][6];
            result.incoming = (incomingVal !== '' && incomingVal != null) ? Number(incomingVal) : null;
            result.kgPerRoll = Number(data[i][5]) || 0; // col F = KG per roll
        } else if (block === 'margin') {
            result.marginPct = _parsePctValue(data[i][6]);
            result.credit_7_15 = _parsePctValue(data[i][7]);
            result.credit_16_30 = _parsePctValue(data[i][8]);
            result.credit_31_90 = _parsePctValue(data[i][9]);
            // col 10 = proforma credit (0.00)
            result.qty_1_19 = _parsePctValue(data[i][10]); // 0.00 → 0 (no discount < 20 rolls)
            result.qty_20_29 = _parsePctValue(data[i][11]);
            result.qty_30_49 = _parsePctValue(data[i][12]);
            result.qty_50_99 = _parsePctValue(data[i][13]);
            result.qty_100p = _parsePctValue(data[i][14]);
        }
    }
    if (result.incoming == null || result.marginPct == null) return null;
    return result;
}

// Locates the second stacked table in the AIR_BUBBLE Master sheet (separated from
// the first table by a blank row). This block uses the NEW flat-₹ format — INCOMING
// is already margin-inclusive, Payment Term / Discount rows are flat ₹, not %.
// Used ONLY to build the qty=0 rate chart; the qty>0 handler above is unaffected.
function _airBubbleChartBlock(sheetName) {
    const data = _readMasterRaw(sheetName);
    if (!data) return null;
    let sepIdx = -1;
    for (let i = 0; i < data.length; i++) {
        if (data[i].every(c => c === '' || c === null || c === undefined)) { sepIdx = i; break; }
    }
    if (sepIdx === -1 || sepIdx + 1 >= data.length) return null;
    return data.slice(sepIdx + 1);
}

function _airBubbleChartColIndex(block2, code) {
    const header = block2[0];
    if (!header) return -1;
    const want = _normTight(code);
    for (let c = 2; c < header.length; c++) {
        if (_normTight(String(header[c] || '')) === want) return c;
    }
    return -1;
}

function _airBubbleChartFindRow(block2, label) {
    const want = _norm(label);
    for (let i = 1; i < block2.length; i++) {
        if (_norm(String(block2[i][1] || '')) === want) return i;
    }
    return -1;
}

// Builds the qty=0 rate chart for AIR BUBBLE directly from the new flat-₹ block:
// Final Rate = INCOMING + Payment Term (₹) − Discount (₹). No margin %, no credit %,
// no qty discount % — pure addition/subtraction, matching the sheet exactly.
// Returns null if the second block / code column isn't found, so the caller can
// fall back to the old generic matrix builder.
// Computes the AIR_BUBBLE chart LIVE from the real Master sheet data —
// Price/INCOMING + Price/MARGIN% to get the final selling price per code, then
// Payment Term% and Discount% applied against that final price to get ₹ amounts.
// Output shape matches the sheet layout (Category/HEAD + code columns), with
// margin never exposed — only the already-marked-up INCOMING row, plus
// Payment Term / Discount rows in ₹, feed the UI and PDF.
// Computes the AIR_BUBBLE full-catalog chart as CODE rows × QTY BRACKET columns
// (client-facing rate card layout), using live Master data: INCOMING + MARGIN%
// gives the real selling price per code; each bracket's Discount% is subtracted
// from that to get the final proforma rate for that code at that quantity tier.
// No margin, no payment-term split exposed — just Code / GSM / KG + final rates.
function _airBubbleComputedChart(sheetName) {
    const data = _readMasterRaw(sheetName);
    if (!data || !data.length) return null;
    const header = data[0];
    if (!header || header.length < 3) return null;
    const numCols = header.length;

    // Category matching is substring-based (e.g. "(Less) Discount" still matches
    // "discount"), and the ACTUAL sheet text is preserved for display, instead of
    // being replaced with a hardcoded label.
    function findRow(catSubstr, head) {
        const wantHead = _norm(head);
        for (let i = 1; i < data.length; i++) {
            const cellCat = _norm(String(data[i][0] || ''));
            if (cellCat.indexOf(catSubstr) !== -1 && _norm(String(data[i][1] || '')) === wantHead) return i;
        }
        return -1;
    }
    function catLabelFor(rowIdx, fallback) {
        return (rowIdx !== -1 && data[rowIdx][0]) ? String(data[rowIdx][0]).trim() : fallback;
    }

    const incomingRow = findRow('price', 'incoming');
    if (incomingRow === -1) return null;
    const marginRow = findRow('price', 'margin');
    const gsmRow = findRow('master', 'gsm');
    const kgRow = findRow('master', 'kg');

    const priceLabel = catLabelFor(incomingRow, 'Price');
    const paymentLabels = ['7 - 15 DAYS', '16 - 30 DAYS', '31 - 90 DAYS'];
    const discountLabels = ['1 - 19 ROLLS', '20 - 29 ROLLS', '30 - 49 ROLLS', '50 - 99 ROLLS', '100+ ROLLS'];
    const paymentRows = paymentLabels.map(function (lbl) { const idx = findRow('payment term', lbl); return { idx: idx, label: lbl, catLabel: catLabelFor(idx, 'Payment Term') }; });
    const discountRows = discountLabels.map(function (lbl) { const idx = findRow('discount', lbl); return { idx: idx, label: lbl, catLabel: catLabelFor(idx, 'Discount') }; });

    const outRows = [];
    if (gsmRow !== -1) outRows.push(data[gsmRow].slice(0, numCols));
    if (kgRow !== -1) outRows.push(data[kgRow].slice(0, numCols));

    const finalIncomingByCol = {};
    const incomingOut = [priceLabel, 'INCOMING'];
    for (let c = 2; c < numCols; c++) {
        const inc = Number(data[incomingRow][c]) || 0;
        const marginPct = marginRow !== -1 ? _parsePctValue(data[marginRow][c]) : 0;
        const finalInc = inc * (1 + marginPct);
        finalIncomingByCol[c] = finalInc;
        incomingOut.push(Math.round(finalInc));
    }
    outRows.push(incomingOut);

    paymentRows.forEach(function (pr) {
        const rowOut = [pr.catLabel, pr.label];
        for (let c = 2; c < numCols; c++) {
            const pct = pr.idx !== -1 ? _parsePctValue(data[pr.idx][c]) : 0;
            rowOut.push(_round2((finalIncomingByCol[c] || 0) * pct));
        }
        outRows.push(rowOut);
    });

    discountRows.forEach(function (dr) {
        const rowOut = [dr.catLabel, dr.label];
        for (let c = 2; c < numCols; c++) {
            const pct = dr.idx !== -1 ? _parsePctValue(data[dr.idx][c]) : 0;
            rowOut.push(_round2((finalIncomingByCol[c] || 0) * pct));
        }
        outRows.push(rowOut);
    });

    return { header: header.slice(0, numCols), rows: outRows };
}

// ─── GARBAGE BAGS HELPERS ─────────────────────────────────────────────────────

function _gbValueCol(variantNorm) {
    return (variantNorm === 'COLORED') ? 3 : 2;
}

function _findGarbageBagSellingPrice(sheetName, variantNorm, sku) {
    const SKU_CELLS = {
        'GARBAGE 10': { incomingRow: 4, marginRow: 8 },
        'GARBAGE 20': { incomingRow: 5, marginRow: 9 }
    };
    const cellMap = SKU_CELLS[sku];
    if (!cellMap) return null;
    const sheet = _getSheet(sheetName);
    if (!sheet) return null;
    const isColored = (variantNorm === 'COLORED');
    const primaryCol = isColored ? 6 : 5;
    const fallbackCol = isColored ? 5 : 6;
    function readCell(row, col) {
        const v = sheet.getRange(row, col).getValue();
        if (v === '' || v == null) return 0;
        const n = Number(v);
        return (isNaN(n) || String(v).trim().toUpperCase() === 'MANUAL') ? 0 : n;
    }
    let incoming = readCell(cellMap.incomingRow, primaryCol);
    if (!incoming) incoming = readCell(cellMap.incomingRow, fallbackCol);
    if (!incoming || incoming <= 0) return null;
    let margin = readCell(cellMap.marginRow, primaryCol);
    if (!margin) margin = readCell(cellMap.marginRow, fallbackCol);
    return incoming + (margin || 0);
}

function _findGarbageBagsValue(sheetName, label, variantNorm) {
    const data = _readRaw(sheetName);
    const target = _norm(label);
    const isColored = (variantNorm === 'COLORED');
    const valIdx = isColored ? 5 : 4;
    const fallback = isColored ? 4 : 5;
    for (let i = 0; i < data.length; i++) {
        if (_norm(String(data[i][3] || '')) === target) {
            let v = data[i][valIdx];
            if (v === '' || v == null || String(v).toUpperCase() === 'MANUAL') v = data[i][fallback];
            if (v !== '' && v != null && !isNaN(Number(v))) return Number(v);
        }
    }
    return null;
}

function _normSize(s) {
    if (!s) return '';
    let n = String(s).toLowerCase().trim();
    n = n.replace(/\binches?\b/g, '').replace(/\bcms?\b/g, '').replace(/\bmms?\b/g, '')
        .replace(/\bin\b/g, '').replace(/\bsq\b/g, '');
    n = n.replace(/\s+/g, '');
    n = n.replace(/(\d)[xX×*](\d)/g, '$1x$2');
    return n;
}

// ─── TEAR-OFF ROLLS HELPERS ───────────────────────────────────────────────────

function _tearOffSizeCol(variant) {
    const v = _normTight(variant);
    if (v === 'small') return 3;
    if (v === 'medium') return 4;
    if (v === 'large') return 5;
    if (v === 'extralarge' || v === 'xl' || v === 'xlarge') return 6;
    return -1;
}

function _readTearOffSellingRateBasic(sheetName, variant) {
    // MASTER-FIRST — sizeLabel (variant) is already the exact Master column header (SMALL/MEDIUM/LARGE/EXTRA LARGE)
    const m = _masterGetValue(sheetName, 'SELLING RATE BASIC', variant);
    if (m.ok) return Number(m.value) || 0;
    const data = _readRaw(sheetName);
    const col = _tearOffSizeCol(variant);
    if (col === -1) return 0;
    for (let i = 0; i < data.length; i++) {
        if (_norm(data[i][2]) === 'selling rate basic') return Number(data[i][col]) || 0;
    }
    return 0;
}

// ─── BOPP HELPERS ──────────────────────────────────────────────────────────────
// 10 CARTONS is now the ONLY source sheet for BOPP incoming rates (NEW/OLD 5
// CARTONS sheets and cylinder-age sheet-routing are retired). Each variant has
// its own block in 10 CARTONS: writing Length/Width into that block's label
// column (row 3 / row 6) and reading back row 3 (Box Rate), row 6 (Rolls),
// row 8 (Tubes) and row 10 (Piece Rate) at the chosen micron's column.
const _BOPP_10CARTONS_BLOCKS = {
    'PLAIN - CLEAR/BROWN': { labelCol: 3 },             // C
    'PRINTED WITH CLEAR/BROWN BASE': { labelCol: 15 },  // O
    'PRINTED WITH COLORED BASE': { labelCol: 27 },      // AA
    'PRINTED WITH TINT': { labelCol: 39 },              // AM
    'ONLY COLOURED BASE': { labelCol: 51 }              // AY
};
const _BOPP_LENGTH_ROW = 3; // write Length here; same row = Box Rate per micron col
const _BOPP_WIDTH_ROW = 6;  // write Width here; same row = Rolls per micron col
const _BOPP_TUBES_ROW = 8;
const _BOPP_PIECE_ROW = 10;
const _BOPP_MICRON_ORDER = [40, 41, 42, 43, 45, 46, 48, 50];

function _boppMicronCol(micron) {
    const m = Number(micron);
    for (let i = 0; i < _BOPP_MICRON_ORDER.length; i++) {
        if (_BOPP_MICRON_ORDER[i] === m) return i;
    }
    return -1;
}

function _boppWidthCol(widthSel) {
    if (!widthSel) return -1;
    const tight = _normTight(widthSel);
    if (tight.indexOf('1"') === 0 && tight.indexOf('1.5') === -1) return 1;
    if (tight.indexOf('1.5"') === 0) return 1.5;
    if (tight.indexOf('2"') === 0 && tight.indexOf('2.5') === -1) return 2;
    if (tight.indexOf('2.5"') === 0) return 2.5;
    if (tight.indexOf('3"') === 0) return 3;
    if (tight.indexOf('4"') === 0) return 4;
    return -1;
}

function _boppNormalizeVariant(variant) {
    const tight = _normTight(variant);
    if (tight.indexOf('plain') === 0) return 'PLAIN - CLEAR/BROWN';
    if (tight.indexOf('printedwithclear') === 0 || tight.indexOf('printedclear') === 0) return 'PRINTED WITH CLEAR/BROWN BASE';
    if (tight.indexOf('printedwithcolor') === 0 || tight.indexOf('printedcolor') === 0) return 'PRINTED WITH COLORED BASE';
    if (tight.indexOf('printedwithtint') === 0 || tight.indexOf('printedtint') === 0) return 'PRINTED WITH TINT';
    if (tight.indexOf('onlycolour') === 0 || tight.indexOf('onlycolor') === 0) return 'ONLY COLOURED BASE';
    return null;
}

function _boppBlockFor(variantNormalized) {
    return _BOPP_10CARTONS_BLOCKS[variantNormalized] || null;
}

// Resolves ONE micron column's Box Rate / Rolls / Tubes / Piece Rate for a variant,
// by writing Length/Width into that variant's block in '10 CARTONS', flushing, and
// reading back the 4 rows at the selected micron's column, then restoring the
// original cell values. Locked since this temporarily overwrites live cells.
function _boppResolveIncomingNew(variantNormalized, length, widthInches, micron, customerRatePct) {
    const block = _boppBlockFor(variantNormalized);
    if (!block) return { error: 'Variant "' + variantNormalized + '" not available in 10 CARTONS sheet.' };
    const micronIdx = _boppMicronCol(micron);
    if (micronIdx === -1) return { error: 'Invalid micron: ' + micron };
    const micronColIdx = block.labelCol + 1 + micronIdx;
    const custMult = 1 + (Number(customerRatePct) || 0) / 100;
    const lock = LockService.getScriptLock();
    let lockAcquired = false;
    try {
        lockAcquired = lock.tryLock(20000);
        if (!lockAcquired) return { error: 'Another user is calculating a BOPP rate right now. Please retry in 5 seconds.' };
        const ss = _masterSS();
        if (!ss) return { error: 'Master spreadsheet not accessible.' };
        const sheet = ss.getSheetByName('10 CARTONS');
        if (!sheet) return { error: 'Sheet not found: 10 CARTONS (Master workbook)' };
        const lengthRange = sheet.getRange(_BOPP_LENGTH_ROW, block.labelCol);
        const widthRange = sheet.getRange(_BOPP_WIDTH_ROW, block.labelCol);
        const origLength = lengthRange.getValue();
        const origWidth = widthRange.getValue();
        let result;
        try {
            lengthRange.setValue(length);
            widthRange.setValue(widthInches);
            SpreadsheetApp.flush();
            const boxRate = sheet.getRange(_BOPP_LENGTH_ROW, micronColIdx).getValue();
            const rolls = sheet.getRange(_BOPP_WIDTH_ROW, micronColIdx).getValue();
            const tubes = sheet.getRange(_BOPP_TUBES_ROW, micronColIdx).getValue();
            const pieceRate = sheet.getRange(_BOPP_PIECE_ROW, micronColIdx).getValue();
            if (boxRate === '' || boxRate === null || isNaN(Number(boxRate)) || Number(boxRate) <= 0) {
                result = { error: 'Length ' + length + 'm not found in 10 CARTONS (or no rate for micron ' + micron + ').' };
            } else {
                result = {
                    incomingBoxRate: Number(boxRate) * custMult,
                    incomingBoxRateBase: Number(boxRate),
                    rollsPerBox: Number(rolls) || 0,
                    tubes: Number(tubes) || 0,
                    pieceRateSheet: Number(pieceRate) * custMult,
                    customerRatePct: Number(customerRatePct) || 0
                };
            }
        } finally {
            try { lengthRange.setValue(origLength); } catch (e) { }
            try { widthRange.setValue(origWidth); } catch (e) { }
            SpreadsheetApp.flush();
        }
        return result;
    } catch (e) {
        return { error: 'BOPP calc error: ' + (e.message || String(e)) };
    } finally {
        if (lockAcquired) { try { lock.releaseLock(); } catch (e) { } }
    }
}

// Same write/flush as above but reads ALL 8 micron columns in one pass — used for
// the qty=0 full rate chart, which needs only Length + Width (no micron picked).
function _boppResolveAllMicrons(variantNormalized, length, widthInches, customerRatePct) {
    const block = _boppBlockFor(variantNormalized);
    if (!block) return { error: 'Variant "' + variantNormalized + '" not available in 10 CARTONS sheet.' };
    const custMult = 1 + (Number(customerRatePct) || 0) / 100;
    const lock = LockService.getScriptLock();
    let lockAcquired = false;
    try {
        lockAcquired = lock.tryLock(20000);
        if (!lockAcquired) return { error: 'Another user is calculating a BOPP rate right now. Please retry in 5 seconds.' };
        const ss = _masterSS();
        if (!ss) return { error: 'Master spreadsheet not accessible.' };
        const sheet = ss.getSheetByName('10 CARTONS');
        if (!sheet) return { error: 'Sheet not found: 10 CARTONS (Master workbook)' };
        const lengthRange = sheet.getRange(_BOPP_LENGTH_ROW, block.labelCol);
        const widthRange = sheet.getRange(_BOPP_WIDTH_ROW, block.labelCol);
        const origLength = lengthRange.getValue();
        const origWidth = widthRange.getValue();
        let out;
        try {
            lengthRange.setValue(length);
            widthRange.setValue(widthInches);
            SpreadsheetApp.flush();
            const firstMicronCol = block.labelCol + 1;
            const boxRates = sheet.getRange(_BOPP_LENGTH_ROW, firstMicronCol, 1, 8).getValues()[0];
            const rolls = sheet.getRange(_BOPP_WIDTH_ROW, firstMicronCol, 1, 8).getValues()[0];
            const tubes = sheet.getRange(_BOPP_TUBES_ROW, firstMicronCol, 1, 8).getValues()[0];
            const pieceRates = sheet.getRange(_BOPP_PIECE_ROW, firstMicronCol, 1, 8).getValues()[0];
            out = _BOPP_MICRON_ORDER.map(function (m, i) {
                const br = boxRates[i];
                if (br === '' || br === null || isNaN(Number(br)) || Number(br) <= 0) return { micron: m, error: 'No rate for micron ' + m };
                return {
                    micron: m,
                    incomingBoxRate: Number(br) * custMult,
                    incomingBoxRateBase: Number(br),
                    rollsPerBox: Number(rolls[i]) || 0,
                    tubes: Number(tubes[i]) || 0,
                    pieceRateSheet: Number(pieceRates[i]) * custMult
                };
            });
        } finally {
            try { lengthRange.setValue(origLength); } catch (e) { }
            try { widthRange.setValue(origWidth); } catch (e) { }
            SpreadsheetApp.flush();
        }
        return { rows: out };
    } catch (e) {
        return { error: 'BOPP calc error: ' + (e.message || String(e)) };
    } finally {
        if (lockAcquired) { try { lock.releaseLock(); } catch (e) { } }
    }
}

// ─── BOPPCELLOTAPE_TERMS reader (Margin / Payment Term / Discount / Cylinder) ──
// Header-text matched (not fixed column indices) — variant column order in this
// sheet is independent of the 10 CARTONS block order.
function _boppTermsSheet() {
    const ss = _masterSS();
    if (!ss) return null;
    return ss.getSheetByName('BOPPCELLOTAPE_TERMS');
}

function _boppTermsColIndex(variantNormalized) {
    const sheet = _boppTermsSheet();
    if (!sheet) return -1;
    const lastCol = sheet.getLastColumn();
    const header = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    const want = _normTight(variantNormalized);
    for (let c = 2; c < header.length; c++) {
        if (_normTight(String(header[c] || '')) === want) return c + 1; // 1-indexed column
    }
    return -1;
}

// Parses CB-count bracket labels like "1-10 CB", "11-20 CB", "51 & 51+ CB".
function _boppParseCbRange(label) {
    const s = _normTight(label).replace('cb', '');
    if (!s) return null;
    if (s.indexOf('&') >= 0 || s.indexOf('+') >= 0) {
        const m = s.match(/^(\d+)/);
        if (m) return { lo: Number(m[1]), hi: Infinity };
        return null;
    }
    const m2 = s.match(/^(\d+)-(\d+)$/);
    if (m2) return { lo: Number(m2[1]), hi: Number(m2[2]) };
    return null;
}

function _boppFindCbDiscount(brackets, cbCount) {
    for (let i = 0; i < brackets.length; i++) {
        const b = brackets[i];
        if (cbCount >= b.lo && cbCount <= b.hi) return { discount: b.pct, label: b.label };
    }
    return { discount: 0, label: null };
}

// Reads Margin / Payment Term % / Discount (CB bracket) % / Cylinder Cost
// applicability for one variant column of BOPPCELLOTAPE_TERMS.
function _boppTermsReadAll(variantNormalized) {
    const sheet = _boppTermsSheet();
    if (!sheet) return { error: 'Sheet not found: BOPPCELLOTAPE_TERMS (Master workbook)' };
    const col = _boppTermsColIndex(variantNormalized);
    if (col === -1) return { error: 'Variant "' + variantNormalized + '" column not found in BOPPCELLOTAPE_TERMS.' };
    const data = sheet.getDataRange().getValues();
    const colIdx0 = col - 1;
    let margin = 0;
    const creditTerms = {};
    const discountBrackets = [];
    let discountCatLabel = 'Discount';
    let cylinderManual = false;
    for (let i = 1; i < data.length; i++) {
        const catRaw = String(data[i][0] || '').trim();
        const cat = _norm(catRaw);
        const head = String(data[i][1] || '').trim();
        const val = data[i][colIdx0];
        if (cat === 'price' && _norm(head) === 'margin') {
            margin = _parsePctValue(val);
        } else if (cat === 'payment term') {
            creditTerms[head] = _parsePctValue(val);
        } else if (cat.indexOf('discount') !== -1 && _norm(head) !== 'unit') {
            const range = _boppParseCbRange(head);
            if (range) {
                discountBrackets.push({ label: head, lo: range.lo, hi: range.hi, pct: _parsePctValue(val) });
                if (catRaw) discountCatLabel = catRaw;
            }
        } else if (cat === 'cost' && head.toUpperCase().indexOf('CYLINDER') !== -1) {
            cylinderManual = (String(val).trim().toUpperCase() === 'MANUAL');
        }
    }
    return { margin: margin, creditTerms: creditTerms, discountBrackets: discountBrackets, discountCatLabel: discountCatLabel, cylinderManual: cylinderManual };
}

// Used by getPaymentTerms() for BOPP — just the configured Payment Term labels.
function _boppReadCreditTerms(variantNormalized) {
    const terms = _boppTermsReadAll(variantNormalized);
    if (terms.error) return ['PAYMENT ON PROFORMA'];
    const list = Object.keys(terms.creditTerms);
    return list.length ? list : ['PAYMENT ON PROFORMA'];
}

// Builds ONE air-bubble-style chart for BOPP: microns across the header, with
// Master (Rolls/Box, Tubes), Price (Incoming Box Rate, Box Rate after Margin),
// Payment Term, and Discount (by CB bracket) rows stacked vertically. Payment
// Term and Discount cells show a signed ₹ amount computed independently off the
// margin-applied Box Rate for that micron (not compounded into one final rate) —
// same convention as _airBubbleComputedChart, which the UI already formats with
// +/− automatically based on the row's Category text. Needs only Length + Width.
// Formats a fraction as a percent label, trimming needless decimals: 0.02 -> "2%", 0.0625 -> "6.25%"
function _fmtPctLabel(frac) {
    const v = Number(frac) * 100;
    const rounded = Math.round(v * 100) / 100;
    const s = (Number.isInteger(rounded)) ? String(rounded) : rounded.toFixed(2).replace(/0+$/, '').replace(/\.$/, '');
    return s + '%';
}

function _buildBoppRawChart(variantNormalized, length, widthInches, customerRatePct) {
    const resolved = _boppResolveAllMicrons(variantNormalized, length, widthInches, customerRatePct);
    if (resolved.error) return null;
    const terms = _boppTermsReadAll(variantNormalized);
    if (terms.error) return null;
    const termList = Object.keys(terms.creditTerms).length ? Object.keys(terms.creditTerms) : ['PAYMENT ON PROFORMA'];
    const brackets = terms.discountBrackets.length ? terms.discountBrackets : [{ label: 'Any CB', lo: 1, hi: Infinity, pct: 0 }];

    const validRows = resolved.rows.filter(function (m) { return !m.error && m.incomingBoxRate; });
    if (!validRows.length) return null;

    const header = ['Category', 'HEAD'].concat(validRows.map(function (m) { return m.micron + ' Microns'; }));

    const rollsRow = ['Master', 'ROLLS / BOX'].concat(validRows.map(function (m) { return m.rollsPerBox; }));
    const tubesRow = ['Master', 'TUBES'].concat(validRows.map(function (m) { return m.tubes; }));

    // Incoming + Margin combined into one RATE row (no separate Incoming line)
    const sellingPriceByMicron = validRows.map(function (m) { return m.incomingBoxRate * (1 + terms.margin); });
    const rateRow = ['Price', 'RATE'].concat(sellingPriceByMicron.map(function (v) { return Math.round(v); }));
    const paymentRows = termList.map(function (t) {
        const pct = (terms.creditTerms[t] !== undefined) ? terms.creditTerms[t] : 0;
        return ['Payment Term', t].concat(sellingPriceByMicron.map(function (sp) { return _round2(sp * pct); }));
    });

    const discountCatLabel = terms.discountCatLabel || 'Discount';
    const discountRows = brackets.map(function (b) {
        return [discountCatLabel, b.label].concat(sellingPriceByMicron.map(function (sp) { return _round2(sp * b.pct); }));
    });

    const rows = [rollsRow, tubesRow, rateRow].concat(paymentRows, discountRows);
    return { header: header, rows: rows };
}

// ─────────────────────────────────────────────
// QUOTATION SYSTEM
// ─────────────────────────────────────────────

function _getOrCreateQuotationSheet() {
    const ss = _ss();
    let sh = ss.getSheetByName(QUOTATION_SHEET_NAME);
    if (!sh) {
        sh = ss.insertSheet(QUOTATION_SHEET_NAME);
        sh.appendRow([
            "QT_NO", "DATE", "VALIDITY_DAYS", "PARTY", "PARTY_EMAIL",
            "SKU", "PRODUCT", "QTY", "UOM", "RATE_EX_GST", "GST_PCT",
            "GST_AMT", "TOTAL_INC_GST", "PAYMENT_TERM", "DELIVERY_TERM",
            "NOTES", "SENT_BY", "EMAIL_SENT", "PDF_URL", "STATUS", "BREAKDOWN_JSON", "LINE_NO"
        ]);
        sh.setFrozenRows(1);
        sh.getRange(1, 1, 1, 22).setFontWeight("bold").setBackground("#131921").setFontColor("#ffffff");
    }
    return sh;
}

function _getNextQuotationNumber() {
    const lock = LockService.getScriptLock();
    let held = false;
    try {
        held = lock.tryLock(15000);
        const sh = _getOrCreateQuotationSheet();
        const year = new Date().getFullYear();
        const prefix = `QT-${year}-`;
        const data = sh.getDataRange().getValues();
        let max = 0;
        for (let i = 1; i < data.length; i++) {
            const qn = String(data[i][0] || "");
            if (qn.startsWith(prefix)) {
                const num = parseInt(qn.replace(prefix, ""), 10);
                if (!isNaN(num) && num > max) max = num;
            }
        }
        return `${prefix}${String(max + 1).padStart(3, "0")}`;
    } finally {
        if (held) { try { lock.releaseLock(); } catch (e) { } }
    }
}

// Indian-style thousand-separator formatting: 20000 -> "20,000.00"
function _fmtMoney2(n) {
    n = Number(n) || 0;
    const neg = n < 0; n = Math.abs(n);
    const fixed = n.toFixed(2);
    const parts = fixed.split('.');
    const intPart = parts[0];
    const lastThree = intPart.slice(-3);
    const other = intPart.slice(0, -3);
    const formattedInt = (other ? other.replace(/\B(?=(\d{2})+(?!\d))/g, ',') + ',' : '') + lastThree;
    return (neg ? '-' : '') + formattedInt + '.' + parts[1];
}
function _fmtQty3(n) {
    return (Number(n) || 0).toFixed(3);
}

function _numberToWordsIndian(num) {
    num = Math.round(Number(num) || 0);
    if (num === 0) return 'Zero';
    const ones = ['', 'One', 'Two', 'Three', 'Four', 'Five', 'Six', 'Seven', 'Eight', 'Nine', 'Ten',
        'Eleven', 'Twelve', 'Thirteen', 'Fourteen', 'Fifteen', 'Sixteen', 'Seventeen', 'Eighteen', 'Nineteen'];
    const tens = ['', '', 'Twenty', 'Thirty', 'Forty', 'Fifty', 'Sixty', 'Seventy', 'Eighty', 'Ninety'];
    function twoDigit(n) {
        if (n < 20) return ones[n];
        return tens[Math.floor(n / 10)] + (n % 10 ? ' ' + ones[n % 10] : '');
    }
    function threeDigit(n) {
        let s = '';
        if (n >= 100) { s += ones[Math.floor(n / 100)] + ' Hundred'; n = n % 100; if (n) s += ' '; }
        if (n) s += twoDigit(n);
        return s;
    }
    const crore = Math.floor(num / 10000000); num %= 10000000;
    const lakh = Math.floor(num / 100000); num %= 100000;
    const thousand = Math.floor(num / 1000); num %= 1000;
    const hundred = num;
    const parts = [];
    if (crore) parts.push(threeDigit(crore) + ' Crore');
    if (lakh) parts.push(twoDigit(lakh) + ' Lakh');
    if (thousand) parts.push(twoDigit(thousand) + ' Thousand');
    if (hundred) parts.push(threeDigit(hundred));
    return parts.join(' ') || 'Zero';
}

function esc2(s) {
    if (s == null) return '';
    return String(s)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');
}

function generateQuotationPDF(payload) {
    try {
        const {
            qtNo, partyName, partyEmail, partyAddress, partyGST, partyMobile,
            paymentTerm, deliveryTerm, validityDays, gstPct, sentBy, termSource,
            partyStateName, partyStateCode
        } = payload;

        // Hardcoded company letterhead
        const COMPANY = {
            name: 'VIVEK INDUSTRIES',
            addressLines: ['SURVEY NO.123,BLOCK NO.7,', 'POLLAM INDUSTRIAL ESTATE,', 'JEEDIMETLA VILLAGE,R.R.District', 'HYDERABAD'],
            msme: 'UDYAM-TS-09-0027951',
            gstin: '36AAGFV9103K2ZU',
            stateName: 'Telangana', stateCode: '36',
            contact: '8099965656,+91-9966061500',
            pan: 'AAGFV9103K'
        };

        // Editable content for chart-only (rate chart) PDFs. CATEGORY_LETTER_WORDING
        // holds per-category fixed text (currently only Garbage Bags); DEFAULT_CHART_WORDING
        // is the fallback used for any other category until its own entry is added here.
        const DEFAULT_CHART_WORDING = {
            introTemplate: 'Please find below the quotation for {CATEGORY} as per size, thickness etc. We hope it is self-explanatory. Please call / WhatsApp for brief discussions on 9966061500. We promise best service and lowest rates in India.',
            terms: [
                'The above-quoted prices exclude GST @ 18% and may change as per Government regulations & policies. Please WhatsApp your GST certificate or GST details to generate the proforma invoice.',
                'All quotes are valid only on the date and time of this document. Prices may change — please request the latest proforma invoice and confirm in writing before placing an order.',
                'Delivery is included for 50 or more rolls for Hyderabad / Secunderabad / Cyberabad only. For quantities below 50 rolls, delivery is ex-Vivek Industries, Jeedimetla.',
                'For any complaints, requests, or clarifications, please contact us directly via WhatsApp or email at vivaan@vivekindustries.biz.',
                'Please transfer 25% advance of the total proforma value and share payment proof on WhatsApp; the balance is payable before dispatch.'
            ],
            contacts: [
                { label: 'Finance & Order', number: '8099965656' },
                { label: 'Customer Care', number: '8686161161' },
                { label: 'Deliveries & Transportation', number: '8978704386' },
                { label: 'Escalation', number: '9966061500' }
            ]
        };

        const CATEGORY_LETTER_WORDING = {
            'GARBAGE BAGS': {
                introTemplate: 'Please find below the quotation for {CATEGORY} as per size, thickness/microns, etc. We hope it is self-explanatory. Please call/WhatsApp for brief discussions on 9966061500. We promise best service and LOWEST RATES in INDIA.',
                terms: [
                    { html: 'The above-quoted prices exclude GST @ 18% and may change as per Government regulations and policies. Please WhatsApp the GST certificate or GST total details to make the proforma invoice.' },
                    { html: 'All the quotes are valid only on the date and time of this document. Prices change every Wednesday/1st or earlier. Please ask for the proforma invoice and confirm in writing only.' },
                    { html: 'Delivery is ex Vivek Industries, Jeedimetla.' },
                    { html: 'For all orders other than listed above, please specify length, width, microns, colour, quantity primarily, etc., to quote the lowest price in India. Always request in writing only on WhatsApp: <strong><u>9966061500</u></strong> – <a href="https://wa.link/foc99c">https://wa.link/foc99c</a>' },
                    { html: 'Please transfer 25% advance of the total value of the proforma invoice and post proof only on WhatsApp: +91 <strong><u>8099965656</u></strong> – <a href="https://wa.link/3irauc">https://wa.link/3irauc</a>. Balance before dispatch.' }
                ],
                contacts: [
                    { label: 'Finance & Order', number: '8099965656', link: 'https://wa.link/3irauc' },
                    { label: 'Deliveries & Transportation', number: '8978704386', link: 'https://wa.link/dtql2m' },
                    { label: 'Samarth Sir Escalation', number: '9100112232', link: 'https://wa.link/ko94u' },
                    { label: 'Vivek Sir Direct Final Escalation', number: '9966061500', link: 'https://wa.link/foc99c' }
                ],
                catalogueLink: 'https://wa.me/c/918099965656',
                googleLocation: 'https://bit.ly/4jKTZ7V',
                allProductsPdfLink: 'https://vivekindwithclicks.linkhost.com'
            },
            'PLASTIC CARRY BAG': {
                introTemplate: 'Please find below the quotation for {CATEGORY} as per size, colour, thickness, plain, printed, etc. I hope it is self-explanatory. Please call/WhatsApp for brief discussions 9966061500. We promise best service and LOWEST RATES IN INDIA.',
                terms: [
                    { html: 'The above-quoted prices exclude GST @ 18% and may change as per Government regulations &amp; policies. Primary Please WhatsApp GST certificate or GST total details to make proforma' },
                    { html: 'All the quotes are valid only on the date and time of this document. Prices change every Wednesday/1st or earlier; please ask for the proforma invoice and confirm in writing only.' },
                    { html: 'Delivery is included for items weighing 500 Kg or more for Hyderabad / Secunderabad / Cyberabad only. For items less than 500 Kg, delivery is ex Vivek Industries, Jeedimetla.' },
                    { html: 'The plate / dye costs for printed carry bags are always as per square cm × Rs. 1.95) per colour per side and remain your property.' },
                    { html: 'For any complaints, requests for photo/video, and explanation, first talk to Vivek sir only directly via WhatsApp - <strong><u>9966061500</u></strong> – <a href="https://wa.link/foc99c">https://wa.link/foc99c</a> or email at vivaan@vivekindustries.biz.' },
                    { html: 'Please transfer 25% advance of the total value of the proforma invoice and post proof only on WhatsApp +91 <strong><u>8099965656</u></strong> – <a href="https://wa.link/3irauc">https://wa.link/3irauc</a>.' }
                ],
                contacts: [
                    { label: 'Finance & Order', number: '8099965656', link: 'https://wa.link/3irauc' },
                    { label: 'Deliveries & Transportation', number: '8978704386', link: 'https://wa.link/dtql2m' },
                    { label: 'Samarth Sir Escalation', number: '9100112232', link: 'https://wa.link/ko94u' },
                    { label: 'Vivek Sir Direct Final Escalation', number: '9966061500', link: 'https://wa.link/foc99c' }
                ],
                catalogueLink: 'https://wa.me/c/918099965656',
                googleLocation: 'https://bit.ly/4jKTZ7V',
                allProductsPdfLink: 'https://vivekindwithclicks.linkhost.com'
            },
            'BOPP CELLO TAPE': {
                introTemplate: 'Please find below the quotation for {CATEGORY} as per size, thickness/microns, etc. We hope it is self-explanatory. Please call/WhatsApp for brief discussions 9966061500. We promise best service and LOWEST RATES in INDIA.',
                preNotes: [
                    { html: 'PRINTED TAPE Single colour printed on clear or brown is 15% extra over the prices as above.' },
                    { html: 'PRINTED TAPE Single colour on any other base colour is 15% extra over the 15% for the base colour coating I.E total 30% extra.' },
                    { html: '10 cartons is MOQ for all printed cartons as per size cheapest' },
                    { html: '5 cartons can be made at an additional cost of 30% over all pricing' },
                    { html: 'One-time cylinder cost of ₹9,700 + GST @ 18% is requESTED in advance after approval of design, WHICH shall remain your property' },
                    { html: 'Coloured tape plain orders 5 carton MOQ, Plain or brown WE can SERVE even for 1 carton.' }
                ],
                terms: [
                    { html: 'The above-quoted prices exclude GST @ 18% and may change as per Government regulations and policies. Primary Please WhatsApp GST certificate or GST total details to make a proforma' },
                    { html: 'All quotes are valid only on the date and time of this document. Prices change every Wednesday/1st or earlier. Please ask for the proforma invoice and confirm in writing only.' },
                    { html: 'Delivery is included for 20 or more cartons for Hyderabad / Secunderabad / Cyberabad only. Even For mixed size orders, delivery is included. For cartons less than 20 - delivery is ex Vivek Industries, Jeedimetla.' },
                    { html: 'For all orders other than listed above, please specify length, gum, quantity, etc., to quote lowest price in India always in Writing only on WhatsApp <strong><u>9966061500</u></strong> — <a href="https://wa.link/foc99c">https://wa.link/foc99c</a>' },
                    { html: 'DISCOUNTS: for 1–10 cartons - 0%, For 11–20 cb 5%, for 21–30 cb - 7%, 31–50 cb - 10%, 51 cartons plus 20% - Discount is on basic prices only always.' },
                    { html: 'For any complaints, requests for photo/video, and explanations, first to Vivek sir only directly via WhatsApp: <strong><u>9966061500</u></strong> - <a href="https://wa.link/foc99c">https://wa.link/foc99c</a> or email vivaan@vivekindustries.biz.' },
                    { html: 'Please transfer 25% advance of the total value of the proforma invoice and post proof on WhatsApp +91 <strong><u>8099965656</u></strong> - <a href="https://wa.link/3irauc">https://wa.link/3irauc</a> Balance before dispatch.' }
                ],
                contacts: [
                    { label: 'Finance & Order', number: '8099965656', link: 'https://wa.link/3irauc' },
                    { label: 'Deliveries & Transportation', number: '8978704386', link: 'https://wa.link/dtql2m' },
                    { label: 'Samarth Sir Escalation', number: '9100112232', link: 'https://wa.link/ko94u' },
                    { label: 'Vivek Sir Direct Final Escalation', number: '9966061500', link: 'https://wa.link/foc99c' }
                ],
                catalogueLink: 'https://wa.me/c/918099965656',
                googleLocation: 'https://bit.ly/4jKTZ7V',
                allProductsPdfLink: 'https://vivekindwithclicks.linkhost.com'
            },
            'BIOCOMPOSTABLE CARRY BAG': {
                introTemplate: 'Please find below the quotation for {CATEGORY} as per size, thickness/microns etc. We hope it is self-explanatory. Please call—WhatsApp for brief discussions 9966061500. We promise best service and LOWEST RATES in INDIA.',
                terms: [
                    { html: 'The above-quoted prices exclude GST @ 18% may change as per Government regulations &amp; policies. Primary Please WhatsApp GST certificate or GST total details to make proforma.' },
                    { html: 'All the quotes are valid only on the date and time of this document. Prices change every Wednesday/1st or earlier, please ask for the proforma invoice and confirm in writing only.' },
                    { html: 'Delivery is included for 500 kg or more within Hyd / Secunderabad / Cyberabad only. Even for mixed size orders. For orders less than 500 kg - delivery is ex Vivek Industries, Jeedimetla.' },
                    { html: 'EXTRA PRINT COLOR ADDS UP ₹ 15 PER COLOUR + BASE COLOUR (RS. 12) EXTRA + DYE COST ADDITIONAL FOR EVERY EXTRA COLOUR, BASE COLOUR ADDS UP ₹ 12.00 ADDITIONAL THAN PRICES QUOTED ABOVE, all proofs like coral draw open file, please help to give LOWEST PRICE IN INDIA - all design files only on WhatsApp <strong><u>9966061500</u></strong> - <a href="https://wa.link/foc99c">https://wa.link/foc99c</a> or Email: vivean@vivekindustries.biz' },
                    { html: 'Please transfer 25% advance of the total value of the proforma invoice and post proof only on WhatsApp - +91 <strong><u>8099965656</u></strong> - <a href="https://wa.link/3irauc">https://wa.link/3irauc</a> and balance before delivery.' }
                ],
                contacts: [
                    { label: 'Finance & Order', number: '8099965656', link: 'https://wa.link/3irauc' },
                    { label: 'Deliveries & Transportation', number: '8978704386', link: 'https://wa.link/dtql2m' },
                    { label: 'Samarth Sir Escalation', number: '9100112232', link: 'https://wa.link/ko94u' },
                    { label: 'Vivek Sir Direct Final Escalation', number: '9966061500', link: 'https://wa.link/foc99c' }
                ],
                catalogueLink: 'https://wa.me/c/918099965656',
                googleLocation: 'https://bit.ly/4jKTZ7V',
                allProductsPdfLink: 'https://vivekindwithclicks.linkhost.com'
            }
        };

        const CHART_PDF = {
            bannerLine1: 'VIVEK INDUSTRIES, POLLAM INDUSTRIAL ESTATE, JEEDIMETLA VILLAGE,',
            bannerLine2: 'QUTHBULLAPUR, HYDERABAD – 500055, TELANGANA, INDIA',
            bankLines: [
                'Vivek Industries',
                'State Bank of India',
                'OD-ABL A/c No: 34961563810',
                'Jeedimetla Branch',
                'NEFT/RTGS: SBIN0020400'
            ]
        };

        const SIGNATURE_DRIVE_FILE_ID = '1as6s5HWJeM-oxFs1ym6U9I67CaD85AEM';
        function _signatureImgTag() {
            return '<img src="https://drive.google.com/thumbnail?id=' + SIGNATURE_DRIVE_FILE_ID + '&sz=w300" style="height:70px;object-fit:contain;" />';
        }
        function _upiQrImgTag() {
            const qrUrl = 'https://api.qrserver.com/v1/create-qr-code/?size=200x200&data=' + encodeURIComponent('upi://pay?pa=vivekindustries1804@sbi&pn=Vivek Industries');
            return '<img src="' + qrUrl + '" style="width:120px;height:120px;" />';
        }

        // Rate Build-Up is internal-only and must never appear in an exported/emailed PDF,
        // regardless of who generates it — it's a web-app-only feature.

        const items = payload.items || [];
        if (!items.length) return { ok: false, error: 'No line items supplied.' };

        // Fetch all available photos (PHOTO_1/2/3) for each line item, to embed in the PDF.
        function _photosForSku(sku) {
            try {
                const sh = _getSheet(SHEETS.INVENTORY);
                if (!sh) return [];
                const data = sh.getDataRange().getValues();
                const headers = data[0].map(function (h) { return String(h).trim(); });
                const skuCol = headers.indexOf('SKU');
                const photoCols = [];
                headers.forEach(function (h, i) { if (/^PHOTO_\d+$/i.test(h)) photoCols.push(i); });
                if (skuCol === -1 || !photoCols.length) return [];
                const wanted = String(sku || '').trim();
                for (let i = 1; i < data.length; i++) {
                    if (String(data[i][skuCol] || '').trim() === wanted) {
                        return photoCols.map(function (c) { return _drivePhoto(data[i][c]); }).filter(Boolean);
                    }
                }
                return [];
            } catch (e) { return []; }
        }

        const gp = Number(gstPct || 18);
        const dateStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd-MM-yyyy");
        const validTill = Utilities.formatDate(
            new Date(Date.now() + validityDays * 86400000),
            Session.getScriptTimeZone(), "dd-MM-yyyy"
        );

        // ── Compute per-line and grand totals ──
        let grandExG = 0;
        let grandOneTime = 0;
        const lines = items.map(function (it, idx) {
            const isMatrix = !!it.isMatrix;
            const qty = isMatrix ? 0 : Number(it.qty || 0);
            const rate = isMatrix ? 0 : Number(it.rateExGST || 0);
            const lineExG = isMatrix ? 0 : rate * qty;
            if (!isMatrix) grandExG += lineExG;
            const ot = (!isMatrix && it.oneTime && Number(it.oneTime.value) > 0) ? Number(it.oneTime.value) : 0;
            grandOneTime += ot;
            // Sub-description lines pulled from Packing / Identity 1 / Identity 2, italicized under the item name
            const subDescLines = [it.packing, it.identity1, it.identity2].filter(function (v) { return v && String(v).trim(); });
            return {
                n: idx + 1, sku: it.sku || '—', name: it.productName || '—',
                qty: qty, uom: it.uom || 'KG', rate: rate, exg: lineExG,
                term: it.paymentTerm || paymentTerm || '—',
                breakdown: it.breakdown || [],
                oneTime: ot, oneTimeLabel: (it.oneTime && it.oneTime.label) || '',
                tallyAlias: it.tallyAlias || '', packing: it.packing || '',
                identity1: it.identity1 || '', identity2: it.identity2 || '',
                subDescLines: subDescLines,
                hsnSac: it.hsnSac || '',
                isMatrix: isMatrix, matrix: it.matrix || null, rawChart: it.rawChart || null,
                category: it.category || '', matrixNote: it.matrixNote || '', matrixGroup: it.matrixGroup || null,
                matrixTitle: it.matrixTitle || '',
                photos: _photosForSku(it.sku)
            };
        });

        const subTotal = grandExG + grandOneTime;
        // Always split evenly as CGST + SGST (intra-state assumed) per current requirement
        const grandGstTotal = parseFloat((subTotal * gp / 100).toFixed(2));
        const cgstAmt = parseFloat((grandGstTotal / 2).toFixed(2));
        const sgstAmt = parseFloat((grandGstTotal - cgstAmt).toFixed(2));
        const grandTotal = parseFloat((subTotal + grandGstTotal).toFixed(2));
        const amountInWords = 'Indian Rupees ' + _numberToWordsIndian(grandTotal) + ' Only';

        const isChartOnly = !lines.some(function (L) { return !L.isMatrix; });
        // categoryMain alone is just "CARRY BAG" for both Plastic and Biocompostable —
        // resolve the real sub-category via the product's own pricing sheet so each
        // gets its own title/wording instead of sharing the generic "CARRY BAG" entry.
        function _letterCategoryForLine(L) {
            const raw = String(L.category || '').trim();
            if (_norm(raw) !== 'carry bag') return raw;
            try {
                const prod = getProducts().find(function (p) { return p.sku === L.sku; });
                const map = prod ? _resolveCategoryMap(prod) : null;
                if (map && map.sheet) return map.sheet.replace(/_/g, ' ');
            } catch (e) { /* fall through */ }
            return raw;
        }
        const firstMatrixLine = lines.find(function (L) { return L.isMatrix && L.category; });
        const chartCategory = firstMatrixLine ? _letterCategoryForLine(firstMatrixLine) : 'PRODUCTS';
        const chartCategoryU = String(chartCategory).toUpperCase().trim();
        const chartWording = CATEGORY_LETTER_WORDING[chartCategoryU] || DEFAULT_CHART_WORDING;
        const chartIntroText = chartWording.introTemplate.replace('{CATEGORY}', chartCategoryU);

        Logger.log('generateQuotationPDF: ' + qtNo + ' | party: ' + partyName +
            ' | lines: ' + lines.length + ' | total: ' + grandTotal);

        // ── Item rows — exact Tally replica: SI No / Description (+ italic sub-lines) / HSN-SAC / Due on / Qty / Rate / per / Amount
        // No currency symbol on per-line Rate/Amount — only the final Total row shows ₹.
        const dueOnStr = validTill;
        const prodRows = lines.filter(function (L) { return !L.isMatrix; }).map(function (L) {
            const subLines = L.subDescLines.map(function (s) { return `<div style="font-style:italic;font-size:9.5px;color:#333;margin-top:2px;">${esc2(s)}</div>`; }).join('');
            return `<tr>
        <td>${L.n}</td>
        <td class="item-desc-cell"><strong>${esc2(L.name)}</strong>${subLines}</td>
        <td class="num">${esc2(L.hsnSac || '')}</td>
        <td class="num" style="font-style:italic;">${esc2(dueOnStr)}</td>
        <td class="num" style="font-weight:700;">${_fmtQty3(L.qty)} ${esc2(L.uom)}</td>
        <td class="num">${_fmtMoney2(L.rate)}</td>
        <td class="num">${esc2(L.uom)}</td>
        <td class="num" style="font-weight:700;">${_fmtMoney2(L.exg)}</td>
      </tr>`;
        }).join("");

        // ── Full rate chart blocks (0-quantity matrix lines) ──
        const matrixBlocks = lines.filter(function (L) {
            return L.isMatrix && ((L.matrixGroup && L.matrixGroup.length) || (L.rawChart && L.rawChart.rows && L.rawChart.rows.length) || (L.matrix && L.matrix.rows && L.matrix.rows.length));
        }).map(function (L) {
            if (L.matrixGroup && L.matrixGroup.length) {
                const chartTitle = L.matrixTitle ? esc2(L.matrixTitle) : (L.category ? esc2(String(L.category).toUpperCase()) : esc2(L.name));
                const subTables = L.matrixGroup.map(function (entry) {
                    const m = entry.matrix;
                    const headHtml = m.terms.map(function (t) { return '<th>' + esc2(t) + '</th>'; }).join('');
                    const rowsHtml = m.rows.map(function (row) {
                        const cells = row.cells.map(function (c) {
                            if (c.rate == null) return '<td>—</td>';
                            let main = '&#8377;' + Math.round(c.rate);
                            if (c.boxRate != null) main += '<div style="font-size:7px;color:#565959;">Box: &#8377;' + Math.round(c.boxRate) + '</div>';
                            return '<td>' + main + '</td>';
                        }).join('');
                        return '<tr><td>' + esc2(row.label) + '</td>' + cells + '</tr>';
                    }).join('');
                    const contextHtml = (entry.context && entry.context.length)
                        ? '<div style="font-size:9px;color:#444;margin-bottom:4px;line-height:1.5;">' + entry.context.map(function (c) { return esc2(c); }).join('<br/>') + '</div>'
                        : '';
                    return `<div style="margin-top:8px;">
          <div style="font-size:10px;font-weight:800;color:#131921;margin-bottom:3px;">${esc2(entry.coreLabel)}</div>
          ${contextHtml}
          <table class="matrix-pdf-table"><thead><tr><th>Qty Bracket</th>${headHtml}</tr></thead><tbody>${rowsHtml}</tbody></table>
        </div>`;
                }).join('');
                return `<div class="bd-block">
        <div class="bd-head">${L.n}. ${chartTitle} — Full Rate Chart</div>
        ${subTables}
        <div class="rc-gst-note">All Prices are exclusive of 18% GST</div>
      </div>`;
            }
            if (L.rawChart && L.rawChart.rows && L.rawChart.rows.length) {
                const rc = L.rawChart;
                const head = rc.header.map(function (h) { return '<th style="border-bottom:3px solid #2c4452;color:#000;">' + esc2(h) + '</th>'; }).join('');
                const catColors = { MASTER: '#F3F3F3', PRICE: '#D7EAD9', 'PAYMENT TERM': '#FFF3E0', DISCOUNT: '#FFFDE7' };
                const rowsHtml = rc.rows.map(function (row) {
                    const category = row[0], headLabel = row[1];
                    const catU = String(category || '').trim().toUpperCase();
                    const isMasterRow = catU.indexOf('MASTER') !== -1;
                    const isPriceRow = catU.indexOf('PRICE') !== -1;
                    const isPaymentRow = catU.indexOf('PAYMENT TERM') !== -1;
                    const isDiscountRow = catU.indexOf('DISCOUNT') !== -1;
                    const bg = isMasterRow ? catColors.MASTER : isPriceRow ? catColors.PRICE : isPaymentRow ? catColors['PAYMENT TERM'] : isDiscountRow ? catColors.DISCOUNT : '#ffffff';
                    const sectionBorder = '';
                    const displayHead = (isPriceRow && String(headLabel || '').trim().toUpperCase() === 'INCOMING') ? 'RATE' : headLabel;
                    const fontWeight = isPriceRow ? 'font-weight:900;' : '';
                    const cellStyle = 'background-color:' + bg + ';' + sectionBorder + fontWeight + 'text-align:center;';
                    const labelCellStyle = cellStyle + 'font-weight:800;font-size:11px;border-right:2px solid #8ba3b0;';
                    const cells = row.map(function (v, i) {
                        if (i === 0) return '<td style="' + labelCellStyle + '">' + esc2(v == null ? '' : v) + '</td>';
                        if (i === 1) return '<td style="' + labelCellStyle + '">' + esc2(displayHead == null ? '' : displayHead) + '</td>';
                        const n = Number(v);
                        if (isNaN(n)) return '<td style="' + cellStyle + 'font-weight:400;">' + esc2(v == null ? '' : v) + '</td>';
                        const rounded = Math.round(n).toLocaleString('en-IN');
                        let text = rounded;
                        if (isPaymentRow) text = '+ &#8377;' + rounded;
                        else if (isDiscountRow) text = '&#8722; &#8377;' + rounded;
                        else if (isPriceRow) text = '&#8377;' + rounded;
                        return '<td style="' + cellStyle + 'font-weight:400;">' + text + '</td>';
                    }).join('');
                    return '<tr>' + cells + '</tr>';
                }).join('');
                const chartTitle = L.matrixTitle ? esc2(L.matrixTitle) : (L.category ? esc2(String(L.category).toUpperCase()) : esc2(L.name));
                return `<div class="bd-block">
                  <div class="bd-head">${L.n}. ${chartTitle} — Full Rate Chart</div>
                  <table class="matrix-pdf-table"><thead><tr>${head}</tr></thead><tbody>${rowsHtml}</tbody></table>
                  <div class="rc-gst-note">All Prices are exclusive of 18% GST</div>
                  ${L.matrixNote ? L.matrixNote.split('||').map(function (t) { return '<div class="rc-color-note">' + esc2(t) + '</div>'; }).join('') : ''}
                </div>`;
            }
            const m = L.matrix;
            const headHtml = m.terms.map(function (t) { return '<th class="num">' + esc2(t) + '</th>'; }).join('');
            const rowsHtml = m.rows.map(function (row) {
                const cells = row.cells.map(function (c) {
                    if (c.rate == null) return '<td class="num">—</td>';
                    let main = '&#8377; ' + Math.round(c.rate);
                    if (c.boxRate != null) main += '<div style="font-size:8px;color:#565959;">Box: &#8377; ' + Math.round(c.boxRate) + '</div>';
                    return '<td class="num">' + main + '</td>';
                }).join('');
                return '<tr><td>' + esc2(row.label) + '</td>' + cells + '</tr>';
            }).join('');
            const genericTitle = L.matrixTitle ? esc2(L.matrixTitle) : esc2(L.name);
            return `<div class="bd-block">
                      <div class="bd-head">${L.n}. ${genericTitle} — Full Rate Chart</div>
                      <table class="matrix-pdf-table"><thead><tr><th>Qty Bracket</th>${headHtml}</tr></thead><tbody>${rowsHtml}</tbody></table>
                      <div class="rc-gst-note">All Prices are exclusive of 18% GST</div>
                        ${L.matrixNote ? L.matrixNote.split('||').map(function (t) { return '<div class="rc-color-note">' + esc2(t) + '</div>'; }).join('') : ''}
                      </div>`;
        }).join("");

        // ── Product Photos section (shown at the very end of the document, after the
        // signature/declaration block). One clearly-labeled block per product, photos
        // shown 3 per row, sized so 3 products (9 photos) fit comfortably on one page —
        // a page break is forced after every 3rd product so each printed page holds a
        // clean set of 3 products rather than splitting one across pages. ──
        // Priced (non-matrix) lines use the photos already attached per line item;
        // matrix/chart lines (qty=0) pull their photos from the Master sheet's own
        // "Photos" row instead, resolved once per product here.
        lines.filter(function (L) { return L.isMatrix; }).forEach(function (L) {
            try {
                const photoProduct = getProducts().find(function (p) { return p.sku === L.sku; });
                const photoMap = photoProduct ? _resolveCategoryMap(photoProduct) : null;
                const photoSheet = photoProduct ? _photoSheetForProduct(photoProduct, photoMap) : null;
                L.photos = photoSheet ? _masterGetPhotoLinks(photoSheet) : [];
            } catch (e) { L.photos = []; }
        });
        const linesWithPhotos = lines.filter(function (L) { return L.photos && L.photos.length; });
        const productPhotosHtml = linesWithPhotos.length ? `
    <div class="section" style="margin-top:24px;">
      <div class="bd-head" style="font-size:12px;padding:6px 10px;">Product Photos</div>
      ${linesWithPhotos.map(function (L, idx) {
                const rows = [];
                for (let i = 0; i < L.photos.length; i += 3) rows.push(L.photos.slice(i, i + 3));
                const rowsHtml = rows.map(function (trio) {
                    const cells = trio.map(function (u) {
                        return `<div style="flex:1;min-width:0;display:flex;justify-content:center;"><img src="${esc2(u)}" style="width:auto;max-width:100%;height:240px;object-fit:contain;background:#fff;border:1px solid #D5D9D9;border-radius:6px;display:block;" /></div>`;
                    }).join('');
                    return `<div style="display:flex;gap:4px;margin-top:6px;width:100%;">${cells}</div>`;
                }).join('');
                const isLast = (idx === linesWithPhotos.length - 1);
                const groupOf3Done = ((idx + 1) % 3 === 0) && !isLast;
                const topDivider = idx > 0 ? '<div style="border-top:2px solid #E8E8E8;margin-bottom:22px;"></div>' : '';
                return `<div style="margin-top:50px;page-break-inside:avoid;${groupOf3Done ? 'page-break-after:always;' : ''}">
          ${topDivider}
          <div style="font-size:14px;font-weight:800;color:#131921;margin-bottom:10px;">${L.n}. ${esc2(L.name)} <span style="font-weight:500;color:#565959;">(SKU: ${esc2(L.sku)})</span></div>
          ${rowsHtml}
        </div>`;
            }).join('')}
    </div>` : '';

        // ── One-time charges ──
        const oneTimeRows = lines.filter(function (L) { return L.oneTime > 0; }).map(function (L) {
            return `<tr>
        <td>${esc2(L.name)}</td>
        <td>${esc2(L.oneTimeLabel || 'One-time charge')}</td>
        <td style="text-align:right;">&#8377; ${L.oneTime.toFixed(2)}</td>
      </tr>`;
        }).join("");
        const totalQtyStr = lines.filter(function (L) { return !L.isMatrix; }).reduce(function (s, L) { return s + Number(L.qty || 0); }, 0).toFixed(3) + ' ' + ((lines.find(function (L) { return !L.isMatrix; }) || {}).uom || 'KG');

        // Rate Build-Up computation removed — this data must never reach a PDF (internal only)

        const html = `<!DOCTYPE html>
    <html>
    <head>
    <meta charset="UTF-8"/>
    <style>
      *{box-sizing:border-box;margin:0;padding:0;-webkit-print-color-adjust:exact !important;print-color-adjust:exact !important;color-adjust:exact !important;}
      body{font-family:Arial,Helvetica,sans-serif;font-size:10.5px;color:#000;background:#fff;padding:24px 30px;}
      .inv-title{text-align:center;font-size:15px;font-weight:700;letter-spacing:0.5px;}
      .inv-subtitle{text-align:center;font-size:10px;margin-bottom:8px;}
      table.frame{width:100%;border-collapse:collapse;border:1px solid #000;}
      table.frame td{border:1px solid #000;padding:8px 10px;vertical-align:top;font-size:10.5px;line-height:1.45;}
      .co-name{font-weight:700;font-size:12px;}
      .lbl{font-size:8.5px;color:#333;}
      .val{font-size:10px;}
      table.item-table{width:100%;border-collapse:collapse;margin-top:-1px;}
      table.item-table tr:last-child td{border-bottom:1px solid #000;}
      table.item-table th{border:1px solid #000;padding:8px 8px;font-size:9.5px;font-weight:700;text-align:left;background:#f2f2f2;}
      table.item-table td{border-left:1px solid #000;border-right:1px solid #000;border-bottom:none;padding:10px 8px;font-size:10.5px;vertical-align:top;line-height:1.5;}
      table.item-table .num{text-align:right;white-space:nowrap;}
      table.item-table .item-desc-cell{min-height:210px;}
      table.item-table .taxrow td{border-top:none;padding-top:2px;padding-bottom:2px;}
      table.item-table .taxrow td{font-style:italic;}
      table.item-table .total-row td{border-top:2px solid #000;font-weight:700;font-size:11px;}
      table.total-strip td{border:1px solid #000;border-top:none;padding:8px 10px;font-size:11px;font-weight:700;white-space:nowrap;}
      table.total-strip .num{text-align:right;}
      .words-strip{border:1px solid #000;border-top:none;padding:8px 10px;font-size:10px;}
      .words-strip .eoe{float:right;font-style:italic;font-size:9px;}
      table.declare-table{width:100%;border-collapse:collapse;}
      table.declare-table td{border:1px solid #000;border-top:none;padding:12px;font-size:9.5px;line-height:1.5;vertical-align:top;}
      table.declare-table .qr-cell{width:180px;}
      .sig-for{font-weight:700;font-size:10px;text-align:right;display:block;margin-top:14px;}
      .sig-auth{font-size:10px;text-align:right;display:block;margin-top:34px;}
      .footer-note{text-align:center;font-size:8.5px;color:#555;margin-top:6px;}
      .idlbl{display:inline-block;width:80px;}
      table.matrix-pdf-table{width:100%;border-collapse:collapse;font-size:9px;margin-top:4px;border:3px solid #2c4452;}
      table.matrix-pdf-table th{background-color:#d6e7f0;color:#000;padding:5px 7px;text-align:center;border:1.5px solid #8ba3b0;border-bottom:3px solid #2c4452;font-weight:900;font-size:10.5px;}
      table.matrix-pdf-table td{padding:5px 7px;border:1.5px solid #8ba3b0;text-align:center;}
      table.matrix-pdf-table td:first-child,table.matrix-pdf-table td:nth-child(2){font-weight:700;}
      .rc-gst-note{font-weight:800;font-size:11.5px;color:#131921;margin-top:6px;}
      .rc-color-note{font-weight:800;font-size:11.5px;color:#131921;margin-top:4px;font-style:italic;}
      .bd-head{font-size:10px;font-weight:700;color:#131921;background:#F2F2F2;padding:4px 8px;border-left:3px solid #F08804;margin-top:10px;}
      .tc-box{border:1px solid #000;padding:10px 12px;font-size:9.5px;margin-top:8px;line-height:1.6;}
      .rc-banner{background:linear-gradient(135deg,#131921 0%,#005580 50%,#00A8E1 100%);color:#fff;padding:14px 18px;border-radius:4px;text-align:center;font-size:13px;font-weight:700;letter-spacing:.3px;margin-bottom:14px;}
      .rc-intro{font-size:10.5px;line-height:1.6;margin-bottom:14px;}
      .rc-terms{margin-top:16px;font-size:9.5px;line-height:1.6;}
      .rc-terms-title{font-weight:700;text-decoration:underline;margin-bottom:6px;font-size:10px;color:#131921;}
      .rc-terms ol{margin:0;padding-left:18px;}
      .rc-terms li{margin-bottom:5px;}
      .rc-signoff{margin-top:16px;font-size:10px;font-weight:700;color:#131921;}
      .rc-computer-gen{margin-top:26px;font-size:9px;color:#565959;font-style:italic;}
      .rc-contacts{margin-top:16px;font-size:9.5px;line-height:1.7;border-top:1px solid #D5D9D9;padding-top:10px;}
      .rc-contacts-title{font-weight:700;margin-bottom:4px;color:#131921;}
      .rc-bank{margin-top:10px;font-size:9.5px;line-height:1.6;}
      .rc-bank-title{font-weight:700;margin-bottom:4px;color:#131921;}
    </style>
    </head>
    <body>

    ${!isChartOnly ? `
    <div class="inv-title">PROFORMA INVOICE</div>
    <div class="inv-subtitle">Quotation</div>

    <table class="frame">
      <tr>
        <td rowspan="4" style="width:52%;">
          <div style="display:flex;align-items:flex-start;gap:10px;">
            <img src="https://drive.google.com/thumbnail?id=1CKrCdFpmvU4CuZPzpLIi0SGlOkm9evLL&amp;sz=w1000" style="height:46px;object-fit:contain;margin-top:2px;" alt="Vivaan Logo"/>
            <div>
          <div class="co-name">${esc2(COMPANY.name)}</div>
          <div>${COMPANY.addressLines.map(function (l) { return esc2(l); }).join('<br/>')}</div>
          <div>MSME -${esc2(COMPANY.msme)}</div>
          <div>GSTIN/UIN: ${esc2(COMPANY.gstin)}</div>
          <div>State Name : ${esc2(COMPANY.stateName)}, Code : ${esc2(COMPANY.stateCode)}</div>
          <div>Contact : ${esc2(COMPANY.contact)}</div>
            </div>
          </div>
        </td>
        <td style="width:24%;"><span class="lbl">Voucher No.</span><br/><span class="val">${esc2(qtNo)}</span></td>
        <td style="width:24%;"><span class="lbl">Dated</span><br/><span class="val">${esc2(dateStr)}</span><br/><span class="lbl">Mode/Terms of Payment</span></td>
      </tr>
      <tr>
        <td><span class="lbl">Buyer's Ref.</span><br/><span class="val">${esc2(qtNo)}</span></td>
        <td><span class="lbl">Other Reference</span></td>
      </tr>
      <tr>
        <td><span class="lbl">Despatch Through</span></td>
        <td><span class="lbl">Destination</span></td>
      </tr>
      <tr>
        <td colspan="2"><span class="lbl">Terms of Delivery</span>${deliveryTerm ? '<br/><span class="val">' + esc2(deliveryTerm) + '</span>' : ''}</td>
      </tr>
      <tr>
        <td colspan="3">
          <span class="lbl">Invoice to</span><br/>
          <strong>${esc2(partyName || '—')}</strong><br/>
          ${esc2(partyAddress || '')}<br/>
          ${partyGST ? '<span class="idlbl">GSTIN/UIN</span>: ' + esc2(partyGST) + '<br/>' : ''}
          ${(partyStateName || partyStateCode) ? '<span class="idlbl">State Name</span>: ' + esc2(partyStateName || '—') + ', Code : ' + esc2(partyStateCode || '—') + '<br/>' : ''}
          ${partyMobile ? '<span class="idlbl">Contact</span>: ' + esc2(partyMobile) + '<br/>' : ''}
          ${partyEmail ? '<span class="idlbl">Email</span>: ' + esc2(partyEmail) : ''}
        </td>
      </tr>
    </table>
    ` : `
    <div class="rc-banner">${esc2(CHART_PDF.bannerLine1)}<br/>${esc2(CHART_PDF.bannerLine2)}</div>
    <div style="text-align:center;font-weight:800;font-size:17px;text-decoration:underline;color:#131921;margin:14px 0 18px;">${esc2(chartCategoryU)}</div>
    <div class="rc-intro">Dear Sir/Madam,<br/><br/>${esc2(chartIntroText)}${chartWording.introNote ? '<br/><br/>' + chartWording.introNote : ''}</div>
    `}

    ${lines.some(function (L) { return !L.isMatrix; }) ? `
    <table class="item-table">
      <thead>
        <tr>
          <th style="width:4%;">Sl<br/>No.</th>
          <th style="width:38%;">Description of Goods</th>
          <th class="num" style="width:10%;">HSN/SAC</th>
          <th class="num" style="width:10%;">Due on</th>
          <th class="num" style="width:12%;">Quantity</th>
          <th class="num" style="width:10%;">Rate</th>
          <th class="num" style="width:6%;">per</th>
          <th class="num" style="width:12%;">Amount</th>
        </tr>
      </thead>
      <tbody>
        ${prodRows}
        ${oneTimeRows ? lines.filter(function (L) { return L.oneTime > 0; }).map(function (L) {
                return `<tr class="taxrow"><td></td><td colspan="6">${esc2(L.oneTimeLabel || 'One-time charge')} — ${esc2(L.name)}</td><td class="num">${_fmtMoney2(L.oneTime)}</td></tr>`;
            }).join('') : ''}
        <tr class="taxrow"><td colspan="6" style="text-align:right;">CGST</td><td></td><td class="num">${_fmtMoney2(cgstAmt)}</td></tr>
        <tr class="taxrow"><td colspan="6" style="text-align:right;">SGST</td><td></td><td class="num">${_fmtMoney2(sgstAmt)}</td></tr>
        <tr class="total-row"><td colspan="2" style="text-align:right;">Total</td><td></td><td></td><td class="num">${totalQtyStr}</td><td></td><td></td><td class="num">&#8377; ${_fmtMoney2(grandTotal)}</td></tr>
      </tbody>
    </table>
    <div class="words-strip">
      Amount Chargeable (in words)<span class="eoe">E. &amp; O.E</span><br/>
      <strong>${esc2(amountInWords)}</strong>
    </div>
    ` : ''}

    ${matrixBlocks ? `
    <div class="section" style="margin-top:12px;">
      <div class="bd-head">Full Rate Charts</div>
      ${matrixBlocks}
    </div>` : ""}

    ${isChartOnly ? `
    ${chartWording.preNotes && chartWording.preNotes.length ? `
    <div class="rc-terms" style="margin-top:14px;">
      <ol>
        ${chartWording.preNotes.map(function (t) {
        return t.html ? ('<li>' + t.html + '</li>') : ('<li>' + esc2(t) + '</li>');
    }).join('')}
      </ol>
    </div>` : ''}
    <div class="rc-terms">
      <div class="rc-terms-title" style="text-align:center;">REQUEST TERMS</div>
      <ol>
        ${chartWording.terms.map(function (t) {
                return t.html ? ('<li>' + t.html + '</li>') : ('<li>' + esc2(t) + '</li>');
            }).join('')}
      </ol>
    </div>
    <div class="rc-signoff">For ${esc2(COMPANY.name)},</div>
    <table style="width:100%;margin-top:10px;border:none;"><tr>
      <td style="vertical-align:top;border:none;width:50%;">
        ${_signatureImgTag()}
        <div style="margin-top:4px;">(VIVEK GUPTA – C.E.O)</div>
      </td>
      <td style="vertical-align:top;border:none;width:50%;text-align:center;">
        <div style="font-weight:800;font-size:11px;">SCAN &amp; PAY</div>
        ${_upiQrImgTag()}
        <div style="font-size:10px;margin-top:2px;">UPI ID: vivekindustries1804@sbi</div>
      </td>
    </tr></table>
    <div class="rc-contacts">
      <div class="rc-contacts-title">Please save the below contacts for</div>
      ${(chartWording.contacts || []).map(function (c) {
                const num = c.link ? ('<u>' + esc2(c.number) + '</u> - <a href="' + esc2(c.link) + '">' + esc2(c.link) + '</a>') : esc2(c.number);
                return '<div>' + esc2(c.label) + ': ' + num + '</div>';
            }).join('')}
      ${chartWording.catalogueLink ? '<div><u>WhatsApp Catalogue link</u>: <a href="' + esc2(chartWording.catalogueLink) + '">' + esc2(chartWording.catalogueLink) + '</a></div>' : ''}
    </div>
    <div class="rc-bank">
      <div class="rc-bank-title">BANK DETAILS:</div>
      ${CHART_PDF.bankLines.map(function (b) { return '<div>' + esc2(b) + '</div>'; }).join('')}
    </div>
    ${chartWording.googleLocation ? '<div style="margin-top:8px;"><u>Google location to visit</u>: <a href="' + esc2(chartWording.googleLocation) + '">' + esc2(chartWording.googleLocation) + '</a></div>' : ''}
    ${chartWording.allProductsPdfLink ? '<div style="margin-top:10px;">PLEASE CLICK FOR ALL PRODUCTS PDF: <a href="' + esc2(chartWording.allProductsPdfLink) + '">' + esc2(chartWording.allProductsPdfLink) + '</a></div>' : ''}
    ` : `
    <table class="declare-table">
      <tr>
        <td>
          <strong>Company's PAN</strong> : ${esc2(COMPANY.pan)}<br/><br/>
          <strong>Declaration</strong><br/>
          We declare that this invoice shows the actual price of the goods described and that all particulars are true and correct.<br/>
          OUR MSME CERTIFICATE NO - ${esc2(COMPANY.msme)}
        </td>
        <td class="qr-cell">
          <div style="text-align:center;">
            <div style="font-weight:800;font-size:11px;">SCAN &amp; PAY</div>
            ${_upiQrImgTag()}
            <div style="font-size:9px;margin-top:2px;">UPI ID: vivekindustries1804@sbi</div>
          </div>
          <span class="sig-for">for ${esc2(COMPANY.name)}</span>
          <span class="sig-auth">Authorised Signatory</span>
        </td>
      </tr>
    </table>
    <div class="footer-note">This is a Computer Generated Document</div>
    `}

    ${productPhotosHtml}

    </body>
    </html>`;

        // ── HTML → PDF ──
        const blob = Utilities.newBlob(html, MimeType.HTML, `${qtNo}.html`);
        const pdfBlob = blob.getAs(MimeType.PDF).setName(`${qtNo}.pdf`);
        let pdfUrl = "";
        let fileId = "";
        try {
            const folder = DriveApp.getFolderById(QUOTATION_FOLDER_ID);
            const file = folder.createFile(pdfBlob);
            try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); }
            catch (shareErr) { Logger.log('Share warning: ' + shareErr.message); }
            fileId = file.getId();
            pdfUrl = "https://drive.google.com/file/d/" + fileId + "/view";
        } catch (driveErr) {
            Logger.log('Drive error: ' + driveErr.message);
            const file = DriveApp.createFile(pdfBlob);
            try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e2) { }
            fileId = file.getId();
            pdfUrl = "https://drive.google.com/file/d/" + fileId + "/view";
        }

        // ── Log one row per line item (skip if every line is a matrix/chart row) ──
        const sh = _getOrCreateQuotationSheet();
        const rows = lines.filter(function (L) { return !L.isMatrix; }).map(function (L) {
            const lineGst = parseFloat((L.exg * gp / 100).toFixed(2));
            return [
                qtNo, dateStr, validityDays, partyName, partyEmail || "",
                L.sku, L.name, L.qty, L.uom,
                L.rate.toFixed(2), gp,
                lineGst.toFixed(2), (L.exg + lineGst).toFixed(2),
                L.term, deliveryTerm || "",
                "", sentBy || "", "NO", pdfUrl, "DRAFT",
                JSON.stringify(L.breakdown || []), L.n
            ];
        });
        if (rows.length) {
            sh.getRange(sh.getLastRow() + 1, 1, rows.length, 22).setValues(rows);
        }

        Logger.log('PDF created: ' + pdfUrl);
        return { ok: true, pdfUrl: pdfUrl, qtNo: qtNo, lineCount: lines.length, grandTotal: grandTotal };

    } catch (e) {
        Logger.log('generateQuotationPDF ERROR: ' + e.message + '\n' + (e.stack || ''));
        return { ok: false, error: e.message + (e.stack ? ' | ' + e.stack.split('\n')[1] : '') };
    }
}

function sendQuotationEmail(payload) {
    try {
        const { qtNo, partyName, partyEmail, pdfUrl, sentByEmail, grandTotal } = payload;
        const items = payload.items || [];

        if (!partyEmail) return { ok: false, error: "No party email provided." };
        if (!items.length) return { ok: false, error: "No line items to send." };

        const headline = items.length === 1
            ? items[0].productName
            : items.length + " products";

        const subject = "Quotation " + qtNo + " | " + headline + " | Peerless Packaging Solutions";

        const plainLines = items.map(function (it, i) {
            if (it.isMatrix) return (i + 1) + ". " + it.productName + " — full rate chart (see attached PDF)";
            return (i + 1) + ". " + it.productName + " — " + it.qty + " " + (it.uom || 'KG') +
                " @ Rs." + Number(it.rateExGST).toFixed(2) + " per " + (it.uom || 'KG') + " (Ex-GST)";
        }).join("\n");

        const body = "Dear " + partyName + ",\n\nPlease find attached our quotation " + qtNo +
            ".\n\n" + plainLines +
            "\n\nGrand Total (Incl. GST): Rs." + Number(grandTotal || 0).toFixed(2) +
            "\n\nKindly review and revert with your confirmation.\n\nWarm Regards,\nVivek Industries - Peerless Packaging Solutions";

        const htmlRows = items.map(function (it, i) {
            if (it.isMatrix) {
                return '<tr>' +
                    '<td style="padding:6px 8px;border-bottom:1px solid #E8E8E8;">' + (i + 1) + '</td>' +
                    '<td style="padding:6px 8px;border-bottom:1px solid #E8E8E8;" colspan="4">' + esc2(it.productName) + ' — <em>full rate chart, see attached PDF</em></td>' +
                    '</tr>';
            }
            const lineTotal = Number(it.rateExGST) * Number(it.qty);
            return '<tr>' +
                '<td style="padding:6px 8px;border-bottom:1px solid #E8E8E8;">' + (i + 1) + '</td>' +
                '<td style="padding:6px 8px;border-bottom:1px solid #E8E8E8;">' + esc2(it.productName) + '</td>' +
                '<td style="padding:6px 8px;border-bottom:1px solid #E8E8E8;text-align:right;">' + esc2(it.qty) + ' ' + esc2(it.uom || 'KG') + '</td>' +
                '<td style="padding:6px 8px;border-bottom:1px solid #E8E8E8;text-align:right;">&#8377;' + Number(it.rateExGST).toFixed(2) + '</td>' +
                '<td style="padding:6px 8px;border-bottom:1px solid #E8E8E8;text-align:right;"><strong>&#8377;' + lineTotal.toFixed(2) + '</strong></td>' +
                '</tr>';
        }).join("");

        const htmlBody =
            '<div style="font-family:Arial,sans-serif;font-size:14px;color:#0F1111;max-width:640px;">' +
            '<div style="background:#131921;padding:18px 24px;border-radius:6px 6px 0 0;">' +
            '<img src="https://drive.google.com/thumbnail?id=1CKrCdFpmvU4CuZPzpLIi0SGlOkm9evLL&amp;sz=w1000" style="height:52px;object-fit:contain;margin-bottom:6px;" alt="Vivaan Logo"/>' +
            '<h2 style="color:#F08804;margin:0;font-size:20px;">VIVEK INDUSTRIES</h2>' +
            '<p style="color:#fff;margin:4px 0 0;font-size:12px;">Peerless Packaging Solutions</p>' +
            '</div>' +
            '<div style="padding:24px;border:1px solid #D5D9D9;border-top:none;border-radius:0 0 6px 6px;">' +
            '<p>Dear <strong>' + esc2(partyName) + '</strong>,</p>' +
            '<p style="margin-top:12px;">Please find attached our quotation <strong style="color:#F08804;">' + esc2(qtNo) + '</strong>.</p>' +
            '<table style="width:100%;border-collapse:collapse;margin:16px 0;font-size:13px;">' +
            '<thead><tr style="background:#131921;color:#fff;">' +
            '<th style="padding:7px 8px;text-align:left;">#</th>' +
            '<th style="padding:7px 8px;text-align:left;">Product</th>' +
            '<th style="padding:7px 8px;text-align:right;">Qty</th>' +
            '<th style="padding:7px 8px;text-align:right;">Rate</th>' +
            '<th style="padding:7px 8px;text-align:right;">Amount</th>' +
            '</tr></thead>' +
            '<tbody>' + htmlRows + '</tbody>' +
            '</table>' +
            '<div style="background:#F2F2F2;border-left:4px solid #F08804;padding:12px 16px;margin:16px 0;border-radius:0 4px 4px 0;">' +
            '<p style="margin:0;font-size:14px;">Grand Total (Incl. GST @18%): <strong>&#8377;' + Number(grandTotal || 0).toFixed(2) + '</strong></p>' +
            '</div>' +
            '<p>All rates are exclusive of GST unless stated. Kindly review and revert with your confirmation at your earliest convenience.</p>' +
            '<p style="margin-top:24px;color:#565959;font-size:12px;">Warm Regards,<br/><strong style="color:#131921;">Vivek Industries - Peerless Packaging Solutions</strong></p>' +
            '</div>' +
            '</div>';

        const emailOptions = { htmlBody: htmlBody, name: "Peerless Packaging Solutions" };
        if (sentByEmail) emailOptions.cc = sentByEmail;

        try {
            const idMatch = String(pdfUrl).match(/\/d\/([^\/]+)/);
            if (idMatch && idMatch[1]) {
                const pdfFile = DriveApp.getFileById(idMatch[1]);
                emailOptions.attachments = [pdfFile.getBlob()];
            }
        } catch (attErr) {
            Logger.log('Attachment warning: ' + attErr.message);
        }

        GmailApp.sendEmail(partyEmail, subject, body, emailOptions);
        Logger.log('Email sent to: ' + partyEmail + ' for ' + qtNo);

        // Update EVERY row belonging to this quotation
        const sh = _getOrCreateQuotationSheet();
        const data = sh.getDataRange().getValues();
        let updated = 0;
        for (let i = 1; i < data.length; i++) {
            if (data[i][0] === qtNo) {
                sh.getRange(i + 1, 18).setValue("YES");
                sh.getRange(i + 1, 20).setValue("SENT");
                updated++;
            }
        }
        Logger.log('Rows marked SENT: ' + updated);

        return { ok: true, rowsUpdated: updated };
    } catch (e) {
        Logger.log('sendQuotationEmail ERROR: ' + e.message + '\n' + (e.stack || ''));
        return { ok: false, error: e.message };
    }
}

function getNextQuotationNumber() {
    return _getNextQuotationNumber();
}

// ═══════════════════════════════════════════════════════════════════════════
//  CATEGORY RATE-CHART LETTER (multi-product catalog-style PDF)
//  Built via DocumentApp (Google Docs), NOT HTML — Apps Script's HTML→PDF
//  conversion has no real repeating page header (no @page margin-box support
//  in the underlying renderer). Google Docs DOES have a true header section
//  (doc.addHeader()) that genuinely repeats on every exported PDF page, so
//  this one letter type is generated through Docs instead of HTML.
// ═══════════════════════════════════════════════════════════════════════════

const LETTER_HEADER_LINE1 = 'VIVEK INDUSTRIES POLLAM INDUSTRIAL ESTATE, JEEDIMETLA VILLAGE,';
const LETTER_HEADER_LINE2 = '              QUTHBULLAPUR, HYDERABAD – 500055, TELANGANA, INDIA';

// Per-category Request Terms. Add more categories here later; everything else
// about the letter (header, intro, signature, contacts, bank) is shared.
const CATEGORY_LETTER_CONFIG = {
    'GARBAGE BAGS': {
        terms: [
            { bold: '1. ', text: 'The above-quoted prices exclude GST @ 18% and may change as per Government regulations and policies. Please WhatsApp the GST certificate or GST total details to make the proforma invoice.' },
            { bold: '2. ', text: 'All the quotes are valid only on the date and time of this document. Prices change every Wednesday/1st or earlier. Please ask for the proforma invoice and confirm in writing only.' },
            { bold: '3. ', text: 'Delivery is ex Vivek Industries, Jeedimetla.' },
            { bold: '4. ', text: 'For all orders other than listed above, please specify length, width, microns, colour, quantity primarily, etc., to quote the lowest price in India. Always request in writing only on WhatsApp: ', linkText: '9966061500', link: 'https://wa.link/foc99c' },
            { bold: '5. ', text: 'Please transfer 25% advance of the total value of the proforma invoice and post proof only on WhatsApp: ', linkText: '+91 8099965656', link: 'https://wa.link/3irauc', tail: ' Balance before dispatch.' }
        ]
    }
};

function _letterNormalizeCatMain(s) {
    return String(s || '').trim().toUpperCase().replace(/_/g, ' ');
}

// Appends a sequence of {text, bold, underline, link} runs into a Text object,
// applying formatting over the exact offsets each run occupies.
function _letterAppendRuns(textObj, runs) {
    runs.forEach(function (r) {
        if (!r.text) return;
        const start = textObj.getText().length;
        textObj.appendText(r.text);
        const end = textObj.getText().length - 1;
        if (end >= start) {
            if (r.bold) textObj.setBold(start, end, true);
            if (r.underline) textObj.setUnderline(start, end, true);
            if (r.link) textObj.setLinkUrl(start, end, r.link);
        }
    });
}

function _letterStyleHeaderCell(cell) {
    cell.setBackgroundColor('#DCEEFB');
    try { cell.editAsText().setBold(true); } catch (e) { }
}

// Builds the qty=0 chart for one GARBAGE BAGS / GARBAGE BAGS TEAR OFF ROLLS
// product, reusing the exact same handlers calculatePrice() uses for qty=0.
function _letterBuildGarbageChart(product) {
    const map = _resolveCategoryMap(product);
    if (!map) return null;
    let matrix = null, title = '';
    if (map.handler === 'garbageBagsTearOffRolls') {
        matrix = _buildTearOffRollsChart(product, map.sheet);
        if (matrix) title = 'GARBAGE BAGS TEAR OFF ROLLS ' + matrix.sizeLabel;
    } else if (map.handler === 'garbageBags') {
        matrix = _buildGarbageBagsChart(product, map.sheet, 0);
        if (matrix) title = 'GARBAGE BAGS ' + matrix.colName;
    }
    if (!matrix || !matrix.rows || !matrix.rows.length) return null;
    return { product: product, matrix: matrix, title: title || product.name };
}

function generateCategoryRateChartPDF(categoryMain, sessionToken) {
    try {
        const catU = _letterNormalizeCatMain(categoryMain);
        const config = CATEGORY_LETTER_CONFIG[catU];
        if (!config) return { ok: false, error: 'No letter template configured yet for category "' + categoryMain + '".' };

        const products = getProducts().filter(function (p) {
            return _letterNormalizeCatMain(p.categoryMain) === catU;
        });
        if (!products.length) return { ok: false, error: 'No products found for category "' + categoryMain + '".' };

        const productCharts = [];
        products.forEach(function (p) {
            const pc = _letterBuildGarbageChart(p);
            if (pc) productCharts.push(pc);
        });
        if (!productCharts.length) {
            return { ok: false, error: 'No priceable charts could be built for "' + categoryMain + '" (check INCOMING values in the Master sheet — items needing a manually-entered rate are skipped in bulk mode).' };
        }

        const doc = DocumentApp.create('TEMP_LETTER_' + catU.replace(/\s+/g, '_') + '_' + new Date().getTime());
        const body = doc.getBody();
        body.setMarginTop(36).setMarginBottom(36).setMarginLeft(50).setMarginRight(50);

        // ── Repeating header — shown on every page of the exported PDF ──
        const header = doc.addHeader();
        [LETTER_HEADER_LINE1, LETTER_HEADER_LINE2].forEach(function (line) {
            const hp = header.appendParagraph(line);
            hp.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
            hp.editAsText().setBold(true).setFontSize(10);
        });

        // ── Title: Category Main ──
        const title = body.appendParagraph(catU);
        title.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
        title.editAsText().setBold(true).setUnderline(true).setFontSize(14);
        body.appendParagraph('');

        body.appendParagraph('Dear Sir/Madam,');

        // ── Intro paragraph — categoryMain substituted in, rest fixed ──
        const introP = body.appendParagraph('');
        _letterAppendRuns(introP.editAsText(), [
            { text: 'Please find below the quotation for ' },
            { text: categoryMain, bold: true },
            { text: ' as per size, thickness/microns, etc. We hope it is self-explanatory. Please call/WhatsApp for brief discussions on ' },
            { text: '9966061500', bold: true, underline: true, link: 'https://wa.link/foc99c' },
            { text: '. We promise best service and ' },
            { text: 'LOWEST RATES in INDIA', bold: true },
            { text: '.' }
        ]);
        body.appendParagraph('');

        // ── One chart per product, each with its own Payment Terms ──
        productCharts.forEach(function (pc) {
            const heading = body.appendParagraph(pc.title + '  (' + pc.product.sku + ')');
            heading.editAsText().setBold(true).setFontSize(11);
            heading.setSpacingBefore(10);

            const m = pc.matrix;
            const table = body.appendTable();
            const headerRow = table.appendTableRow();
            _letterStyleHeaderCell(headerRow.appendTableCell('Qty Bracket'));
            m.terms.forEach(function (t) { _letterStyleHeaderCell(headerRow.appendTableCell(t)); });

            m.rows.forEach(function (row) {
                const tr = table.appendTableRow();
                tr.appendTableCell(row.label).setBackgroundColor('#F8F8F8');
                row.cells.forEach(function (c) {
                    const val = (c.rate == null) ? '—' : ('Rs ' + Math.round(c.rate));
                    tr.appendTableCell(val);
                });
            });
            body.appendParagraph('');
        });

        // ── Request Terms (category-specific) ──
        const reqTitle = body.appendParagraph('REQUEST TERMS');
        reqTitle.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
        reqTitle.editAsText().setBold(true).setUnderline(true).setFontSize(12);

        config.terms.forEach(function (term) {
            const p = body.appendParagraph('');
            const runs = [{ text: term.bold, bold: true }, { text: term.text }];
            if (term.linkText) runs.push({ text: term.linkText, bold: true, underline: true, link: term.link });
            if (term.tail) runs.push({ text: term.tail });
            _letterAppendRuns(p.editAsText(), runs);
        });

        body.appendParagraph('');
        body.appendParagraph('For Vivek Industries,');
        body.appendParagraph('');

        const scanTitle = body.appendParagraph('SCAN & PAY');
        scanTitle.editAsText().setBold(true);
        try {
            const qrUrl = 'https://api.qrserver.com/v1/create-qr-code/?size=220x220&data=' + encodeURIComponent('upi://pay?pa=vivekindustries1804@sbi&pn=Vivek Industries');
            const qrBlob = UrlFetchApp.fetch(qrUrl).getBlob();
            body.appendImage(qrBlob).setWidth(120).setHeight(120);
        } catch (e) { /* non-fatal */ }

        try {
            const sigFile = DriveApp.getFileById(SIGNATURE_DRIVE_FILE_ID);
            body.appendImage(sigFile.getBlob()).setWidth(140).setHeight(70);
        } catch (e) { /* non-fatal */ }
        body.appendParagraph('(VIVEK GUPTA – C.E.O)');
        body.appendParagraph('UPI ID: vivekindustries1804@sbi');
        body.appendParagraph('');

        const contactsTitle = body.appendParagraph('Please save the below contacts for');
        contactsTitle.editAsText().setBold(true);
        const contacts = [
            { label: 'Finance & Order', number: '8099965656', link: 'https://wa.link/3irauc' },
            { label: 'Deliveries & Transportation', number: '8978704386', link: 'https://wa.link/dtql2m' },
            { label: 'Samarth Sir Escalation', number: '9100112232', link: 'https://wa.link/ko94u' },
            { label: 'Vivek Sir Direct Final Escalation', number: '9966061500', link: 'https://wa.link/foc99c' }
        ];
        contacts.forEach(function (c) {
            const p = body.appendParagraph('');
            _letterAppendRuns(p.editAsText(), [
                { text: c.label + ': ' },
                { text: c.number, underline: true, link: c.link }
            ]);
        });
        const catalogueP = body.appendParagraph('');
        _letterAppendRuns(catalogueP.editAsText(), [
            { text: 'WhatsApp Catalogue link: ', underline: true },
            { text: 'https://wa.me/c/918099965656', underline: true, link: 'https://wa.me/c/918099965656' }
        ]);

        body.appendParagraph('');
        const bankTitle = body.appendParagraph('BANK DETAILS:');
        bankTitle.editAsText().setBold(true).setUnderline(true);
        body.appendParagraph('Vivek Industries, State Bank of India, OD-ABL A/c No.: 34961563810, Jeedimetla Branch.');
        body.appendParagraph('NEFT/RTGS: SBIN0020400');

        body.appendParagraph('');
        const locP = body.appendParagraph('');
        _letterAppendRuns(locP.editAsText(), [
            { text: 'Google location to visit: ', underline: true },
            { text: 'https://bit.ly/4jKTZ7V', underline: true, link: 'https://bit.ly/4jKTZ7V' }
        ]);

        body.appendParagraph('');
        const pdfLinkP = body.appendParagraph('');
        _letterAppendRuns(pdfLinkP.editAsText(), [
            { text: 'PLEASE CLICK FOR ALL PRODUCTS PDF: ' },
            { text: 'https://vivekindwithclicks.linkhost.com', link: 'https://vivekindwithclicks.linkhost.com' }
        ]);

        doc.saveAndClose();
        const docFile = DriveApp.getFileById(doc.getId());
        const pdfBlob = docFile.getAs(MimeType.PDF).setName(catU.replace(/\s+/g, '_') + '_RATE_CHART_' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'ddMMyyyy_HHmmss') + '.pdf');

        let pdfUrl = '';
        try {
            const folder = DriveApp.getFolderById(QUOTATION_FOLDER_ID);
            const file = folder.createFile(pdfBlob);
            try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { }
            pdfUrl = 'https://drive.google.com/file/d/' + file.getId() + '/view';
        } catch (e) {
            const file = DriveApp.createFile(pdfBlob);
            try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e2) { }
            pdfUrl = 'https://drive.google.com/file/d/' + file.getId() + '/view';
        }
        try { docFile.setTrashed(true); } catch (e) { }

        return { ok: true, pdfUrl: pdfUrl, productCount: productCharts.length };
    } catch (e) {
        return { ok: false, error: e.message + (e.stack ? ' | ' + e.stack.split('\n')[1] : '') };
    }
}

// ─── HELPERS ──────────────────────────────────────────────────────────────────

function _formatDate(d) {
    if (!d) return '';
    const dt = (d instanceof Date) ? d : new Date(d);
    if (isNaN(dt.getTime())) return String(d);
    const dd = String(dt.getDate()).padStart(2, '0');
    const mm = String(dt.getMonth() + 1).padStart(2, '0');
    const yy = dt.getFullYear();
    return dd + '/' + mm + '/' + yy;
}

function DIAG_checkBackend() {
    const out = {};
    try {
        const ss = _ss();
        out.spreadsheetName = ss ? ss.getName() : 'NULL — no active/bound spreadsheet';
        out.allSheets = ss ? ss.getSheets().map(s => s.getName()) : [];
        const sh = ss ? ss.getSheetByName(SHEETS.INVENTORY) : null;
        out.inventorySheetFound = !!sh;
        if (sh) {
            const data = sh.getDataRange().getValues();
            out.totalRows = data.length;
            out.headerRow = data[0];
            out.skuHeaderExactMatch = data[0].some(h => String(h) === 'SKU');
            out.firstDataRow = data[1] || null;
        }
        out.productsParsed = getProducts().length;
        out.partiesParsed = getParties().length;
    } catch (e) {
        out.ERROR = e.message + ' | ' + e.stack;
    }
    Logger.log(JSON.stringify(out, null, 2));
    return out;
}

function DIAG_clearCache() {
    CacheService.getUserCache().removeAll(['products_v2', 'parties_v3']);
    return 'Cache cleared. Re-deploy or refresh the web app.';
}

function DIAG_testQuotation() {
    try {
        // Test 1: SpreadsheetApp
        const ss = _ss();
        Logger.log('SS OK: ' + ss.getName());

        // Test 2: Quotation sheet
        const sh = _getOrCreateQuotationSheet();
        Logger.log('Sheet OK: ' + sh.getName());

        // Test 3: Drive folder
        const folder = DriveApp.getFolderById("1bGHDO2yOWrsn31hiSioRoSnsMOLWXrcH");
        Logger.log('Folder OK: ' + folder.getName());

        // Test 4: Gmail
        const me = Session.getEffectiveUser().getEmail();
        Logger.log('Gmail OK, user: ' + me);

        // Test 5: QT number
        const qtNo = _getNextQuotationNumber();
        Logger.log('QT No OK: ' + qtNo);

        return 'ALL OK';
    } catch (e) {
        Logger.log('ERROR: ' + e.message + '\n' + e.stack);
        return 'FAIL: ' + e.message;
    }
}

function DIAG_testPDFGeneration() {
    try {
        const testPayload = {
            qtNo: "QT-TEST-001",
            partyName: "Test Party",
            partyEmail: "pankajkannavedia@dtableanalytics.com",
            partyAddress: "Test Address",
            partyGST: "",
            gstPct: 18,
            paymentTerm: "PAYMENT ON PROFORMA",
            termSource: "product",
            deliveryTerm: "",
            validityDays: 7,
            sentBy: "Admin",
            sentByEmail: "pankajkannavedia@dtableanalytics.com",
            items: [
                {
                    sku: "TEST-SKU-1", productName: "Test Product One", qty: 100, uom: "KG",
                    rateExGST: 174, paymentTerm: "PAYMENT ON PROFORMA",
                    tallyAlias: "TEST ALIAS 1", packing: "TEST PACKING",
                    oneTime: { label: "Cylinder Cost (one-time)", value: 5000 },
                    breakdown: [
                        { label: "Incoming", value: 164, sign: "=" },
                        { label: "Margin", value: 10, sign: "+" },
                        { label: "Final Rate", value: 174, sign: "=", highlight: true }
                    ]
                },
                {
                    sku: "TEST-SKU-2", productName: "Test Product Two", qty: 50, uom: "NO'S",
                    rateExGST: 320, paymentTerm: "PAYMENT ON PROFORMA",
                    tallyAlias: "TEST ALIAS 2", packing: "",
                    oneTime: null,
                    breakdown: [
                        { label: "Incoming", value: 300, sign: "=" },
                        { label: "Margin", value: 20, sign: "+" },
                        { label: "Final Rate", value: 320, sign: "=", highlight: true }
                    ]
                }
            ]
        };

        const result = generateQuotationPDF(testPayload);
        Logger.log('Result: ' + JSON.stringify(result));
        return result;
    } catch (e) {
        Logger.log('DIAG ERROR: ' + e.message + '\n' + e.stack);
        return { ok: false, error: e.message };
    }
}

function DIAG_testEmail() {
    const res = sendQuotationEmail({
        qtNo: "QT-TEST-001",
        partyName: "Test",
        partyEmail: "pankajkannavedia@dtableanalytics.com",
        pdfUrl: "",
        productName: "Test Product",
        sentByEmail: "",
        rateExGST: 174,
        qty: 100,
        uom: "KG"
    });
    Logger.log(JSON.stringify(res));
    return res;
}

function logSheetNames() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    Logger.log('Spreadsheet: %s', ss.getName());
    Logger.log('Active sheet: %s', ss.getActiveSheet().getName());

    const names = ss.getSheets().map(s => s.getName());
    Logger.log('All sheets: %s', names.join(', '));
}

// FIX: isolated end-to-end diagnostic for the getProducts() client failure
function DIAG_cacheSize() {
    const j = JSON.stringify(_readProductsFresh());
    Logger.log('products JSON chars: ' + j.length + ' | cacheable: ' + (j.length < 95000));
    return j.length;
}