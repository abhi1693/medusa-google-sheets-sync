"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.SettingsError = exports.moduleFor = void 0;
exports.parseAccount = parseAccount;
exports.bindingId = bindingId;
exports.runtime = runtime;
exports.locked = locked;
exports.listWorksheetColumns = listWorksheetColumns;
exports.readSettings = readSettings;
exports.changeSettings = changeSettings;
const oauth_1 = require("./oauth");
const columns_1 = require("./columns");
const node_crypto_1 = require("node:crypto");
const utils_1 = require("@medusajs/framework/utils");
const google_1 = require("./google");
const moduleFor = (scope) => scope.resolve("googleSheetsSync");
exports.moduleFor = moduleFor;
class SettingsError extends Error {
    status;
    constructor(message, status = 400) {
        super(message);
        this.status = status;
    }
}
exports.SettingsError = SettingsError;
function encryptionKey() {
    const root = process.env.JWT_SECRET;
    if (!root || root.length < 32)
        throw new SettingsError("Configure a stable server JWT secret before saving secrets.", 503);
    return Buffer.from((0, node_crypto_1.hkdfSync)("sha256", root, "medusa-google-sheets-sync", "settings-v1", 32));
}
function seal(value) {
    const iv = (0, node_crypto_1.randomBytes)(12);
    const cipher = (0, node_crypto_1.createCipheriv)("aes-256-gcm", encryptionKey(), iv);
    const data = Buffer.concat([cipher.update(value, "utf8"), cipher.final()]);
    return [iv, cipher.getAuthTag(), data]
        .map((b) => b.toString("base64"))
        .join(".");
}
function open(value) {
    const [iv, tag, data] = value.split(".").map((s) => Buffer.from(s, "base64"));
    const cipher = (0, node_crypto_1.createDecipheriv)("aes-256-gcm", encryptionKey(), iv);
    cipher.setAuthTag(tag);
    return Buffer.concat([cipher.update(data), cipher.final()]).toString("utf8");
}
function parseAccount(value) {
    try {
        if (typeof value !== "string" || value.length > 32768)
            throw Error();
        const { type, client_email, private_key } = JSON.parse(value);
        if (type !== "service_account" ||
            typeof client_email !== "string" ||
            !/^[^@\s]+@[^@\s]+$/.test(client_email) ||
            typeof private_key !== "string" ||
            (0, node_crypto_1.createPrivateKey)(private_key).asymmetricKeyType !== "rsa")
            throw Error();
        return { client_email, private_key };
    }
    catch {
        throw new SettingsError("Choose a valid Google service-account JSON key.");
    }
}
function bindingId(config, generation) {
    const key = [
        config.spreadsheetId,
        config.sheetId,
        config.locationId,
        config.currencyCode,
    ];
    return (0, node_crypto_1.createHash)("sha256")
        .update(JSON.stringify(generation ? [...key, generation] : key))
        .digest("hex");
}
async function runtime(scope) {
    const service = (0, exports.moduleFor)(scope);
    const [record] = await service.listSheetSyncConfigurations({ id: "default" });
    const saved = (record?.data || {});
    const config = {
        serialColumn: saved.serialColumn ?? null,
        statusColumn: saved.statusColumn ?? null,
        columns: saved.columns ?? columns_1.defaultColumns,
        columnHeaders: saved.columnHeaders ?? undefined,
        spreadsheetId: saved.spreadsheetId ?? "",
        sheetId: saved.sheetId ?? 0,
        locationId: saved.locationId ?? "",
        currencyCode: saved.currencyCode ?? "inr",
        removeBlankRows: saved.removeBlankRows === true,
        colorSyncStatus: saved.colorSyncStatus === true,
        sortBySku: saved.sortBySku === true,
        twoWay: saved.twoWay ?? true,
        automatic: saved.automatic ?? true,
        webhookSecret: saved.webhook ? open(saved.webhook) : "",
    };
    const credentials = saved.credential
        ? JSON.parse(open(saved.credential))
        : undefined;
    return {
        config,
        service,
        saved,
        credentials,
        revision: record?.revision || 0,
        id: bindingId(config, saved.generation),
    };
}
function locked(scope, work) {
    return scope
        .resolve(utils_1.Modules.LOCKING)
        .execute("google-sheets-sync:configuration", work, {
        provider: (0, exports.moduleFor)(scope).config.lockProvider,
        timeout: 10,
    });
}
async function worksheetColumns(state) {
    if (!state.credentials || !state.config.spreadsheetId)
        throw new SettingsError("Connect a worksheet to choose its columns.", 422);
    const book = new google_1.Workbook({ ...state.config, headers: ["SKU", "Price", "Quantity"] }, state.credentials);
    try {
        await book.checkActive();
        return await book.listColumns();
    }
    catch (error) {
        throw new SettingsError(error instanceof google_1.WorkbookUnavailable
            ? error.message
            : "Could not load worksheet headers. Check the connection and try again.", 422);
    }
}
async function listWorksheetColumns(scope) {
    const state = await runtime(scope);
    return { revision: state.revision, ...(await worksheetColumns(state)) };
}
async function readSettings(scope) {
    const { config, revision, saved, credentials, service, id } = await runtime(scope);
    const locationService = scope.resolve(utils_1.Modules.STOCK_LOCATION);
    const [locations, [enrollment]] = await Promise.all([
        locationService.listStockLocations({}, { select: ["id", "name"], take: null, order: { name: "ASC" } }),
        service.listSheetSyncStates({ id }),
    ]);
    return {
        revision,
        serialColumn: config.serialColumn,
        statusColumn: config.statusColumn,
        columns: config.columns,
        spreadsheetId: config.spreadsheetId,
        sheetId: config.sheetId,
        locationId: config.locationId,
        currencyCode: config.currencyCode,
        removeBlankRows: config.removeBlankRows,
        colorSyncStatus: config.colorSyncStatus,
        sortBySku: config.sortBySku,
        twoWay: config.twoWay,
        automatic: config.automatic,
        serviceAccountEmail: credentials && "client_email" in credentials
            ? credentials.client_email
            : null,
        googleAccountConnected: !!credentials && "refreshToken" in credentials,
        oauthEnabled: (0, oauth_1.oauthEnabled)(),
        webhookConfigured: !!config.webhookSecret,
        verifiedAt: saved.verifiedAt || null,
        tabName: saved.tabName || null,
        locations: locations.map(({ id, name }) => ({ id, name })),
        headers: config.columnHeaders ??
            enrollment?.data?.headers ??
            null,
    };
}
function stringField(data, key) {
    if (typeof data[key] !== "string")
        throw new SettingsError("Invalid " + key + ".");
    return data[key].trim();
}
function connectionTarget(input) {
    const spreadsheetId = stringField(input, "spreadsheetId");
    const sheetId = input.sheetId;
    if (!/^[\w-]{1,180}$/.test(spreadsheetId) ||
        typeof sheetId !== "number" ||
        !Number.isSafeInteger(sheetId) ||
        sheetId < 0 ||
        sheetId > 2147483647)
        throw new SettingsError("Enter a valid spreadsheet ID and numeric tab ID.");
    let webhook;
    if (input.webhookSecret !== undefined && input.webhookSecret !== "") {
        webhook = stringField(input, "webhookSecret");
        if (webhook.length < 32 || webhook.length > 1024)
            throw new SettingsError("Use a webhook secret between 32 and 1024 characters.");
    }
    return {
        spreadsheetId,
        sheetId,
        ...(webhook ? { webhook: seal(webhook) } : {}),
    };
}
async function connectionInput(state, target, replacement) {
    const { spreadsheetId, sheetId } = target;
    const credentials = replacement || state.credentials;
    if (!credentials)
        throw new SettingsError("Upload a Google service-account JSON key or sign in with Google in Connection.");
    const book = new google_1.Workbook({ spreadsheetId, sheetId, headers: ["SKU", "Price", "Qty"] }, credentials);
    let tabName;
    try {
        tabName = await book.verifyAccess();
    }
    catch (error) {
        if (error instanceof google_1.WorkbookUnavailable)
            throw new SettingsError(error.message, 422);
        throw new SettingsError("Google could not verify this tab. Check its ID, enable the Sheets API and grant the connected Google account Editor access.", 422);
    }
    return {
        spreadsheetId,
        sheetId,
        tabName,
        verifiedAt: new Date().toISOString(),
        ...(replacement ? { credential: seal(JSON.stringify(replacement)) } : {}),
        ...(target.webhook ? { webhook: target.webhook } : {}),
    };
}
async function syncInput(scope, input) {
    const locationId = stringField(input, "locationId"), currencyCode = stringField(input, "currencyCode").toLowerCase();
    if (!locationId ||
        !/^[a-z]{3}$/.test(currencyCode) ||
        (input.removeBlankRows !== undefined &&
            typeof input.removeBlankRows !== "boolean") ||
        (input.colorSyncStatus !== undefined &&
            typeof input.colorSyncStatus !== "boolean") ||
        (input.sortBySku !== undefined && typeof input.sortBySku !== "boolean") ||
        typeof input.twoWay !== "boolean" ||
        typeof input.automatic !== "boolean")
        throw new SettingsError("Select a location, currency and sync mode.");
    const [locations, currencies] = await Promise.all([
        scope
            .resolve(utils_1.Modules.STOCK_LOCATION)
            .listStockLocations({ id: locationId }, { take: 1 }),
        scope
            .resolve(utils_1.Modules.CURRENCY)
            .listCurrencies({ code: [currencyCode] }, { take: 1 }),
    ]);
    if (!locations.length || !currencies.length)
        throw new SettingsError("Select an existing stock location and Medusa currency.");
    let columns;
    if (input.columns !== undefined) {
        try {
            columns = (0, columns_1.parseColumns)(input.columns);
        }
        catch (error) {
            throw new SettingsError(error.message);
        }
    }
    return {
        ...(columns ? { columns } : {}),
        locationId,
        currencyCode,
        ...(typeof input.removeBlankRows === "boolean"
            ? { removeBlankRows: input.removeBlankRows }
            : {}),
        ...(typeof input.colorSyncStatus === "boolean"
            ? { colorSyncStatus: input.colorSyncStatus }
            : {}),
        ...(typeof input.sortBySku === "boolean"
            ? { sortBySku: input.sortBySku }
            : {}),
        twoWay: input.twoWay,
        automatic: input.automatic,
    };
}
async function startConsent(state, actor, input) {
    if (!(0, oauth_1.oauthEnabled)())
        throw new SettingsError("Configure the Google OAuth web client on the server to enable sign-in.", 503);
    const target = connectionTarget(input);
    const { url, state: nonce, codeVerifier } = await (0, oauth_1.consent)();
    const pendingConsent = {
        actor,
        state: nonce,
        verifier: codeVerifier,
        expires: Date.now() + 600000,
        target,
    };
    const record = {
        id: "default",
        revision: state.revision + 1,
        data: {
            ...state.saved,
            pendingConsent: seal(JSON.stringify(pendingConsent)),
        },
    };
    if (state.revision)
        await state.service.updateSheetSyncConfigurations(record);
    else
        await state.service.createSheetSyncConfigurations(record);
    return { url };
}
async function finishConsent(state, actor, input) {
    const pending = state.saved.pendingConsent
        ? JSON.parse(open(state.saved.pendingConsent))
        : undefined;
    if (!pending ||
        typeof input.state !== "string" ||
        pending.state !== input.state ||
        pending.expires < Date.now() ||
        pending.actor !== actor ||
        typeof input.code !== "string" ||
        !input.code ||
        input.code.length > 4096)
        throw new SettingsError("This Google sign-in expired or settings changed. Start sign-in again.", 409);
    let refreshToken;
    try {
        const { tokens } = await (0, oauth_1.oauthClient)().getToken({
            code: input.code,
            codeVerifier: pending.verifier,
        });
        refreshToken = tokens.refresh_token;
    }
    catch {
        throw new SettingsError("Google could not complete authorization. Start sign-in again.", 422);
    }
    if (!refreshToken)
        throw new SettingsError("Google did not grant offline access. Sign in again and approve access.", 422);
    return connectionInput(state, pending.target, { refreshToken });
}
async function changeSettings(scope, body, verifyOnly = false, actor) {
    if (!body || typeof body !== "object" || Array.isArray(body))
        throw new SettingsError("Invalid settings.");
    const input = body;
    return locked(scope, async () => {
        const state = await runtime(scope);
        const oauthFinish = !verifyOnly && !!actor && input.section === "oauth-finish";
        if (!oauthFinish && input.revision !== state.revision)
            throw new SettingsError("Settings changed since you opened this form. Reload the settings and try again.", 409);
        if (!verifyOnly && actor && input.section === "oauth-start")
            return startConsent(state, actor, input);
        const disconnect = !verifyOnly && input.section === "disconnect";
        if (input.section !== "connection" &&
            !oauthFinish &&
            !disconnect &&
            (verifyOnly || input.section !== "sync"))
            throw new SettingsError("Unknown settings section.");
        const edits = oauthFinish
            ? await finishConsent(state, actor, input)
            : disconnect
                ? {}
                : input.section === "connection"
                    ? await connectionInput(state, connectionTarget(input), input.serviceAccountJson === undefined ||
                        input.serviceAccountJson === ""
                        ? undefined
                        : parseAccount(input.serviceAccountJson))
                    : await syncInput(scope, input);
        if (verifyOnly)
            return {
                verified: true,
                tabName: "tabName" in edits ? edits.tabName : null,
                verifiedAt: "verifiedAt" in edits ? edits.verifiedAt : null,
            };
        const saved = { ...state.saved, ...edits };
        saved.pendingConsent = null;
        if (disconnect) {
            saved.credential = null;
            saved.verifiedAt = null;
        }
        const destinationChanged = bindingId({ ...state.config, ...edits }) !== bindingId(state.config);
        const statusEdited = input.section === "sync" && input.statusColumn !== undefined;
        const serialEdited = input.section === "sync" && input.serialColumn !== undefined;
        const mappingChanged = !!edits.columns || statusEdited || serialEdited;
        if (saved.spreadsheetId !== state.config.spreadsheetId ||
            saved.sheetId !== state.saved.sheetId) {
            saved.statusColumn = null;
            saved.serialColumn = null;
        }
        if (destinationChanged)
            saved.columnHeaders = null;
        if (destinationChanged || mappingChanged) {
            const [row] = await state.service.listSheetSyncStates({ id: state.id });
            const previous = row?.data;
            const [receipt] = await state.service.listSheetSyncEdits({ binding: state.id }, { take: 1, select: ["id"] });
            if (previous?.intent ||
                previous?.exportPlan ||
                previous?.sheetPlan ||
                receipt)
                throw new SettingsError("Finish the pending sync before changing its destination.", 409);
            const options = mappingChanged ? await worksheetColumns(state) : undefined;
            if (statusEdited && options) {
                const selection = input.statusColumn;
                if (selection === null)
                    saved.statusColumn = null;
                else {
                    const found = options.statusColumns.find((c) => c.letter === selection);
                    if (!found || found.header !== input.selectedStatusHeader)
                        throw new SettingsError("The Sync status header changed. Refresh the columns and select it again.", 409);
                    saved.statusColumn = found;
                }
            }
            if (mappingChanged &&
                saved.statusColumn &&
                (edits.columns ?? state.config.columns ?? columns_1.defaultColumns).includes(saved.statusColumn.letter))
                throw new SettingsError("Choose a different column for Sync status.", 422);
            if (serialEdited && options) {
                if (input.serialColumn === null)
                    saved.serialColumn = null;
                else {
                    const found = options.columns.find((c) => c.letter === input.serialColumn);
                    if (!found?.header.trim() ||
                        found.header !== input.selectedSerialHeader)
                        throw new SettingsError("The serial number header changed. Refresh the columns and select it again.", 409);
                    saved.serialColumn = found;
                }
            }
            if (mappingChanged &&
                saved.serialColumn &&
                (saved.serialColumn.letter === saved.statusColumn?.letter ||
                    (edits.columns ?? state.config.columns ?? columns_1.defaultColumns).includes(saved.serialColumn.letter)))
                throw new SettingsError("Choose a different column for serial numbers.", 422);
            if (edits.columns && options) {
                const available = options.columns;
                const selected = edits.columns.map((letter) => available.find((column) => column.letter === letter));
                if (selected.some((column) => !column))
                    throw new SettingsError("A selected column is missing. Refresh the worksheet columns.", 422);
                const headers = selected.map((column) => column.header);
                if (!Array.isArray(input.selectedHeaders) ||
                    JSON.stringify(headers) !== JSON.stringify(input.selectedHeaders))
                    throw new SettingsError("The worksheet headers changed. Refresh the columns and review your selections.", 409);
                if (headers.every((header) => header === "")) {
                    if (!destinationChanged && previous?.baseline)
                        throw new SettingsError("Restore the headers in row 1 before remapping an enrolled worksheet.", 422);
                    saved.columnHeaders = null;
                }
                else
                    saved.columnHeaders = [headers[0], headers[1], headers[2]];
            }
            if (destinationChanged)
                saved.generation = (0, node_crypto_1.randomUUID)();
        }
        const record = {
            id: "default",
            data: { ...saved },
            revision: state.revision + 1,
        };
        if (state.revision)
            await state.service.updateSheetSyncConfigurations(record);
        else
            await state.service.createSheetSyncConfigurations(record);
        return { saved: true, revision: record.revision };
    });
}
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoic2V0dGluZ3MuanMiLCJzb3VyY2VzIjpbIi4uLy4uLy4uLy4uL3NyYy9zeW5jL3NldHRpbmdzLnRzIl0sIm5hbWVzIjpbXSwibWFwcGluZ3MiOiI7Ozs7Ozs7Ozs7QUFBQSxtQ0FLZ0I7QUFDaEIsdUNBS2tCO0FBQ2xCLDZDQVFvQjtBQU9wQixxREFBbUQ7QUFHbkQscUNBQXdEO0FBRWpELE1BQU0sU0FBUyxHQUFHLENBQUMsS0FBc0IsRUFBRSxFQUFFLENBQ2xELEtBQUssQ0FBQyxPQUFPLENBQW1CLGtCQUFrQixDQUFDLENBQUE7QUFEeEMsUUFBQSxTQUFTLEdBQVQsU0FBUyxDQUMrQjtBQUNyRCxtQkFBMkIsU0FBUSxLQUFLO0lBRzNCLE1BQU07SUFGakIsWUFDRSxPQUFlLEVBQ04sTUFBTSxHQUFHLEdBQUc7UUFFckIsS0FBSyxDQUFDLE9BQU8sQ0FBQyxDQUFBO3NCQUZMLE1BQU07SUFHakIsQ0FBQztDQUNGOztBQXVCRCxTQUFTLGFBQWE7SUFDcEIsTUFBTSxJQUFJLEdBQUcsT0FBTyxDQUFDLEdBQUcsQ0FBQyxVQUFVLENBQUE7SUFDbkMsSUFBSSxDQUFDLElBQUksSUFBSSxJQUFJLENBQUMsTUFBTSxHQUFHLEVBQUU7UUFDM0IsTUFBTSxJQUFJLGFBQWEsQ0FDckIsNkRBQTZELEVBQzdELEdBQUcsQ0FDSixDQUFBO0lBQ0gsT0FBTyxNQUFNLENBQUMsSUFBSSxDQUNoQixJQUFBLHNCQUFRLEVBQUMsUUFBUSxFQUFFLElBQUksRUFBRSwyQkFBMkIsRUFBRSxhQUFhLEVBQUUsRUFBRSxDQUFDLENBQ3pFLENBQUE7QUFDSCxDQUFDO0FBQ0QsU0FBUyxJQUFJLENBQUMsS0FBYTtJQUN6QixNQUFNLEVBQUUsR0FBRyxJQUFBLHlCQUFXLEVBQUMsRUFBRSxDQUFDLENBQUE7SUFDMUIsTUFBTSxNQUFNLEdBQUcsSUFBQSw0QkFBYyxFQUFDLGFBQWEsRUFBRSxhQUFhLEVBQUUsRUFBRSxFQUFFLENBQUMsQ0FBQTtJQUNqRSxNQUFNLElBQUksR0FBRyxNQUFNLENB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