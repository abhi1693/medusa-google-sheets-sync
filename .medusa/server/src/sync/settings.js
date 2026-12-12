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
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoic2V0dGluZ3MuanMiLCJzb3VyY2VSb290IjoiIiwic291cmNlcyI6WyIuLi8uLi8uLi8uLi9zcmMvc3luYy9zZXR0aW5ncy50cyJdLCJuYW1lcyI6W10sIm1hcHBpbmdzIjoiOzs7QUF5RkEsb0NBZ0JDO0FBQ0QsOEJBZ0JDO0FBQ0QsMEJBK0JDO0FBRUQsd0JBT0M7QUFvQkQsb0RBR0M7QUFDRCxvQ0EwQ0M7QUEwTUQsd0NBc0xDO0FBcm1CRCxtQ0FLZ0I7QUFDaEIsdUNBS2tCO0FBQ2xCLDZDQVFvQjtBQU9wQixxREFBbUQ7QUFHbkQscUNBQXdEO0FBRWpELE1BQU0sU0FBUyxHQUFHLENBQUMsS0FBc0IsRUFBRSxFQUFFLENBQ2xELEtBQUssQ0FBQyxPQUFPLENBQW1CLGtCQUFrQixDQUFDLENBQUE7QUFEeEMsUUFBQSxTQUFTLGFBQytCO0FBQ3JELE1BQWEsYUFBYyxTQUFRLEtBQUs7SUFHM0I7SUFGWCxZQUNFLE9BQWUsRUFDTixTQUFTLEdBQUc7UUFFckIsS0FBSyxDQUFDLE9BQU8sQ0FBQyxDQUFBO1FBRkwsV0FBTSxHQUFOLE1BQU0sQ0FBTTtJQUd2QixDQUFDO0NBQ0Y7QUFQRCxzQ0FPQztBQXVCRCxTQUFTLGFBQWE7SUFDcEIsTUFBTSxJQUFJLEdBQUcsT0FBTyxDQUFDLEdBQUcsQ0FBQyxVQUFVLENBQUE7SUFDbkMsSUFBSSxDQUFDLElBQUksSUFBSSxJQUFJLENBQUMsTUFBTSxHQUFHLEVBQUU7UUFDM0IsTUFBTSxJQUFJLGFBQWEsQ0FDckIsNkRBQTZELEVBQzdELEdBQUcsQ0FDSixDQUFBO0lBQ0gsT0FBTyxNQUFNLENBQUMsSUFBSSxDQUNoQixJQUFBLHNCQUFRLEVBQUMsUUFBUSxFQUFFLElBQUksRUFBRSwyQkFBMkIsRUFBRSxhQUFhLEVBQUUsRUFBRSxDQUFDLENBQ3pFLENBQUE7QUFDSCxDQUFDO0FBQ0QsU0FBUyxJQUFJLENBQUMsS0FBYTtJQUN6QixNQUFNLEVBQUUsR0FBRyxJQUFBLHlCQUFXLEVBQUMsRUFBRSxDQUFDLENBQUE7SUFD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