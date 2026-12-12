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
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoic2V0dGluZ3MuanMiLCJzb3VyY2VSb290IjoiIiwic291cmNlcyI6WyIuLi8uLi8uLi8uLi9zcmMvc3luYy9zZXR0aW5ncy50cyJdLCJuYW1lcyI6W10sIm1hcHBpbmdzIjoiOzs7QUF1RkEsb0NBZ0JDO0FBQ0QsOEJBZ0JDO0FBQ0QsMEJBNkJDO0FBRUQsd0JBT0M7QUFvQkQsb0RBR0M7QUFDRCxvQ0F3Q0M7QUFnTUQsd0NBc0xDO0FBcmxCRCxtQ0FLZ0I7QUFDaEIsdUNBS2tCO0FBQ2xCLDZDQVFvQjtBQU9wQixxREFBbUQ7QUFHbkQscUNBQXdEO0FBRWpELE1BQU0sU0FBUyxHQUFHLENBQUMsS0FBc0IsRUFBRSxFQUFFLENBQ2xELEtBQUssQ0FBQyxPQUFPLENBQW1CLGtCQUFrQixDQUFDLENBQUE7QUFEeEMsUUFBQSxTQUFTLGFBQytCO0FBQ3JELE1BQWEsYUFBYyxTQUFRLEtBQUs7SUFHM0I7SUFGWCxZQUNFLE9BQWUsRUFDTixTQUFTLEdBQUc7UUFFckIsS0FBSyxDQUFDLE9BQU8sQ0FBQyxDQUFBO1FBRkwsV0FBTSxHQUFOLE1BQU0sQ0FBTTtJQUd2QixDQUFDO0NBQ0Y7QUFQRCxzQ0FPQztBQXFCRCxTQUFTLGFBQWE7SUFDcEIsTUFBTSxJQUFJLEdBQUcsT0FBTyxDQUFDLEdBQUcsQ0FBQyxVQUFVLENBQUE7SUFDbkMsSUFBSSxDQUFDLElBQUksSUFBSSxJQUFJLENBQUMsTUFBTSxHQUFHLEVBQUU7UUFDM0IsTUFBTSxJQUFJLGFBQWEsQ0FDckIsNkRBQTZELEVBQzdELEdBQUcsQ0FDSixDQUFBO0lBQ0gsT0FBTyxNQUFNLENBQUMsSUFBSSxDQUNoQixJQUFBLHNCQUFRLEVBQUMsUUFBUSxFQUFFLElBQUksRUFBRSwyQkFBMkIsRUFBRSxhQUFhLEVBQUUsRUFBRSxDQUFDLENBQ3pFLENBQUE7QUFDSCxDQUFDO0FBQ0QsU0FBUyxJQUFJLENBQUMsS0FBYTtJQUN6QixNQUFNLEVBQUUsR0FBRyxJQUFBLHlCQUFXLEVBQUMsRUFBRSxDQUFDLENBQUE7SUFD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