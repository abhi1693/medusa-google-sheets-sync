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
        columns: saved.columns ?? columns_1.defaultColumns,
        columnHeaders: saved.columnHeaders ?? undefined,
        spreadsheetId: saved.spreadsheetId ?? "",
        sheetId: saved.sheetId ?? 0,
        locationId: saved.locationId ?? "",
        currencyCode: saved.currencyCode ?? "inr",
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
    return { revision: state.revision, columns: await worksheetColumns(state) };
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
        columns: config.columns,
        spreadsheetId: config.spreadsheetId,
        sheetId: config.sheetId,
        locationId: config.locationId,
        currencyCode: config.currencyCode,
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
        const mappingChanged = "columns" in edits && !!edits.columns;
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
            if (mappingChanged && edits.columns) {
                const available = await worksheetColumns(state);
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
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoic2V0dGluZ3MuanMiLCJzb3VyY2VSb290IjoiIiwic291cmNlcyI6WyIuLi8uLi8uLi8uLi9zcmMvc3luYy9zZXR0aW5ncy50cyJdLCJuYW1lcyI6W10sIm1hcHBpbmdzIjoiOzs7QUErRUEsb0NBZ0JDO0FBQ0QsOEJBZ0JDO0FBQ0QsMEJBMEJDO0FBRUQsd0JBT0M7QUFvQkQsb0RBR0M7QUFDRCxvQ0FxQ0M7QUE0TEQsd0NBbUhDO0FBaGdCRCxtQ0FLZ0I7QUFDaEIsdUNBQTJFO0FBQzNFLDZDQVFvQjtBQU9wQixxREFBbUQ7QUFHbkQscUNBQXdEO0FBRWpELE1BQU0sU0FBUyxHQUFHLENBQUMsS0FBc0IsRUFBRSxFQUFFLENBQ2xELEtBQUssQ0FBQyxPQUFPLENBQW1CLGtCQUFrQixDQUFDLENBQUE7QUFEeEMsUUFBQSxTQUFTLGFBQytCO0FBQ3JELE1BQWEsYUFBYyxTQUFRLEtBQUs7SUFHM0I7SUFGWCxZQUNFLE9BQWUsRUFDTixTQUFTLEdBQUc7UUFFckIsS0FBSyxDQUFDLE9BQU8sQ0FBQyxDQUFBO1FBRkwsV0FBTSxHQUFOLE1BQU0sQ0FBTTtJQUd2QixDQUFDO0NBQ0Y7QUFQRCxzQ0FPQztBQWtCRCxTQUFTLGFBQWE7SUFDcEIsTUFBTSxJQUFJLEdBQUcsT0FBTyxDQUFDLEdBQUcsQ0FBQyxVQUFVLENBQUE7SUFDbkMsSUFBSSxDQUFDLElBQUksSUFBSSxJQUFJLENBQUMsTUFBTSxHQUFHLEVBQUU7UUFDM0IsTUFBTSxJQUFJLGFBQWEsQ0FDckIsNkRBQTZELEVBQzdELEdBQUcsQ0FDSixDQUFBO0lBQ0gsT0FBTyxNQUFNLENBQUMsSUFBSSxDQUNoQixJQUFBLHNCQUFRLEVBQUMsUUFBUSxFQUFFLElBQUksRUFBRSwyQkFBMkIsRUFBRSxhQUFhLEVBQUUsRUFBRSxDQUFDLENBQ3pFLENBQUE7QUFDSCxDQUFDO0FBQ0QsU0FBUyxJQUFJLENBQUMsS0FBYTtJQUN6QixNQUFNLEVBQUUsR0FBRyxJQUFBLHlCQUFXLEVBQUMsRUFBRSxDQUFDLENBQUE7SUFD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