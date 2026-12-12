"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.verifyNotification = verifyNotification;
const node_crypto_1 = require("node:crypto");
function verifyNotification(config, body, signature, now = Date.now()) {
    if (!body ||
        typeof body !== "object" ||
        !config.webhookSecret ||
        config.webhookSecret.length < 32 ||
        !signature ||
        !/^[a-f0-9]{64}$/.test(signature))
        return null;
    const { spreadsheetId, sheetId, time, id } = body;
    if (spreadsheetId !== config.spreadsheetId ||
        sheetId !== config.sheetId ||
        typeof time !== "number" ||
        !Number.isSafeInteger(time) ||
        Math.abs(now - time) > 300000 ||
        typeof id !== "string" ||
        !/^[0-9a-f-]{36}$/.test(id))
        return null;
    const expected = (0, node_crypto_1.createHmac)("sha256", config.webhookSecret)
        .update([spreadsheetId, sheetId, time, id].join("\n"))
        .digest();
    return (0, node_crypto_1.timingSafeEqual)(expected, Buffer.from(signature, "hex")) ? id : null;
}
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoibm90aWZ5LmpzIiwic291cmNlUm9vdCI6IiIsInNvdXJjZXMiOlsiLi4vLi4vLi4vLi4vc3JjL3N5bmMvbm90aWZ5LnRzIl0sIm5hbWVzIjpbXSwibWFwcGluZ3MiOiI7O0FBRUEsZ0RBOEJDO0FBaENELDZDQUF5RDtBQUV6RCxTQUFnQixrQkFBa0IsQ0FDaEMsTUFBb0IsRUFDcEIsSUFBYSxFQUNiLFNBQTZCLEVBQzdCLEdBQUcsR0FBRyxJQUFJLENBQUMsR0FBRyxFQUFFO0lBRWhCLElBQ0UsQ0FBQyxJQUFJO1FBQ0wsT0FBTyxJQUFJLEtBQUssUUFBUTtRQUN4QixDQUFDLE1BQU0sQ0FBQyxhQUFhO1FBQ3JCLE1BQU0sQ0FBQyxhQUFhLENBQUMsTUFBTSxHQUFHLEVBQUU7UUFDaEMsQ0FBQyxTQUFTO1FBQ1YsQ0FBQyxnQkFBZ0IsQ0FBQyxJQUFJLENBQUMsU0FBUyxDQUFDO1FBRWpDLE9BQU8sSUFBSSxDQUFBO0lBQ2IsTUFBTSxFQUFFLGFBQWEsRUFBRSxPQUFPLEVBQUUsSUFBSSxFQUFFLEVBQUUsRUFBRSxHQUFHLElBQStCLENBQUE7SUFDNUUsSUFDRSxhQUFhLEtBQUssTUFBTSxDQUFDLGFBQWE7UUFDdEMsT0FBTyxLQUFLLE1BQU0sQ0FBQyxPQUFPO1FBQzFCLE9BQU8sSUFBSSxLQUFLLFFBQVE7UUFDeEIsQ0FBQyxNQUFNLENBQUMsYUFBYSxDQUFDLElBQUksQ0FBQztRQUMzQixJQUFJLENBQUMsR0FBRyxDQUFDLEdBQUcsR0FBRyxJQUFJLENBQUMsR0FBRyxNQUFNO1FBQzdCLE9BQU8sRUFBRSxLQUFLLFFBQVE7UUFDdEIsQ0FBQyxpQkFBaUIsQ0FBQyxJQUFJLENBQUMsRUFBRSxDQUFDO1FBRTNCLE9BQU8sSUFBSSxDQUFBO0lBQ2IsTUFBTSxRQUFRLEdBQUcsSUFBQSx3QkFBVSxFQUFDLFFBQVEsRUFBRSxNQUFNLENBQUMsYUFBYSxDQUFDO1NBQ3hELE1BQU0sQ0FBQyxDQUFDLGFBQWEsRUFBRSxPQUFPLEVBQUUsSUFBSSxFQUFFLEVBQUUsQ0FBQyxDQUFDLElBQUksQ0FBQyxJQUFJLENBQUMsQ0FBQztTQUNyRCxNQUFNLEVBQUUsQ0FBQTtJQUNYLE9BQU8sSUFBQSw2QkFBZSxFQUFDLFFBQVEsRUFBRSxNQUFNLENBQUMsSUFBSSxDQUFDLFNBQVMsRUFBRSxLQUFLLENBQUMsQ0FBQyxDQUFDLENBQUMsQ0FBQyxFQUFFLENBQUMsQ0FBQyxDQUFDLElBQUksQ0FBQTtBQUM3RSxDQUFDIn0=