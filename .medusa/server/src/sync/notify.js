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
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoibm90aWZ5LmpzIiwic291cmNlcyI6WyIuLi8uLi8uLi8uLi9zcmMvc3luYy9ub3RpZnkudHMiXSwibmFtZXMiOltdLCJtYXBwaW5ncyI6Ijs7O0FBQUEsNkNBQXlEO0FBRXpELDRCQUNFLE1BQW9CLEVBQ3BCLElBQWEsRUFDYixTQUE2QixFQUM3QixHQUFHLEdBQUcsSUFBSSxDQUFDLEdBQUcsRUFBRTtJQUVoQixJQUNFLENBQUMsSUFBSTtRQUNMLE9BQU8sSUFBSSxLQUFLLFFBQVE7UUFDeEIsQ0FBQyxNQUFNLENBQUMsYUFBYTtRQUNyQixNQUFNLENBQUMsYUFBYSxDQUFDLE1BQU0sR0FBRyxFQUFFO1FBQ2hDLENBQUMsU0FBUztRQUNWLENBQUMsZ0JBQWdCLENBQUMsSUFBSSxDQUFDLFNBQVMsQ0FBQztRQUVqQyxPQUFPLElBQUksQ0FBQTtJQUNiLE1BQU0sRUFBRSxhQUFhLEVBQUUsT0FBTyxFQUFFLElBQUksRUFBRSxFQUFFLEVBQUUsR0FBRyxJQUErQixDQUFBO0lBQzVFLElBQ0UsYUFBYSxLQUFLLE1BQU0sQ0FBQyxhQUFhO1FBQ3RDLE9BQU8sS0FBSyxNQUFNLENBQUMsT0FBTztRQUMxQixPQUFPLElBQUksS0FBSyxRQUFRO1FBQ3hCLENBQUMsTUFBTSxDQUFDLGFBQWEsQ0FBQyxJQUFJLENBQUM7UUFDM0IsSUFBSSxDQUFDLEdBQUcsQ0FBQyxHQUFHLEdBQUcsSUFBSSxDQUFDLEdBQUcsTUFBTTtRQUM3QixPQUFPLEVBQUUsS0FBSyxRQUFRO1FBQ3RCLENBQUMsaUJBQWlCLENBQUMsSUFBSSxDQUFDLEVBQUUsQ0FBQztRQUUzQixPQUFPLElBQUksQ0FBQTtJQUNiLE1BQU0sUUFBUSxHQUFHLElBQUEsd0JBQVUsRUFBQyxRQUFRLEVBQUUsTUFBTSxDQUFDLGFBQWEsQ0FBQztTQUN4RCxNQUFNLENBQUMsQ0FBQyxhQUFhLEVBQUUsT0FBTyxFQUFFLElBQUksRUFBRSxFQUFFLENBQUMsQ0FBQyxJQUFJLENBQUMsSUFBSSxDQUFDLENBQUM7U0FDckQsTUFBTSxFQUFFLENBQUE7SUFDWCxPQUFPLElBQUEsNkJBQWUsRUFBQyxRQUFRLEVBQUUsTUFBTSxDQUFDLElBQUksQ0FBQyxTQUFTLEVBQUUsS0FBSyxDQUFDLENBQUMsQ0FBQyxDQUFDLENBQUMsRUFBRSxDQUFDLENBQUMsQ0FBQyxJQUFJLENBQUE7QUFDN0UsQ0FBQyJ9