"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.POST = POST;
const utils_1 = require("@medusajs/framework/utils");
const settings_1 = require("../../../sync/settings");
const notify_1 = require("../../../sync/notify");
async function POST(req, res) {
    const { config } = await (0, settings_1.runtime)(req.scope);
    const id = (0, notify_1.verifyNotification)(config, req.body, req.get("X-Sheet-Signature"));
    if (!id)
        return res.sendStatus(401);
    if (!config.automatic)
        return res.sendStatus(202);
    await req.scope
        .resolve(utils_1.Modules.EVENT_BUS)
        .emit({ name: "google-sheets-sync.edited", data: { id } }, { jobId: "sheet-edit-" + id });
    return res.sendStatus(202);
}
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoicm91dGUuanMiLCJzb3VyY2VSb290IjoiIiwic291cmNlcyI6WyIuLi8uLi8uLi8uLi8uLi8uLi9zcmMvYXBpL2hvb2tzL2dvb2dsZS1zaGVldHMtc3luYy9yb3V0ZS50cyJdLCJuYW1lcyI6W10sIm1hcHBpbmdzIjoiOztBQUtBLG9CQVlDO0FBZkQscURBQW1EO0FBQ25ELHFEQUFnRDtBQUNoRCxpREFBeUQ7QUFDbEQsS0FBSyxVQUFVLElBQUksQ0FBQyxHQUFrQixFQUFFLEdBQW1CO0lBQ2hFLE1BQU0sRUFBRSxNQUFNLEVBQUUsR0FBRyxNQUFNLElBQUEsa0JBQU8sRUFBQyxHQUFHLENBQUMsS0FBSyxDQUFDLENBQUE7SUFDM0MsTUFBTSxFQUFFLEdBQUcsSUFBQSwyQkFBa0IsRUFBQyxNQUFNLEVBQUUsR0FBRyxDQUFDLElBQUksRUFBRSxHQUFHLENBQUMsR0FBRyxDQUFDLG1CQUFtQixDQUFDLENBQUMsQ0FBQTtJQUM3RSxJQUFJLENBQUMsRUFBRTtRQUFFLE9BQU8sR0FBRyxDQUFDLFVBQVUsQ0FBQyxHQUFHLENBQUMsQ0FBQTtJQUNuQyxJQUFJLENBQUMsTUFBTSxDQUFDLFNBQVM7UUFBRSxPQUFPLEdBQUcsQ0FBQyxVQUFVLENBQUMsR0FBRyxDQUFDLENBQUE7SUFDakQsTUFBTSxHQUFHLENBQUMsS0FBSztTQUNaLE9BQU8sQ0FBeUIsZUFBTyxDQUFDLFNBQVMsQ0FBQztTQUNsRCxJQUFJLENBQ0gsRUFBRSxJQUFJLEVBQUUsMkJBQTJCLEVBQUUsSUFBSSxFQUFFLEVBQUUsRUFBRSxFQUFFLEVBQUUsRUFDbkQsRUFBRSxLQUFLLEVBQUUsYUFBYSxHQUFHLEVBQUUsRUFBRSxDQUM5QixDQUFBO0lBQ0gsT0FBTyxHQUFHLENBQUMsVUFBVSxDQUFDLEdBQUcsQ0FBQyxDQUFBO0FBQzVCLENBQUMifQ==