"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.settingsRequest = settingsRequest;
const settings_1 = require("./settings");
async function settingsRequest(req, res, action) {
    res.setHeader("Cache-Control", "private, no-store");
    const config = (0, settings_1.moduleFor)(req.scope).config;
    if (req.auth_context?.actor_type !== "user" ||
        !req.auth_context.actor_id ||
        !(await config.authorize(req, action === "read" ? "settings.view" : "settings.manage")))
        return res.sendStatus(403);
    try {
        if (action === "columns")
            return res.json(await (0, settings_1.listWorksheetColumns)(req.scope));
        if (action === "verify")
            return res.json(await (0, settings_1.changeSettings)(req.scope, req.body, true));
        if (action === "save") {
            const result = await (0, settings_1.changeSettings)(req.scope, req.body, false, req.auth_context.actor_id);
            if ("url" in result)
                return res.json(result);
        }
        return res.json({
            ...(await (0, settings_1.readSettings)(req.scope)),
            canManage: await config.authorize(req, "settings.manage"),
        });
    }
    catch (err) {
        if (err instanceof settings_1.SettingsError)
            return res.status(err.status).json({ message: err.message });
        return res.status(503).json({
            message: "Settings could not be loaded or saved. Refresh and try again.",
        });
    }
}
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoic2V0dGluZ3MtaHR0cC5qcyIsInNvdXJjZXMiOlsiLi4vLi4vLi4vLi4vc3JjL3N5bmMvc2V0dGluZ3MtaHR0cC50cyJdLCJuYW1lcyI6W10sIm1hcHBpbmdzIjoiOzs7QUFJQSx5Q0FNbUI7QUFFWixLQUFLLDBCQUNWLEdBQStCLEVBQy9CLEdBQW1CLEVBQ25CLE1BQThDO0lBRTlDLEdBQUcsQ0FBQyxTQUFTLENBQUMsZUFBZSxFQUFFLG1CQUFtQixDQUFDLENBQUE7SUFDbkQsTUFBTSxNQUFNLEdBQUcsSUFBQSxvQkFBUyxFQUFDLEdBQUcsQ0FBQyxLQUFLLENBQUMsQ0FBQyxNQUFNLENBQUE7SUFDMUMsSUFDRSxHQUFHLENBQUMsWUFBWSxFQUFFLFVBQVUsS0FBSyxNQUFNO1FBQ3ZDLENBQUMsR0FBRyxDQUFDLFlBQVksQ0FBQyxRQUFRO1FBQzFCLENBQUMsQ0FBQyxNQUFNLE1BQU0sQ0FBQyxTQUFTLENBQ3RCLEdBQUcsRUFDSCxNQUFNLEtBQUssTUFBTSxDQUFDLENBQUMsQ0FBQyxlQUFlLENBQUMsQ0FBQyxDQUFDLGlCQUFpQixDQUN4RCxDQUFDO1FBRUYsT0FBTyxHQUFHLENBQUMsVUFBVSxDQUFDLEdBQUcsQ0FBQyxDQUFBO0lBQzVCLElBQUksQ0FBQztRQUNILElBQUksTUFBTSxLQUFLLFNBQVM7WUFDdEIsT0FBTyxHQUFHLENBQUMsSUFBSSxDQUFDLE1BQU0sSUFBQSwrQkFBb0IsRUFBQyxHQUFHLENBQUMsS0FBSyxDQUFDLENBQUMsQ0FBQTtRQUN4RCxJQUFJLE1BQU0sS0FBSyxRQUFRO1lBQ3JCLE9BQU8sR0FBRyxDQUFDLElBQUksQ0FBQyxNQUFNLElBQUEseUJBQWMsRUFBQyxHQUFHLENBQUMsS0FBSyxFQUFFLEdBQUcsQ0FBQyxJQUFJLEVBQUUsSUFBSSxDQUFDLENBQUMsQ0FBQTtRQUNsRSxJQUFJLE1BQU0sS0FBSyxNQUFNLEVBQUUsQ0FBQztZQUN0QixNQUFNLE1BQU0sR0FBRyxNQUFNLElBQUEseUJBQWMsRUFDakMsR0FBRyxDQUFDLEtBQUssRUFDVCxHQUFHLENBQUMsSUFBSSxFQUNSLEtBQUssRUFDTCxHQUFHLENBQUMsWUFBWSxDQUFDLFFBQVEsQ0FDMUIsQ0FBQTtZQUNELElBQUksS0FBSyxJQUFJLE1BQU07Z0JBQUUsT0FBTyxHQUFHLENBQUMsSUFBSSxDQUFDLE1BQU0sQ0FBQyxDQUFBO1FBQzlDLENBQUM7UUFDRCxPQUFPLEdBQUcsQ0FBQyxJQUFJLENBQUM7WUFDZCxHQUFHLENBQUMsTUFBTSxJQUFBLHVCQUFZLEVBQUMsR0FBRyxDQUFDLEtBQUssQ0FBQyxDQUFDO1lBQ2xDLFNBQVMsRUFBRSxNQUFNLE1BQU0sQ0FBQyxTQUFTLENBQUMsR0FBRyxFQUFFLGlCQUFpQixDQUFDO1NBQzFELENBQUMsQ0FBQTtJQUNKLENBQUM7SUFBQyxPQUFPLEdBQUcsRUFBRSxDQUFDO1FBQ2IsSUFBSSxHQUFHLFlBQVksd0JBQWE7WUFDOUIsT0FBTyxHQUFHLENBQUMsTUFBTSxDQUFDLEdBQUcsQ0FBQyxNQUFNLENBQUMsQ0FBQyxJQUFJLENBQUMsRUFBRSxPQUFPLEVBQUUsR0FBRyxDQUFDLE9BQU8sRUFBRSxDQUFDLENBQUE7UUFDOUQsT0FBTyxHQUFHLENBQUMsTUFBTSxDQUFDLEdBQUcsQ0FBQyxDQUFDLElBQUksQ0FBQztZQUMxQixPQUFPLEVBQUUsK0RBQStEO1NBQ3pFLENBQUMsQ0FBQTtJQUNKLENBQUM7QUFDSCxDQUFDIn0=