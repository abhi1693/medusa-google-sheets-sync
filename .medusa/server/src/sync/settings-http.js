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
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoic2V0dGluZ3MtaHR0cC5qcyIsInNvdXJjZVJvb3QiOiIiLCJzb3VyY2VzIjpbIi4uLy4uLy4uLy4uL3NyYy9zeW5jL3NldHRpbmdzLWh0dHAudHMiXSwibmFtZXMiOltdLCJtYXBwaW5ncyI6Ijs7QUFZQSwwQ0F5Q0M7QUFqREQseUNBTW1CO0FBRVosS0FBSyxVQUFVLGVBQWUsQ0FDbkMsR0FBK0IsRUFDL0IsR0FBbUIsRUFDbkIsTUFBOEM7SUFFOUMsR0FBRyxDQUFDLFNBQVMsQ0FBQyxlQUFlLEVBQUUsbUJBQW1CLENBQUMsQ0FBQTtJQUNuRCxNQUFNLE1BQU0sR0FBRyxJQUFBLG9CQUFTLEVBQUMsR0FBRyxDQUFDLEtBQUssQ0FBQyxDQUFDLE1BQU0sQ0FBQTtJQUMxQyxJQUNFLEdBQUcsQ0FBQyxZQUFZLEVBQUUsVUFBVSxLQUFLLE1BQU07UUFDdkMsQ0FBQyxHQUFHLENBQUMsWUFBWSxDQUFDLFFBQVE7UUFDMUIsQ0FBQyxDQUFDLE1BQU0sTUFBTSxDQUFDLFNBQVMsQ0FDdEIsR0FBRyxFQUNILE1BQU0sS0FBSyxNQUFNLENBQUMsQ0FBQyxDQUFDLGVBQWUsQ0FBQyxDQUFDLENBQUMsaUJBQWlCLENBQ3hELENBQUM7UUFFRixPQUFPLEdBQUcsQ0FBQyxVQUFVLENBQUMsR0FBRyxDQUFDLENBQUE7SUFDNUIsSUFBSSxDQUFDO1FBQ0gsSUFBSSxNQUFNLEtBQUssU0FBUztZQUN0QixPQUFPLEdBQUcsQ0FBQyxJQUFJLENBQUMsTUFBTSxJQUFBLCtCQUFvQixFQUFDLEdBQUcsQ0FBQyxLQUFLLENBQUMsQ0FBQyxDQUFBO1FBQ3hELElBQUksTUFBTSxLQUFLLFFBQVE7WUFDckIsT0FBTyxHQUFHLENBQUMsSUFBSSxDQUFDLE1BQU0sSUFBQSx5QkFBYyxFQUFDLEdBQUcsQ0FBQyxLQUFLLEVBQUUsR0FBRyxDQUFDLElBQUksRUFBRSxJQUFJLENBQUMsQ0FBQyxDQUFBO1FBQ2xFLElBQUksTUFBTSxLQUFLLE1BQU0sRUFBRSxDQUFDO1lBQ3RCLE1BQU0sTUFBTSxHQUFHLE1BQU0sSUFBQSx5QkFBYyxFQUNqQyxHQUFHLENBQUMsS0FBSyxFQUNULEdBQUcsQ0FBQyxJQUFJLEVBQ1IsS0FBSyxFQUNMLEdBQUcsQ0FBQyxZQUFZLENBQUMsUUFBUSxDQUMxQixDQUFBO1lBQ0QsSUFBSSxLQUFLLElBQUksTUFBTTtnQkFBRSxPQUFPLEdBQUcsQ0FBQyxJQUFJLENBQUMsTUFBTSxDQUFDLENBQUE7UUFDOUMsQ0FBQztRQUNELE9BQU8sR0FBRyxDQUFDLElBQUksQ0FBQztZQUNkLEdBQUcsQ0FBQyxNQUFNLElBQUEsdUJBQVksRUFBQyxHQUFHLENBQUMsS0FBSyxDQUFDLENBQUM7WUFDbEMsU0FBUyxFQUFFLE1BQU0sTUFBTSxDQUFDLFNBQVMsQ0FBQyxHQUFHLEVBQUUsaUJBQWlCLENBQUM7U0FDMUQsQ0FBQyxDQUFBO0lBQ0osQ0FBQztJQUFDLE9BQU8sR0FBRyxFQUFFLENBQUM7UUFDYixJQUFJLEdBQUcsWUFBWSx3QkFBYTtZQUM5QixPQUFPLEdBQUcsQ0FBQyxNQUFNLENBQUMsR0FBRyxDQUFDLE1BQU0sQ0FBQyxDQUFDLElBQUksQ0FBQyxFQUFFLE9BQU8sRUFBRSxHQUFHLENBQUMsT0FBTyxFQUFFLENBQUMsQ0FBQTtRQUM5RCxPQUFPLEdBQUcsQ0FBQyxNQUFNLENBQUMsR0FBRyxDQUFDLENBQUMsSUFBSSxDQUFDO1lBQzFCLE9BQU8sRUFBRSwrREFBK0Q7U0FDekUsQ0FBQyxDQUFBO0lBQ0osQ0FBQztBQUNILENBQUMifQ==