"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.manualSync = manualSync;
const service_1 = require("./service");
const catalog_1 = require("./catalog");
async function manualSync(direction, req, res) {
    res.setHeader("Cache-Control", "private, no-store");
    if (req.auth_context?.actor_type !== "user" ||
        !req.auth_context.actor_id ||
        !(await (0, service_1.moduleFor)(req.scope).config.authorize?.(req, direction)))
        return res.sendStatus(403);
    try {
        const cancel = req.body
            ?.cancelExport;
        if (cancel !== undefined &&
            (direction !== "push" || typeof cancel !== "string" || !cancel))
            return res
                .status(400)
                .json({ message: "Select the pending export to abandon." });
        await (0, service_1.synchronize)(req.scope, direction, cancel);
        return res.json(await (0, service_1.adminStatus)(req));
    }
    catch (error) {
        if (error instanceof catalog_1.Conflict)
            return res.status(409).json({ message: error.message });
        return res.status(503).json({
            message: "Sync did not complete. Check sync status before retrying.",
        });
    }
}
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoibWFudWFsLmpzIiwic291cmNlcyI6WyIuLi8uLi8uLi8uLi9zcmMvc3luYy9tYW51YWwudHMiXSwibmFtZXMiOltdLCJtYXBwaW5ncyI6Ijs7O0FBSUEsdUNBQStEO0FBQy9ELHVDQUFvQztBQUM3QixLQUFLLHFCQUNWLFNBQTBCLEVBQzFCLEdBQStCLEVBQy9CLEdBQW1CO0lBRW5CLEdBQUcsQ0FBQyxTQUFTLENBQUMsZUFBZSxFQUFFLG1CQUFtQixDQUFDLENBQUE7SUFDbkQsSUFDRSxHQUFHLENBQUMsWUFBWSxFQUFFLFVBQVUsS0FBSyxNQUFNO1FBQ3ZDLENBQUMsR0FBRyxDQUFDLFlBQVksQ0FBQyxRQUFRO1FBQzFCLENBQUMsQ0FBQyxNQUFNLElBQUEsbUJBQVMsRUFBQyxHQUFHLENBQUMsS0FBSyxDQUFDLENBQUMsTUFBTSxDQUFDLFNBQVMsRUFBRSxDQUFDLEdBQUcsRUFBRSxTQUFTLENBQUMsQ0FBQztRQUVoRSxPQUFPLEdBQUcsQ0FBQyxVQUFVLENBQUMsR0FBRyxDQUFDLENBQUE7SUFDNUIsSUFBSSxDQUFDO1FBQ0gsTUFBTSxNQUFNLEdBQUksR0FBRyxDQUFDLElBQStDO1lBQ2pFLEVBQUUsWUFBWSxDQUFBO1FBQ2hCLElBQ0UsTUFBTSxLQUFLLFNBQVM7WUFDcEIsQ0FBQyxTQUFTLEtBQUssTUFBTSxJQUFJLE9BQU8sTUFBTSxLQUFLLFFBQVEsSUFBSSxDQUFDLE1BQU0sQ0FBQztZQUUvRCxPQUFPLEdBQUc7aUJBQ1AsTUFBTSxDQUFDLEdBQUcsQ0FBQztpQkFDWCxJQUFJLENBQUMsRUFBRSxPQUFPLEVBQUUsdUNBQXVDLEVBQUUsQ0FBQyxDQUFBO1FBQy9ELE1BQU0sSUFBQSxxQkFBVyxFQUFDLEdBQUcsQ0FBQyxLQUFLLEVBQUUsU0FBUyxFQUFFLE1BQU0sQ0FBQyxDQUFBO1FBQy9DLE9BQU8sR0FBRyxDQUFDLElBQUksQ0FBQyxNQUFNLElBQUEscUJBQVcsRUFBQyxHQUFHLENBQUMsQ0FBQyxDQUFBO0lBQ3pDLENBQUM7SUFBQyxPQUFPLEtBQUssRUFBRSxDQUFDO1FBQ2YsSUFBSSxLQUFLLFlBQVksa0JBQVE7WUFDM0IsT0FBTyxHQUFHLENBQUMsTUFBTSxDQUFDLEdBQUcsQ0FBQyxDQUFDLElBQUksQ0FBQyxFQUFFLE9BQU8sRUFBRSxLQUFLLENBQUMsT0FBTyxFQUFFLENBQUMsQ0FBQTtRQUN6RCxPQUFPLEdBQUcsQ0FBQyxNQUFNLENBQUMsR0FBRyxDQUFDLENBQUMsSUFBSSxDQUFDO1lBQzFCLE9BQU8sRUFBRSwyREFBMkQ7U0FDckUsQ0FBQyxDQUFBO0lBQ0osQ0FBQztBQUNILENBQUMifQ==