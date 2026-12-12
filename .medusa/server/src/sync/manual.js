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
        await (0, service_1.synchronize)(req.scope, direction, undefined, cancel);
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
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoibWFudWFsLmpzIiwic291cmNlUm9vdCI6IiIsInNvdXJjZXMiOlsiLi4vLi4vLi4vLi4vc3JjL3N5bmMvbWFudWFsLnRzIl0sIm5hbWVzIjpbXSwibWFwcGluZ3MiOiI7O0FBTUEsZ0NBK0JDO0FBakNELHVDQUErRDtBQUMvRCx1Q0FBb0M7QUFDN0IsS0FBSyxVQUFVLFVBQVUsQ0FDOUIsU0FBMEIsRUFDMUIsR0FBK0IsRUFDL0IsR0FBbUI7SUFFbkIsR0FBRyxDQUFDLFNBQVMsQ0FBQyxlQUFlLEVBQUUsbUJBQW1CLENBQUMsQ0FBQTtJQUNuRCxJQUNFLEdBQUcsQ0FBQyxZQUFZLEVBQUUsVUFBVSxLQUFLLE1BQU07UUFDdkMsQ0FBQyxHQUFHLENBQUMsWUFBWSxDQUFDLFFBQVE7UUFDMUIsQ0FBQyxDQUFDLE1BQU0sSUFBQSxtQkFBUyxFQUFDLEdBQUcsQ0FBQyxLQUFLLENBQUMsQ0FBQyxNQUFNLENBQUMsU0FBUyxFQUFFLENBQUMsR0FBRyxFQUFFLFNBQVMsQ0FBQyxDQUFDO1FBRWhFLE9BQU8sR0FBRyxDQUFDLFVBQVUsQ0FBQyxHQUFHLENBQUMsQ0FBQTtJQUM1QixJQUFJLENBQUM7UUFDSCxNQUFNLE1BQU0sR0FBSSxHQUFHLENBQUMsSUFBK0M7WUFDakUsRUFBRSxZQUFZLENBQUE7UUFDaEIsSUFDRSxNQUFNLEtBQUssU0FBUztZQUNwQixDQUFDLFNBQVMsS0FBSyxNQUFNLElBQUksT0FBTyxNQUFNLEtBQUssUUFBUSxJQUFJLENBQUMsTUFBTSxDQUFDO1lBRS9ELE9BQU8sR0FBRztpQkFDUCxNQUFNLENBQUMsR0FBRyxDQUFDO2lCQUNYLElBQUksQ0FBQyxFQUFFLE9BQU8sRUFBRSx1Q0FBdUMsRUFBRSxDQUFDLENBQUE7UUFDL0QsTUFBTSxJQUFBLHFCQUFXLEVBQUMsR0FBRyxDQUFDLEtBQUssRUFBRSxTQUFTLEVBQUUsU0FBUyxFQUFFLE1BQU0sQ0FBQyxDQUFBO1FBQzFELE9BQU8sR0FBRyxDQUFDLElBQUksQ0FBQyxNQUFNLElBQUEscUJBQVcsRUFBQyxHQUFHLENBQUMsQ0FBQyxDQUFBO0lBQ3pDLENBQUM7SUFBQyxPQUFPLEtBQUssRUFBRSxDQUFDO1FBQ2YsSUFBSSxLQUFLLFlBQVksa0JBQVE7WUFDM0IsT0FBTyxHQUFHLENBQUMsTUFBTSxDQUFDLEdBQUcsQ0FBQyxDQUFDLElBQUksQ0FBQyxFQUFFLE9BQU8sRUFBRSxLQUFLLENBQUMsT0FBTyxFQUFFLENBQUMsQ0FBQTtRQUN6RCxPQUFPLEdBQUcsQ0FBQyxNQUFNLENBQUMsR0FBRyxDQUFDLENBQUMsSUFBSSxDQUFDO1lBQzFCLE9BQU8sRUFBRSwyREFBMkQ7U0FDckUsQ0FBQyxDQUFBO0lBQ0osQ0FBQztBQUNILENBQUMifQ==