"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.GET = GET;
const service_1 = require("../../../sync/service");
async function GET(req, res) {
    res.setHeader("Cache-Control", "private, no-store");
    if (req.auth_context?.actor_type !== "user" ||
        !req.auth_context.actor_id ||
        !(await (0, service_1.moduleFor)(req.scope).config.authorize?.(req, "view")))
        return res.sendStatus(403);
    return res.json(await (0, service_1.adminStatus)(req));
}
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoicm91dGUuanMiLCJzb3VyY2VzIjpbIi4uLy4uLy4uLy4uLy4uLy4uL3NyYy9hcGkvYWRtaW4vZ29vZ2xlLXNoZWV0cy1zeW5jL3JvdXRlLnRzIl0sIm5hbWVzIjpbXSwibWFwcGluZ3MiOiI7OztBQUlBLG1EQUE4RDtBQUV2RCxLQUFLLGNBQ1YsR0FBK0IsRUFDL0IsR0FBbUI7SUFFbkIsR0FBRyxDQUFDLFNBQVMsQ0FBQyxlQUFlLEVBQUUsbUJBQW1CLENBQUMsQ0FBQTtJQUNuRCxJQUNFLEdBQUcsQ0FBQyxZQUFZLEVBQUUsVUFBVSxLQUFLLE1BQU07UUFDdkMsQ0FBQyxHQUFHLENBQUMsWUFBWSxDQUFDLFFBQVE7UUFDMUIsQ0FBQyxDQUFDLE1BQU0sSUFBQSxtQkFBUyxFQUFDLEdBQUcsQ0FBQyxLQUFLLENBQUMsQ0FBQyxNQUFNLENBQUMsU0FBUyxFQUFFLENBQUMsR0FBRyxFQUFFLE1BQU0sQ0FBQyxDQUFDO1FBRTdELE9BQU8sR0FBRyxDQUFDLFVBQVUsQ0FBQyxHQUFHLENBQUMsQ0FBQTtJQUM1QixPQUFPLEdBQUcsQ0FBQyxJQUFJLENBQUMsTUFBTSxJQUFBLHFCQUFXLEVBQUMsR0FBRyxDQUFDLENBQUMsQ0FBQTtBQUN6QyxDQUFDIn0=