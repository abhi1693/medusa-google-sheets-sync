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
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoicm91dGUuanMiLCJzb3VyY2VSb290IjoiIiwic291cmNlcyI6WyIuLi8uLi8uLi8uLi8uLi8uLi9zcmMvYXBpL2FkbWluL2dvb2dsZS1zaGVldHMtc3luYy9yb3V0ZS50cyJdLCJuYW1lcyI6W10sIm1hcHBpbmdzIjoiOztBQU1BLGtCQVlDO0FBZEQsbURBQThEO0FBRXZELEtBQUssVUFBVSxHQUFHLENBQ3ZCLEdBQStCLEVBQy9CLEdBQW1CO0lBRW5CLEdBQUcsQ0FBQyxTQUFTLENBQUMsZUFBZSxFQUFFLG1CQUFtQixDQUFDLENBQUE7SUFDbkQsSUFDRSxHQUFHLENBQUMsWUFBWSxFQUFFLFVBQVUsS0FBSyxNQUFNO1FBQ3ZDLENBQUMsR0FBRyxDQUFDLFlBQVksQ0FBQyxRQUFRO1FBQzFCLENBQUMsQ0FBQyxNQUFNLElBQUEsbUJBQVMsRUFBQyxHQUFHLENBQUMsS0FBSyxDQUFDLENBQUMsTUFBTSxDQUFDLFNBQVMsRUFBRSxDQUFDLEdBQUcsRUFBRSxNQUFNLENBQUMsQ0FBQztRQUU3RCxPQUFPLEdBQUcsQ0FBQyxVQUFVLENBQUMsR0FBRyxDQUFDLENBQUE7SUFDNUIsT0FBTyxHQUFHLENBQUMsSUFBSSxDQUFDLE1BQU0sSUFBQSxxQkFBVyxFQUFDLEdBQUcsQ0FBQyxDQUFDLENBQUE7QUFDekMsQ0FBQyJ9