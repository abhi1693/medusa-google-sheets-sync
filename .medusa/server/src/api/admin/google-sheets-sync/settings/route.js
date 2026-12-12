"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.GET = GET;
exports.POST = POST;
const settings_http_1 = require("../../../../sync/settings-http");
async function GET(req, res) {
    return (0, settings_http_1.settingsRequest)(req, res, req.query.view === "columns" ? "columns" : "read");
}
async function POST(req, res) {
    return (0, settings_http_1.settingsRequest)(req, res, "save");
}
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoicm91dGUuanMiLCJzb3VyY2VSb290IjoiIiwic291cmNlcyI6WyIuLi8uLi8uLi8uLi8uLi8uLi8uLi9zcmMvYXBpL2FkbWluL2dvb2dsZS1zaGVldHMtc3luYy9zZXR0aW5ncy9yb3V0ZS50cyJdLCJuYW1lcyI6W10sIm1hcHBpbmdzIjoiOztBQUtBLGtCQVNDO0FBQ0Qsb0JBS0M7QUFoQkQsa0VBQWdFO0FBQ3pELEtBQUssVUFBVSxHQUFHLENBQ3ZCLEdBQStCLEVBQy9CLEdBQW1CO0lBRW5CLE9BQU8sSUFBQSwrQkFBZSxFQUNwQixHQUFHLEVBQ0gsR0FBRyxFQUNILEdBQUcsQ0FBQyxLQUFLLENBQUMsSUFBSSxLQUFLLFNBQVMsQ0FBQyxDQUFDLENBQUMsU0FBUyxDQUFDLENBQUMsQ0FBQyxNQUFNLENBQ2xELENBQUE7QUFDSCxDQUFDO0FBQ00sS0FBSyxVQUFVLElBQUksQ0FDeEIsR0FBK0IsRUFDL0IsR0FBbUI7SUFFbkIsT0FBTyxJQUFBLCtCQUFlLEVBQUMsR0FBRyxFQUFFLEdBQUcsRUFBRSxNQUFNLENBQUMsQ0FBQTtBQUMxQyxDQUFDIn0=