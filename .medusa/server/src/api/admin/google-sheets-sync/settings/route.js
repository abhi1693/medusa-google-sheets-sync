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
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoicm91dGUuanMiLCJzb3VyY2VzIjpbIi4uLy4uLy4uLy4uLy4uLy4uLy4uL3NyYy9hcGkvYWRtaW4vZ29vZ2xlLXNoZWV0cy1zeW5jL3NldHRpbmdzL3JvdXRlLnRzIl0sIm5hbWVzIjpbXSwibWFwcGluZ3MiOiI7Ozs7QUFJQSxrRUFBZ0U7QUFDekQsS0FBSyxjQUNWLEdBQStCLEVBQy9CLEdBQW1CO0lBRW5CLE9BQU8sSUFBQSwrQkFBZSxFQUNwQixHQUFHLEVBQ0gsR0FBRyxFQUNILEdBQUcsQ0FBQyxLQUFLLENBQUMsSUFBSSxLQUFLLFNBQVMsQ0FBQyxDQUFDLENBQUMsU0FBUyxDQUFDLENBQUMsQ0FBQyxNQUFNLENBQ2xELENBQUE7QUFDSCxDQUFDO0FBQ00sS0FBSyxlQUNWLEdBQStCLEVBQy9CLEdBQW1CO0lBRW5CLE9BQU8sSUFBQSwrQkFBZSxFQUFDLEdBQUcsRUFBRSxHQUFHLEVBQUUsTUFBTSxDQUFDLENBQUE7QUFDMUMsQ0FBQyJ9