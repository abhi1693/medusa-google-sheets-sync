"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.config = void 0;
exports.default = edited;
const service_1 = require("../sync/service");
async function edited({ container, event, }) {
    await (0, service_1.synchronize)(container, "reconcile", undefined, {
        notificationId: event.data.id,
    });
}
exports.config = { event: "google-sheets-sync.edited" };
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoiZ29vZ2xlLXNoZWV0LWVkaXRlZC5qcyIsInNvdXJjZXMiOlsiLi4vLi4vLi4vLi4vc3JjL3N1YnNjcmliZXJzL2dvb2dsZS1zaGVldC1lZGl0ZWQudHMiXSwibmFtZXMiOltdLCJtYXBwaW5ncyI6Ijs7OztBQUNBLDZDQUE2QztBQUM5QixLQUFLLGlCQUFpQixFQUNuQyxTQUFTLEVBQ1QsS0FBSyxHQUMwQjtJQUMvQixNQUFNLElBQUEscUJBQVcsRUFBQyxTQUFTLEVBQUUsV0FBVyxFQUFFLFNBQVMsRUFBRTtRQUNuRCxjQUFjLEVBQUUsS0FBSyxDQUFDLElBQUksQ0FBQyxFQUFFO0tBQzlCLENBQUMsQ0FBQTtBQUNKLENBQUM7QUFDWSxRQUFBLE1BQU0sR0FBcUIsRUFBRSxLQUFLLEVBQUUsMkJBQTJCLEVBQUUsQ0FBQSJ9