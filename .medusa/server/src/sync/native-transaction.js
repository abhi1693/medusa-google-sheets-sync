"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.nativeTransaction = nativeTransaction;
const node_crypto_1 = require("node:crypto");
const utils_1 = require("@medusajs/framework/utils");
const modules_sdk_1 = require("@medusajs/framework/modules-sdk");
const core_1 = require("@medusajs/framework/mikro-orm/core");
// Supply the native public service methods with a transaction manager containing
// their own model metadata. The framework normally creates a fresh manager for
// each individual call. No model writes or schema management take place here.
const managers = new WeakMap();
async function ownerManager(scope, owner) {
    const service = scope.resolve(owner);
    const options = modules_sdk_1.MedusaModule.getModuleResolutions(owner)?.options;
    if (options?.manager)
        return options.manager;
    let pending = managers.get(service);
    if (!pending) {
        const models = service.constructor[utils_1.MedusaServiceModelObjectsSymbol];
        if (!models)
            throw Error("The configured commerce module does not expose local transaction metadata.");
        const database = options?.database ?? {
            connection: scope.resolve(utils_1.ContainerRegistrationKeys.PG_CONNECTION),
        };
        pending = (0, utils_1.mikroOrmCreateConnection)(database, (0, utils_1.toMikroOrmEntities)(Object.values(models)), __dirname).then((orm) => orm.em);
        managers.set(service, pending);
        pending.catch(() => managers.delete(service));
    }
    return pending;
}
async function nativeTransaction(scope, owner, work) {
    const manager = await ownerManager(scope, owner);
    const eventGroupId = (0, node_crypto_1.randomUUID)();
    const bus = scope.resolve(utils_1.Modules.EVENT_BUS);
    const messageAggregator = new utils_1.MessageAggregator();
    let result;
    try {
        result = await manager.fork().transactional(async (transactionManager) => {
            const value = await work({
                transactionManager,
                eventGroupId,
                messageAggregator,
            });
            await transactionManager.flush();
            // Native service decorators dispatch immediately available messages.
            // A caller-owned transaction can also produce events at flush time.
            for (const messages of Object.values(messageAggregator.getMessages()))
                await bus.emit(messages, { internal: true });
            messageAggregator.clearMessages();
            return value;
        }, { isolationLevel: core_1.IsolationLevel.REPEATABLE_READ });
    }
    catch (error) {
        await bus.clearGroupedEvents(eventGroupId);
        throw error;
    }
    await bus.releaseGroupedEvents(eventGroupId);
    return result;
}
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoibmF0aXZlLXRyYW5zYWN0aW9uLmpzIiwic291cmNlUm9vdCI6IiIsInNvdXJjZXMiOlsiLi4vLi4vLi4vLi4vc3JjL3N5bmMvbmF0aXZlLXRyYW5zYWN0aW9uLnRzIl0sIm5hbWVzIjpbXSwibWFwcGluZ3MiOiI7O0FBdURBLDhDQWtDQztBQXpGRCw2Q0FBd0M7QUFNeEMscURBT2tDO0FBQ2xDLGlFQUE4RDtBQUM5RCw2REFHMkM7QUFFM0MsaUZBQWlGO0FBQ2pGLCtFQUErRTtBQUMvRSw4RUFBOEU7QUFDOUUsTUFBTSxRQUFRLEdBQUcsSUFBSSxPQUFPLEVBQWtDLENBQUE7QUFDOUQsS0FBSyxVQUFVLFlBQVksQ0FDekIsS0FBc0IsRUFDdEIsS0FBOEI7SUFFOUIsTUFBTSxPQUFPLEdBQUcsS0FBSyxDQUFDLE9BQU8sQ0FBQyxLQUFLLENBQUMsQ0FBQTtJQUNwQyxNQUFNLE9BQU8sR0FBRywwQkFBWSxDQUFDLG9CQUFvQixDQUFDLEtBQUssQ0FBQyxFQUFFLE9BQU8sQ0FBQTtJQUNqRSxJQUFJLE9BQU8sRUFBRSxPQUFPO1FBQUUsT0FBTyxPQUFPLENBQUMsT0FBd0IsQ0FBQTtJQUM3RCxJQUFJLE9BQU8sR0FBRyxRQUFRLENBQUMsR0FBRyxDQUFDLE9BQU8sQ0FBQyxDQUFBO0lBQ25DLElBQUksQ0FBQyxPQUFPLEVBQUUsQ0FBQztRQUNiLE1BQU0sTUFBTSxHQUNWLE9BQU8sQ0FBQyxXQUdULENBQUMsdUNBQStCLENBQUMsQ0FBQTtRQUNsQyxJQUFJLENBQUMsTUFBTTtZQUNULE1BQU0sS0FBSyxDQUNULDRFQUE0RSxDQUM3RSxDQUFBO1FBQ0gsTUFBTSxRQUFRLEdBQUcsT0FBTyxFQUFFLFFBQVEsSUFBSTtZQUNwQyxVQUFVLEVBQUUsS0FBSyxDQUFDLE9BQU8sQ0FBQyxpQ0FBeUIsQ0FBQyxhQUFhLENBQUM7U0FDbkUsQ0FBQTtRQUNELE9BQU8sR0FBRyxJQUFBLGdDQUF3QixFQUNoQyxRQUFRLEVBQ1IsSUFBQSwwQkFBa0IsRUFBQyxNQUFNLENBQUMsTUFBTSxDQUFDLE1BQU0sQ0FBQyxDQUFDLEVBQ3pDLFNBQVMsQ0FDVixDQUFDLElBQUksQ0FBQyxDQUFDLEdBQUcsRUFBRSxFQUFFLENBQUMsR0FBRyxDQUFDLEVBQUUsQ0FBQyxDQUFBO1FBQ3ZCLFFBQVEsQ0FBQyxHQUFHLENBQUMsT0FBTyxFQUFFLE9BQU8sQ0FBQyxDQUFBO1FBQzlCLE9BQU8sQ0FBQyxLQUFLLENBQUMsR0FBRyxFQUFFLENBQUMsUUFBUSxDQUFDLE1BQU0sQ0FBQyxPQUFPLENBQUMsQ0FBQyxDQUFBO0lBQy9DLENBQUM7SUFDRCxPQUFPLE9BQU8sQ0FBQTtBQUNoQixDQUFDO0FBQ00sS0FBSyxVQUFVLGlCQUFpQixDQUNyQyxLQUFzQixFQUN0QixLQUE4QixFQUM5QixJQUFpRDtJQUVqRCxNQUFNLE9BQU8sR0FBRyxNQUFNLFlBQVksQ0FBQyxLQUFLLEVBQUUsS0FBSyxDQUFDLENBQUE7SUFDaEQsTUFBTSxZQUFZLEdBQUcsSUFBQSx3QkFBVSxHQUFFLENBQUE7SUFDakMsTUFBTSxHQUFHLEdBQUcsS0FBSyxDQUFDLE9BQU8sQ0FBeUIsZUFBTyxDQUFDLFNBQVMsQ0FBQyxDQUFBO0lBQ3BFLE1BQU0saUJBQWlCLEdBQUcsSUFBSSx5QkFBaUIsRUFBRSxDQUFBO0lBQ2pELElBQUksTUFBUyxDQUFBO0lBQ2IsSUFBSSxDQUFDO1FBQ0gsTUFBTSxHQUFHLE1BQU0sT0FBTyxDQUFDLElBQUksRUFBRSxDQUFDLGFBQWEsQ0FDekMsS0FBSyxFQUFFLGtCQUFrQixFQUFFLEVBQUU7WUFDM0IsTUFBTSxLQUFLLEdBQUcsTUFBTSxJQUFJLENBQUM7Z0JBQ3ZCLGtCQUFrQjtnQkFDbEIsWUFBWTtnQkFDWixpQkFBaUI7YUFDbEIsQ0FBQyxDQUFBO1lBQ0YsTUFBTSxrQkFBa0IsQ0FBQyxLQUFLLEVBQUUsQ0FBQTtZQUNoQyxxRUFBcUU7WUFDckUsb0VBQW9FO1lBQ3BFLEtBQUssTUFBTSxRQUFRLElBQUksTUFBTSxDQUFDLE1BQU0sQ0FBQyxpQkFBaUIsQ0FBQyxXQUFXLEVBQUUsQ0FBQztnQkFDbkUsTUFBTSxHQUFHLENBQUMsSUFBSSxDQUFDLFFBQVEsRUFBRSxFQUFFLFFBQVEsRUFBRSxJQUFJLEVBQUUsQ0FBQyxDQUFBO1lBQzlDLGlCQUFpQixDQUFDLGFBQWEsRUFBRSxDQUFBO1lBQ2pDLE9BQU8sS0FBSyxDQUFBO1FBQ2QsQ0FBQyxFQUNELEVBQUUsY0FBYyxFQUFFLHFCQUFjLENBQUMsZUFBZSxFQUFFLENBQ25ELENBQUE7SUFDSCxDQUFDO0lBQUMsT0FBTyxLQUFLLEVBQUUsQ0FBQztRQUNmLE1BQU0sR0FBRyxDQUFDLGtCQUFrQixDQUFDLFlBQVksQ0FBQyxDQUFBO1FBQzFDLE1BQU0sS0FBSyxDQUFBO0lBQ2IsQ0FBQztJQUNELE1BQU0sR0FBRyxDQUFDLG9CQUFvQixDQUFDLFlBQVksQ0FBQyxDQUFBO0lBQzVDLE9BQU8sTUFBTSxDQUFBO0FBQ2YsQ0FBQyJ9