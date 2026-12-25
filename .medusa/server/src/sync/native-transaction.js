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
        // A PostgreSQL advisory lock runs inside the locking module's ambient
        // transaction. Fork the owner directly or its models resolve as Locking.
        result = await manager
            .fork({ disableContextResolution: true })
            .transactional(async (transactionManager) => {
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
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoibmF0aXZlLXRyYW5zYWN0aW9uLmpzIiwic291cmNlcyI6WyIuLi8uLi8uLi8uLi9zcmMvc3luYy9uYXRpdmUtdHJhbnNhY3Rpb24udHMiXSwibmFtZXMiOltdLCJtYXBwaW5ncyI6Ijs7O0FBQUEsNkNBQXdDO0FBTXhDLHFEQU9rQztBQUNsQyxpRUFBOEQ7QUFDOUQsNkRBRzJDO0FBRTNDLGlGQUFpRjtBQUNqRiwrRUFBK0U7QUFDL0UsOEVBQThFO0FBQzlFLE1BQU0sUUFBUSxHQUFHLElBQUksT0FBTyxFQUFrQyxDQUFBO0FBQzlELEtBQUssVUFBVSxZQUFZLENBQ3pCLEtBQXNCLEVBQ3RCLEtBQThCO0lBRTlCLE1BQU0sT0FBTyxHQUFHLEtBQUssQ0FBQyxPQUFPLENBQUMsS0FBSyxDQUFDLENBQUE7SUFDcEMsTUFBTSxPQUFPLEdBQUcsMEJBQVksQ0FBQyxvQkFBb0IsQ0FBQyxLQUFLLENBQUMsRUFBRSxPQUFPLENBQUE7SUFDakUsSUFBSSxPQUFPLEVBQUUsT0FBTztRQUFFLE9BQU8sT0FBTyxDQUFDLE9BQXdCLENBQUE7SUFDN0QsSUFBSSxPQUFPLEdBQUcsUUFBUSxDQUFDLEdBQUcsQ0FBQyxPQUFPLENBQUMsQ0FBQTtJQUNuQyxJQUFJLENBQUMsT0FBTyxFQUFFLENBQUM7UUFDYixNQUFNLE1BQU0sR0FDVixPQUFPLENBQUMsV0FHVCxDQUFDLHVDQUErQixDQUFDLENBQUE7UUFDbEMsSUFBSSxDQUFDLE1BQU07WUFDVCxNQUFNLEtBQUssQ0FDVCw0RUFBNEUsQ0FDN0UsQ0FBQTtRQUNILE1BQU0sUUFBUSxHQUFHLE9BQU8sRUFBRSxRQUFRLElBQUk7WUFDcEMsVUFBVSxFQUFFLEtBQUssQ0FBQyxPQUFPLENBQUMsaUNBQXlCLENBQUMsYUFBYSxDQUFDO1NBQ25FLENBQUE7UUFDRCxPQUFPLEdBQUcsSUFBQSxnQ0FBd0IsRUFDaEMsUUFBUSxFQUNSLElBQUEsMEJBQWtCLEVBQUMsTUFBTSxDQUFDLE1BQU0sQ0FBQyxNQUFNLENBQUMsQ0FBQyxFQUN6QyxTQUFTLENBQ1YsQ0FBQyxJQUFJLENBQUMsQ0FBQyxHQUFHLEVBQUUsRUFBRSxDQUFDLEdBQUcsQ0FBQyxFQUFFLENBQUMsQ0FBQTtRQUN2QixRQUFRLENBQUMsR0FBRyxDQUFDLE9BQU8sRUFBRSxPQUFPLENBQUMsQ0FBQTtRQUM5QixPQUFPLENBQUMsS0FBSyxDQUFDLEdBQUcsRUFBRSxDQUFDLFFBQVEsQ0FBQyxNQUFNLENBQUMsT0FBTyxDQUFDLENBQUMsQ0FBQTtJQUMvQyxDQUFDO0lBQ0QsT0FBTyxPQUFPLENBQUE7QUFDaEIsQ0FBQztBQUNNLEtBQUssNEJBQ1YsS0FBc0IsRUFDdEIsS0FBOEIsRUFDOUIsSUFBaUQ7SUFFakQsTUFBTSxPQUFPLEdBQUcsTUFBTSxZQUFZLENBQUMsS0FBSyxFQUFFLEtBQUssQ0FBQyxDQUFBO0lBQ2hELE1BQU0sWUFBWSxHQUFHLElBQUEsd0JBQVUsR0FBRSxDQUFBO0lBQ2pDLE1BQU0sR0FBRyxHQUFHLEtBQUssQ0FBQyxPQUFPLENBQXlCLGVBQU8sQ0FBQyxTQUFTLENBQUMsQ0FBQTtJQUNwRSxNQUFNLGlCQUFpQixHQUFHLElBQUkseUJBQWlCLEVBQUUsQ0FBQTtJQUNqRCxJQUFJLE1BQVMsQ0FBQTtJQUNiLElBQUksQ0FBQztRQUNILHNFQUFzRTtRQUN0RSx5RUFBeUU7UUFDekUsTUFBTSxHQUFHLE1BQU0sT0FBTzthQUNuQixJQUFJLENBQUMsRUFBRSx3QkFBd0IsRUFBRSxJQUFJLEVBQUUsQ0FBQzthQUN4QyxhQUFhLENBQ1osS0FBSyxFQUFFLGtCQUFrQixFQUFFLEVBQUU7WUFDM0IsTUFBTSxLQUFLLEdBQUcsTUFBTSxJQUFJLENBQUM7Z0JBQ3ZCLGtCQUFrQjtnQkFDbEIsWUFBWTtnQkFDWixpQkFBaUI7YUFDbEIsQ0FBQyxDQUFBO1lBQ0YsTUFBTSxrQkFBa0IsQ0FBQyxLQUFLLEVBQUUsQ0FBQTtZQUNoQyxxRUFBcUU7WUFDckUsb0VBQW9FO1lBQ3BFLEtBQUssTUFBTSxRQUFRLElBQUksTUFBTSxDQUFDLE1BQU0sQ0FBQyxpQkFBaUIsQ0FBQyxXQUFXLEVBQUUsQ0FBQztnQkFDbkUsTUFBTSxHQUFHLENBQUMsSUFBSSxDQUFDLFFBQVEsRUFBRSxFQUFFLFFBQVEsRUFBRSxJQUFJLEVBQUUsQ0FBQyxDQUFBO1lBQzlDLGlCQUFpQixDQUFDLGFBQWEsRUFBRSxDQUFBO1lBQ2pDLE9BQU8sS0FBSyxDQUFBO1FBQ2QsQ0FBQyxFQUNELEVBQUUsY0FBYyxFQUFFLHFCQUFjLENBQUMsZUFBZSxFQUFFLENBQ25ELENBQUE7SUFDTCxDQUFDO0lBQUMsT0FBTyxLQUFLLEVBQUUsQ0FBQztRQUNmLE1BQU0sR0FBRyxDQUFDLGtCQUFrQixDQUFDLFlBQVksQ0FBQyxDQUFBO1FBQzFDLE1BQU0sS0FBSyxDQUFBO0lBQ2IsQ0FBQztJQUNELE1BQU0sR0FBRyxDQUFDLG9CQUFvQixDQUFDLFlBQVksQ0FBQyxDQUFBO0lBQzVDLE9BQU8sTUFBTSxDQUFBO0FBQ2YsQ0FBQyJ9