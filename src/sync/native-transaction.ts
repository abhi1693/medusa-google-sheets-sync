import { randomUUID } from "node:crypto"
import type {
  Context,
  IEventBusModuleService,
  MedusaContainer,
} from "@medusajs/framework/types"
import {
  ContainerRegistrationKeys,
  MedusaServiceModelObjectsSymbol,
  MessageAggregator,
  Modules,
  mikroOrmCreateConnection,
  toMikroOrmEntities,
} from "@medusajs/framework/utils"
import { MedusaModule } from "@medusajs/framework/modules-sdk"
import {
  type EntityManager,
  IsolationLevel,
} from "@medusajs/framework/mikro-orm/core"

// Supply the native public service methods with a transaction manager containing
// their own model metadata. The framework normally creates a fresh manager for
// each individual call. No model writes or schema management take place here.
const managers = new WeakMap<object, Promise<EntityManager>>()
async function ownerManager(
  scope: MedusaContainer,
  owner: "pricing" | "inventory"
) {
  const service = scope.resolve(owner)
  const options = MedusaModule.getModuleResolutions(owner)?.options
  if (options?.manager) return options.manager as EntityManager
  let pending = managers.get(service)
  if (!pending) {
    const models = (
      service.constructor as unknown as {
        [MedusaServiceModelObjectsSymbol]: Record<string, unknown>
      }
    )[MedusaServiceModelObjectsSymbol]
    if (!models)
      throw Error(
        "The configured commerce module does not expose local transaction metadata."
      )
    const database = options?.database ?? {
      connection: scope.resolve(ContainerRegistrationKeys.PG_CONNECTION),
    }
    pending = mikroOrmCreateConnection(
      database,
      toMikroOrmEntities(Object.values(models)),
      __dirname
    ).then((orm) => orm.em)
    managers.set(service, pending)
    pending.catch(() => managers.delete(service))
  }
  return pending
}
export async function nativeTransaction<T>(
  scope: MedusaContainer,
  owner: "pricing" | "inventory",
  work: (ctx: Context<EntityManager>) => Promise<T>
) {
  const manager = await ownerManager(scope, owner)
  const eventGroupId = randomUUID()
  const bus = scope.resolve<IEventBusModuleService>(Modules.EVENT_BUS)
  const messageAggregator = new MessageAggregator()
  let result: T
  try {
    // A PostgreSQL advisory lock runs inside the locking module's ambient
    // transaction. Fork the owner directly or its models resolve as Locking.
    result = await manager
      .fork({ disableContextResolution: true })
      .transactional(
        async (transactionManager) => {
          const value = await work({
            transactionManager,
            eventGroupId,
            messageAggregator,
          })
          await transactionManager.flush()
          // Native service decorators dispatch immediately available messages.
          // A caller-owned transaction can also produce events at flush time.
          for (const messages of Object.values(messageAggregator.getMessages()))
            await bus.emit(messages, { internal: true })
          messageAggregator.clearMessages()
          return value
        },
        { isolationLevel: IsolationLevel.REPEATABLE_READ }
      )
  } catch (error) {
    await bus.clearGroupedEvents(eventGroupId)
    throw error
  }
  await bus.releaseGroupedEvents(eventGroupId)
  return result
}
