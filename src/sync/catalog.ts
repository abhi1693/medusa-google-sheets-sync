import type {
  IInventoryService,
  IEventBusModuleService,
  ILockingModule,
  IPricingModuleService,
  MedusaContainer,
} from "@medusajs/framework/types"
import {
  ContainerRegistrationKeys,
  InventoryLevelWorkflowEvents,
  Modules,
} from "@medusajs/framework/utils"
import { nativeTransaction } from "./native-transaction"
import { duplicateSkus, validNumber } from "./grid"
import type { CatalogRow, Field, SyncSettings } from "./types"

interface Variant {
  id: string
  sku: string | null
  product?: { status: string }
  manage_inventory: boolean
  price_set?: {
    id: string
    prices: {
      id: string
      amount: number | string
      price_list_id?: string
      currency_code: string
      rules_count: number
      min_quantity?: number
      max_quantity?: number
    }[]
  }
  inventory_items: {
    inventory_item_id: string
    required_quantity: number
    inventory?: {
      location_levels: {
        id: string
        location_id: string
        updated_at: string | Date
        stocked_quantity: number
      }[]
    }
  }[]
}

export async function catalog(
  container: MedusaContainer,
  options: SyncSettings,
  sku?: string
) {
  const query = container.resolve(ContainerRegistrationKeys.QUERY)
  const variants: Variant[] = []
  const take = 200
  for (let skip = 0; ; skip += take) {
    const { data } = await query.graph({
      entity: "product_variant",
      filters: sku === undefined ? {} : { sku },
      fields: [
        "id",
        "sku",
        "manage_inventory",
        "product.status",
        "price_set.id",
        "price_set.prices.id",
        "price_set.prices.amount",
        "price_set.prices.price_list_id",
        "price_set.prices.currency_code",
        "price_set.prices.min_quantity",
        "price_set.prices.max_quantity",
        "price_set.prices.rules_count",
        "inventory_items.inventory_item_id",
        "inventory_items.required_quantity",
        "inventory_items.inventory.location_levels.id",
        "inventory_items.inventory.location_levels.location_id",
        "inventory_items.inventory.location_levels.stocked_quantity",
        "inventory_items.inventory.location_levels.updated_at",
      ],
      pagination: { skip, take, order: { id: "ASC" } },
    })
    variants.push(...(data as unknown as Variant[]))
    if (data.length < take) break
  }
  const itemUsage = new Map<string, number>()
  for (const v of variants)
    for (const i of v.inventory_items || [])
      itemUsage.set(
        i.inventory_item_id,
        (itemUsage.get(i.inventory_item_id) || 0) + 1
      )
  if (sku !== undefined && itemUsage.size) {
    const { data } = await query.graph({
      entity: "product_variant_inventory_item",
      fields: ["inventory_item_id", "variant_id"],
      filters: { inventory_item_id: Array.from(itemUsage.keys()) },
    })
    itemUsage.clear()
    for (const link of data)
      itemUsage.set(
        link.inventory_item_id,
        (itemUsage.get(link.inventory_item_id) || 0) + 1
      )
  }
  const rows: CatalogRow[] = []
  for (const v of variants) {
    if (!v.sku) continue
    const prices = (v.price_set?.prices || []).filter(
      (p) =>
        p.currency_code === options.currencyCode &&
        !p.price_list_id &&
        Number(p.rules_count) === 0 &&
        p.min_quantity == null &&
        p.max_quantity == null
    )
    const price = prices.length === 1 ? prices[0] : undefined
    const link =
      v.inventory_items?.length === 1 ? v.inventory_items[0] : undefined
    const level =
      v.manage_inventory &&
      link &&
      Number(link.required_quantity) === 1 &&
      itemUsage.get(link.inventory_item_id) === 1
        ? link.inventory?.location_levels.find(
            (l) => l.location_id === options.locationId
          )
        : undefined
    rows.push({
      sku: v.sku,
      variantId: v.id,
      published: v.product?.status === "published",
      priceId: price?.id || "",
      priceSetId: v.price_set?.id || "",
      price: price ? Number(price.amount) : null,
      itemId: level && link ? link.inventory_item_id : "",
      levelId: level?.id || "",
      stockVersion: level?.updated_at
        ? new Date(level.updated_at).toISOString()
        : undefined,
      qty: level ? Number(level.stocked_quantity) : null,
    })
  }
  if (duplicateSkus(rows).size)
    throw Error(
      "Duplicate variant SKUs in the store. Resolve them before syncing."
    )
  return rows.sort((a, b) => a.sku.localeCompare(b.sku))
}

export class Conflict extends Error {}

export async function applyValue(
  container: MedusaContainer,
  config: SyncSettings,
  baseline: CatalogRow,
  current: CatalogRow,
  field: Field,
  value: number,
  observedSince: string | null
) {
  const owner = field === "price" ? Modules.PRICING : Modules.INVENTORY
  async function checkMapping() {
    const [fresh] = await catalog(container, config, baseline.sku)
    if (
      !fresh ||
      fresh.variantId !== baseline.variantId ||
      current.variantId !== fresh.variantId
    )
      throw new Conflict("SKU removed or reassigned to another variant.")
    const sameMapping =
      field === "price"
        ? fresh.priceId &&
          fresh.priceId === baseline.priceId &&
          fresh.priceSetId === baseline.priceSetId
        : fresh.levelId &&
          fresh.levelId === baseline.levelId &&
          fresh.itemId === baseline.itemId
    if (!sameMapping)
      throw new Conflict(
        field === "price"
          ? "Base price mapping is missing or changed."
          : "Stock must map to one unshared item at the configured location."
      )
  }
  if (
    !validNumber(field, value, config.currencyDigits) &&
    !(field === "price" && value === 0 && current.price === 0)
  )
    throw new Conflict("Invalid value.")
  async function write() {
    try {
      return await nativeTransaction(container, owner, async (ctx) => {
        await checkMapping()
        if (field === "price") {
          const pricing = container.resolve<IPricingModuleService>(
            Modules.PRICING
          )
          const [price] = await pricing.listPrices(
            { id: [baseline.priceId], price_set_id: [baseline.priceSetId] },
            {},
            ctx
          )
          if (!price) throw new Conflict("Base price mapping changed.")
          if (Number(price.amount) === value) return
          if (Number(price.amount) !== baseline.price || value === 0)
            throw new Conflict(
              "The store price changed. Review the current price."
            )
          await pricing.addPrices(
            {
              priceSetId: baseline.priceSetId,
              prices: [
                {
                  id: baseline.priceId,
                  currency_code: config.currencyCode,
                  amount: value,
                },
              ],
            },
            ctx
          )
          await ctx.transactionManager!.flush()
          await checkMapping()
          return
        }
        const inventory = container.resolve<IInventoryService>(
          Modules.INVENTORY
        )
        const level = await inventory.retrieveInventoryLevelByItemAndLocation(
          baseline.itemId,
          config.locationId,
          ctx
        )
        if (level.id !== baseline.levelId)
          throw new Conflict("Stock location mapping changed.")
        if (value < Number(level.reserved_quantity))
          throw new Conflict("The total is below current reservations.")
        const version = new Date(level.updated_at).toISOString()
        if (Number(level.stocked_quantity) === value) return version
        const moved = baseline.stockVersion
          ? version !== baseline.stockVersion
          : !observedSince || Date.parse(version) >= Date.parse(observedSince)
        if (Number(level.stocked_quantity) !== baseline.qty || moved)
          throw new Conflict(
            "Inventory moved while this sheet edit was being detected. Review the count."
          )
        await inventory.updateInventoryLevels(
          {
            inventory_item_id: baseline.itemId,
            location_id: config.locationId,
            stocked_quantity: value,
          },
          ctx
        )
        // The module can serialize its DTO before MikroORM flushes onUpdate
        // timestamps. A fresh read inside the same transaction acknowledges
        // exactly the version written by this import.
        await ctx.transactionManager!.flush()
        const [updated] = await inventory.listInventoryLevels(
          { id: level.id },
          { options: { refresh: true } },
          ctx
        )
        await checkMapping()
        await container
          .resolve<IEventBusModuleService>(Modules.EVENT_BUS)
          .emit({
            name: InventoryLevelWorkflowEvents.UPDATED,
            data: { id: level.id },
            metadata: { eventGroupId: ctx.eventGroupId },
          })
        return new Date(updated.updated_at).toISOString()
      })
    } catch (error) {
      if (["40001", "40P01"].includes((error as { code?: string }).code || ""))
        throw new Conflict(
          "The store changed during this edit. Review the current value."
        )
      throw error
    }
  }
  if (field === "price") return write()
  return container
    .resolve<ILockingModule>(Modules.LOCKING)
    .execute([baseline.itemId], write)
}
