"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.Conflict = void 0;
exports.catalog = catalog;
exports.applyValue = applyValue;
const utils_1 = require("@medusajs/framework/utils");
const native_transaction_1 = require("./native-transaction");
const grid_1 = require("./grid");
async function catalog(container, options, sku) {
    const query = container.resolve(utils_1.ContainerRegistrationKeys.QUERY);
    const variants = [];
    const take = 200;
    for (let skip = 0;; skip += take) {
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
        });
        variants.push(...data);
        if (data.length < take)
            break;
    }
    const itemUsage = new Map();
    for (const v of variants)
        for (const i of v.inventory_items || [])
            itemUsage.set(i.inventory_item_id, (itemUsage.get(i.inventory_item_id) || 0) + 1);
    if (sku !== undefined && itemUsage.size) {
        const { data } = await query.graph({
            entity: "product_variant_inventory_item",
            fields: ["inventory_item_id", "variant_id"],
            filters: { inventory_item_id: Array.from(itemUsage.keys()) },
        });
        itemUsage.clear();
        for (const link of data)
            itemUsage.set(link.inventory_item_id, (itemUsage.get(link.inventory_item_id) || 0) + 1);
    }
    const rows = [];
    for (const v of variants) {
        if (!v.sku)
            continue;
        const prices = (v.price_set?.prices || []).filter((p) => p.currency_code === options.currencyCode &&
            !p.price_list_id &&
            Number(p.rules_count) === 0 &&
            p.min_quantity == null &&
            p.max_quantity == null);
        const price = prices.length === 1 ? prices[0] : undefined;
        const link = v.inventory_items?.length === 1 ? v.inventory_items[0] : undefined;
        const level = v.manage_inventory &&
            link &&
            Number(link.required_quantity) === 1 &&
            itemUsage.get(link.inventory_item_id) === 1
            ? link.inventory?.location_levels.find((l) => l.location_id === options.locationId)
            : undefined;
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
        });
    }
    if ((0, grid_1.duplicateSkus)(rows).size)
        throw Error("Duplicate variant SKUs in the store. Resolve them before syncing.");
    return rows.sort((a, b) => a.sku.localeCompare(b.sku));
}
class Conflict extends Error {
}
exports.Conflict = Conflict;
async function applyValue(container, config, baseline, current, field, value, observedSince) {
    const owner = field === "price" ? utils_1.Modules.PRICING : utils_1.Modules.INVENTORY;
    async function checkMapping() {
        const [fresh] = await catalog(container, config, baseline.sku);
        if (!fresh ||
            fresh.variantId !== baseline.variantId ||
            current.variantId !== fresh.variantId)
            throw new Conflict("SKU removed or reassigned to another variant.");
        const sameMapping = field === "price"
            ? fresh.priceId &&
                fresh.priceId === baseline.priceId &&
                fresh.priceSetId === baseline.priceSetId
            : fresh.levelId &&
                fresh.levelId === baseline.levelId &&
                fresh.itemId === baseline.itemId;
        if (!sameMapping)
            throw new Conflict(field === "price"
                ? "Base price mapping is missing or changed."
                : "Stock must map to one unshared item at the configured location.");
    }
    if (!(0, grid_1.validNumber)(field, value, config.currencyDigits) &&
        !(field === "price" && value === 0 && current.price === 0))
        throw new Conflict("Invalid value.");
    async function write() {
        try {
            return await (0, native_transaction_1.nativeTransaction)(container, owner, async (ctx) => {
                await checkMapping();
                if (field === "price") {
                    const pricing = container.resolve(utils_1.Modules.PRICING);
                    const [price] = await pricing.listPrices({ id: [baseline.priceId], price_set_id: [baseline.priceSetId] }, {}, ctx);
                    if (!price)
                        throw new Conflict("Base price mapping changed.");
                    if (Number(price.amount) === value)
                        return;
                    if (Number(price.amount) !== baseline.price || value === 0)
                        throw new Conflict("The store price changed. Review the current price.");
                    await pricing.addPrices({
                        priceSetId: baseline.priceSetId,
                        prices: [
                            {
                                id: baseline.priceId,
                                currency_code: config.currencyCode,
                                amount: value,
                            },
                        ],
                    }, ctx);
                    await ctx.transactionManager.flush();
                    await checkMapping();
                    return;
                }
                const inventory = container.resolve(utils_1.Modules.INVENTORY);
                const level = await inventory.retrieveInventoryLevelByItemAndLocation(baseline.itemId, config.locationId, ctx);
                if (level.id !== baseline.levelId)
                    throw new Conflict("Stock location mapping changed.");
                if (value < Number(level.reserved_quantity))
                    throw new Conflict("The total is below current reservations.");
                const version = new Date(level.updated_at).toISOString();
                if (Number(level.stocked_quantity) === value)
                    return version;
                const moved = baseline.stockVersion
                    ? version !== baseline.stockVersion
                    : !observedSince || Date.parse(version) >= Date.parse(observedSince);
                if (Number(level.stocked_quantity) !== baseline.qty || moved)
                    throw new Conflict("Inventory moved while this sheet edit was being detected. Review the count.");
                await inventory.updateInventoryLevels({
                    inventory_item_id: baseline.itemId,
                    location_id: config.locationId,
                    stocked_quantity: value,
                }, ctx);
                // The module can serialize its DTO before MikroORM flushes onUpdate
                // timestamps. A fresh read inside the same transaction acknowledges
                // exactly the version written by this import.
                await ctx.transactionManager.flush();
                const [updated] = await inventory.listInventoryLevels({ id: level.id }, { options: { refresh: true } }, ctx);
                await checkMapping();
                await container
                    .resolve(utils_1.Modules.EVENT_BUS)
                    .emit({
                    name: utils_1.InventoryLevelWorkflowEvents.UPDATED,
                    data: { id: level.id },
                    metadata: { eventGroupId: ctx.eventGroupId },
                });
                return new Date(updated.updated_at).toISOString();
            });
        }
        catch (error) {
            if (["40001", "40P01"].includes(error.code || ""))
                throw new Conflict("The store changed during this edit. Review the current value.");
            throw error;
        }
    }
    if (field === "price")
        return write();
    return container
        .resolve(utils_1.Modules.LOCKING)
        .execute([baseline.itemId], write);
}
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoiY2F0YWxvZy5qcyIsInNvdXJjZVJvb3QiOiIiLCJzb3VyY2VzIjpbIi4uLy4uLy4uLy4uL3NyYy9zeW5jL2NhdGFsb2cudHMiXSwibmFtZXMiOltdLCJtYXBwaW5ncyI6Ijs7O0FBK0NBLDBCQW9HQztBQUlELGdDQXNJQztBQXRSRCxxREFJa0M7QUFDbEMsNkRBQXdEO0FBQ3hELGlDQUFtRDtBQWtDNUMsS0FBSyxVQUFVLE9BQU8sQ0FDM0IsU0FBMEIsRUFDMUIsT0FBcUIsRUFDckIsR0FBWTtJQUVaLE1BQU0sS0FBSyxHQUFHLFNBQVMsQ0FBQyxPQUFPLENBQUMsaUNBQXlCLENBQUMsS0FBSyxDQUFDLENBQUE7SUFDaEUsTUFBTSxRQUFRLEdBQWMsRUFBRSxDQUFBO0lBQzlCLE1BQU0sSUFBSSxHQUFHLEdBQUcsQ0FBQTtJQUNoQixLQUFLLElBQUksSUFBSSxHQUFHLENBQUMsR0FBSSxJQUFJLElBQUksSUFBSSxFQUFFLENBQUM7UUFDbEMsTUFBTSxFQUFFLElBQUksRUFBRSxHQUFHLE1BQU0sS0FBSyxDQUFDLEtBQUssQ0FBQztZQUNqQyxNQUFNLEVBQUUsaUJBQWlCO1lBQ3pCLE9BQU8sRUFBRSxHQUFHLEtBQUssU0FBUyxDQUFDLENBQUMsQ0FBQyxFQUFFLENBQUMsQ0FBQyxDQUFDLEVBQUUsR0FBRyxFQUFFO1lBQ3pDLE1BQU0sRUFBRTtnQkFDTixJQUFJO2dCQUNKLEtBQUs7Z0JBQ0wsa0JBQWtCO2dCQUNsQixnQkFBZ0I7Z0JBQ2hCLGNBQWM7Z0JBQ2QscUJBQXFCO2dCQUNyQix5QkFBeUI7Z0JBQ3pCLGdDQUFnQztnQkFDaEMsZ0NBQWdDO2dCQUNoQywrQkFBK0I7Z0JBQy9CLCtCQUErQjtnQkFDL0IsOEJBQThCO2dCQUM5QixtQ0FBbUM7Z0JBQ25DLG1DQUFtQztnQkFDbkMsOENBQThDO2dCQUM5Qyx1REFBdUQ7Z0JBQ3ZELDREQUE0RDtnQkFDNUQsc0RBQXNEO2FBQ3ZEO1lBQ0QsVUFBVSxFQUFFLEVBQUUsSUFBSSxFQUFFLElBQUksRUFBRSxLQUFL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