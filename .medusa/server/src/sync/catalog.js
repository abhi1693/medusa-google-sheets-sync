"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.Conflict = void 0;
exports.catalog = catalog;
exports.stockMappingProblem = stockMappingProblem;
exports.applyValue = applyValue;
const utils_1 = require("@medusajs/framework/utils");
const native_transaction_1 = require("./native-transaction");
const grid_1 = require("./grid");
function isBasePrice(price) {
    return (!price.price_list_id &&
        Number(price.rules_count) === 0 &&
        price.min_quantity == null &&
        price.max_quantity == null);
}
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
        const prices = (v.price_set?.prices || []).filter((p) => p.currency_code === options.currencyCode && isBasePrice(p));
        const price = prices.length === 1 ? prices[0] : undefined;
        const link = v.inventory_items?.length === 1 ? v.inventory_items[0] : undefined;
        const levels = link?.inventory?.location_levels?.filter((l) => l.location_id === options.locationId) ?? [];
        const usage = link && itemUsage.get(link.inventory_item_id);
        let stockProblem;
        if (!v.manage_inventory)
            stockProblem = "Inventory tracking is disabled for this variant.";
        else if (!v.inventory_items?.length)
            stockProblem = "No inventory item is linked to this variant.";
        else if (!link)
            stockProblem = "Multiple inventory items are linked to this variant.";
        else if (Number(link.required_quantity) !== 1)
            stockProblem = "Stock sync requires one unit per variant.";
        else if (!usage)
            stockProblem = "Could not verify the inventory item link.";
        else if (usage > 1)
            stockProblem = "This inventory item is shared by multiple variants.";
        else if (!levels.length)
            stockProblem = "No stock level exists at the configured location.";
        else if (levels.length > 1)
            stockProblem = "Multiple stock levels exist at the configured location.";
        const level = stockProblem ? undefined : levels[0];
        rows.push({
            sku: v.sku,
            ...(stockProblem ? { stockProblem } : {}),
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
function stockMappingProblem(before, current) {
    if (current.stockProblem)
        return current.stockProblem;
    if (!current.itemId || !current.levelId)
        return "Could not verify the inventory item and stock level at the configured location.";
    if (!before.itemId || !before.levelId)
        return "Medusa has a stock level, but the plugin has no saved inventory mapping. Review the sync settings.";
    if (before.itemId !== current.itemId)
        return "The linked inventory item has changed since the last sync.";
    if (before.levelId !== current.levelId)
        return "The stock level at the configured location has changed since the last sync.";
}
class Conflict extends Error {
}
exports.Conflict = Conflict;
async function applyValue(container, config, baseline, current, field, value, observedSince) {
    const owner = field === "price" ? utils_1.Modules.PRICING : utils_1.Modules.INVENTORY;
    const creating = field === "price" && current.price === null && !current.priceId;
    async function checkMapping() {
        const [fresh] = await catalog(container, config, baseline.sku);
        if (!fresh ||
            fresh.variantId !== baseline.variantId ||
            current.variantId !== fresh.variantId)
            throw new Conflict("SKU removed or reassigned to another variant.");
        if (field === "qty") {
            const problem = stockMappingProblem(baseline, fresh);
            if (problem)
                throw new Conflict(problem);
        }
        else if (!fresh.priceSetId ||
            fresh.priceSetId !== baseline.priceSetId ||
            (creating
                ? !!fresh.priceId
                : !fresh.priceId || fresh.priceId !== baseline.priceId))
            throw new Conflict("Base price mapping is missing or changed.");
    }
    if (!(0, grid_1.validNumber)(field, value, config.currencyDigits) &&
        !(field === "price" && value === 0 && current.price === 0))
        throw new Conflict("Invalid value.");
    async function write() {
        return (0, native_transaction_1.nativeTransaction)(container, owner, async (ctx) => {
            await checkMapping();
            if (field === "price") {
                const pricing = container.resolve(utils_1.Modules.PRICING);
                const basePrices = async () => (await pricing.listPrices({
                    price_set_id: [baseline.priceSetId],
                    currency_code: [config.currencyCode],
                }, { take: null }, ctx)).filter(isBasePrice);
                const prices = await basePrices();
                if (prices.length > 1)
                    throw new Conflict("Multiple base prices exist for this currency.");
                const [price] = prices;
                if (creating ? !!price : !price || price.id !== baseline.priceId)
                    throw new Conflict("Base price mapping changed.");
                if (price && Number(price.amount) === value)
                    return price.id;
                if ((price && Number(price.amount) !== baseline.price) || value === 0)
                    throw new Conflict("The store price changed. Review the current price.");
                await pricing.addPrices({
                    priceSetId: baseline.priceSetId,
                    prices: [
                        {
                            ...(creating ? {} : { id: baseline.priceId }),
                            currency_code: config.currencyCode,
                            amount: value,
                        },
                    ],
                }, ctx);
                await ctx.transactionManager.flush();
                await checkMapping();
                if (!creating)
                    return baseline.priceId;
                const created = await basePrices();
                if (created.length !== 1 || Number(created[0].amount) !== value)
                    throw new Conflict("Could not verify the new base price.");
                return created[0].id;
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
            await container.resolve(utils_1.Modules.EVENT_BUS).emit({
                name: utils_1.InventoryLevelWorkflowEvents.UPDATED,
                data: { id: level.id },
                metadata: { eventGroupId: ctx.eventGroupId },
            });
            return new Date(updated.updated_at).toISOString();
        });
    }
    if (field === "price") {
        const priceId = await write();
        current.priceId = priceId;
        return;
    }
    return container
        .resolve(utils_1.Modules.LOCKING)
        .execute([baseline.itemId], write);
}
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoiY2F0YWxvZy5qcyIsInNvdXJjZVJvb3QiOiIiLCJzb3VyY2VzIjpbIi4uLy4uLy4uLy4uL3NyYy9zeW5jL2NhdGFsb2cudHMiXSwibmFtZXMiOltdLCJtYXBwaW5ncyI6Ijs7O0FBNkRBLDBCQTZHQztBQUVELGtEQVVDO0FBSUQsZ0NBNElDO0FBL1RELHFEQUlrQztBQUNsQyw2REFBd0Q7QUFDeEQsaUNBQW1EO0FBa0NuRCxTQUFTLFdBQVcsQ0FBQyxLQUtwQjtJQUNDLE9BQU8sQ0FDTCxDQUFDLEtBQUssQ0FBQyxhQUFhO1FBQ3BCLE1BQU0sQ0FBQyxLQUFLLENBQUMsV0FBVyxDQUFDLEtBQUssQ0FBQztRQUMvQixLQUFLLENBQUMsWUFBWSxJQUFJLElBQUk7UUFDMUIsS0FBSyxDQUFDLFlBQVksSUFBSSxJQUFJLENBQzNCLENBQUE7QUFDSCxDQUFDO0FBRU0sS0FBSyxVQUFVLE9BQU8sQ0FDM0IsU0FBMEIsRUFDMUIsT0FBcUIsRUFDckIsR0FBWTtJQUVaLE1BQU0sS0FBSyxHQUFHLFNBQVMsQ0FBQyxPQUFPLENBQUMsaUNBQXlCLENBQUMsS0FBSyxDQUFDLENBQUE7SUFDaEUsTUFBTSxRQUFRLEdBQWMsRUFBRSxDQUFBO0lBQzlCLE1BQU0sSUFBSSxHQUFHLEdBQUcsQ0FBQTtJQUNoQixLQUFLLElBQUksSUFBSSxHQUFHLENBQUMsR0FBSSxJQUFJLElBQUksSUFBSSxFQUFFLENBQUM7UUFDbEMsTUFBTSxFQUFFLElBQUksRUFBRSxHQUFHLE1BQU0sS0FBSyxDQUFDLEtBQUssQ0FBQztZQUNqQyxNQUFNLEVBQUUsaUJBQWlCO1lBQ3pCLE9BQU8sRUFBRSxHQUFHLEtBQUssU0FBUyxDQUFDLENBQUMsQ0FBQyxFQUFFLENBQUMsQ0FBQyxDQUFDLEVBQUUsR0FBRyxFQUFFO1lBQ3pDLE1BQU0sRUFBRTtnQkFDTixJQUFJO2dCQUNKLEtBQUs7Z0JBQ0wsa0JBQWtCO2dCQUNsQixnQkFBZ0I7Z0JBQ2hCLGNBQWM7Z0JBQ2QscUJBQXFCO2dCQUNyQix5QkFBeUI7Z0JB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