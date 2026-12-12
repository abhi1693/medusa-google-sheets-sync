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
function stockMappingProblem(current) {
    if (current.stockProblem)
        return current.stockProblem;
    if (!current.itemId || !current.levelId)
        return "Could not verify the inventory item and stock level at the configured location.";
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
            fresh.sku !== baseline.sku ||
            current.sku !== fresh.sku ||
            fresh.variantId !== baseline.variantId ||
            current.variantId !== fresh.variantId)
            throw new Conflict("SKU removed or reassigned to another variant.");
        if (field === "qty") {
            const problem = stockMappingProblem(fresh);
            if (problem)
                throw new Conflict(problem);
            if (current.itemId !== fresh.itemId || current.levelId !== fresh.levelId)
                throw new Conflict("Inventory mapping changed during this sync.");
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
            const level = await inventory.retrieveInventoryLevelByItemAndLocation(current.itemId, config.locationId, ctx);
            if (level.id !== current.levelId)
                throw new Conflict("Stock location mapping changed.");
            if (value < Number(level.reserved_quantity))
                throw new Conflict("The total is below current reservations.");
            const version = new Date(level.updated_at).toISOString();
            if (Number(level.stocked_quantity) === value)
                return version;
            const moved = baseline.stockVersion
                ? version !== baseline.stockVersion
                : !observedSince || !(Date.parse(version) < Date.parse(observedSince));
            if (Number(level.stocked_quantity) !== baseline.qty || moved)
                throw new Conflict("Inventory moved while this sheet edit was being detected. Review the count.");
            await inventory.updateInventoryLevels({
                inventory_item_id: current.itemId,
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
    const problem = stockMappingProblem(current);
    if (problem)
        throw new Conflict(problem);
    return container
        .resolve(utils_1.Modules.LOCKING)
        .execute([current.itemId], write);
}
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoiY2F0YWxvZy5qcyIsInNvdXJjZVJvb3QiOiIiLCJzb3VyY2VzIjpbIi4uLy4uLy4uLy4uL3NyYy9zeW5jL2NhdGFsb2cudHMiXSwibmFtZXMiOltdLCJtYXBwaW5ncyI6Ijs7O0FBNkRBLDBCQTZHQztBQUVELGtEQUlDO0FBSUQsZ0NBa0pDO0FBL1RELHFEQUlrQztBQUNsQyw2REFBd0Q7QUFDeEQsaUNBQW1EO0FBa0NuRCxTQUFTLFdBQVcsQ0FBQyxLQUtwQjtJQUNDLE9BQU8sQ0FDTCxDQUFDLEtBQUssQ0FBQyxhQUFhO1FBQ3BCLE1BQU0sQ0FBQyxLQUFLLENBQUMsV0FBVyxDQUFDLEtBQUssQ0FBQztRQUMvQixLQUFLLENBQUMsWUFBWSxJQUFJLElBQUk7UUFDMUIsS0FBSyxDQUFDLFlBQVksSUFBSSxJQUFJLENBQzNCLENBQUE7QUFDSCxDQUFDO0FBRU0sS0FBSyxVQUFVLE9BQU8sQ0FDM0IsU0FBMEIsRUFDMUIsT0FBcUIsRUFDckIsR0FBWTtJQUVaLE1BQU0sS0FBSyxHQUFHLFNBQVMsQ0FBQyxPQUFPLENBQUMsaUNBQXlCLENBQUMsS0FBSyxDQUFDLENBQUE7SUFDaEUsTUFBTSxRQUFRLEdBQWMsRUFBRSxDQUFBO0lBQzlCLE1BQU0sSUFBSSxHQUFHLEdBQUcsQ0FBQTtJQUNoQixLQUFLLElBQUksSUFBSSxHQUFHLENBQUMsR0FBSSxJQUFJLElBQUksSUFBSSxFQUFFLENBQUM7UUFDbEMsTUFBTSxFQUFFLElBQUksRUFBRSxHQUFHLE1BQU0sS0FBSyxDQUFDLEtBQUssQ0FBQztZQUNqQyxNQUFNLEVBQUUsaUJBQWlCO1lBQ3pCLE9BQU8sRUFBRSxHQUFHLEtBQUssU0FBUyxDQUFDLENBQUMsQ0FBQyxFQUFFLENBQUMsQ0FBQyxDQUFDLEVBQUUsR0FBRyxFQUFFO1lBQ3pDLE1BQU0sRUFBRTtnQkFDTixJQUFJO2dCQUNKLEtBQUs7Z0JBQ0wsa0JBQWtCO2dCQUNsQixnQkFBZ0I7Z0JBQ2hCLGNBQWM7Z0JBQ2QscUJBQXFCO2dCQUNyQix5QkFBeUI7Z0JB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