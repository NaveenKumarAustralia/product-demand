import { useEffect, useState, useCallback } from "react";
import {
  reactExtension,
  useApi,
  BlockStack,
  InlineStack,
  Box,
  Text,
  Button,
  Banner,
  Divider,
  Badge,
  ProgressIndicator,
  TextField,
  Select,
} from "@shopify/ui-extensions-react/admin";

const TARGET = "admin.product-details.block.render";
const APP_URL = "https://product-demand-production.up.railway.app";
const PORTAL_URL = `${APP_URL}/portal`;

export default reactExtension(TARGET, () => <ProductOrderBlock />);

type OrderLineStatus = { variantId: string; qtyOrdered: number };
type OrderStatusItem = {
  id: number;
  supplier: string;
  totalQty: number;
  productType?: string | null;
  eta: string | null;
  supplierStatus?: string | null;
  priority?: string | null;
  notes?: string | null;
  lines?: OrderLineStatus[];
};
type OrderStatus = OrderStatusItem | null;
type Variant = { id: string; title: string; sku: string; barcode: string; stockQty: number; onOrderQty: number; qtyOrdered: string };

const ORDER_LIMIT = 2;
const GAP = "small" as const;
const STATUS_OPTIONS = [
  { value: "on_order", label: "On Order" },
  { value: "on_production", label: "On Production" },
  { value: "in_shipment", label: "In Shipment" },
  { value: "packed", label: "Packed" },
  { value: "arrived", label: "Arrived" },
  { value: "arrived_loaded", label: "Arrived and Loaded" },
  { value: "cancelled", label: "Cancelled" },
  { value: "ready_to_send", label: "Ready To Send" },
];
const PRIORITY_OPTIONS = [
  { value: "low", label: "LOW" },
  { value: "high", label: "HIGH" },
  { value: "urgent", label: "URGENT" },
  { value: "cancelled", label: "Cancelled" },
];
const BASE_PRODUCT_GROUP_OPTIONS = [
  "Dresses",
  "Tops",
  "Skirts",
  "Pants",
  "Corduroy",
];
const PRODUCT_GROUP_PLACEHOLDER_VALUE = "__select_product_group__";
const NEW_PRODUCT_GROUP_VALUE = "__new_product_group__";
const PRODUCT_GROUP_RENAMES: Record<string, string> = {
  "Short Sleeve Dresses": "Dresses",
};

function normalizeProductGroup(value?: string | null) {
  const trimmed = value?.trim() ?? "";
  return PRODUCT_GROUP_RENAMES[trimmed] ?? trimmed;
}

function isRealProductGroup(value?: string | null) {
  return Boolean(
    value &&
    value !== PRODUCT_GROUP_PLACEHOLDER_VALUE &&
    value !== NEW_PRODUCT_GROUP_VALUE,
  );
}

function currentTagQuery(value: string) {
  const match = value.match(/(^|\s)@([a-z0-9._-]*)$/i);
  return match ? match[2].toLowerCase() : null;
}

function insertStaffTag(value: string, name: string) {
  const tag = `@${name.trim().split(/\s+/)[0]}`;
  if (/(^|\s)@[a-z0-9._-]*$/i.test(value)) {
    return value.replace(/(^|\s)@[a-z0-9._-]*$/i, (_match, prefix) => `${prefix}${tag} `);
  }
  return `${value}${value.endsWith(" ") || !value ? "" : " "}${tag} `;
}

function labelFor(options: Array<{ value: string; label: string }>, value?: string | null) {
  return options.find((option) => option.value === value)?.label ?? value ?? "On Order";
}

function formatShortDate(value?: string | null) {
  if (!value) return "No ETA";
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) return "No ETA";
  return date.toLocaleDateString("en-AU", { day: "2-digit", month: "2-digit", year: "2-digit" });
}

function tableWidths(orderCount: number) {
  return orderCount <= 1
    ? { size: "16%", stock: "15%", order: "20%", addOrder: "23%", total: "16%" }
    : { size: "13%", stock: "11%", order: "15%", addOrder: "19%", total: "10%" };
}

function productGroupOptions(currentGroup: string) {
  const options = [...BASE_PRODUCT_GROUP_OPTIONS, currentGroup]
    .map((value) => normalizeProductGroup(value))
    .filter(isRealProductGroup);
  return [
    { value: PRODUCT_GROUP_PLACEHOLDER_VALUE, label: "Select product group" },
    ...Array.from(new Set(options)).map((value) => ({ value, label: value })),
    { value: NEW_PRODUCT_GROUP_VALUE, label: "Create new group" },
  ];
}

function Col({ w, align = "start", children }: { w: string; align?: "start" | "end" | "center"; children: React.ReactNode }) {
  return (
    <Box inlineSize={w as any}>
      <Box inlineSize="100%">
        <InlineStack inlineAlignment={align} blockAlignment="center">{children}</InlineStack>
      </Box>
    </Box>
  );
}

function CenterCell({ children }: { children: React.ReactNode }) {
  return (
    <Box inlineSize="100%">
      <InlineStack inlineAlignment="center" blockAlignment="center">
        {children}
      </InlineStack>
    </Box>
  );
}

function AddOrderCell({ value, onChange }: { value: string; onChange: (value: string) => void }) {
  return (
    <CenterCell>
      <Box inlineSize="78%">
        <TextField
          label=" "
          value={value}
          onChange={onChange}
        />
      </Box>
    </CenterCell>
  );
}

function ProductOrderBlock() {
  const { data, auth, query } = useApi(TARGET);
  const productGid: string | undefined = data.selected?.[0]?.id;

  const [shop, setShop] = useState<string | null>(null);
  const [productTitle, setProductTitle] = useState("");
  const [productVendor, setProductVendor] = useState("");
  const [productImageUrl, setProductImageUrl] = useState<string | null>(null);
  const [order, setOrder] = useState<OrderStatus>(null);
  const [orders, setOrders] = useState<OrderStatusItem[]>([]);
  const [loading, setLoading] = useState(true);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [showForm, setShowForm] = useState(true);
  const [variants, setVariants] = useState<Variant[]>([]);
  const [formError, setFormError] = useState<string | null>(null);
  const [submitting, setSubmitting] = useState(false);
  const [savingPriority, setSavingPriority] = useState(false);
  const [savingProductGroup, setSavingProductGroup] = useState(false);
  const [successMsg, setSuccessMsg] = useState<string | null>(null);
  const [notes, setNotes] = useState("");
  const [staffNames, setStaffNames] = useState<string[]>([]);
  const [statusOptions, setStatusOptions] = useState(STATUS_OPTIONS);
  const [priorityOptions, setPriorityOptions] = useState(PRIORITY_OPTIONS);
  const [orderPriority, setOrderPriority] = useState("");
  const [orderProductGroup, setOrderProductGroup] = useState(PRODUCT_GROUP_PLACEHOLDER_VALUE);
  const [customProductGroup, setCustomProductGroup] = useState("");
  const [activeGroup, setActiveGroup] = useState(0);

  const applyOrderStatus = useCallback((nextOrder: OrderStatus, nextOrders: OrderStatusItem[]) => {
    const visibleOrders = nextOrders.slice(0, ORDER_LIMIT);
    setOrder(nextOrder);
    setOrders(visibleOrders);
    setOrderPriority(nextOrder?.priority || "");
    setOrderProductGroup((current) => (
      normalizeProductGroup(nextOrder?.productType) || current || PRODUCT_GROUP_PLACEHOLDER_VALUE
    ));

    const onOrderByVariant = new Map<string, number>();
    for (const item of visibleOrders) {
      for (const line of item.lines ?? []) {
        onOrderByVariant.set(
          line.variantId,
          (onOrderByVariant.get(line.variantId) ?? 0) + line.qtyOrdered,
        );
      }
    }
    setVariants((prev) => prev.map((variant) => ({
      ...variant,
      onOrderQty: onOrderByVariant.get(variant.id) ?? 0,
    })));
  }, []);

  const refreshOrderStatus = useCallback(async (shopDomain: string, productId: string) => {
    const token = await auth.idToken();
    if (!token) throw new Error("No auth token");
    const res = await fetch(
      `${APP_URL}/api/order-status?productId=${encodeURIComponent(productId)}&shop=${encodeURIComponent(shopDomain)}`,
      { headers: { Authorization: `Bearer ${token}` } },
    );
    const json = await res.json();
    if (!res.ok) throw new Error(json.error ?? "Could not load order status");
    applyOrderStatus(json.order ?? null, json.orders ?? []);
    setStaffNames(Array.isArray(json.staffNames) ? json.staffNames : []);
    setStatusOptions(Array.isArray(json.statusOptions) ? json.statusOptions : STATUS_OPTIONS);
    setPriorityOptions(Array.isArray(json.priorityOptions) ? json.priorityOptions : PRIORITY_OPTIONS);
  }, [applyOrderStatus, auth]);

  useEffect(() => {
    if (!productGid) { setLoading(false); return; }
    async function init() {
      try {
        const result = await query<{
          shop: { myshopifyDomain: string };
          product: {
            title: string; vendor: string;
            featuredImage: { url: string } | null;
            variants: { nodes: Array<{ id: string; title: string; sku: string; barcode: string | null; inventoryQuantity: number }> };
          };
        }>(`{
          shop { myshopifyDomain }
          product(id: "${productGid}") {
            title vendor
            featuredImage { url }
            variants(first: 100) { nodes { id title sku barcode inventoryQuantity } }
          }
        }`);
        const shopDomain = result.data?.shop?.myshopifyDomain;
        if (!shopDomain) throw new Error("Could not resolve shop");
        setShop(shopDomain);
        const p = result.data?.product;
        if (p) {
          setProductTitle(p.title);
          setProductVendor(p.vendor ?? "");
          setProductImageUrl(p.featuredImage?.url ?? null);
          setVariants((p.variants?.nodes ?? []).map((v) => ({
            id: v.id, title: v.title, sku: v.sku ?? "", barcode: v.barcode ?? "",
            stockQty: v.inventoryQuantity ?? 0, onOrderQty: 0, qtyOrdered: "",
          })));
        }
        await refreshOrderStatus(shopDomain, productGid!);
      } catch (e: any) {
        setErrorMsg(`Error: ${e?.message ?? String(e)}`);
      } finally {
        setLoading(false);
      }
    }
    init();
  }, [productGid, query, refreshOrderStatus]);

  const updateQty = useCallback((variantId: string, val: string) => {
    setVariants((prev) => prev.map((v) => v.id === variantId ? { ...v, qtyOrdered: val.replace(/\D/g, "") } : v));
  }, []);

  async function updatePriority(nextPriority: string) {
    setOrderPriority(nextPriority);
    if (!order || !shop) return;
    setSavingPriority(true);
    setFormError(null);
    try {
      const token = await auth.idToken();
      if (!token) throw new Error("No auth token");
      const res = await fetch(`${APP_URL}/api/update-order`, {
        method: "POST",
        headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
        body: JSON.stringify({
          shop,
          orderId: order.id,
          priority: nextPriority,
        }),
      });
      const json = await res.json();
      if (!res.ok) { setFormError(`Error ${res.status}: ${json.error ?? "unknown"}`); return; }
      setOrder((current) => current ? { ...current, priority: json.order.priority } : current);
      setOrders((current) => current.map((item) => (
        item.id === json.order.id ? { ...item, priority: json.order.priority } : item
      )));
    } catch (e: any) {
      setFormError(`Error: ${e?.message ?? String(e)}`);
    } finally {
      setSavingPriority(false);
    }
  }

  async function saveProductGroup(nextProductGroup: string) {
    if (!order || !shop) return;
    setSavingProductGroup(true);
    setFormError(null);
    try {
      const token = await auth.idToken();
      if (!token) throw new Error("No auth token");
      const res = await fetch(`${APP_URL}/api/update-order`, {
        method: "POST",
        headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
        body: JSON.stringify({
          shop,
          orderId: order.id,
          productType: nextProductGroup,
        }),
      });
      const json = await res.json();
      if (!res.ok) { setFormError(`Error ${res.status}: ${json.error ?? "unknown"}`); return; }
      setOrder((current) => current ? { ...current, productType: json.order.productType } : current);
      setOrders((current) => current.map((item) => (
        item.id === json.order.id ? { ...item, productType: json.order.productType } : item
      )));
    } catch (e: any) {
      setFormError(`Error: ${e?.message ?? String(e)}`);
    } finally {
      setSavingProductGroup(false);
    }
  }

  async function updateProductGroup(nextProductGroup: string) {
    setOrderProductGroup(nextProductGroup);
    if (nextProductGroup === NEW_PRODUCT_GROUP_VALUE || nextProductGroup === PRODUCT_GROUP_PLACEHOLDER_VALUE) return;
    setCustomProductGroup("");
    await saveProductGroup(nextProductGroup);
  }

  async function updateCustomProductGroup(nextProductGroup: string) {
    const normalizedProductGroup = normalizeProductGroup(nextProductGroup);
    setCustomProductGroup(normalizedProductGroup);
    if (normalizedProductGroup) await saveProductGroup(normalizedProductGroup);
  }

  async function handleSubmit(mode: "existing" | "new") {
    const selectedProductGroup = orderProductGroup === NEW_PRODUCT_GROUP_VALUE
      ? normalizeProductGroup(customProductGroup)
      : normalizeProductGroup(orderProductGroup);
    // JJ orders don't use priority / product group. Everyone else must pick one.
    if (!isJJ && !isRealProductGroup(selectedProductGroup)) {
      setFormError("Select or create a product group");
      return;
    }

    const orderedLines = variants.filter((v) => Number(v.qtyOrdered) > 0);
    const trimmedNotes = notes.trim();
    if (!orderedLines.length && !trimmedNotes) {
      setFormError("Enter a quantity or add an order note");
      return;
    }
    setFormError(null);
    setSubmitting(true);
    try {
      const token = await auth.idToken();
      if (!token) throw new Error("No auth token");
      const res = await fetch(`${APP_URL}/api/place-order`, {
        method: "POST",
        headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
        body: JSON.stringify({
          shop, productId: productGid, productTitle,
          productType: isJJ ? undefined : (selectedProductGroup || undefined),
          productImageUrl: productImageUrl || undefined,
          supplier: productVendor || "Unknown",
          notes: trimmedNotes || undefined,
          priority: isJJ ? undefined : (orderPriority || undefined),
          existingOrderId: mode === "existing" ? order?.id : undefined,
          lines: orderedLines.map((v) => ({
            variantId: v.id, variantTitle: v.title,
            sku: v.sku || undefined, barcode: v.barcode || undefined, qtyOrdered: Number(v.qtyOrdered),
          })),
        }),
      });
      const json = await res.json();
      if (!res.ok) { setFormError(`Error ${res.status}: ${json.error ?? "unknown"}`); return; }
      const total = orderedLines.reduce((s, v) => s + Number(v.qtyOrdered), 0);
      setSuccessMsg(
        total > 0
          ? `${mode === "existing" ? "Existing order updated" : "New order created"} — ${total} units`
          : `${mode === "existing" ? "Existing order note added" : "New order note created"}`,
      );
      if (shop && productGid) await refreshOrderStatus(shop, productGid);
      setNotes("");
      setCustomProductGroup("");
      setVariants((prev) => prev.map((v) => ({ ...v, qtyOrdered: "" })));
    } catch (e: any) {
      setFormError(`Error: ${e?.message ?? String(e)}`);
    } finally {
      setSubmitting(false);
    }
  }

  if (loading) return <InlineStack inlineAlignment="center"><ProgressIndicator size="small-200" /></InlineStack>;
  if (errorMsg) return <Banner tone="warning">{errorMsg}</Banner>;

  const statusRow = (
    <InlineStack gap="small" blockAlignment="center">
      {order ? (
        <>
          <Badge tone="success">{orders.length > 1 ? `${orders.length} open orders` : "On order"}</Badge>
          <Text>{order.totalQty} units</Text>
        </>
      ) : (
        <Badge>Not on order</Badge>
      )}
    </InlineStack>
  );

  if (!showForm) {
    return (
      <BlockStack gap="base">
        {successMsg && <Banner tone="success">{successMsg}</Banner>}
        {statusRow}
        <InlineStack gap="base" blockAlignment="center">
          <Button onPress={() => setShowForm(true)}>Add order or order note</Button>
          <Button href={PORTAL_URL} target="_blank" variant="secondary">Open portal</Button>
        </InlineStack>
      </BlockStack>
    );
  }

  const totalStock = variants.reduce((s, v) => s + v.stockQty, 0);
  const orderColumns = orders.slice(0, ORDER_LIMIT);
  const W = tableWidths(orderColumns.length);
  const getOrderQty = (item: OrderStatusItem, variantId: string) =>
    (item.lines ?? [])
      .filter((line) => line.variantId === variantId)
      .reduce((sum, line) => sum + line.qtyOrdered, 0);
  const totalOnOrder = variants.reduce((s, v) => s + v.onOrderQty, 0);
  const totalAddOrder = variants.reduce((s, v) => s + (Number(v.qtyOrdered) || 0), 0);
  const selectedProductGroup = orderProductGroup === NEW_PRODUCT_GROUP_VALUE
    ? normalizeProductGroup(customProductGroup)
    : normalizeProductGroup(orderProductGroup);
  const hasProductGroup = isRealProductGroup(selectedProductGroup);
  const isJJ = (productVendor || "").trim().toLowerCase() === "jj";
  const tagQuery = currentTagQuery(notes);
  const staffSuggestions = tagQuery == null
    ? []
    : staffNames
        .filter((name) => name.toLowerCase().includes(tagQuery))
        .slice(0, 5);

  // Split long variant lists into two side-by-side tables. If titles look
  // like "Size / Length" with exactly two lengths, split by length;
  // otherwise split down the middle.
  const SPLIT_THRESHOLD = 8;
  type GroupedVariant = Variant & { groupLabel: string };
  const variantGroups: GroupedVariant[][] = (() => {
    if (variants.length <= SPLIT_THRESHOLD) return [];
    const lastPart = (title: string) => {
      const parts = title.split(" / ");
      return parts.length > 1 ? parts[parts.length - 1].trim() : "";
    };
    const labels = Array.from(new Set(variants.map((v) => lastPart(v.title))));
    if (labels.length === 2 && labels.every(Boolean)) {
      return labels.map((label) => variants
        .filter((v) => lastPart(v.title) === label)
        .map((v) => ({ ...v, groupLabel: label })));
    }
    const half = Math.ceil(variants.length / 2);
    return [variants.slice(0, half), variants.slice(half)].map((list) => list.map((v) => ({ ...v, groupLabel: "" })));
  })();
  const shortTitle = (v: GroupedVariant) => (
    v.groupLabel && v.title.endsWith(` / ${v.groupLabel}`)
      ? v.title.slice(0, -(` / ${v.groupLabel}`).length)
      : v.title
  );

  const renderTable = (list: GroupedVariant[], heading?: string) => (
    <>
      <InlineStack gap={GAP} blockAlignment="center">
        <Col w={W.size}><Text fontWeight="bold">{heading || "Size"}</Text></Col>
        <Col w={W.stock} align="center"><Text fontWeight="bold">In stock</Text></Col>
        {orderColumns.map((item) => (
          <Col key={item.id} w={W.order} align="center">
            <BlockStack gap="none">
              <Text>ETA</Text>
              <Text fontWeight="bold">{formatShortDate(item.eta)}</Text>
              <Text>{labelFor(statusOptions, item.supplierStatus)}</Text>
            </BlockStack>
          </Col>
        ))}
        <Col w={W.addOrder} align="center"><Text fontWeight="bold">Add order</Text></Col>
        <Col w={W.total} align="center"><Text fontWeight="bold">Total</Text></Col>
      </InlineStack>
      <Divider />
      {list.map((v) => {
        const rowTotal = v.stockQty + v.onOrderQty + (Number(v.qtyOrdered) || 0);
        return (
          <InlineStack key={v.id} gap={GAP} blockAlignment="center">
            <Col w={W.size}><Text>{shortTitle(v)}</Text></Col>
            <Col w={W.stock} align="center"><CenterCell><Text>{v.stockQty}</Text></CenterCell></Col>
            {orderColumns.map((item) => (
              <Col key={item.id} w={W.order} align="center"><CenterCell><Text>{getOrderQty(item, v.id)}</Text></CenterCell></Col>
            ))}
            <Col w={W.addOrder} align="center">
              <AddOrderCell value={v.qtyOrdered} onChange={(val) => updateQty(v.id, val)} />
            </Col>
            <Col w={W.total} align="center"><CenterCell><Text fontWeight="bold">{rowTotal}</Text></CenterCell></Col>
          </InlineStack>
        );
      })}
    </>
  );

  // Buttons sit ABOVE the size table: Shopify caps a block's height, so on
  // products with many variants (e.g. 7 sizes x Regular/Tall) anything below
  // the table gets cut off and the order buttons disappear.
  const actionButtons = (
    <InlineStack gap="base">
      {order && (
        <Button variant="primary" disabled={(isJJ ? false : !hasProductGroup) || submitting} onPress={() => handleSubmit("existing")}>
          {submitting ? "Saving..." : "Add to existing order"}
        </Button>
      )}
      <Button variant={order ? "secondary" : "primary"} disabled={(isJJ ? false : !hasProductGroup) || submitting} onPress={() => handleSubmit("new")}>
        {submitting ? "Saving..." : "Create new order"}
      </Button>
      <Button href={PORTAL_URL} target="_blank" variant="secondary">Open portal</Button>
      <Button variant="tertiary" onPress={() => { setFormError(null); setNotes(""); }}>Cancel</Button>
    </InlineStack>
  );

  return (
    <BlockStack gap="small">
      {successMsg && <Banner tone="success">{successMsg}</Banner>}
      {statusRow}
      <Divider />
      {formError && <Banner tone="critical">{formError}</Banner>}

      {/* JJ orders don't use priority / product group. */}
      {!isJJ && (
        <InlineStack gap="base" blockAlignment="end">
          <Box inlineSize="30%">
            <Select
              label={savingPriority ? "Priority saving..." : "Priority"}
              value={orderPriority}
              options={[{ value: "", label: "— Priority —" }, ...priorityOptions]}
              onChange={updatePriority}
            />
          </Box>
          <Box inlineSize="30%">
            <Select
              label={savingProductGroup ? "Group saving..." : "Product group"}
              value={orderProductGroup}
              options={productGroupOptions(orderProductGroup === NEW_PRODUCT_GROUP_VALUE ? customProductGroup : orderProductGroup)}
              onChange={updateProductGroup}
            />
          </Box>
        </InlineStack>
      )}
      {!isJJ && orderProductGroup === NEW_PRODUCT_GROUP_VALUE && (
        <TextField
          label="New product group"
          value={customProductGroup}
          onInput={(value) => setCustomProductGroup(normalizeProductGroup(value))}
          onChange={updateCustomProductGroup}
          placeholder="Type new group name"
        />
      )}
      {!isJJ && !hasProductGroup && (
        <Banner tone="warning">Select or create a product group before adding an order.</Banner>
      )}
      <TextField
        label="Notes for supplier portal"
        value={notes}
        onChange={setNotes}
      />
      {staffSuggestions.length > 0 && (
        <BlockStack gap="small">
          <Text>Tag staff</Text>
          <InlineStack gap="small">
            {staffSuggestions.map((name) => (
              <Button key={name} variant="tertiary" onPress={() => setNotes((current) => insertStaffTag(current, name))}>
                @{name}
              </Button>
            ))}
          </InlineStack>
        </BlockStack>
      )}
      {actionButtons}
      <Divider />

      {variantGroups.length > 1 ? (
        // Shopify caps the block height and the admin components have no
        // scroll box, so long variant lists are shown one page at a time
        // (e.g. Regular | Tall). Quantities typed on any page are kept.
        <BlockStack gap="small">
          <InlineStack gap="small" blockAlignment="center">
            {variantGroups.map((group, i) => {
              const label = group[0]?.groupLabel || `Sizes ${i * Math.ceil(variants.length / variantGroups.length) + 1}-${i * Math.ceil(variants.length / variantGroups.length) + group.length}`;
              const added = group.reduce((sum, v) => sum + (Number(v.qtyOrdered) || 0), 0);
              return (
                <Button
                  key={i}
                  variant={i === activeGroup ? "primary" : "secondary"}
                  onPress={() => setActiveGroup(i)}
                >
                  {added > 0 ? `${label} (+${added})` : label}
                </Button>
              );
            })}
          </InlineStack>
          {renderTable(variantGroups[Math.min(activeGroup, variantGroups.length - 1)], variantGroups[Math.min(activeGroup, variantGroups.length - 1)][0]?.groupLabel)}
        </BlockStack>
      ) : (
        renderTable(variants.map((v) => ({ ...v, groupLabel: "" })), "")
      )}

      <Divider />

      {/* Totals */}
      <InlineStack gap={GAP} blockAlignment="center">
        <Col w={W.size}><Text fontWeight="bold">Total</Text></Col>
        <Col w={W.stock} align="center"><Text fontWeight="bold">{totalStock}</Text></Col>
        {orderColumns.map((item) => (
          <Col key={item.id} w={W.order} align="center"><Text fontWeight="bold">{item.totalQty}</Text></Col>
        ))}
        <Col w={W.addOrder} align="center"><Text fontWeight="bold">{totalAddOrder}</Text></Col>
        <Col w={W.total} align="center"><Text fontWeight="bold">{totalStock + totalOnOrder + totalAddOrder}</Text></Col>
      </InlineStack>

    </BlockStack>
  );
}
