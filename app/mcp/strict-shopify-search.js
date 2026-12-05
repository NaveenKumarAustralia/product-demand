// Strict, read-only Shopify search primitives for the MCP adapter. No transport or authentication is granted here.
// A completed connection is not proof that Shopify's search index matched every possible title/SKU.
// The caller must authenticate and recheck current grants, paginate product AND variant connections,
// and apply the portal's canonical size aliases before allowing any write preview.
export async function collectStrictShopifyPages(load, pick, maxPages=10) {
  if (!Number.isInteger(maxPages) || maxPages < 1) throw new Error("Invalid Shopify page limit");
  const rows=[], ids=new Set(), cursors=new Set();
  let cursor=null;
  for (let page=0; page<maxPages; page++) {
    let result;
    try { result=await load(cursor); }
    catch { throw new Error("Shopify search unavailable: request failed"); }
    if (!result || typeof result !== "object" ||
        (result.errors !== undefined && (!Array.isArray(result.errors) || result.errors.length)) ||
        !result.data || typeof result.data !== "object") {
      throw new Error("Shopify search unavailable: invalid or partial GraphQL response");
    }
    let connection;
    try { connection=pick(result.data); } catch { throw new Error("Shopify search unavailable: missing connection"); }
    if (!Array.isArray(connection?.nodes) || typeof connection.pageInfo?.hasNextPage !== "boolean") {
      throw new Error("Shopify search unavailable: missing connection or pagination");
    }
    for (const node of connection.nodes) {
      if (typeof node?.id !== "string" || !node.id.trim() || ids.has(node.id)) {
        throw new Error("Shopify search incomplete: invalid or repeated node identity");
      }
      ids.add(node.id); rows.push(node);
    }
    if (!connection.pageInfo.hasNextPage) return rows;
    const next=connection.pageInfo.endCursor;
    if (!connection.nodes.length || typeof next !== "string" || !next.trim() || cursors.has(next)) {
      throw new Error("Shopify search incomplete: invalid or repeated cursor");
    }
    cursors.add(next); cursor=next;
  }
  throw new Error("Shopify search incomplete: page limit reached");
}

export function projectStrictShopifyVariants(rawVariants) {
  if (!Array.isArray(rawVariants) || rawVariants.length === 0) throw new Error("Shopify variants unavailable");
  const ids=new Set(), sizeGroups=new Map();
  const variants=rawVariants.map(v=>{
    if (typeof v?.id !== "string" || !v.id.trim() || ids.has(v.id) ||
        typeof v.title !== "string" || !v.title.trim() ||
        !Array.isArray(v.selectedOptions) ||
        v.selectedOptions.some(o=>typeof o?.name!=="string" || typeof o?.value!=="string")) {
      throw new Error("Shopify variants incomplete: invalid or repeated identity");
    }
    ids.add(v.id);
    const options=v.selectedOptions.filter(o=>o.name.trim().toLowerCase()==="size");
    if (options.length>1) throw new Error("Shopify variants incomplete: conflicting size options");
    const size=options[0]?.value.trim() || (rawVariants.length===1?"Free Size":null);
    if (size) {
      const key=size.toLowerCase();
      const group=sizeGroups.get(key)??{size,variant_ids:[]};
      group.variant_ids.push(v.id);sizeGroups.set(key,group);
    }
    return {id:v.id,title:v.title,sku:typeof v.sku==="string"&&v.sku.trim()?v.sku:null,size};
  });
  const ambiguous_sizes=[...sizeGroups.values()].filter(g=>g.variant_ids.length>1);
  const unmapped_variant_ids=variants.filter(v=>v.size===null).map(v=>v.id);
  return {variants,sizes:[...sizeGroups.values()].map(g=>g.size),skus:[...new Set(variants.map(v=>v.sku).filter(Boolean))],
    ambiguous_sizes,unmapped_variant_ids,can_resolve_size_quantities:ambiguous_sizes.length===0&&unmapped_variant_ids.length===0};
}
