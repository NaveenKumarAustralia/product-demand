import { collectStrictShopifyPages, projectStrictShopifyVariants } from "./strict-shopify-search.js";

// Public read only, never a product identity resolver for order writes.
const PRODUCTS = "query McpProductSearch($query: String!, $after: String) { products(first: 25, after: $after, query: $query, sortKey: TITLE) { nodes { id title } pageInfo { hasNextPage endCursor } } }";
const VARIANTS = "query McpProductVariants($id: ID!, $after: String) { product(id: $id) { id variants(first: 100, after: $after) { nodes { id title sku selectedOptions { name value } } pageInfo { hasNextPage endCursor } } } }";

export async function readStrictPublicSearch({ query, authorize, graphql }) {
  const q=typeof query==="string"?query.trim():"";
  if(q.length<2 || q.length>200 || /[\x00-\x1f\x7f]/.test(q)) throw Error("Give a search query of 2–200 characters");
  await authorize();
  // Quote user input rather than accepting search operators. Shopify indexing
  // may still tokenize the phrase. A result is not proof of exact identity.
  const escaped=q.replace(/[\\"]/g,"\\$&");
  const indexedQuery='title:"'+escaped+'" OR sku:"'+escaped+'"';
  async function read(document, variables) {
    const result=await graphql(document, variables);
    if(Array.isArray(result?.extensions?.search) && result.extensions.search.some(x=>Array.isArray(x?.warnings)&&x.warnings.length)) throw Error("Shopify search warning");
    return result;
  }
  const matches=await collectStrictShopifyPages(after=>read(PRODUCTS,{query:indexedQuery,after}),data=>data.products,1);
  const products=[];
  for(const match of matches) {
    if(!/^gid:\/\/shopify\/Product\/\d+$/.test(match.id)||typeof match.title!=="string"||!match.title.trim()) throw Error("Shopify product identity unavailable");
    const raw=await collectStrictShopifyPages(after=>read(VARIANTS,{id:match.id,after}),data=>{
      if(data.product?.id!==match.id) throw Error("Shopify product identity changed");
      return data.product.variants;
    },3);
    const projection=projectStrictShopifyVariants(raw);
    products.push({product_id:match.id,title:match.title,...projection});
  }
  await authorize();
  return {products,search_index_only:true,exact_identity_verified:false,note:"Shopify indexed phrase search only; no matches do not prove absence. Narrow broad queries. Variant size labels are not yet canonicalized for order writes."};
}
