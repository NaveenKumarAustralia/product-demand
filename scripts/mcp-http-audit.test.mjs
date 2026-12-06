// Real built HTTP routes + real Prisma store. No production database or remote requests.
import assert from "node:assert/strict";
import test from "node:test";
import { randomBytes, createHash } from "node:crypto";

const dbUrl = "postgresql://mcp_test:mcp_test@127.0.0.1:5432/mcp_audit_test?schema=mcp_http_test";
if (process.env.CI !== "true" || process.env.MCP_DISPOSABLE_DB !== "yes" ||
    process.env.DATABASE_URL !== dbUrl || process.env.SHOPIFY_API_KEY !== "synthetic-ci-key" ||
    process.env.SHOPIFY_API_SECRET !== "synthetic-ci-secret" ||
    process.env.SHOPIFY_APP_URL !== "http://localhost:3000" || process.env.PORTAL_BACKGROUND_JOBS !== "off") {
  throw new Error("Refusing HTTP regression outside disposable CI");
}
const { PrismaClient } = await import("@prisma/client");
const { default: bcrypt } = await import("bcryptjs");
const { createRequestHandler } = await import("react-router");
const build = await import("../build/server/index.js");
const handle = createRequestHandler(build, "production");
const db = new PrismaClient({ datasourceUrl: dbUrl });
const origin = "http://localhost:3000";
const redirect = "https://chatgpt.com/connector_platform_oauth_redirect";
const userKey = "supplier-portal-users-v1";
const hash = s => createHash("sha256").update(s).digest("hex");

async function post(path, body, bearer) {
  const headers = new Headers();
  headers.set("content-type", body instanceof URLSearchParams ? "application/x-www-form-urlencoded" : "application/json");
  if (bearer) headers.set("authorization", "Bearer " + bearer);
  if (path === "/portal") {
    headers.set("origin", origin);
    headers.set("host", new URL(origin).host);
  }
  // Call the actual built React Router request handler; no outgoing network or redirects.
  return handle(new Request(origin + path, {
    method: "POST", headers,
    body: body instanceof URLSearchParams ? body : JSON.stringify(body)
  }));
}
async function rpc(method, params, bearer) {
  return post("/mcp", { jsonrpc: "2.0", id: 1, method, params }, bearer);
}
async function call(name, args, bearer) {
  const res = await rpc("tools/call", { name, arguments: args }, bearer);
  assert.equal(res.status, 200, "expected JSON-RPC response");
  const payload = await res.json();
  assert.ok(payload.result, "expected tool result");
  return payload.result;
}
async function refresh(client, token, scope) {
  return post("/oauth/token", new URLSearchParams({
    grant_type: "refresh_token", client_id: client, refresh_token: token,
    ...(scope ? { scope } : {})
  }));
}
async function connect(username, password) {
  const registered = await post("/oauth/register", {
    redirect_uris: [redirect], client_name: "Synthetic CI client", token_endpoint_auth_method: "none"
  });
  assert.equal(registered.status, 201);
  const { client_id: client } = await registered.json();
  const verifier = randomBytes(32).toString("base64url");
  const form = new URLSearchParams({
    response_type: "code", client_id: client, redirect_uri: redirect,
    code_challenge: createHash("sha256").update(verifier).digest("base64url"),
    code_challenge_method: "S256", state: "synthetic-state",
    scope: "portal:read portal:write", username, password, decision: "approve"
  });
  const approved = await post("/oauth/authorize", form);
  if (username !== "Synthetic Admin") {
    assert.equal(approved.status, 200, "non-admin must not be redirected with a code");
    assert.equal(approved.headers.has("location"), false);
    return null;
  }
  assert.equal(approved.status, 303);
  const location = new URL(approved.headers.get("location"));
  assert.equal(location.origin, "https://chatgpt.com");
  assert.equal(location.searchParams.get("state"), "synthetic-state");
  const code = location.searchParams.get("code");
  assert.ok(code);
  const request = new URLSearchParams({
    grant_type: "authorization_code", client_id: client, code,
    code_verifier: verifier, redirect_uri: redirect
  });
  const exchanged = await post("/oauth/token", request);
  assert.equal(exchanged.status, 200);
  const tokens = await exchanged.json();
  assert.equal(tokens.scope, "portal:read portal:write");
  assert.equal((await post("/oauth/token", request)).status, 400, "code replay");
  return { client, tokens };
}

test("built OAuth/MCP routes enforce real DB grant scope, revocation, replay and active admin", { timeout: 60000 }, async () => {
  try {
    assert.equal(await db.portalSetting.count(), 0, "expected fresh isolated schema");
    assert.equal(await db.mcpOAuthToken.count(), 0);
    assert.equal(await db.mcpPendingChange.count(), 0);
    assert.equal(await db.portalMessage.count(), 0);

    // Shared staff/collection image route: synthetic bytes only. This is a
    // response-hardening check, NOT proof of attachment authorization.
    const imageFixtures = [
      { mimeType: "image/png", bytes: Buffer.from([137,80,78,71,13,10,26,10]) },
      { mimeType: "image/svg+xml", bytes: Buffer.from('<svg xmlns="http://www.w3.org/2000/svg"><text>synthetic</text></svg>') },
    ];
    for (const fixture of imageFixtures) {
      const key = randomBytes(16).toString("hex");
      await db.collectionImage.create({data:{key,collectionId:0,...fixture}});
      try {
        const response = await handle(new Request(origin + "/portal/collection-image/" + key));
        assert.equal(response.status,200);
        assert.equal(response.headers.get("content-type"),fixture.mimeType);
        assert.equal(response.headers.get("x-content-type-options"),"nosniff");
        assert.equal(response.headers.get("content-security-policy"),"sandbox");
        assert.deepEqual(Buffer.from(await response.arrayBuffer()),fixture.bytes);
      } finally {
        await db.collectionImage.delete({where:{key}});
      }
    }
    console.log("Collection and staff attachment HTTP: unchanged bytes, no-sniff and sandbox headers verified");

    // Diagnostics must reject unauthenticated callers before stored sessions or remote Shopify.
    for (const authorization of [undefined, "Basic synthetic", "Bearer two tokens"]) {
      const response = await handle(new Request(origin + "/api/debug-shopify?q=synthetic", {
        headers: authorization === undefined ? {} : { authorization }
      }));
      assert.equal(response.status, 401);
      assert.equal(response.headers.get("cache-control"), "no-store");
      assert.deepEqual(await response.json(), { error: "Unauthorized" });
    }
    assert.equal(await db.session.count(), 0, "anonymous diagnostics must not initialize sessions");
    // Synthetic keys and invalid dates only: no report calculation or remote service.
    const oldAislingKey = process.env.AISLING_API_KEY;
    const oldDashboardKey = process.env.DASHBOARD_API_KEY;
    try {
      process.env.AISLING_API_KEY = "  synthetic-aisling-ci-key  ";
      process.env.DASHBOARD_API_KEY = "synthetic-dashboard-ci-key";
      const query = "/api/aisling/costing?from=2026-02-30&to=2026-03-01";
      const getCosting = (path, key) => handle(new Request(origin + path, {
        headers: key === undefined ? {} : {"x-api-key":key}
      }));
      for (const key of [undefined,"wrong-key","synthetic-dashboard-ci-key"]) {
        const rejected = await getCosting(query,key);
        assert.equal(rejected.status,401);
        assert.equal(rejected.headers.get("cache-control"),"no-store");
        assert.deepEqual(await rejected.json(),{error:"Unauthorized"});
      }
      for (const path of [
        query,
        "/api/aisling/costing?from=2026-01-01&from=2026-01-02&to=2026-01-03",
        "/api/aisling/costing?from=2026-01-01",
        "/api/aisling/costing?from=2026-02-01&to=2026-01-01",
        "/api/aisling/costing?from=2025-01-01&to=2026-12-31"
      ]) {
        const rejected = await getCosting(path,"synthetic-aisling-ci-key");
        assert.equal(rejected.status,400, path);
        assert.equal(rejected.headers.get("cache-control"),"no-store");
        assert.equal(typeof (await rejected.json()).error,"string");
      }
      for (const key of [undefined,"   "]) {
        if (key === undefined) delete process.env.AISLING_API_KEY;
        else process.env.AISLING_API_KEY = key;
        assert.equal((await getCosting(query,"synthetic-aisling-ci-key")).status,401);
      }
      assert.equal(await db.portalSetting.count(),0,"invalid costing requests must not initialize portal settings");
      assert.equal(await db.mcpPendingChange.count(),0);
    } finally {
      if (oldAislingKey === undefined) delete process.env.AISLING_API_KEY;
      else process.env.AISLING_API_KEY = oldAislingKey;
      if (oldDashboardKey === undefined) delete process.env.DASHBOARD_API_KEY;
      else process.env.DASHBOARD_API_KEY = oldDashboardKey;
    }
    const password = randomBytes(24).toString("hex");
    const passwordHash = await bcrypt.hash(password, 4);
    const users = [
      { id: "ci-admin", name: "Synthetic Admin", role: "admin", active: true, passwordHash },
      { id: "ci-staff", name: "Synthetic Staff", role: "user", active: true, passwordHash },
      { id: "ci-other-staff", name: "Other Recipient", role: "user", active: true, passwordHash }
    ];
    await db.portalSetting.create({ data: { key: userKey, value: users } });
    assert.equal((await rpc("tools/list", {}, null)).status, 401);
    await connect("Synthetic Staff", password);
    assert.equal(await db.mcpOAuthToken.count(), 0);
    const { client, tokens } = await connect("Synthetic Admin", password);
    const listed = await rpc("tools/list", {}, tokens.access_token);
    assert.equal(listed.status, 200);
    const { result } = await listed.json();
    assert.ok(result.tools.some(t => t.name === "list_staff_users"));
    assert.ok(result.tools.some(t => t.name === "preview_send_staff_message"));
    const staff = await call("list_staff_users", {}, tokens.access_token);
    assert.equal(staff.isError, false);
    assert.ok(staff.structuredContent.staff.some(u => u.id === "ci-staff"));
    assert.ok(staff.structuredContent.staff.every(u => Object.keys(u).every(k => ["id","name"].includes(k))));
    const args = { to: ["ci-staff"], message: "Synthetic only", order_id: 2147483647 };
    // Missing, inaccessible and unsafe targets deliberately have one public
    // denial; do not disclose whether an order exists to an ungranted caller.
    const firstMessageDenial = "Cannot prepare a new message: check current order and recipient permissions, and use a thread reply if a note or conversation already exists.";
    const denialOrder = await db.supplierOrder.create({data:{
      shop:"ci-test",supplier:"Karma East",productId:"ci-first-message-denial",productTitle:"CI private first-message fixture"
    }});
    try {
      const snapshot = async () => ({
        order: await db.supplierOrder.findUniqueOrThrow({where:{id:denialOrder.id}}),
        pending: await db.mcpPendingChange.count(),
        messages: await db.portalMessage.count()
      });
      const before = await snapshot();
      const expectDenial = async input => {
        const denied = await call("preview_send_staff_message", input, tokens.access_token);
        assert.equal(denied.isError, true);
        assert.equal(denied.structuredContent.error, firstMessageDenial);
        assert.deepEqual(await snapshot(),before,"denied preview must not stage or send anything");
      };
      // Same response for a missing and an existing but inaccessible order.
      await expectDenial(args);
      await expectDenial({...args,order_id:denialOrder.id});
      // With sender access, missing targets and recipients without the
      // relevant department grant still cannot create previews.
      await db.portalSetting.update({where:{key:userKey},data:{value:users.map(u=>u.id==="ci-admin"?{...u,pageAccess:{restock:true}}:u)}});
      await expectDenial(args);
      await expectDenial({...args,order_id:denialOrder.id});
    } finally {
      await db.portalSetting.update({where:{key:userKey},data:{value:users}});
      await db.supplierOrder.delete({where:{id:denialOrder.id}});
    }
    const narrowed = await refresh(client, tokens.refresh_token, "portal:read");
    assert.equal(narrowed.status, 200);
    const read = await narrowed.json();
    assert.equal(read.scope, "portal:read");
    assert.equal((await rpc("tools/list", {}, tokens.access_token)).status, 401);
    assert.equal((await call("list_staff_users", {}, read.access_token)).isError, false);
    // Read-only sample / design details, using actual disposable Prisma records.
    const designBearer = read.access_token;
    // The public search read must enforce current page grants and must not
    // create a service user or contact a shop when no offline session exists.
    const searchSnapshot = async () => ({
      settings: await db.portalSetting.findMany({orderBy:{key:"asc"}}),
      sessions: await db.session.count(),
      pending: await db.mcpPendingChange.count(),
      messages: await db.portalMessage.count()
    });
    const searchArgs = {query:"Synthetic Dress"};
    const searchDenied = async () => {
      const before = await searchSnapshot();
      const result = await call("search_products",searchArgs,designBearer);
      assert.equal(result.isError,true);
      assert.equal(result.structuredContent.error,"Product search requires current Reorder Planner permission");
      assert.deepEqual(await searchSnapshot(),before);
    };
    await searchDenied();
    await db.portalSetting.update({where:{key:userKey},data:{value:users.map(u=>u.id==="ci-admin"?{...u,pageAccess:{reorder:true}}:u)}});
    assert.equal(await db.session.count(),0);
    const beforeSearch = await searchSnapshot();
    const noShop = await call("search_products",searchArgs,designBearer);
    assert.equal(noShop.isError,true);
    assert.match(noShop.structuredContent.error,/unique offline shop session/);
    assert.deepEqual(await searchSnapshot(),beforeSearch);
    await db.portalSetting.update({where:{key:userKey},data:{value:users}});
    await searchDenied();

    // Product prices: exercise the actual read-only MCP route with synthetic costing data.
    // Before a saved fabric snapshot exists, the read must fail rather than initialize storage.
    const pricingFabricKey = "production-portal-fabric-manual-sheets-v1";
    const pricingInfoKey = "production-portal-product-info-v2";
    const pricingSnapshot = async () => ({
      settings: await db.portalSetting.findMany({ orderBy: { key: "asc" } }),
      pending: await db.mcpPendingChange.count(),
      messages: await db.portalMessage.count(),
    });
    const setPriceGrant = (pageAccess, role="admin") => db.portalSetting.update({where:{key:userKey},data:{value:users.map(u=>u.id==="ci-admin"?{...u,role,pageAccess}:u)}});
    const priceDenied = async () => {
      const result = await call("get_product_prices",{titles:["CI Dress Amber"]},read.access_token);
      assert.equal(result.isError,true);
      assert.deepEqual(result.structuredContent,{error:"Product price access requires current Packing Lists page permission"});
    };
    await priceDenied();
    await setPriceGrant({restock:true});
    await priceDenied();
    await setPriceGrant({packing:true});
    const beforeMissingPrice = await pricingSnapshot();
    assert.equal((await rpc("tools/call", {name:"get_product_prices",arguments:{titles:["CI Dress Amber"]}},null)).status,401);
    const noFabric = await call("get_product_prices", {titles:["CI Dress Amber"]},read.access_token);
    assert.equal(noFabric.isError,true,"read must not initialize missing fabric snapshot");
    assert.notEqual(noFabric.structuredContent.error,"Product price access requires current Packing Lists page permission");
    assert.deepEqual(await pricingSnapshot(),beforeMissingPrice);
    // Aisling's costing GET and MCP share the same report calculation.
    // With no saved fabric snapshot, neither may initialize legacy storage.
    const reportRange = {from:"2026-01-15",to:"2026-01-15"};
    const aislingReport = async () => {
      const oldKey = process.env.AISLING_API_KEY;
      try {
        process.env.AISLING_API_KEY = "synthetic-report-ci-key";
        const response = await handle(new Request(origin + "/api/aisling/costing?" + new URLSearchParams(reportRange), {
          headers: {"x-api-key":"synthetic-report-ci-key"}
        }));
        assert.equal(response.status,200);
        assert.equal(response.headers.get("cache-control"),"no-store");
        return await response.json();
      } finally {
        if (oldKey === undefined) delete process.env.AISLING_API_KEY;
        else process.env.AISLING_API_KEY = oldKey;
      }
    };
    const denyCosting = async () => {
      const before = await pricingSnapshot();
      const denied = await call("costing_report",reportRange,read.access_token);
      assert.equal(denied.isError,true);
      assert.deepEqual(denied.structuredContent,{error:"Costing report access requires an active Super Admin"});
      assert.deepEqual(await pricingSnapshot(),before);
    };
    await denyCosting(); // Packing Lists access is not financial reporting access.
    await setPriceGrant({restock:true});
    await denyCosting();
    await setPriceGrant({});
    await denyCosting();
    await setPriceGrant({},"superadmin");
    const beforeMissingReport = await pricingSnapshot();
    const missingSnapshotReport = await call("costing_report",reportRange,read.access_token);
    assert.equal(missingSnapshotReport.isError,false);
    assert.equal(missingSnapshotReport.structuredContent.ok,true);
    assert.equal(missingSnapshotReport.structuredContent.pieces,0);
    assert.deepEqual(await aislingReport(),missingSnapshotReport.structuredContent);
    assert.deepEqual(await pricingSnapshot(),beforeMissingReport,"costing reads must not initialize fabric storage");
    await setPriceGrant({packing:true});
    await denyCosting(); // Same bearer after Super Admin role removal.

    await db.portalSetting.create({data:{key:pricingInfoKey,value:{
      categories:[{id:"ci-category",name:"CI category",styles:[
        {id:"ci-dress",name:"CI Dress",averageMeters:1,stitchingCost:50},
        {id:"ci-unpriced",name:"CI Unpriced",averageMeters:1}
      ]}],
      titlePriceOverrides:{"ci dress manual":137.5}
    }}});
    await db.portalSetting.create({data:{key:pricingFabricKey,value:[
      {gid:"ci-price-stock",kind:"stock",name:"CI prices",headers:["Name","Cost per Meter","Meters in Stock"],rows:[
        ["Amber","100","20"],["Birch","200","20"],["Cedar","400","20"],["Dahlia","700","20"],
        ["Duplicate","100","20"],["Duplicate","200","20"]
      ]}
    ]}});
    try {
      const titles=["CI Dress Amber","CI Dress Birch","CI Dress Cedar","CI Dress Dahlia",
        "CI Dress Manual","CI Dress Duplicate","CI Unpriced Amber","CI unknown"];
      const beforePricing = await pricingSnapshot();
      const prices = await call("get_product_prices",{titles},read.access_token);
      assert.equal(prices.isError,false);
      assert.equal(prices.structuredContent.ok,true);
      const results = prices.structuredContent.prices;
      assert.deepEqual(results.map(row=>row.title),titles);
      // 5% fabric wastage; current factory cost 30/80/100, profit 20/17.5/15/12.5%.
      assert.deepEqual(results.map(row=>row.price_rupees),[220,390,640,980,137.5,null,null,null]);
      assert.ok(results.slice(0,5).every(row=>row.missing===null));
      assert.match(results[5].missing,/2 fabrics/i);
      assert.match(results[6].missing,/stitching cost or average meters/i);
      assert.match(results[7].missing,/No style matched/i);
      assert.deepEqual(await pricingSnapshot(),beforePricing,"read-only pricing must preserve settings and queues");
      await setPriceGrant({});
      await priceDenied();
      await setPriceGrant({},"superadmin");
      const superPrices = await call("get_product_prices",{titles},read.access_token);
      assert.equal(superPrices.isError,false);
      assert.deepEqual(superPrices.structuredContent,prices.structuredContent);
      await db.portalSetting.update({where:{key:userKey},data:{value:users}});
      console.log("Product price reads: Packing Lists grant, same-token revocation, Super Admin and preservation verified");
      const shipment = await db.packingList.create({data:{
        title:"CI costing shipment",shipmentDate:new Date("2026-01-15T12:00:00Z"),
        lines:{create:[
          {productTitle:"CI Dress Amber",qtys:{S:2}},
          {productTitle:"CI Dress Amber",qtys:{M:3},priceRupees:250},
          {productTitle:"CI Bag",qtys:{S:2},priceRupees:10},
          {productTitle:"CI unknown",qtys:{S:1}}
        ]}
      }});
      try {
        await denyCosting();
        await setPriceGrant({},"superadmin");
        const beforeReport = { ...await pricingSnapshot(), shipment: await db.packingList.findUnique({where:{id:shipment.id},include:{lines:true}}) };
        const report = await call("costing_report",reportRange,read.access_token);
        assert.equal(report.isError,false);
        const result = report.structuredContent;
        assert.equal(result.ok,true);
        assert.equal(result.pieces,8);
        assert.equal(result.garment_pieces,6);
        assert.equal(result.non_garment_pieces,2);
        assert.equal(result.priced_pieces,7);
        assert.equal(result.costed_pieces,5);
        assert.equal(result.sales_rupees,1210);
        assert.equal(result.sales_rupees_on_costed,1190);
        assert.equal(result.variable_rupees_on_costed,775);
        assert.equal(result.non_garment_sales_rupees,20);
        assert.deepEqual(result.missing.map(row=>[row.title,row.pieces]),[["CI unknown",1]]);
        assert.deepEqual(await aislingReport(),result,"Aisling GET and MCP must agree");
        assert.deepEqual({ ...await pricingSnapshot(), shipment: await db.packingList.findUnique({where:{id:shipment.id},include:{lines:true}}) },beforeReport);
        await setPriceGrant({packing:true});
        await denyCosting();
        assert.deepEqual(await aislingReport(),result,"Independent Aisling API remains unchanged after portal grant removal");
        await db.portalSetting.update({where:{key:userKey},data:{value:users}});
        console.log("Costing report reads: Super Admin, same-token role removal, Aisling API parity and preservation verified");
        // Packing list read permissions use current page grants, not grant-time role.
        const setPackingGrant = (pageAccess, role="admin") => db.portalSetting.update({where:{key:userKey},data:{value:users.map(u=>u.id==="ci-admin"?{...u,role,pageAccess}:u)}});
        const denyShipmentReads = async () => {
          for (const [name,args] of [["list_shipments",{}],["get_shipment",{shipment_id:shipment.id}],["get_shipment",{shipment_id:2147483647}]]) {
            const result = await call(name,args,designBearer);
            assert.equal(result.isError,true,name);
            assert.deepEqual(result.structuredContent,{error:"Shipment access requires current Packing Lists page permission"});
          }
        };
        const allowShipmentReads = async () => {
          const before = {...await pricingSnapshot(), shipment:await db.packingList.findUnique({where:{id:shipment.id},include:{lines:true}})};
          const listing = await call("list_shipments",{},designBearer);
          assert.equal(listing.isError,false);
          const item = listing.structuredContent.shipments.find(s=>s.shipment_id===shipment.id);
          assert.equal(item.pieces,8);
          const detail = await call("get_shipment",{shipment_id:shipment.id},designBearer);
          assert.equal(detail.isError,false);
          assert.equal(detail.structuredContent.id,shipment.id);
          assert.equal(detail.structuredContent.lines.length,4);
          assert.deepEqual({...await pricingSnapshot(),shipment:await db.packingList.findUnique({where:{id:shipment.id},include:{lines:true}})},before);
        };
        try {
          await denyShipmentReads();
          await setPackingGrant({restock:true});
          await denyShipmentReads();
          await setPackingGrant({packing:true});
          await allowShipmentReads();
          await setPackingGrant({});
          await denyShipmentReads();
          await setPackingGrant({},"superadmin");
          await allowShipmentReads();
        } finally {
          await db.portalSetting.update({where:{key:userKey},data:{value:users}});
        }
        console.log("Shipment MCP list and detail: current Packing Lists grant, Super Admin, revocation and preservation verified");
      } finally {
        await db.packingList.delete({where:{id:shipment.id}});
      }
    } finally {
      // Only disposable CI fixture records created above, before subsequent fabric tests.
      await db.portalSetting.delete({where:{key:pricingFabricKey}});
      await db.portalSetting.delete({where:{key:pricingInfoKey}});
    }
    const fixtureSample = await db.sample.create({data:{name:"CI detail sample",iterations:{create:[
      {version:1,name:"Earlier",notes:"earlier note",images:["CI-PRIVATE-IMAGE"],taggedUsers:["CI-PRIVATE-TAG"]},
      {version:2,name:"Latest",notes:"x".repeat(2100),factoryCost:"12.50",images:["CI-PRIVATE-IMAGE"],thumbnail:"CI-PRIVATE-THUMB"}
    ]}}});
    const boardV1 = await db.visionBoard.create({data:{name:"CI board v1",items:{create:[
      {name:"Second",sortOrder:2,notes:"second note",fields:["CI-PRIVATE-FIELD"]},
      {name:"First",sortOrder:1,images:["CI-PRIVATE-IMAGE"]}
    ]}}});
    const boardV2 = await db.visionBoardV2.create({data:{name:"CI board v2",items:{create:[
      {name:"Second v2",sortOrder:2,notes:"y".repeat(2100),fields:["CI-PRIVATE-FIELD"]},
      {name:"First v2",sortOrder:1,status:"under_consideration",thumbnail:"CI-PRIVATE-THUMB"}
    ]}}});
    const designSnapshot = async () => ({
      samples:await db.sample.findMany({orderBy:{id:"asc"},include:{iterations:{orderBy:{id:"asc"}}}}),
      boards:await db.visionBoard.findMany({orderBy:{id:"asc"},include:{items:{orderBy:{id:"asc"}}}}),
      boardsV2:await db.visionBoardV2.findMany({orderBy:{id:"asc"},include:{items:{orderBy:{id:"asc"}}}}),
      pending:await db.mcpPendingChange.count(),messages:await db.portalMessage.count()
    });
    const beforeDesign = await designSnapshot();
    const designList = await rpc("tools/list",{},designBearer);
    assert.equal(designList.status,200);
    const designTools = (await designList.json()).result.tools;
    for(const name of ["get_sample_detail","get_vision_board_detail"]){
      assert.equal(designTools.find(t=>t.name===name)?.annotations?.readOnlyHint,true,name);
      assert.equal((await rpc("tools/call",{name,arguments:{}},null)).status,401);
    }
    const checkRead = async(name,args)=>{
      const detail=await call(name,args,designBearer);
      assert.equal(detail.isError,false,name);
      assert.doesNotMatch(JSON.stringify(detail),/CI-PRIVATE-|taggedUsers|thumbnail|"images"|"fields"/);
      return detail.structuredContent;
    };
    const setSampleGrant = pageAccess => db.portalSetting.update({where:{key:userKey},data:{value:users.map(u=>u.id==="ci-admin"?{...u,pageAccess}:u)}});
    const denySampleRead = async () => {
      for (const [name,args] of [["list_samples",{search:"CI detail sample"}],["get_sample_detail",{sample_id:fixtureSample.id}],["get_sample_detail",{sample_id:2147483647}]]) {
        const denied = await call(name,args,designBearer);
        assert.equal(denied.isError,true,name);
        assert.deepEqual(denied.structuredContent,{error:"Sample access requires current Samples page permission"});
      }
    };
    await denySampleRead();
    await setSampleGrant({restock:true});
    await denySampleRead();
    await setSampleGrant({samples:true});
    const sampleList = await checkRead("list_samples",{search:"CI detail sample",limit:1});
    assert.equal(sampleList.samples[0].id,fixtureSample.id);
    assert.equal(sampleList.samples[0].iterations[0].version,2);
    const firstSample=await checkRead("get_sample_detail",{sample_id:fixtureSample.id,limit:1});
    assert.equal(firstSample.sample.id,fixtureSample.id);
    assert.equal(firstSample.iterations[0].version,2);
    assert.equal(firstSample.iterations[0].notes,"x".repeat(2000)+" [truncated]");
    assert.equal(firstSample.next_offset,1);
    const secondSample=await checkRead("get_sample_detail",{sample_id:fixtureSample.id,offset:1,limit:1});
    assert.equal(secondSample.iterations[0].version,1);
    assert.equal(secondSample.next_offset,null);
    await setSampleGrant({});
    await denySampleRead();
    // Ordinary admins must not access the Super Admin-only Vision Board, even with a read grant.
    const checkVisionDenied = async () => {
      for (const [version,board] of [[1,boardV1],[2,boardV2]]) {
        for (const [name,args] of [["list_vision_boards",{version,limit:1}],["get_vision_board_detail",{board_id:board.id,version,limit:1}]]) {
          const denied = await call(name,args,designBearer);
          assert.equal(denied.isError,true,name);
          assert.deepEqual(denied.structuredContent,{error:"Vision Board access requires an active Super Admin"});
        }
      }
    };
    await checkVisionDenied();
    // Synthetic fixture only. Same bearer must follow current role, not cached grant-time role.
    await db.portalSetting.update({where:{key:userKey},data:{value:users.map(u=>u.id==="ci-admin"?{...u,role:"superadmin"}:u)}});
    for(const [version,board,expected] of [[1,boardV1,"First"],[2,boardV2,"First v2"]]){
      const listedBoards=await checkRead("list_vision_boards",{version,limit:1});
      assert.equal(listedBoards.boards[0].id,board.id);
      const first=await checkRead("get_vision_board_detail",{board_id:board.id,version,limit:1});
      assert.equal(first.version,version);
      assert.equal(first.board.id,board.id);
      assert.equal(first.items[0].name,expected);
      assert.equal(first.next_offset,1);
      if(version===2) assert.equal(first.items[0].status,"under_consideration");
      const second=await checkRead("get_vision_board_detail",{board_id:board.id,version,offset:1,limit:1});
      assert.equal(second.next_offset,null);
      assert.equal(second.items[0].name,version===1?"Second":"Second v2");
      if(version===2) assert.equal(second.items[0].notes,"y".repeat(2000)+" [truncated]");
    }
    assert.equal((await checkRead("get_sample_detail",{sample_id:fixtureSample.id,limit:1})).sample.id,fixtureSample.id);
    assert.equal((await checkRead("list_samples",{search:"CI detail sample"})).samples[0].id,fixtureSample.id);
    assert.equal((await call("get_sample_detail",{sample_id:2147483647},designBearer)).isError,true);
    assert.equal((await call("get_vision_board_detail",{board_id:2147483647,version:2},designBearer)).isError,true);
    await db.portalSetting.update({where:{key:userKey},data:{value:users}});
    await checkVisionDenied();
    // Cross-department activity payloads require current Super Admin authority.
    // Both rows are fictional and exist only in the disposable HTTP schema.
    const auditEntity = "2147483646";
    const activityFixture = await db.activityLog.create({data:{action:"synthetic",entity:"fabric_row",entityId:auditEntity,toValue:"Synthetic restricted activity"}});
    const auditFixture = await db.mcpAuditLog.create({data:{tool:"synthetic",kind:"fabric_staff_message",entityId:auditEntity,outcome:"applied",before:{notes:"Synthetic restricted before"},after:{notes:"Synthetic restricted after"}}});
    try {
      const denyActivity = async () => {
        for (const args of [{limit:5},{limit:5,order_id:Number(auditEntity)}]) {
          const denied=await call("recent_activity",args,designBearer);
          assert.equal(denied.isError,true);
          assert.deepEqual(denied.structuredContent,{error:"Recent activity requires an active Super Admin"});
        }
      };
      await denyActivity();
      await db.portalSetting.update({where:{key:userKey},data:{value:users.map(u=>u.id==="ci-admin"?{...u,pageAccess:{fabric:true}}:u)}});
      await denyActivity();
      await db.portalSetting.update({where:{key:userKey},data:{value:users.map(u=>u.id==="ci-admin"?{...u,role:"superadmin"}:u)}});
      const allowed=await checkRead("recent_activity",{limit:5,order_id:Number(auditEntity)});
      assert.equal(allowed.portal_activity[0].value,"Synthetic restricted activity");
      assert.deepEqual(allowed.chatgpt_actions[0].before,{notes:"Synthetic restricted before"});
      assert.deepEqual(allowed.chatgpt_actions[0].after,{notes:"Synthetic restricted after"});
      await db.portalSetting.update({where:{key:userKey},data:{value:users}});
      await denyActivity();
      assert.deepEqual(await db.activityLog.findUniqueOrThrow({where:{id:activityFixture.id}}),activityFixture);
      assert.deepEqual(await db.mcpAuditLog.findUniqueOrThrow({where:{id:auditFixture.id}}),auditFixture);
    } finally {
      await db.portalSetting.update({where:{key:userKey},data:{value:users}});
      await db.activityLog.delete({where:{id:activityFixture.id}});
      await db.mcpAuditLog.delete({where:{id:auditFixture.id}});
    }
    await denySampleRead();
    await setSampleGrant({samples:true});
    assert.equal((await checkRead("get_sample_detail",{sample_id:fixtureSample.id,limit:1})).sample.id,fixtureSample.id);
    await db.portalSetting.update({where:{key:userKey},data:{value:users}});
    assert.deepEqual(await designSnapshot(),beforeDesign,"design reads must not change any fixture or queue");
    console.log("Sample MCP list and detail: current page grant, Super Admin, revocation, pagination and preservation verified");
    // The two collection spreadsheet pages share a table, but not permissions.
    const collectionSheets = [];
    const collectionRowMessages = [];
    try {
      for (const kind of ["collection","jj-new","unknown-ci-kind"]) {
        collectionSheets.push(await db.collection.create({data:{name:"Synthetic "+kind,kind,columns:[{key:"notes"}],rows:[{__rowKey:"ci-sheet-row",notes:"Synthetic "+kind+" row"},{notes:"Second row"}]}}));
      }
      for (const sheet of collectionSheets) {
        collectionRowMessages.push(await db.portalMessage.create({data:{orderId:sheet.id,entityType:"collection_row",entityKey:"ci-sheet-row",field:"notes",userId:"ci-staff",userName:"Synthetic Staff",body:"CI collection row scope "+sheet.kind}}));
      }
      // Invalid historical references must remain stored but must not leak.
      for (const invalid of [{entityKey:"missing-ci-row",field:"notes"},{entityKey:"ci-sheet-row",field:"costPrice"}]) {
        collectionRowMessages.push(await db.portalMessage.create({data:{orderId:collectionSheets[0].id,entityType:"collection_row",...invalid,userId:"ci-staff",userName:"Synthetic Staff",body:"CI collection row scope invalid"}}));
      }
      const setSheetGrant = (pageAccess,role="admin") => db.portalSetting.update({where:{key:userKey},data:{value:users.map(u=>u.id==="ci-admin"?{...u,role,pageAccess}:u)}});
      const deniedWithoutGrant = async () => {
        for (const [name,args] of [["list_new_collections",{}],["get_new_collection",{collection_id:collectionSheets[0].id}]]) {
          const denied=await call(name,args,designBearer);
          assert.equal(denied.isError,true);
          assert.deepEqual(denied.structuredContent,{error:"Collection access requires current Collections or JJ New Products page permission"});
        }
      };
      const checkSheetKinds = async (allowedKinds) => {
        const listing=await call("list_new_collections",{},designBearer);
        assert.equal(listing.isError,false);
        const entries=listing.structuredContent.collections;
        assert.ok(entries.every(c=>allowedKinds.includes(c.kind)));
        const missing=await call("get_new_collection",{collection_id:2147483647},designBearer);
        assert.equal(missing.isError,true);
        for (const sheet of collectionSheets) {
          const detail=await call("get_new_collection",{collection_id:sheet.id,max_rows:1},designBearer);
          if (allowedKinds.includes(sheet.kind)) {
            assert.ok(entries.some(c=>c.collection_id===sheet.id && c.rows===2));
            assert.equal(detail.isError,false);
            assert.equal(detail.structuredContent.id,sheet.id);
            assert.equal(detail.structuredContent.total_rows,2);
            assert.deepEqual(detail.structuredContent.rows,[{__rowKey:"ci-sheet-row",notes:"Synthetic "+sheet.kind+" row"}]);
          } else {
            assert.ok(!entries.some(c=>c.collection_id===sheet.id));
            assert.equal(detail.isError,true);
            assert.deepEqual(detail.structuredContent,missing.structuredContent);
          }
        }
      };
      const checkRowMessages = async (allowedKinds) => {
        const exact = (sheet, overrides={}) => call("list_staff_messages",{entity_type:"collection_row",order_id:sheet.id,entity_key:"ci-sheet-row",field:"notes",...overrides},designBearer);
        const denied = await exact(collectionSheets[0],{order_id:2147483647});
        assert.equal(denied.isError,true);
        for (const sheet of collectionSheets) {
          const result = await exact(sheet);
          if (allowedKinds.includes(sheet.kind)) {
            assert.equal(result.isError,false);
            assert.ok(result.structuredContent.messages.some(m=>m.id===collectionRowMessages[collectionSheets.indexOf(sheet)].id));
          } else {
            assert.equal(result.isError,true);
            assert.deepEqual(result.structuredContent,denied.structuredContent);
          }
        }
        for (const overrides of [{entity_key:"missing-ci-row"},{field:"costPrice"},{entity_key:""}]) {
          const result=await exact(collectionSheets[0],overrides);
          assert.equal(result.isError,true);
          assert.deepEqual(result.structuredContent,denied.structuredContent);
        }
        for (const filters of [{search:"CI collection row scope"},{recipient_id:"ci-staff",order_id:collectionSheets[0].id}]) {
          const result=await call("list_staff_messages",filters,designBearer);
          assert.equal(result.isError,false);
          assert.ok(result.structuredContent.messages.every(m=>m.entityType!=="collection_row"));
        }
      };
      await setSheetGrant({fabric:true});
      await deniedWithoutGrant();
      await checkRowMessages([]);
      await setSheetGrant({collections:true});
      await checkSheetKinds(["collection"]);
      await checkRowMessages(["collection"]);
      await setSheetGrant({"jj-new-products":true});
      await checkSheetKinds(["jj-new"]);
      await checkRowMessages(["jj-new"]);
      await setSheetGrant({collections:true,"jj-new-products":true});
      await checkSheetKinds(["collection","jj-new"]);
      await checkRowMessages(["collection","jj-new"]);
      await setSheetGrant({},"superadmin");
      await checkSheetKinds(["collection","jj-new"]);
      await checkRowMessages(["collection","jj-new"]);
      await setSheetGrant({});
      await deniedWithoutGrant();
      await checkRowMessages([]);
      for (const message of collectionRowMessages) assert.deepEqual(await db.portalMessage.findUniqueOrThrow({where:{id:message.id}}),message);
      console.log("Collection row MCP HTTP: exact cell scope, current grants, missing cells and unchanged messages verified");
      for (const sheet of collectionSheets) assert.deepEqual(await db.collection.findUniqueOrThrow({where:{id:sheet.id}}),sheet);
      console.log("Collection sheet MCP HTTP: kind isolation, current grants, hidden IDs and unchanged fixtures verified");
    } finally {
      await db.portalSetting.update({where:{key:userKey},data:{value:users}});
      for (const message of collectionRowMessages) await db.portalMessage.delete({where:{id:message.id}});
      for (const sheet of collectionSheets) await db.collection.delete({where:{id:sheet.id}});
    }
    // Actual built MCP collection checklist reader, using synthetic scoped tasks and unread note.
    const taskKey = "collections-tasks-v1";
    const taskArgs = {scope_type:"group",scope_id:"ci-group"};
    const task = {id:"ci-t2",scopeType:"group",scopeId:"ci-group",scopeName:"CI group",
      text:"x".repeat(2001),assigneeId:"ci-staff",assigneeName:"Synthetic Staff",due:"2026-12-10",
      done:false,doneAt:null,imageKey:"CI-PRIVATE-TASK-IMAGE",createdAt:"2026-01-01"};
    assert.equal(designTools.find(t=>t.name==="list_collection_tasks")?.annotations?.readOnlyHint,true);
    assert.equal((await rpc("tools/call",{name:"list_collection_tasks",arguments:taskArgs},null)).status,401);
    const collectionNote = await db.portalMessage.create({data:{userId:"ci-admin",userName:"Synthetic Admin",
      fromName:"Synthetic Staff",entityType:"collection_group",orderId:0,entityKey:"ci-group",
      field:"hub_note",body:"CI-PRIVATE-COLLECTION-NOTE"}});
    const taskSnapshot = async()=>({
      settings:await db.portalSetting.findMany({orderBy:{key:"asc"}}),
      messages:await db.portalMessage.findMany({orderBy:{id:"asc"}}),
      pending:await db.mcpPendingChange.findMany({orderBy:{id:"asc"}})
    });
    try {
      await db.portalSetting.create({data:{key:taskKey,value:{tasks:[
        task,{...task,id:"ci-t1",done:true,doneAt:"2026-12-01"},
        {...task,id:"ci-t3",scopeId:"ci-other",text:"CI-PRIVATE-OTHER-SCOPE"},
        {...task,id:"ci-t4",scopeType:"collection",scopeId:"123",text:"CI sheet task"}
      ],metadata:"preserve"}}});
      const denied = await call("list_collection_tasks",taskArgs,designBearer);
      assert.equal(denied.isError,true);
      assert.match(denied.structuredContent.error,/active Super Admin/);
      // The generic message reader must not bypass the checklist role boundary,
      // including recipient, body, field, entity key and order ID searches.
      const hubSearch = {search:"CI-PRIVATE-COLLECTION-NOTE"};
      const denyHubMessages = async () => {
        for (const entity_type of ["collection_group","collection_sheet","collection_task"]) {
          const result = await call("list_staff_messages",{entity_type},designBearer);
          assert.equal(result.isError,true);
          assert.match(result.structuredContent.error,/active Super Admin/);
        }
        for (const filters of [hubSearch,{recipient_id:"ci-admin"},{field:"hub_note"},{entity_key:"ci-group"},{order_id:0}]) {
          const result = await call("list_staff_messages",filters,designBearer);
          assert.equal(result.isError,false);
          assert.ok(result.structuredContent.messages.every(m=>!["collection_group","collection_sheet","collection_task"].includes(m.entityType)));
          assert.doesNotMatch(JSON.stringify(result),/CI-PRIVATE-COLLECTION-NOTE/);
        }
      };
      const beforeDenied = await taskSnapshot();
      await denyHubMessages();
      assert.deepEqual(await taskSnapshot(),beforeDenied);
      await db.portalSetting.update({where:{key:userKey},data:{value:users.map(u=>u.id==="ci-admin"?{...u,role:"superadmin"}:u)}});
      const beforeTasks = await taskSnapshot();
      const allowedNote = await call("list_staff_messages",{entity_type:"collection_group",order_id:0,entity_key:"ci-group",field:"hub_note"},designBearer);
      assert.equal(allowedNote.isError,false);
      assert.ok(allowedNote.structuredContent.messages.some(m=>m.id===collectionNote.id && m.body==="CI-PRIVATE-COLLECTION-NOTE" && m.readAt===null));
      const allowedBroad = await call("list_staff_messages",hubSearch,designBearer);
      assert.equal(allowedBroad.isError,false);
      assert.ok(allowedBroad.structuredContent.messages.some(m=>m.id===collectionNote.id));
      const first = await checkRead("list_collection_tasks",{...taskArgs,limit:1});
      assert.equal(first.total,2);
      assert.equal(first.next_offset,1);
      assert.equal(first.tasks[0].id,"ci-t1");
      assert.equal(first.tasks[0].done,true);
      assert.equal(first.tasks[0].assignee_id,"ci-staff");
      assert.equal(first.tasks[0].due,"2026-12-10");
      assert.equal(first.tasks[0].text.length,2000);
      assert.equal(first.tasks[0].text_truncated,true);
      const next = await checkRead("list_collection_tasks",{...taskArgs,offset:1,limit:1});
      assert.equal(next.tasks[0].id,"ci-t2");
      assert.equal(next.next_offset,null);
      assert.equal(next.tasks[0].done,false);
      const sheet = await checkRead("list_collection_tasks",{scope_type:"collection",scope_id:"123"});
      assert.deepEqual(sheet.tasks.map(t=>t.id),["ci-t4"]);
      assert.equal((await checkRead("list_collection_tasks",{scope_type:"group",scope_id:"missing"})).total,0);
      assert.equal((await call("list_collection_tasks",{scope_type:"collection",scope_id:"01"},designBearer)).isError,true);
      assert.deepEqual(await taskSnapshot(),beforeTasks,"checklist reads preserve settings, unread notes and pending changes");
      await db.portalSetting.update({where:{key:taskKey},data:{value:[task,task]}});
      const beforeAmbiguous = await taskSnapshot();
      assert.equal((await call("list_collection_tasks",taskArgs,designBearer)).isError,true);
      assert.deepEqual(await taskSnapshot(),beforeAmbiguous);
      await db.portalSetting.update({where:{key:taskKey},data:{value:[{id:"broken"}]}});
      const beforeMalformed = await taskSnapshot();
      assert.equal((await call("list_collection_tasks",taskArgs,designBearer)).isError,true);
      assert.deepEqual(await taskSnapshot(),beforeMalformed);
      await db.portalSetting.update({where:{key:userKey},data:{value:users}});
      assert.equal((await call("list_collection_tasks",taskArgs,designBearer)).isError,true,"same bearer follows demoted role");
      const afterDemotion = await taskSnapshot();
      await denyHubMessages();
      assert.deepEqual(await taskSnapshot(),afterDemotion);
      console.log("Collection Hub message MCP HTTP: explicit and broad role filtering, demotion and read-only preservation verified");
      console.log("Collection checklist MCP HTTP: role, scope, pagination and read-only preservation verified");
    } finally {
      // Only fixtures created above in the guarded disposable schema.
      await db.portalSetting.update({where:{key:userKey},data:{value:users}});
      await db.portalSetting.deleteMany({where:{key:taskKey}});
      await db.portalMessage.delete({where:{id:collectionNote.id}});
    }
    for (const name of ["preview_send_staff_message", "preview_send_fabric_staff_message", "preview_staff_thread_reply",
      "preview_create_production_order", "confirm_change", "cancel_change"]) {
      const denied = await call(name, {}, read.access_token);
      assert.equal(denied.isError, true, name);
      assert.match(denied.structuredContent.error, /lacks the portal:write permission/, name);
    }
    assert.equal((await refresh(client, read.refresh_token, "portal:read portal:write")).status, 400);
    assert.equal((await rpc("tools/list", {}, read.access_token)).status, 200);
    // Inject a real database revocation failure, only in this disposable schema.
    await db.$executeRawUnsafe(`CREATE FUNCTION mcp_http_test.reject_test_revocation()
      RETURNS trigger LANGUAGE plpgsql AS 'BEGIN
        RAISE EXCEPTION ''synthetic revocation failure'';
      END;'`);
    try {
      await db.$executeRawUnsafe(`CREATE TRIGGER reject_test_revocation
        BEFORE UPDATE OF "revokedAt" ON mcp_http_test."McpOAuthToken"
        FOR EACH ROW EXECUTE FUNCTION mcp_http_test.reject_test_revocation()`);
      try {
        const failed = await post("/oauth/revoke", new URLSearchParams({ token: tokens.access_token }));
        assert.equal(failed.status, 503, "failed revocation must not report success");
        assert.equal(failed.headers.get("cache-control"), "no-store");
        assert.equal(failed.headers.get("retry-after"), "5");
        assert.equal(await failed.text(), "", "no internal details leaked");
        assert.equal((await rpc("tools/list", {}, read.access_token)).status, 200,
          "failed revocation rolled back; client must assume token remains active");
        assert.equal(await db.mcpOAuthToken.count({ where: { clientId: client, revokedAt: { not: null } } }), 0);
      } finally {
        await db.$executeRawUnsafe(`DROP TRIGGER reject_test_revocation ON mcp_http_test."McpOAuthToken"`);
      }
    } finally {
      await db.$executeRawUnsafe(`DROP FUNCTION mcp_http_test.reject_test_revocation()`);
    }
    assert.equal((await post("/oauth/revoke", new URLSearchParams({ token: "unknown-synthetic-token" }))).status, 200,
      "RFC 7009 unknown tokens remain idempotent");
    const revoked = await post("/oauth/revoke", new URLSearchParams({ token: tokens.access_token }));
    assert.equal(revoked.status, 200);
    assert.equal((await rpc("tools/list", {}, read.access_token)).status, 401);
    assert.equal((await refresh(client, read.refresh_token)).status, 400);
    const rows = await db.mcpOAuthToken.findMany({ where: { clientId: client } });
    assert.equal(rows.length, 2);
    assert.ok(rows.every(r => r.revokedAt !== null));
    assert.ok(rows.some(r => r.accessTokenHash === hash(tokens.access_token)));
    assert.ok(rows.some(r => r.refreshTokenHash === hash(read.refresh_token)));
    assert.ok(rows.every(r => /^[a-f0-9]{64}$/.test(r.accessTokenHash) && /^[a-f0-9]{64}$/.test(r.refreshTokenHash)));
    const second = await connect("Synthetic Admin", password);
    const rotated = await refresh(second.client, second.tokens.refresh_token);
    assert.equal(rotated.status, 200);
    const successor = await rotated.json();
    assert.equal((await refresh(second.client, second.tokens.refresh_token)).status, 400);
    assert.equal((await rpc("tools/list", {}, successor.access_token)).status, 401);

    // Existing chat-approval executor, strictly fictional disposable CI only.
    // This does NOT verify independent human consent.
    const messaging = await connect("Synthetic Admin", password);
    const bearer = messaging.tokens.access_token;
    const fabricKey = "production-portal-fabric-manual-sheets-v1";
    const sheets = [
      { gid: "ci-sheet", name: "Synthetic stock", headers: ["Name", "Fabric Type", "Notes", "__rowKey"], rows: [
        ["Synthetic fabric", "Cotton", "", "ci-fabric", "preserve-extra-cell"],
        ["Synthetic fabric", "Linen", "Untouched note", "ci-other-fabric"]
      ] },
      { gid: "ci-other-sheet", name: "Other stock", headers: ["Name", "Fabric Type", "Notes", "__rowKey"], rows: [
        ["Other fabric", "Cotton", "Other note", "ci-third-fabric"]
      ] }
    ];
    await db.portalSetting.create({ data: { key: fabricKey, value: sheets } });
    const anchorQuery = { search: "Synthetic fabric", fabric_type: "Cotton" };
    assert.equal((await call("list_fabric_message_rows", anchorQuery, bearer)).isError, true, "ungranted OAuth admin cannot discover fabric anchors");
    const usersBeforeAnchor = (await db.portalSetting.findUniqueOrThrow({where:{key:userKey}})).value;
    let lookup;
    try {
      await db.portalSetting.update({where:{key:userKey},data:{value:usersBeforeAnchor.map(u=>u.id==="ci-admin"?{...u,pageAccess:{reorder:true}}:u)}});
      assert.equal((await call("list_fabric_message_rows", anchorQuery, bearer)).isError,true,"reorder grant alone does not permit fabric anchor discovery");
      await db.portalSetting.update({where:{key:userKey},data:{value:usersBeforeAnchor.map(u=>u.id==="ci-admin"?{...u,pageAccess:{fabric:true}}:u)}});
      lookup = await call("list_fabric_message_rows", anchorQuery, bearer);
      assert.equal(lookup.isError, false);
    } finally {
      await db.portalSetting.update({where:{key:userKey},data:{value:usersBeforeAnchor}});
    }
    assert.equal((await call("list_fabric_message_rows",anchorQuery,bearer)).isError,true,"revoked Fabric grant applies to the same OAuth token");
    assert.deepEqual((await db.portalSetting.findUniqueOrThrow({where:{key:fabricKey}})).value,sheets);
    assert.equal(await db.portalMessage.count(),0);
    assert.equal(await db.mcpPendingChange.count(),0);
    assert.equal(lookup.structuredContent.rows.length, 1);
    const anchor = lookup.structuredContent.rows[0];
    assert.equal(anchor.entity_key, "ci-fabric");
    assert.equal(anchor.sheet_id, "ci-sheet");
    assert.equal(anchor.message_ready, true);
    const input = { entity_key: anchor.entity_key, sheet_id: anchor.sheet_id, fabric_name: anchor.name,
      fabric_type: anchor.fabric_type, to: ["ci-staff", "ci-other-staff"], message: "Fictional ETA check" };
    const exactIds = ["ci-other-staff", "ci-staff"];
    const setFabricMessageGrant = pageAccess => db.portalSetting.update({where:{key:userKey},data:{value:usersBeforeAnchor.map(u=>u.id==="ci-admin"?{...u,pageAccess}:u)}});
    const deniedNewFabric = await call("preview_send_fabric_staff_message", input, bearer);
    assert.equal(deniedNewFabric.isError, true);
    assert.match(deniedNewFabric.structuredContent.error, /Fabric page access/);
    assert.equal(await db.mcpPendingChange.count(), 0);
    await setFabricMessageGrant({fabric:true});
    assert.equal((await call("preview_send_fabric_staff_message", { ...input, message: "Unapproved @SyntheticAdmin" }, bearer)).isError, true);
    assert.equal(await db.mcpPendingChange.count(), 0);
    const preview = await call("preview_send_fabric_staff_message", input, bearer);
    assert.equal(preview.isError, false);
    assert.equal(preview.structuredContent.status, "awaiting_approval");
    assert.deepEqual(preview.structuredContent.preview.notified.map(u => u.id).sort(), exactIds);
    const stale = await call("preview_send_fabric_staff_message", { ...input, message: "Competing fictional preview" }, bearer);
    assert.equal(stale.isError, false);
    const readSheet = async () => (await db.portalSetting.findUniqueOrThrow({ where: { key: fabricKey } })).value;
    assert.deepEqual(await readSheet(), sheets, "preview must not edit notes");
    assert.equal(await db.portalMessage.count(), 0, "preview must not send notifications");
    // Confirm without stored consent must fail without consuming the preview.
    assert.equal(preview.structuredContent.human_approval_required, true);
    const deniedConfirm = await call("confirm_change", { change_id: stale.structuredContent.change_id }, bearer);
    assert.equal(deniedConfirm.isError, true);
    assert.match(deniedConfirm.structuredContent.error, /authenticated human approval/);
    assert.equal((await db.mcpPendingChange.findUniqueOrThrow({ where: { id: stale.structuredContent.change_id } })).status, "pending");
    assert.deepEqual(await readSheet(), sheets);
    assert.equal(await db.portalMessage.count(), 0);
    // Human approval route: authorize only the competing fictional preview.
    // All requests go directly to the built handler, never to a real host.
    const humanOrigin = "https://approval.example.test";
    const humanPath = "/mcp-human-approval?change_id=" + encodeURIComponent(stale.structuredContent.change_id);
    const oldPublicUrl = process.env.MCP_PUBLIC_URL;
    const oldApprovalSecret = process.env.MCP_HUMAN_APPROVAL_SECRET;
    const human = async (form, headers = {}) => handle(new Request(humanOrigin + humanPath, {
      method: form ? "POST" : "GET",
      headers: form ? { "content-type": "application/x-www-form-urlencoded", origin: humanOrigin, ...headers } : headers,
      ...(form ? { body: new URLSearchParams(form) } : {})
    }));
    const credentials = { username: "Synthetic Admin", password };
    const approvalId = stale.structuredContent.change_id;
    const stored = () => db.mcpHumanApproval.findUnique({ where: { changeId: approvalId } });
    try {
      process.env.MCP_PUBLIC_URL = humanOrigin;
      delete process.env.MCP_HUMAN_APPROVAL_SECRET;
      assert.equal((await human(null)).status, 404, "page disabled without separate secret");
      process.env.MCP_HUMAN_APPROVAL_SECRET = randomBytes(32).toString("base64url");
      const landing = await human(null);
      assert.equal(landing.status, 200);
      assert.equal(landing.headers.get("cache-control"), "no-store");
      assert.match(landing.headers.get("content-security-policy"), /frame-ancestors 'none'/);
      assert.doesNotMatch(await landing.text(), /Competing fictional preview|Synthetic fabric/);
      assert.equal((await human(null, { authorization: "Bearer " + bearer })).status, 403);
      assert.equal((await human({ decision: "review", ...credentials }, { origin: "https://evil.example.test" })).status, 403);
      assert.equal((await human({ decision: "review", ...credentials }, { authorization: "Bearer " + bearer })).status, 403);
      assert.equal((await human({ decision: "approve", ...credentials })).status, 403, "credentials alone do not approve");
      assert.equal((await human({ decision: "review", username: "Synthetic Staff", password })).status, 403);
      assert.equal((await human({ decision: "review", username: "Synthetic Admin", password: "wrong-synthetic-password" })).status, 403);
      assert.equal(await stored(), null);
      async function review() {
        const res = await human({ decision: "review", ...credentials });
        assert.equal(res.status, 200);
        const html = await res.text();
        assert.match(html, /Competing fictional preview/);
        assert.match(html, /Synthetic fabric/);
        assert.match(html, /ci-fabric/);
        assert.match(html, /ci-other-staff/);
        assert.match(html, /ci-staff/);
        const nonce = html.match(/name="nonce" value="([A-Za-z0-9_-]{43})"/)?.[1];
        assert.ok(nonce, "signed challenge must have a form nonce");
        const cookie = res.headers.get("set-cookie");
        assert.match(cookie, /Secure; HttpOnly; SameSite=Strict/);
        return { nonce, cookie: cookie.split(";")[0] };
      }
      // Change only the exact synthetic grant in this disposable database.
      // An otherwise valid admin must not see details for a narrowed/revoked grant.
      const candidate = await db.mcpPendingChange.findUniqueOrThrow({ where: { id: approvalId } });
      const activeToken = await db.mcpOAuthToken.findFirstOrThrow({
        where: { grantId: candidate.grantId, rotatedAt: null, revokedAt: null }
      });
      assert.match(activeToken.scope, /portal:write/);
      try {
        await db.mcpOAuthToken.update({ where: { id: activeToken.id }, data: { scope: "portal:read" } });
        // Separate synthetic clients for independent grant-revocation cases; do not exhaust the real per-IP limit before replay assertions.
        const narrowedReview = await human({ decision: "review", ...credentials }, { "x-forwarded-for": "192.0.2.41" });
        assert.equal(narrowedReview.status, 403);
        assert.doesNotMatch(await narrowedReview.text(), /Competing fictional preview|Synthetic fabric/);
        await db.mcpOAuthToken.update({ where: { id: activeToken.id }, data: { scope: activeToken.scope, revokedAt: new Date() } });
        const revokedReview = await human({ decision: "review", ...credentials }, { "x-forwarded-for": "192.0.2.41" });
        assert.equal(revokedReview.status, 403);
        assert.doesNotMatch(await revokedReview.text(), /Competing fictional preview|Synthetic fabric/);
        assert.equal(await stored(), null);
        assert.deepEqual(await readSheet(), sheets);
        assert.equal(await db.portalMessage.count(), 0);
      } finally {
        await db.mcpOAuthToken.update({ where: { id: activeToken.id }, data: { scope: activeToken.scope, revokedAt: null } });
      }
      await setFabricMessageGrant({reorder:true});
      assert.ok(!(await call("list_pending_changes",{},bearer)).structuredContent.pending.some(r=>r.change_id===approvalId));
      const deniedFabricReview=await human({decision:"review",...credentials}, {"x-forwarded-for":"192.0.2.41"});
      assert.equal(deniedFabricReview.status,403);
      assert.doesNotMatch(await deniedFabricReview.text(),/Competing fictional preview|Synthetic fabric/);
      assert.equal(await stored(),null);
      await setFabricMessageGrant({fabric:true});
      const first = await review();
      assert.equal(await stored(), null, "review must not approve");
      assert.equal((await human({ decision: "approve", ...credentials, nonce: "B".repeat(43) }, { cookie: first.cookie })).status, 403);
      assert.equal(await stored(), null);
      assert.equal((await human({ decision: "cancel" })).status, 200);
      assert.equal(await stored(), null);
      const second = await review();
      const approved = await human({ decision: "approve", ...credentials, nonce: second.nonce }, { cookie: second.cookie });
      assert.equal(approved.status, 200);
      assert.match(await approved.text(), /Approval recorded/);
      const saved = await stored();
      assert.ok(saved);
      assert.equal(saved.approverPortalUserId, "ci-admin");
      assert.match(saved.digest, /^[a-f0-9]{64}$/);
      assert.ok(saved.expiresAt.getTime() - saved.approvedAt.getTime() <= 300000);
      assert.equal((await db.mcpPendingChange.findUniqueOrThrow({ where: { id: approvalId } })).status, "pending");
      assert.equal((await human({ decision: "approve", ...credentials, nonce: second.nonce }, { cookie: second.cookie })).status, 403);
      assert.deepEqual(await stored(), saved, "replay must not replace consent");
      // Verify the unchanged per-IP limiter separately on an unused documentation-only address.
      const limitedClient = { "x-forwarded-for": "192.0.2.45" };
      for (let attempt = 0; attempt < 10; attempt++) {
        const res = await human({ decision: "review", username: "Synthetic Staff", password }, limitedClient);
        assert.equal(res.status, 403, `attempt ${attempt + 1} must reach authorization`);
      }
      assert.equal((await human({ decision: "review", username: "Synthetic Staff", password }, limitedClient)).status, 429, "eleventh attempt must be rate limited");
      assert.deepEqual(await stored(), saved, "rate-limited client must not replace consent");
      assert.deepEqual(await readSheet(), sheets, "human approval page must not change notes");
      assert.equal(await db.portalMessage.count(), 0, "human approval page must not send messages");
    } finally {
      if (oldPublicUrl === undefined) delete process.env.MCP_PUBLIC_URL; else process.env.MCP_PUBLIC_URL = oldPublicUrl;
      if (oldApprovalSecret === undefined) delete process.env.MCP_HUMAN_APPROVAL_SECRET; else process.env.MCP_HUMAN_APPROVAL_SECRET = oldApprovalSecret;
    }
    const confirmArgs = { change_id: stale.structuredContent.change_id };
    const consentBeforeFabricRevocation=await stored();
    await setFabricMessageGrant({});
    assert.equal((await call("confirm_change",confirmArgs,bearer)).isError,true);
    assert.deepEqual(await stored(),consentBeforeFabricRevocation);
    assert.equal((await db.mcpPendingChange.findUniqueOrThrow({where:{id:approvalId}})).status,"pending");
    assert.deepEqual(await readSheet(),sheets);
    assert.equal(await db.portalMessage.count(),0);
    await setFabricMessageGrant({fabric:true});
    const applied = await call("confirm_change", confirmArgs, bearer);
    assert.equal(applied.isError, false);
    assert.equal(applied.structuredContent.status, "applied");
    const body = stale.structuredContent.preview.body;
    assert.ok((await stored()).consumedAt, "execution consumes stored consent");
    const expectedSheets = structuredClone(sheets);
    expectedSheets[0].rows[0][2] = body;
    assert.deepEqual(await readSheet(), expectedSheets, "only exact note cell may change");
    const allMessages = () => db.portalMessage.findMany({ orderBy: { id: "asc" } });
    const originals = await allMessages();
    assert.equal(originals.length, 2);
    assert.deepEqual(originals.map(m => m.userId).sort(), exactIds);
    assert.ok(originals.every(m => m.entityType === "fabric_row" && m.entityKey === "ci-fabric" &&
      m.orderId === 0 && m.field === "notes" && m.body === body && m.readAt === null && m.parentMessageId === null));
    const successAuditWhere = {changeId:approvalId,tool:"confirm_change",outcome:"applied"};
    const appliedAudits = await db.mcpAuditLog.findMany({where:successAuditWhere});
    assert.equal(appliedAudits.length,1);
    assert.equal(appliedAudits[0].portalUserId,"ci-admin");
    assert.equal(appliedAudits[0].entityId,"ci-fabric");
    assert.equal(appliedAudits[0].entityType,"fabric_row");
    assert.deepEqual(appliedAudits[0].after,applied.structuredContent.fabric_message);
    assert.equal((await call("confirm_change", confirmArgs, bearer)).structuredContent.status, "already_applied");
    await setFabricMessageGrant({});
    const deniedFabricReplay=await call("confirm_change",confirmArgs,bearer);
    assert.equal(deniedFabricReplay.isError,true);
    assert.doesNotMatch(JSON.stringify(deniedFabricReplay),/Competing fictional preview/);
    await setFabricMessageGrant({fabric:true});
    assert.deepEqual(await db.mcpAuditLog.findMany({where:successAuditWhere}),appliedAudits);
    const staleResult = await call("confirm_change", { change_id: preview.structuredContent.change_id }, bearer);
    assert.equal(staleResult.isError, true);
    assert.match(staleResult.structuredContent.error, /authenticated human approval/);
    assert.equal((await db.mcpPendingChange.findUniqueOrThrow({ where: { id: preview.structuredContent.change_id } })).status, "pending");
    assert.equal((await call("cancel_change", { change_id: preview.structuredContent.change_id }, bearer)).structuredContent.status, "cancelled");
    assert.deepEqual(await allMessages(), originals);
    assert.deepEqual(await readSheet(), expectedSheets);
    await db.portalSetting.update({where:{key:userKey},data:{value:usersBeforeAnchor}});
    const threadArgs = { entity_type: "fabric_row", order_id: 0, entity_key: "ci-fabric", field: "notes" };
    const usersBeforeThread = (await db.portalSetting.findUniqueOrThrow({where:{key:userKey}})).value;
    let thread;
    try {
      const setThreadGrant = pageAccess => db.portalSetting.update({where:{key:userKey},data:{value:usersBeforeThread.map(u=>u.id==="ci-admin"?{...u,role:"admin",pageAccess}:u)}});
      await setThreadGrant({reorder:true});
      const denied = await call("list_staff_messages",threadArgs,bearer);
      assert.equal(denied.isError,true);
      assert.match(denied.structuredContent.error,/Fabric page access/);
      for (const filters of [{entity_key:"ci-fabric"},{order_id:0},{field:"notes"},{recipient_id:exactIds[0]}]) {
        const broad = await call("list_staff_messages",filters,bearer);
        assert.equal(broad.isError,false);
        assert.ok(broad.structuredContent.messages.every(m=>m.entityType!=="fabric_row"));
      }
      await setThreadGrant({fabric:true});
      thread = await call("list_staff_messages",threadArgs,bearer);
      assert.equal(thread.isError,false);
      await setThreadGrant({});
      assert.equal((await call("list_staff_messages",threadArgs,bearer)).isError,true,"revocation applies to same bearer");
      assert.deepEqual(await allMessages(),originals);
      assert.deepEqual(await readSheet(),expectedSheets);
    } finally {
      await db.portalSetting.update({where:{key:userKey},data:{value:usersBeforeThread}});
    }
    assert.equal(thread.isError, false);
    assert.deepEqual(thread.structuredContent.messages.map(m => m.id).sort((a,b) => a-b), originals.map(m => m.id));
    assert.deepEqual(await allMessages(), originals, "reading thread must not mark messages read");
    const replyBody = "Fictional follow-up";
    const fabricReplyInput = { parent_message_id: originals[0].id, message: replyBody };
    const replyGrant = pageAccess => db.portalSetting.update({where:{key:userKey},data:{value:usersBeforeThread.map(u=>u.id==="ci-admin"?{...u,role:"admin",pageAccess}:u)}});
    await replyGrant({reorder:true});
    const pendingBeforeReply = await db.mcpPendingChange.count();
    const deniedReply = await call("preview_staff_thread_reply",fabricReplyInput,bearer);
    assert.equal(deniedReply.isError,true);
    assert.doesNotMatch(JSON.stringify(deniedReply),/Competing fictional preview/);
    assert.equal(await db.mcpPendingChange.count(),pendingBeforeReply);
    assert.deepEqual(await allMessages(),originals);
    await replyGrant({fabric:true});
    const reply = await call("preview_staff_thread_reply",fabricReplyInput,bearer);
    assert.equal(reply.isError, false);
    assert.deepEqual(reply.structuredContent.preview.recipients.map(u => u.id).sort(), exactIds);
    assert.deepEqual(await allMessages(), originals, "reply preview must not notify");
    const replyArgs = { change_id: reply.structuredContent.change_id };
    assert.equal(reply.structuredContent.human_approval_required,true);
    const noConsent = await call("confirm_change",replyArgs,bearer);
    assert.equal(noConsent.isError,true);
    assert.match(noConsent.structuredContent.error,/authenticated human approval/);
    assert.deepEqual(await allMessages(),originals);
    const replyPath="/mcp-human-approval?change_id="+encodeURIComponent(replyArgs.change_id);
    const replyHuman=(form,headers={})=>handle(new Request(humanOrigin+replyPath,{
      method:"POST",headers:{"content-type":"application/x-www-form-urlencoded",origin:humanOrigin,
        "x-forwarded-for":"192.0.2.42",...headers},body:new URLSearchParams(form)
    }));
    try {
      process.env.MCP_PUBLIC_URL=humanOrigin;
      process.env.MCP_HUMAN_APPROVAL_SECRET=randomBytes(32).toString("base64url");
      await replyGrant({reorder:true});
      assert.ok(!(await call("list_pending_changes",{},bearer)).structuredContent.pending.some(r=>r.change_id===replyArgs.change_id));
      const deniedReview=await replyHuman({decision:"review",...credentials});
      assert.equal(deniedReview.status,403);
      assert.doesNotMatch(await deniedReview.text(),/Fictional follow-up|Competing fictional preview/);
      assert.equal(await db.mcpHumanApproval.findUnique({where:{changeId:replyArgs.change_id}}),null);
      await replyGrant({fabric:true});
      const reviewed=await replyHuman({decision:"review",...credentials});
      assert.equal(reviewed.status,200);
      const html=await reviewed.text();
      assert.match(html,/Approve a staff conversation reply/);
      assert.match(html,/Fictional follow-up/);
      assert.match(html,/Competing fictional preview/);
      assert.match(html,/ci-fabric/);
      assert.match(html,/ci-staff/);
      assert.match(html,/ci-other-staff/);
      const nonce=html.match(/name="nonce" value="([A-Za-z0-9_-]{43})"/)?.[1];
      assert.ok(nonce);
      const cookie=reviewed.headers.get("set-cookie").split(";")[0];
      assert.equal(await db.mcpHumanApproval.findUnique({where:{changeId:replyArgs.change_id}}),null);
      // Parent edit after review must invalidate the exact consent, even if the body stays unchanged.
      await db.portalMessage.update({where:{id:originals[0].id},data:{field:"other-notes"}});
      try {
        assert.equal((await replyHuman({decision:"approve",...credentials,nonce},{cookie})).status,403);
        assert.equal(await db.mcpHumanApproval.findUnique({where:{changeId:replyArgs.change_id}}),null);
      } finally {
        await db.portalMessage.update({where:{id:originals[0].id},data:{field:originals[0].field}});
      }
      const fresh=await replyHuman({decision:"review",...credentials});
      assert.equal(fresh.status,200);
      const freshNonce=(await fresh.text()).match(/name="nonce" value="([A-Za-z0-9_-]{43})"/)?.[1];
      assert.ok(freshNonce);
      const freshCookie=fresh.headers.get("set-cookie").split(";")[0];
      assert.equal((await replyHuman({decision:"approve",...credentials,nonce:freshNonce},{cookie:freshCookie})).status,200);
      assert.ok(await db.mcpHumanApproval.findUnique({where:{changeId:replyArgs.change_id}}));
      assert.deepEqual(await allMessages(),originals,"human reply approval alone must not send");
    } finally {
      if(oldPublicUrl===undefined) delete process.env.MCP_PUBLIC_URL; else process.env.MCP_PUBLIC_URL=oldPublicUrl;
      if(oldApprovalSecret===undefined) delete process.env.MCP_HUMAN_APPROVAL_SECRET; else process.env.MCP_HUMAN_APPROVAL_SECRET=oldApprovalSecret;
    }
    const approvedBeforeRevocation=await db.mcpHumanApproval.findUniqueOrThrow({where:{changeId:replyArgs.change_id}});
    await replyGrant({});
    assert.equal((await call("confirm_change",replyArgs,bearer)).isError,true);
    assert.deepEqual(await db.mcpHumanApproval.findUniqueOrThrow({where:{changeId:replyArgs.change_id}}),approvedBeforeRevocation);
    assert.equal((await db.mcpPendingChange.findUniqueOrThrow({where:{id:replyArgs.change_id}})).status,"pending");
    assert.deepEqual(await allMessages(),originals);
    await replyGrant({fabric:true});
    const appliedReply=await call("confirm_change",replyArgs,bearer);
    assert.equal(appliedReply.structuredContent.status,"applied");
    assert.ok((await db.mcpHumanApproval.findUniqueOrThrow({where:{changeId:replyArgs.change_id}})).consumedAt);
    assert.equal(await db.mcpAuditLog.count({where:{changeId:replyArgs.change_id,outcome:"applied",kind:"staff_reply"}}),1);
    assert.equal((await call("confirm_change", replyArgs, bearer)).structuredContent.status, "already_applied");
    await replyGrant({});
    const deniedReplay=await call("confirm_change",replyArgs,bearer);
    assert.equal(deniedReplay.isError,true);
    assert.doesNotMatch(JSON.stringify(deniedReplay),/Fictional follow-up/);
    await db.portalSetting.update({where:{key:userKey},data:{value:usersBeforeThread}});
    const finalMessages = await allMessages();
    assert.equal(finalMessages.length, 4);
    assert.deepEqual(finalMessages.slice(0, 2), originals, "existing copies preserved");
    assert.deepEqual(finalMessages.slice(2).map(m => m.userId).sort(), exactIds);
    assert.ok(finalMessages.slice(2).every(m => m.parentMessageId === originals[0].id && m.entityType === "fabric_row" &&
      m.entityKey === "ci-fabric" && m.orderId === 0 && m.field === "notes" && m.body === replyBody && m.readAt === null));
    assert.deepEqual(await readSheet(), expectedSheets, "reply must not overwrite note");
    assert.equal(await db.mcpPendingChange.count({ where: { status: "pending" } }), 0);
    assert.equal(await db.mcpPendingChange.count({ where: { status: "done" } }), 2);
    assert.equal(await db.mcpPendingChange.count({ where: { status: "failed" } }), 0);
    assert.equal(await db.mcpPendingChange.count({ where: { status: "cancelled" } }), 1);
    // Synthetic Collection Hub reply: ordinary admin may not preview or approve;
    // an independently approved reply must fail if the account is demoted.
    const hubParent=await db.portalMessage.create({data:{userId:"ci-staff",userName:"Synthetic Staff",
      fromName:"Other Recipient",entityType:"collection_task",orderId:0,entityKey:"ci-hub-task",
      field:"task_comment",body:"CI-PRIVATE-HUB-PARENT"}});
    const hubArgs={parent_message_id:hubParent.id,message:"Synthetic hub reply"};
    const hubMessages=await allMessages();
    const hubPendingBefore=await db.mcpPendingChange.count();
    let hubChangeId;
    try {
      const denied=await call("preview_staff_thread_reply",hubArgs,bearer);
      assert.equal(denied.isError,true);
      assert.doesNotMatch(JSON.stringify(denied),/CI-PRIVATE-HUB-PARENT/);
      assert.equal(await db.mcpPendingChange.count(),hubPendingBefore);
      assert.deepEqual(await allMessages(),hubMessages);
      await db.portalSetting.update({where:{key:userKey},data:{value:users.map(u=>u.id==="ci-admin"?{...u,role:"superadmin"}:u)}});
      const permitted=await call("preview_staff_thread_reply",hubArgs,bearer);
      assert.equal(permitted.isError,false);
      hubChangeId=permitted.structuredContent.change_id;
      assert.equal(permitted.structuredContent.preview.parent.body,"CI-PRIVATE-HUB-PARENT");
      assert.ok((await call("list_pending_changes",{},bearer)).structuredContent.pending.some(r=>r.change_id===hubChangeId));
      const hubHuman=(form,headers={})=>handle(new Request(humanOrigin+"/mcp-human-approval?change_id="+encodeURIComponent(hubChangeId),{
        method:"POST",headers:{"content-type":"application/x-www-form-urlencoded",origin:humanOrigin,
          "x-forwarded-for":"192.0.2.44",...headers},body:new URLSearchParams(form)
      }));
      process.env.MCP_PUBLIC_URL=humanOrigin;
      process.env.MCP_HUMAN_APPROVAL_SECRET=randomBytes(32).toString("base64url");
      await db.portalSetting.update({where:{key:userKey},data:{value:users}});
      assert.ok(!(await call("list_pending_changes",{},bearer)).structuredContent.pending.some(r=>r.change_id===hubChangeId));
      const blockedReview=await hubHuman({decision:"review",...credentials});
      assert.equal(blockedReview.status,403);
      assert.doesNotMatch(await blockedReview.text(),/CI-PRIVATE-HUB-PARENT/);
      assert.equal(await db.mcpHumanApproval.findUnique({where:{changeId:hubChangeId}}),null);
      await db.portalSetting.update({where:{key:userKey},data:{value:users.map(u=>u.id==="ci-admin"?{...u,role:"superadmin"}:u)}});
      const reviewedHub=await hubHuman({decision:"review",...credentials});
      assert.equal(reviewedHub.status,200);
      const hubNonce=(await reviewedHub.text()).match(/name="nonce" value="([A-Za-z0-9_-]{43})"/)?.[1];
      assert.ok(hubNonce);
      const hubCookie=reviewedHub.headers.get("set-cookie").split(";")[0];
      assert.equal((await hubHuman({decision:"approve",...credentials,nonce:hubNonce},{cookie:hubCookie})).status,200);
      const approvedHub=await db.mcpHumanApproval.findUniqueOrThrow({where:{changeId:hubChangeId}});
      await db.portalSetting.update({where:{key:userKey},data:{value:users}});
      assert.equal((await call("confirm_change",{change_id:hubChangeId},bearer)).isError,true);
      assert.deepEqual(await db.mcpHumanApproval.findUniqueOrThrow({where:{changeId:hubChangeId}}),approvedHub);
      assert.equal((await db.mcpPendingChange.findUniqueOrThrow({where:{id:hubChangeId}})).status,"pending");
      assert.deepEqual(await allMessages(),hubMessages);
      assert.equal((await call("cancel_change",{change_id:hubChangeId},bearer)).structuredContent.status,"cancelled");
      console.log("Collection Hub reply MCP HTTP: ordinary admin denial, elevated preview, demoted review and approved execution denial verified");
      // Exercise replay disclosure with a synthetic completed snapshot only.
      // Do not send a second reply or modify the real approved/cancelled fixture.
      const stored=await db.mcpPendingChange.findUniqueOrThrow({where:{id:hubChangeId}});
      const replayId=randomBytes(16).toString("hex");
      await db.mcpPendingChange.create({data:{id:replayId,grantId:stored.grantId,portalUserId:stored.portalUserId,
        kind:"staff_reply",payload:stored.payload,before:stored.before,summary:stored.summary,
        status:"done",expiresAt:stored.expiresAt,executedAt:new Date(),result:{after:{body:"CI-PRIVATE-HUB-REPLAY"}}}});
      try {
        const replayDenied=await call("confirm_change",{change_id:replayId},bearer);
        assert.equal(replayDenied.isError,true);
        assert.doesNotMatch(JSON.stringify(replayDenied),/CI-PRIVATE-HUB-REPLAY/);
        await db.portalSetting.update({where:{key:userKey},data:{value:users.map(u=>u.id==="ci-admin"?{...u,role:"superadmin"}:u)}});
        const replayAllowed=await call("confirm_change",{change_id:replayId},bearer);
        assert.equal(replayAllowed.structuredContent.status,"already_applied");
        assert.equal(replayAllowed.structuredContent.result.after.body,"CI-PRIVATE-HUB-REPLAY");
        assert.deepEqual(await allMessages(),hubMessages);
      } finally {
        await db.mcpPendingChange.delete({where:{id:replayId}});
      }
      console.log("Collection Hub stored reply MCP HTTP: pending summary filtering and completed replay authorization verified");
    } finally {
      await db.portalSetting.update({where:{key:userKey},data:{value:users}});
      await db.portalMessage.delete({where:{id:hubParent.id}});
      if(oldPublicUrl===undefined) delete process.env.MCP_PUBLIC_URL; else process.env.MCP_PUBLIC_URL=oldPublicUrl;
      if(oldApprovalSecret===undefined) delete process.env.MCP_HUMAN_APPROVAL_SECRET; else process.env.MCP_HUMAN_APPROVAL_SECRET=oldApprovalSecret;
    }
    assert.deepEqual(await allMessages(),finalMessages);
    // Run the portal action after the messaging fixtures. The registered-session
    // flow requires an explicitly provisioned owner; never auto-seed one.
    process.env.PORTAL_SESSION_SECRET = randomBytes(32).toString("hex");
    const loginUsers = [...users, { id: "ci-owner", name: "Synthetic Owner", role: "superadmin", active: true, passwordHash }];
    await db.portalSetting.update({ where: { key: userKey }, data: { value: loginUsers } });
    // Real built portal action: a signed-out request cannot delete a sample.
    // Only disposable synthetic rows; never call a production URL.
    const sample = await db.sample.create({ data: { name: "Synthetic sample", iterations: { create: { version: 1 } } } });
    const sampleForm = () => new URLSearchParams({ intent: "delete_sample", sampleId: String(sample.id) });
    await post("/portal", sampleForm());
    assert.equal(await db.sample.count({ where: { id: sample.id } }), 1, "signed-out deletion denied");
    assert.equal(await db.sampleIteration.count({ where: { sampleId: sample.id } }), 1);
    const crossOrigin = await handle(new Request(origin + "/portal", { method: "POST", headers: { origin: "https://invalid.example", host: new URL(origin).host, "content-type": "application/x-www-form-urlencoded" }, body: new URLSearchParams({ intent: "portal_login", username: "Synthetic Admin", password }) }));
    assert.ok([400, 403].includes(crossOrigin.status), "cross-origin request must be denied by the framework or portal");
    assert.equal(await db.portalLoginSession.count(), 0);
    const signedIn = await post("/portal", new URLSearchParams({ intent: "portal_login", username: "Synthetic Admin", password }));
    assert.equal(signedIn.status, 303);
    const portalCookie = signedIn.headers.get("set-cookie")?.split(";")[0];
    assert.match(portalCookie ?? "", /^supplier_portal_session=/);
    assert.match(signedIn.headers.get("set-cookie") ?? "", /HttpOnly; Secure; SameSite=Lax/);
    assert.equal(await db.portalLoginSession.count({where:{userId:"ci-admin"}}), 1);
    assert.deepEqual((await db.portalSetting.findUniqueOrThrow({where:{key:userKey}})).value, loginUsers);
    const portalAction = (body) => handle(new Request(origin + "/portal", { method: "POST",
      headers: { "content-type": "application/x-www-form-urlencoded", cookie: portalCookie, origin, host: new URL(origin).host },
      body
    }));
    // Exercise the actual loader via the built React Router data endpoint.
    const designPage = (page, cookie) => handle(new Request(origin + "/portal.data?page=" + page, { headers: cookie ? { cookie } : {} }));
    for (const [page, marker] of [["samples", "Synthetic sample"], ["visionboard", "CI board v2"]]) {
      const anonymous = await designPage(page);
      assert.ok(anonymous.status < 500, "anonymous design URL must not crash");
      const anonymousBody = await anonymous.text();
      assert.ok(!anonymousBody.includes(marker), "anonymous design payload must not disclose records");
      assert.ok(!anonymousBody.includes(passwordHash));
      const forged = await designPage(page, "supplier_portal_user=ci-admin; portal_user_id=ci-admin");
      assert.ok(!(await forged.text()).includes(marker), "unsigned cookies cannot grant record access");
      const denied = await designPage(page, portalCookie);
      assert.equal(denied.status, 403, "direct design page requires matching grant");
      assert.ok(!(await denied.text()).includes(marker));
    }
    // Actual browser count route: signed identity, distinct parent namespaces,
    // read-only receipts and exact department scope, on disposable fixtures.
    const countRequest = (query, cookie) => handle(new Request(origin + "/api/portal-thread-counts?" + query, { headers: { host: new URL(origin).host, ...(cookie ? {cookie} : {}) } }));
    assert.equal((await countRequest("entityType=supplier_order")).status,401);
    assert.equal((await countRequest("entityType=supplier_order","portal_user_id=ci-admin")).status,401);
    assert.equal((await countRequest("entityType=supplier_order",portalCookie)).status,403);
    const ordinaryOrder = await db.supplierOrder.create({data:{shop:"ci-test",supplier:"Karma East",productId:"ci-count-ordinary",productTitle:"CI ordinary"}});
    const jjOrder = await db.supplierOrder.create({data:{shop:"ci-test",supplier:" JJ ",productId:"ci-count-jj",productTitle:"CI JJ"}});
    const countCollection = await db.collection.create({data:{name:"CI count collection",kind:"collection",rows:[{__rowKey:"ci-count-row",notes:"CI note"}]}});
    const jjCountCollection = await db.collection.create({data:{name:"CI count JJ new products",kind:"jj-new",rows:[{__rowKey:"ci-count-jj-row",notes:"CI note"}]}});
    const sampleCountParent = await db.sampleIteration.findFirstOrThrow({where:{sampleId:sample.id},select:{id:true}});
    const countFixtures = [
      {orderId:ordinaryOrder.id,entityType:"supplier_order",field:"notes",entityKey:null},
      {orderId:jjOrder.id,entityType:"supplier_order",field:"notes",entityKey:null},
      {orderId:countCollection.id,entityType:"collection_row",field:"notes",entityKey:"ci-count-row"},
      {orderId:countCollection.id,entityType:"collection_row",field:"notes",entityKey:"ci-missing-row"},
      {orderId:countCollection.id,entityType:"collection_row",field:"costPrice",entityKey:"ci-count-row"},
      {orderId:sampleCountParent.id,entityType:"supplier_order",field:"sample_notes",entityKey:null},
      {orderId:sampleCountParent.id,entityType:"supplier_order",field:"sample_notes",entityKey:"invalid-cell"},
      {orderId:2147483647,entityType:"supplier_order",field:"sample_notes",entityKey:null},
      {orderId:0,entityType:"fabric_row",field:"notes",entityKey:"ci-other-fabric"},
      {orderId:0,entityType:"fabric_row",field:"notes",entityKey:"ci-count-missing-fabric"},
      {orderId:0,entityType:"fabric_row",field:"costPrice",entityKey:"ci-other-fabric"},
      {orderId:1,entityType:"fabric_row",field:"notes",entityKey:"ci-other-fabric"},
      {orderId:jjCountCollection.id,entityType:"collection_row",field:"notes",entityKey:"ci-count-jj-row"}
    ];
    const createdCountMessages = [];
    for (const f of countFixtures) {
      createdCountMessages.push(await db.portalMessage.create({data:{...f,userId:"ci-admin",userName:"Synthetic Admin",body:"CI count fixture"}}));
    }
    const beforeCounts = await db.portalMessage.findMany({orderBy:{id:"asc"}});
    const drawer = (key, cookie, markRead = false) => handle(new Request(origin + "/api/portal-thread?thread=" + encodeURIComponent(key) + (markRead ? "&markRead=1" : ""), {headers:{host:new URL(origin).host,...(cookie ? {cookie} : {})}}));
    const ordinaryThread = "supplier_order:"+ordinaryOrder.id+"::notes";
    const jjThread = "supplier_order:"+jjOrder.id+"::notes";
    const sampleThread = "supplier_order:"+sampleCountParent.id+"::sample_notes";
    const collectionThread = "collection_row:"+countCollection.id+":ci-count-row:notes";
    const fabricThread = "fabric_row:0:ci-other-fabric:notes";
    assert.equal((await drawer(ordinaryThread,undefined,true)).status,401);
    assert.equal((await drawer(ordinaryThread,"portal_user_id=ci-admin",true)).status,401);
    assert.equal((await drawer(ordinaryThread,portalCookie,true)).status,403);
    const expectDrawer = async (key, status) => {
      const response = await drawer(key,portalCookie,status !== 200);
      assert.equal(response.status,status,key);
      assert.match(response.headers.get("cache-control") ?? "",/no-store/);
      const payload = await response.json();
      if(status===200) assert.ok(payload.messages.some(m=>m.body==="CI count fixture"),key);
      else assert.ok(!JSON.stringify(payload).includes("CI count fixture"),key);
    };
    const grantCount = pageAccess => db.portalSetting.update({where:{key:userKey},data:{value:loginUsers.map(u=>u.id==="ci-admin"?{...u,pageAccess}:u)}});
    // MCP reads use the same parent/field policy, even on broad searches,
    // and paginate authorized records rather than dropping rows after a limit.
    const checkSupplierMessageScope = async (indexes) => {
      const expected = indexes.map(i => createdCountMessages[i].id).sort((a,b)=>b-a);
      const exactArgs = {entity_type:"supplier_order",search:"CI count fixture"};
      const list = await call("list_staff_messages",exactArgs,bearer);
      assert.equal(list.isError,false);
      assert.deepEqual(list.structuredContent.messages.map(m=>m.id),expected);
      const broad = await call("list_staff_messages",{search:"CI count fixture",recipient_id:"ci-admin"},bearer);
      assert.equal(broad.isError,false);
      assert.deepEqual(broad.structuredContent.messages.filter(m=>m.entityType==="supplier_order").map(m=>m.id),expected);
      for (const i of [0,1,5,6,7]) {
        const f=countFixtures[i];
        const exact=await call("list_staff_messages",{...exactArgs,order_id:f.orderId,field:f.field,...(f.entityKey?{entity_key:f.entityKey}:{})},bearer);
        assert.equal(exact.isError,false);
        assert.deepEqual(exact.structuredContent.messages.map(m=>m.id),indexes.includes(i)?[createdCountMessages[i].id]:[]);
      }
      let cursor, seen=[];
      for(let page=0;page<=expected.length;page++){
        const result=await call("list_staff_messages",{...exactArgs,limit:1,...(cursor?{before_id:cursor}:{})},bearer);
        assert.equal(result.isError,false);
        seen.push(...result.structuredContent.messages.map(m=>m.id));
        cursor=result.structuredContent.next_before_id;
        if(cursor===null)break;
      }
      assert.equal(cursor,null);
      assert.deepEqual(seen,expected);
    };
    try {
      // Direct order list and detail must follow the actual supplier department.
      const orderSnapshot = await db.supplierOrder.findMany({orderBy:{id:"asc"},include:{lines:true}});
      const queueSnapshot = await db.mcpPendingChange.findMany({orderBy:{id:"asc"}});
      try {
        for (const [grant, allowed] of [[{},[]],[{samples:true},[]],[{restock:true},[ordinaryOrder.id]],[{"jj-restock":true},[jjOrder.id]],[{restock:true,"jj-restock":true},[ordinaryOrder.id,jjOrder.id]],[{},[]]]) {
          await grantCount(grant);
          const result = await call("list_production_orders",{product:"CI ",include_closed:true},bearer);
          if (!allowed.length) assert.equal(result.isError,true);
          else {
            assert.equal(result.isError,false);
            const fixtureIds=[ordinaryOrder.id,jjOrder.id];
            assert.deepEqual(result.structuredContent.orders.filter(o=>fixtureIds.includes(o.order_id)).map(o=>o.order_id).sort((a,b)=>a-b),[...allowed].sort((a,b)=>a-b));
            for(const order of [ordinaryOrder,jjOrder]){
              const exact=await call("list_production_orders",{product_id:order.productId,include_closed:true,limit:1},bearer);
              assert.equal(exact.structuredContent.total_matching,allowed.includes(order.id)?1:0);
              assert.equal(exact.structuredContent.returned,allowed.includes(order.id)?1:0);
              if(allowed.includes(order.id))assert.equal(exact.structuredContent.orders[0].order_id,order.id);
            }
            const jjOnly=await call("list_production_orders",{supplier:" JJ ",product_id:jjOrder.productId,include_closed:true},bearer);
            assert.equal(jjOnly.structuredContent.total_matching,allowed.includes(jjOrder.id)?1:0);
          }
          for (const id of [ordinaryOrder.id,jjOrder.id,2147483647]) {
            const detail=await call("get_production_order",{order_id:id},bearer);
            assert.equal(!!detail.isError,!allowed.includes(id));
            if(allowed.includes(id)) assert.equal(detail.structuredContent.order_id,id);
            else assert.deepEqual(detail.structuredContent,{error:"Production order unavailable for current Restock permissions"});
          }
        }
        assert.deepEqual(await db.supplierOrder.findMany({orderBy:{id:"asc"},include:{lines:true}}),orderSnapshot);
        assert.deepEqual(await db.portalMessage.findMany({orderBy:{id:"asc"}}),beforeCounts);
        assert.deepEqual(await db.mcpPendingChange.findMany({orderBy:{id:"asc"}}),queueSnapshot);
        console.log("Direct production order reads: current department, exact supplier, scoped counts, revocation and preservation verified");
      } finally {
        await grantCount({});
      }
      // Combined reorder totals must never silently undercount a hidden department.
      // No Shopify session in this disposable test, so the internal read must
      // report no_session (not a swallowed HTTP 403 or fabricated stock).
      assert.equal(await db.session.count(),0);
      const viewProductId = "gid://shopify/Product/987654321";
      const viewTitle = "CI scoped reorder overview";
      const viewOrderA = await db.supplierOrder.create({data:{shop:"ci-test",supplier:"Karma East",productId:viewProductId,productTitle:viewTitle,notes:"CI ordinary private note",lines:{create:{variantId:"ci-view-a",variantTitle:"M",qtyOrdered:12,qtyReceived:2,costPrice:11}}}});
      const viewOrderB = await db.supplierOrder.create({data:{shop:"ci-test",supplier:" JJ ",productId:viewProductId,productTitle:viewTitle,notes:"CI JJ private note",lines:{create:{variantId:"ci-view-b",variantTitle:"M",qtyOrdered:20,qtyReceived:3,costPrice:22}}}});
      const viewShipment = await db.packingList.create({data:{title:"CI restricted shipment",lines:{create:{productId:viewProductId,productTitle:viewTitle,qtys:{M:5}}}}});
      try {
        const viewSnapshot = async()=>Promise.all([
          db.supplierOrder.findMany({where:{productId:viewProductId},orderBy:{id:"asc"},include:{lines:true}}),
          db.packingList.findUnique({where:{id:viewShipment.id},include:{lines:true}}),
          db.portalMessage.findMany({orderBy:{id:"asc"}}),
          db.mcpPendingChange.findMany({orderBy:{id:"asc"}}),
          db.portalSetting.findMany({orderBy:{key:"asc"}})
        ]);
        const viewArgs={product_id:viewProductId,since:"2026-01-01",until:"2026-01-02"};
        const viewCases=[
          [{},[],false,false],
          [{restock:true},[],false,false],
          [{reorder:true},[],false,true],
          [{reorder:true,restock:true},[viewOrderA.id],false,true],
          [{reorder:true,"jj-restock":true},[viewOrderB.id],false,true],
          [{reorder:true,restock:true,"jj-restock":true,packing:true},[viewOrderA.id,viewOrderB.id],true,true],
          [{},[],false,false]
        ];
        for(const [grant,expected,packing,permitted] of viewCases){
          await grantCount(grant);
          const before=await viewSnapshot();
          const catalog=await call("reorder_planner_overview",{since:"2026-01-01",until:"2026-01-02"},bearer);
          assert.equal(!!catalog.isError,!permitted);
          if(permitted) assert.deepEqual(catalog.structuredContent,{ok:false,error:"no_session"});
          const result=await call("get_product_production_view",viewArgs,bearer);
          assert.equal(!!result.isError,!permitted);
          if(permitted){
            const v=result.structuredContent;
            assert.equal(v.window.plan_error,"no_session");
            assert.equal(v.window.stock_available,false);
            assert.equal(v.window.sales_available,false);
            assert.equal(v.sizes.find(s=>s.size==="M").on_order,27);
            assert.equal(v.sizes.find(s=>s.size==="M").in_packing_lists,5);
            assert.equal(v.sizes.find(s=>s.size==="M").shopify_stock,null);
            assert.equal(v.sizes.find(s=>s.size==="M").units_sold,null);
            assert.deepEqual(v.open_orders.map(o=>o.order_id).sort((a,b)=>a-b),expected);
            assert.deepEqual(v.shipments.map(s=>s.id),packing?[viewShipment.id]:[]);
            assert.equal(v.detail_scope.totals,"all_departments");
            assert.equal(v.detail_scope.open_orders,expected.length===2?"complete":"restricted");
            assert.equal(v.detail_scope.shipments,packing?"complete":"restricted");
            assert.equal(JSON.stringify(v).includes("CI JJ private note"),expected.includes(viewOrderB.id));
            assert.equal(JSON.stringify(v).includes("CI ordinary private note"),expected.includes(viewOrderA.id));
            assert.equal(JSON.stringify(v).includes("CI restricted shipment"),packing);
          }else assert.deepEqual(result.structuredContent,{error:"Product production overview requires current Reorder Planner permission"});
          assert.deepEqual(await viewSnapshot(),before);
        }
        // External callers cannot create the in-process read marker with headers or a legacy cookie.
        for (const intent of ["reorder_plan","reorder_overview"]) for (const headers of [{}, {cookie:"supplier_portal_user=ci-admin; portal_user_id=ci-admin", "x-portal-user-id":"ci-admin", authorization:"Bearer "+bearer}]) {
          const spoof = await handle(new Request(origin + "/portal", {
            method:"POST", headers:{"content-type":"application/x-www-form-urlencoded", origin, host:new URL(origin).host, ...headers},
            body:new URLSearchParams({intent,productId:viewProductId,since:"2026-01-01",until:"2026-01-02"})
          }));
          assert.equal(spoof.status,401,"external request cannot forge internal principal");
          assert.ok(!(await spoof.text()).includes("no_session"),"unauthorized request cannot reach the reorder read");
        }
        console.log("Combined reorder view: authorized internal read, full quantities, scoped details, unavailable stock/sales and preservation verified");
      }finally{
        await db.supplierOrder.deleteMany({where:{id:{in:[viewOrderA.id,viewOrderB.id]}}});
        await db.packingList.delete({where:{id:viewShipment.id}});
        await grantCount({});
      }
      // Preview and stored summary must follow actual current supplier/collection cell.
      // Only disposable previews are staged; no notification or approval is sent.
      const scopedPreviewIds = [];
      try {
        for (const [grant,allowed] of [[{restock:true},0],[{"jj-restock":true},1],[{samples:true},5],[{collections:true},2],[{"jj-new-products":true},12]]) {
          await grantCount(grant);
          for (const i of [0,1,2,3,4,5,6,7,12]) {
            const input = {parent_message_id:createdCountMessages[i].id,message:"CI scoped MCP reply"};
            const beforePending = await db.mcpPendingChange.count();
            const result = await call("preview_staff_thread_reply",input,bearer);
            if (i !== allowed) {
              assert.equal(result.isError,true);
              assert.doesNotMatch(JSON.stringify(result),/CI count fixture/);
              assert.equal(await db.mcpPendingChange.count(),beforePending);
            } else {
              assert.equal(result.isError,false);
              const id = result.structuredContent.change_id;
              scopedPreviewIds.push(id);
              assert.ok((await call("list_pending_changes",{},bearer)).structuredContent.pending.some(p=>p.change_id===id));
            }
          }
        }
        await grantCount({fabric:true});
        assert.ok((await call("list_pending_changes",{},bearer)).structuredContent.pending.every(p=>!scopedPreviewIds.includes(p.change_id)));
        assert.deepEqual(await db.portalMessage.findMany({orderBy:{id:"asc"}}),beforeCounts);
        console.log("Supplier/collection MCP reply preview: exact parent grants, invalid cells and revoked summary access verified");
        // Exercise the actual human consent route, transactional execution and
        // completed replay for each scoped entity on this disposable database.
        const scopedGrants = [{restock:true},{"jj-restock":true},{samples:true},{collections:true},{"jj-new-products":true}];
        assert.equal(scopedPreviewIds.length,scopedGrants.length);
        try {
          process.env.MCP_PUBLIC_URL=humanOrigin;
          process.env.MCP_HUMAN_APPROVAL_SECRET=randomBytes(32).toString("base64url");
          for (const [index,changeId] of scopedPreviewIds.entries()) {
            const args={change_id:changeId};
            const humanScoped=(form,headers={})=>handle(new Request(humanOrigin+"/mcp-human-approval?change_id="+encodeURIComponent(changeId),{
              method:"POST",headers:{"content-type":"application/x-www-form-urlencoded",origin:humanOrigin,
                "x-forwarded-for":"192.0.2."+(60+index),...headers},body:new URLSearchParams(form)
            }));
            const consent=()=>db.mcpHumanApproval.findUnique({where:{changeId}});
            const review=async()=>{
              const response=await humanScoped({decision:"review",...credentials});
              assert.equal(response.status,200);
              const html=await response.text();
              assert.match(html,/CI scoped MCP reply/);
              const nonce=html.match(/name="nonce" value="([A-Za-z0-9_-]{43})"/)?.[1];
              assert.ok(nonce);
              return {nonce,cookie:response.headers.get("set-cookie").split(";")[0]};
            };
            const approve=({nonce,cookie})=>humanScoped({decision:"approve",...credentials,nonce},{cookie});
            const original=await db.mcpPendingChange.findUniqueOrThrow({where:{id:changeId}});
            const baseline=await db.portalMessage.findMany({orderBy:{id:"asc"}});
            await grantCount({fabric:true});
            const deniedReview=await humanScoped({decision:"review",...credentials});
            assert.equal(deniedReview.status,403);
            assert.doesNotMatch(await deniedReview.text(),/CI scoped MCP reply|CI count fixture/);
            // A grant for the other collection kind is not a substitute for the actual parent grant.
            if (index === 3 || index === 4) {
              await grantCount(index === 3 ? {"jj-new-products":true} : {collections:true});
              assert.equal((await humanScoped({decision:"review",...credentials})).status,403);
              assert.ok((await call("list_pending_changes",{},bearer)).structuredContent.pending.every(p=>p.change_id!==changeId));
            }
            await grantCount(scopedGrants[index]);
            const staleReview=await review();
            await grantCount({fabric:true});
            assert.equal((await approve(staleReview)).status,403);
            assert.equal(await consent(),null);
            await grantCount(scopedGrants[index]);
            assert.equal((await approve(await review())).status,200);
            const approved=await consent();
            assert.ok(approved && !approved.consumedAt);
            assert.deepEqual(await db.portalMessage.findMany({orderBy:{id:"asc"}}),baseline);
            await grantCount({fabric:true});
            assert.equal((await call("confirm_change",args,bearer)).isError,true);
            assert.deepEqual(await consent(),approved);
            assert.equal((await db.mcpPendingChange.findUniqueOrThrow({where:{id:changeId}})).status,"pending");
            assert.deepEqual(await db.portalMessage.findMany({orderBy:{id:"asc"}}),baseline);
            await grantCount(scopedGrants[index]);
            const applied=await call("confirm_change",args,bearer);
            assert.equal(applied.structuredContent?.status,"applied");
            assert.ok((await consent()).consumedAt);
            const created=await db.portalMessage.findMany({where:{parentMessageId:original.before.id,body:"CI scoped MCP reply"},orderBy:{id:"asc"}});
            assert.deepEqual(created.map(m=>m.userId).sort(),original.payload.recipients.map(r=>r.id).sort());
            assert.ok(created.length>0 && created.every(m=>m.readAt===null && m.entityType===original.before.entityType &&
              m.orderId===original.before.orderId && m.entityKey===original.before.entityKey && m.field===original.before.field));
            assert.equal(await db.mcpAuditLog.count({where:{changeId,outcome:"applied",kind:"staff_reply"}}),1);
            const after=await db.portalMessage.findMany({orderBy:{id:"asc"}});
            await grantCount({fabric:true});
            const deniedReplay=await call("confirm_change",args,bearer);
            assert.equal(deniedReplay.isError,true);
            assert.doesNotMatch(JSON.stringify(deniedReplay),/CI scoped MCP reply/);
            await grantCount(scopedGrants[index]);
            assert.equal((await call("confirm_change",args,bearer)).structuredContent.status,"already_applied");
            assert.deepEqual(await db.portalMessage.findMany({orderBy:{id:"asc"}}),after);
            await db.portalMessage.deleteMany({where:{id:{in:created.map(m=>m.id)}}});
            assert.deepEqual(await db.portalMessage.findMany({orderBy:{id:"asc"}}),baseline);
          }
          console.log("Supplier/collection MCP reply consent: five department grants including JJ New Products, revoked review/approval/execution/replay and exactly-once delivery verified");
        } finally {
          if(oldPublicUrl===undefined) delete process.env.MCP_PUBLIC_URL; else process.env.MCP_PUBLIC_URL=oldPublicUrl;
          if(oldApprovalSecret===undefined) delete process.env.MCP_HUMAN_APPROVAL_SECRET; else process.env.MCP_HUMAN_APPROVAL_SECRET=oldApprovalSecret;
          await db.portalMessage.deleteMany({where:{parentMessageId:{in:createdCountMessages.map(m=>m.id)},body:"CI scoped MCP reply"}});
          await db.mcpHumanApproval.deleteMany({where:{changeId:{in:scopedPreviewIds}}});
          await db.mcpAuditLog.deleteMany({where:{changeId:{in:scopedPreviewIds}}});
        }
      } finally {
        await db.mcpPendingChange.deleteMany({where:{id:{in:scopedPreviewIds}}});
      }
      await grantCount({restock:true});
      await checkSupplierMessageScope([0]);
      await expectDrawer(ordinaryThread,200);
      await expectDrawer(jjThread,403);
      await expectDrawer(sampleThread,403);
      await expectDrawer(collectionThread,403);
      const ordinaryCounts = await countRequest("entityType=supplier_order",portalCookie);
      assert.equal(ordinaryCounts.status,200);
      assert.match(ordinaryCounts.headers.get("cache-control") ?? "",/no-store/);
      const ordinaryResult = (await ordinaryCounts.json()).counts;
      assert.ok(ordinaryResult.some(c=>c.key==="supplier_order:"+ordinaryOrder.id+"::notes" && c.unread===1));
      assert.ok(!ordinaryResult.some(c=>c.key==="supplier_order:"+jjOrder.id+"::notes"));
      assert.equal((await countRequest("entityType=supplier_order&entityId=bad",portalCookie)).status,400);
      assert.equal((await countRequest("entityType=collection_row&entityId="+countCollection.id,portalCookie)).status,403);
      await grantCount({"jj-restock":true});
      await checkSupplierMessageScope([1]);
      await expectDrawer(jjThread,200);
      await expectDrawer(ordinaryThread,403);
      const jjResult = (await (await countRequest("entityType=supplier_order",portalCookie)).json()).counts;
      assert.ok(jjResult.some(c=>c.key==="supplier_order:"+jjOrder.id+"::notes"));
      assert.ok(!jjResult.some(c=>c.key==="supplier_order:"+ordinaryOrder.id+"::notes"));
      assert.ok(!jjResult.some(c=>c.key.endsWith(":sample_notes")));
      assert.ok(!ordinaryResult.some(c=>c.key.endsWith(":sample_notes")));
      await grantCount({samples:true});
      await checkSupplierMessageScope([5]);
      await expectDrawer(sampleThread,200);
      await expectDrawer(ordinaryThread,403);
      await expectDrawer("supplier_order:"+sampleCountParent.id+":invalid-cell:sample_notes",403);
      const sampleResult = await countRequest("entityType=supplier_order",portalCookie);
      assert.equal(sampleResult.status,200);
      assert.deepEqual((await sampleResult.json()).counts,[{key:"supplier_order:"+sampleCountParent.id+"::sample_notes",total:1,unread:1}]);
      assert.equal((await countRequest("entityType=fabric_row",portalCookie)).status,403);
      await grantCount({restock:true,"jj-restock":true,samples:true});
      await checkSupplierMessageScope([0,1,5]);
      await grantCount({fabric:true});
      await checkSupplierMessageScope([]);
      console.log("Supplier MCP HTTP: ordinary/JJ/sample parent isolation, broad search, pagination and current grants verified");
      const fabricResult = await countRequest("entityType=fabric_row",portalCookie);
      await expectDrawer(fabricThread,200);
      await expectDrawer("fabric_row:0:ci-count-missing-fabric:notes",403);
      await expectDrawer("fabric_row:0:ci-other-fabric:costPrice",403);
      assert.equal(fabricResult.status,200);
      const fabricCounts = (await fabricResult.json()).counts;
      assert.ok(fabricCounts.some(c=>c.key==="fabric_row:0:ci-other-fabric:notes" && c.total===1 && c.unread===1));
      assert.ok(!fabricCounts.some(c=>c.key.includes("ci-count-missing-fabric") || c.key.endsWith(":costPrice") || c.key.startsWith("fabric_row:1:")));
      assert.equal((await countRequest("entityType=fabric_row&entityId=1",portalCookie)).status,400);
      assert.equal((await countRequest("entityType=supplier_order",portalCookie)).status,403);
      const savedFabric = await readSheet();
      try {
        // Hidden sheets and duplicate row keys must not disclose counts.
        const duplicate = {gid:"ci-count-duplicate",name:"CI duplicate stock",headers:["Name","Fabric Type","Notes","__rowKey"],rows:[["Duplicate","Cotton","","ci-other-fabric"]]};
        const hidden = {gid:"ci-count-hidden",name:"Fabric on order",headers:["Name","Fabric Type","Notes","__rowKey"],rows:[["Hidden","Cotton","","ci-count-missing-fabric"]]};
        await db.portalSetting.update({where:{key:fabricKey},data:{value:[...savedFabric,duplicate,hidden]}});
        const narrowed = await countRequest("entityType=fabric_row",portalCookie);
        await expectDrawer(fabricThread,403);
        await expectDrawer("fabric_row:0:ci-count-missing-fabric:notes",403);
        assert.equal(narrowed.status,200);
        const narrowedCounts = (await narrowed.json()).counts;
        assert.ok(!narrowedCounts.some(c=>c.key.includes("ci-other-fabric") || c.key.includes("ci-count-missing-fabric")));
      } finally {
        await db.portalSetting.update({where:{key:fabricKey},data:{value:savedFabric}});
      }
      assert.deepEqual(await readSheet(),savedFabric,"fabric count reads preserve the saved sheet");
      await grantCount({collections:true});
      await expectDrawer(collectionThread,200);
      await expectDrawer("collection_row:"+countCollection.id+":ci-missing-row:notes",403);
      await expectDrawer("collection_row:"+countCollection.id+":ci-count-row:costPrice",403);
      await expectDrawer(fabricThread,403);
      assert.equal((await countRequest("entityType=collection_row",portalCookie)).status,400);
      const collectionResult = (await (await countRequest("entityType=collection_row&entityId="+countCollection.id,portalCookie)).json()).counts;
      assert.deepEqual(collectionResult,[{key:"collection_row:"+countCollection.id+":ci-count-row:notes",total:1,unread:1}]);
      assert.deepEqual(await db.portalMessage.findMany({orderBy:{id:"asc"}}),beforeCounts,"count reads never update receipts or notes");
      // GET with the historic flag is now read-only. POST requires the same origin,
      // registered session and exact page grant, and marks only the signed-in recipient.
      await grantCount({restock:true});
      const otherCopy = await db.portalMessage.create({data:{...countFixtures[0],userId:"ci-other-recipient",userName:"Other recipient",body:"CI count fixture"}});
      createdCountMessages.push(otherCopy);
      const receiptBefore = await db.portalMessage.findMany({orderBy:{id:"asc"}});
      const receipt = (key,cookie,requestOrigin,method="POST",flag=true) => handle(new Request(origin+"/api/portal-thread?thread="+encodeURIComponent(key)+(flag?"&markRead=1":""),{method,headers:{host:new URL(origin).host,...(cookie?{cookie}:{}),...(requestOrigin?{origin:requestOrigin}:{})}}));
      assert.equal((await drawer(ordinaryThread,portalCookie,true)).status,200);
      assert.equal((await receipt(ordinaryThread,portalCookie,undefined)).status,403);
      assert.equal((await receipt(ordinaryThread,portalCookie,"https://outside.invalid")).status,403);
      assert.equal((await receipt(ordinaryThread,undefined,origin)).status,401);
      assert.equal((await receipt(ordinaryThread,"portal_user_id=ci-admin",origin)).status,401);
      assert.equal((await receipt(jjThread,portalCookie,origin)).status,403);
      assert.equal((await receipt(ordinaryThread,portalCookie,origin,"POST",false)).status,400);
      assert.deepEqual(await db.portalMessage.findMany({orderBy:{id:"asc"}}),receiptBefore);
      const marked = await receipt(ordinaryThread,portalCookie,origin);
      assert.equal(marked.status,200);
      assert.match(marked.headers.get("cache-control")??"",/no-store/);
      assert.ok((await marked.json()).messages.some(m=>m.unreadForMe===true),"first receipt response preserves new-message divider");
      const receiptAfter = await db.portalMessage.findMany({orderBy:{id:"asc"}});
      const ownId = createdCountMessages[0].id;
      assert.ok(receiptAfter.find(m=>m.id===ownId).readAt);
      assert.deepEqual(receiptAfter.filter(m=>m.id!==ownId),receiptBefore.filter(m=>m.id!==ownId),"other recipients and cells must remain unchanged");
      assert.equal((await receipt(ordinaryThread,portalCookie,origin)).status,200);
      assert.deepEqual(await db.portalMessage.findMany({orderBy:{id:"asc"}}),receiptAfter,"retry must preserve original receipt timestamp");
      // Resolution writes share the exact cell policy; serialize different threads
      // even when the map does not yet exist. Disposable schema only.
      const resolvedKey = "portal-threads-resolved-v1";
      const savedResolved = await db.portalSetting.findUnique({where:{key:resolvedKey}});
      const resolveThread = key => portalAction(new URLSearchParams({intent:"toggle_thread_resolved",threadKey:key}));
      try {
        await db.portalSetting.deleteMany({where:{key:resolvedKey}});
        assert.equal((await resolveThread(jjThread)).status,403);
        assert.equal((await resolveThread("supplier_order:bad::notes")).status,400);
        assert.equal((await resolveThread("supplier_order:"+ordinaryOrder.id+"::costPrice")).status,403);
        assert.equal(await db.portalSetting.findUnique({where:{key:resolvedKey}}),null);
        await grantCount({restock:true,"jj-restock":true});
        const concurrent = await Promise.all([resolveThread(ordinaryThread),resolveThread(jjThread)]);
        assert.deepEqual(concurrent.map(r=>r.status),[200,200]);
        const both = (await db.portalSetting.findUniqueOrThrow({where:{key:resolvedKey}})).value;
        assert.ok(both[ordinaryThread] && both[jjThread],"concurrent updates preserve both threads");
        assert.equal(both[ordinaryThread].by,"Synthetic Admin");
        assert.equal((await resolveThread(ordinaryThread)).status,200);
        const remaining = (await db.portalSetting.findUniqueOrThrow({where:{key:resolvedKey}})).value;
        assert.deepEqual(remaining,{[jjThread]:both[jjThread]});
        assert.deepEqual(await db.portalMessage.findMany({orderBy:{id:"asc"}}),receiptAfter,"resolution does not change messages or receipts");
      } finally {
        if(savedResolved) await db.portalSetting.upsert({where:{key:resolvedKey},create:{key:resolvedKey,value:savedResolved.value},update:{value:savedResolved.value}});
        else await db.portalSetting.deleteMany({where:{key:resolvedKey}});
      }
      // Staff browser reply: parent authorization, signed sender and atomic recipient copies.
      const groupKey = "collections-groups-v1";
      const savedGroups = await db.portalSetting.findUnique({where:{key:groupKey}});
      const replyIds = [];
      // Fetcher submissions use React Router single-fetch (.data), not a document POST.
      const reply = (id, body="CI scoped reply") => handle(new Request(origin + "/portal.data", {method:"POST",headers:{"content-type":"application/x-www-form-urlencoded",cookie:portalCookie,origin,host:new URL(origin).host},body:new URLSearchParams({intent:"create_thread_reply",parentMessageId:String(id),body,fromName:"Spoofed",fromUserId:"spoofed"})}));
      try {
        await db.portalSetting.upsert({where:{key:groupKey},create:{key:groupKey,value:{groups:[{id:"ci-reply-group",name:"CI group",collectionIds:[countCollection.id]}]}},update:{value:{groups:[{id:"ci-reply-group",name:"CI group",collectionIds:[countCollection.id]}]}}});
        const sheetParent = await db.portalMessage.create({data:{orderId:countCollection.id,entityType:"collection_sheet",entityKey:null,field:"hub_note",userId:"ci-admin",userName:"Synthetic Admin",body:"CI sheet parent"}});
        const groupParent = await db.portalMessage.create({data:{orderId:0,entityType:"collection_group",entityKey:"ci-reply-group",field:"hub_note",userId:"ci-admin",userName:"Synthetic Admin",body:"CI group parent"}});
        const absentGroup = await db.portalMessage.create({data:{orderId:0,entityType:"collection_group",entityKey:"ci-missing-group",field:"hub_note",userId:"ci-admin",userName:"Synthetic Admin",body:"CI missing group"}});
        createdCountMessages.push(sheetParent,groupParent,absentGroup);
        await grantCount({restock:true});
        const beforeReplies = await db.portalMessage.findMany({orderBy:{id:"asc"}});
        assert.equal((await reply("1e2")).status,400);
        assert.equal((await reply(createdCountMessages[0].id," ")).status,400);
        for (const parent of [createdCountMessages[1],createdCountMessages[2],createdCountMessages[5],createdCountMessages[8],sheetParent,groupParent]) assert.equal((await reply(parent.id)).status,403);
        assert.equal((await reply(2147483647)).status,403);
        assert.deepEqual(await db.portalMessage.findMany({orderBy:{id:"asc"}}),beforeReplies,"denied reply preserves messages");
        const expectReply = async parent => {
          const response = await reply(parent.id);
          assert.equal(response.status,200);
          // Single-fetch uses a streamed transport rather than a plain JSON body.
          // Independently verify committed rows, not just the returned success status.
          const responseBody = await response.text();
          assert.match(responseBody,/replyIds/,"fetcher result contains reply IDs");
          const rows = await db.portalMessage.findMany({where:{parentMessageId:parent.id,id:{notIn:beforeReplies.map(m=>m.id)}},orderBy:{id:"asc"}});
          assert.ok(rows.length>0,"authorized reply persists at least one row");
          replyIds.push(...rows.map(m=>m.id));
          assert.ok(rows.every(m=>m.parentMessageId===parent.id && m.entityType===parent.entityType && m.orderId===parent.orderId && m.entityKey===parent.entityKey && m.field===parent.field && m.fromName==="Synthetic Admin" && m.body==="CI scoped reply" && m.logicalMessageId));
          assert.equal(new Set(rows.map(m=>m.logicalMessageId)).size,1);
          assert.equal((await reply(rows[0].id)).status,403,"nested replies are not a supported UI action");
        };
        await expectReply(createdCountMessages[0]);
        await grantCount({"jj-restock":true});
        await expectReply(createdCountMessages[1]);
        await grantCount({samples:true});
        await expectReply(createdCountMessages[5]);
        await grantCount({fabric:true});
        await expectReply(createdCountMessages[8]);
        assert.equal((await reply(createdCountMessages[9].id)).status,403);
        await grantCount({collections:true});
        await expectReply(createdCountMessages[2]);
        await expectReply(sheetParent);
        assert.equal((await reply(createdCountMessages[3].id)).status,403);
        assert.equal((await reply(groupParent.id)).status,403);
        await grantCount({collections:true,"jj-new-products":true});
        await expectReply(groupParent);
        assert.equal((await reply(absentGroup.id)).status,403);
        assert.deepEqual(await db.portalMessage.findMany({where:{id:{notIn:replyIds}},orderBy:{id:"asc"}}),beforeReplies,"only new reply rows are added");
      } finally {
        await db.portalMessage.deleteMany({where:{id:{in:replyIds}}});
        if(savedGroups) await db.portalSetting.upsert({where:{key:groupKey},create:{key:groupKey,value:savedGroups.value},update:{value:savedGroups.value}});
        else await db.portalSetting.deleteMany({where:{key:groupKey}});
      }
    } finally {
      await db.portalSetting.update({where:{key:userKey},data:{value:loginUsers}});
      await db.portalMessage.deleteMany({where:{id:{in:createdCountMessages.map(m=>m.id)}}});
      await db.collection.deleteMany({where:{id:{in:[countCollection.id,jjCountCollection.id]}}});
      await db.supplierOrder.deleteMany({where:{id:{in:[ordinaryOrder.id,jjOrder.id]}}});
    }
    // The reorder picker and fabric pending report expose different page data.
    const fabricPicker = (query, cookie) => handle(new Request(origin + "/api/reorder-fabric?" + query, {headers:{host:new URL(origin).host,...(cookie ? {cookie} : {})}}));
    for (const query of ["title=CI%20Synthetic", "pending=1"]) {
      assert.equal((await fabricPicker(query)).status,401);
      assert.equal((await fabricPicker(query,"supplier_portal_user=ci-admin; portal_user_id=ci-admin")).status,401);
      assert.equal((await fabricPicker(query,portalCookie)).status,403);
    }
    const fabricMcp = (product_title) => call("get_fabric_availability", product_title ? {product_title} : {}, bearer);
    const productInfoMcp = (product_title) => call("get_product_information", {product_title}, bearer);
    assert.equal((await fabricMcp("CI Synthetic")).isError,true,"OAuth admin without reorder grant denied");
    assert.equal((await productInfoMcp("CI Synthetic")).isError,true,"combined product information requires reorder grant");
    assert.equal((await fabricMcp()).isError,true,"OAuth admin without fabric grant denied");
    const forged = await handle(new Request(origin + "/api/reorder-fabric?pending=1&portalUserId=ci-admin", {headers:{"x-portal-user-id":"ci-admin",authorization:"Bearer "+bearer}}));
    assert.equal(forged.status,401,"public request cannot impersonate internal bridge");
    const fabricBeforePicker = await readSheet();
    const ordersBeforePicker = await db.supplierOrder.findMany({orderBy:{id:"asc"}});
    try {
      await grantCount({reorder:true});
      const picker = await fabricPicker("title=CI%20Synthetic",portalCookie);
      assert.equal(picker.status,200);
      assert.match(picker.headers.get("cache-control") ?? "", /no-store/);
      assert.equal((await picker.json()).ok,true);
      assert.equal((await fabricPicker("pending=1",portalCookie)).status,403);
      assert.equal((await fabricMcp("CI Synthetic")).isError,false);
      assert.equal((await fabricMcp()).isError,true);
      await grantCount({fabric:true});
      const pending = await fabricPicker("pending=1",portalCookie);
      assert.equal(pending.status,200);
      assert.match(pending.headers.get("cache-control") ?? "", /no-store/);
      assert.equal((await pending.json()).ok,true);
      assert.equal((await fabricPicker("title=CI%20Synthetic",portalCookie)).status,403);
      assert.equal((await fabricMcp()).isError,false);
      assert.equal((await fabricMcp("CI Synthetic")).isError,true,"removed reorder grant applies immediately");
      assert.equal((await productInfoMcp("CI Synthetic")).isError,true,"removed reorder grant applies to combined product information");
      assert.deepEqual(await readSheet(),fabricBeforePicker);
      assert.deepEqual(await db.supplierOrder.findMany({orderBy:{id:"asc"}}),ordersBeforePicker);
    } finally {
      await db.portalSetting.update({where:{key:userKey},data:{value:loginUsers}});
    }
    // A real reservation must reduce the available quantity. A failed product-info
    // query must not masquerade as an empty order list or zero reserved meters.
    const reservationOrder = await db.supplierOrder.create({data:{
      shop:"ci-test",supplier:"Karma East",productId:"ci-reservation-audit",
      productTitle:"CI Dress Audit Print",status:"open",supplierStatus:"on_order",
      fabricConsumed:false,totalQty:10
    }});
    const reservationInfo = {categories:[{id:"ci-category",styles:[
      {id:"ci-dress",name:"CI Dress",averageMeters:2}
    ]}]};
    try {
      await db.portalSetting.create({data:{key:pricingInfoKey,value:reservationInfo}});
      await db.portalSetting.update({where:{key:fabricKey},data:{value:[
        {gid:"ci-reservation",name:"CI stock",kind:"stock",
          headers:["Name","Meters in Stock","Fabric Type"],
          rows:[["Audit Print","100","Cotton"]]}
      ]}});
      await grantCount({reorder:true,fabric:true});
      const successfulPicker = await fabricPicker("title=CI%20Dress%20Audit%20Print",portalCookie);
      assert.equal(successfulPicker.status,200);
      const good = await successfulPicker.json();
      assert.equal(good.ok,true);
      const reserved = good.all.find(f=>f.key==="ci stock::audit print");
      assert.equal(reserved.reserved,20);
      assert.equal(reserved.available,80);
      assert.equal(good.consumption.maxPiecesForSelectedFabric,40);
      const successfulPending = await fabricPicker("pending=1",portalCookie);
      assert.equal(successfulPending.status,200);
      const goodPending = await successfulPending.json();
      assert.equal(goodPending.byKey["ci stock::audit print"].reserved,20);
      const mcpPicker = await fabricMcp("CI Dress Audit Print");
      assert.equal(mcpPicker.isError,false);
      assert.equal(mcpPicker.structuredContent.all.find(f=>f.key==="ci stock::audit print").available,80);
      const productInfo = await productInfoMcp("CI Dress Audit Print");
      assert.equal(productInfo.isError,false);
      assert.equal(productInfo.structuredContent.matching_styles[0].style.name,"CI Dress");
      assert.equal(productInfo.structuredContent.fabric_planner.all.find(f=>f.key==="ci stock::audit print").available,80);
      const mcpPending = await fabricMcp();
      assert.equal(mcpPending.isError,false);
      assert.equal(mcpPending.structuredContent.byKey["ci stock::audit print"].reserved,20);
      // Deliberately malformed JSONB in the disposable schema triggers the
      // actual PostgreSQL jsonb_array_elements error, rather than a mock.
      await db.portalSetting.update({where:{key:pricingInfoKey},data:{value:{categories:{invalid:true}}}});
      const beforeFailure = await db.portalSetting.findMany({orderBy:{key:"asc"}});
      const beforeFailureOrders = await db.supplierOrder.findMany({orderBy:{id:"asc"}});
      for (const query of ["title=CI%20Dress%20Audit%20Print","pending=1"]) {
        const failed = await fabricPicker(query,portalCookie);
        assert.equal(failed.status,503);
        assert.match(failed.headers.get("cache-control") ?? "",/no-store/);
        const failure = await failed.json();
        assert.equal(failure.ok,false);
        assert.match(failure.error,/Retry before committing fabric/);
        for (const key of ["all","candidates","byKey","consumption"]) assert.equal(key in failure,false);
      }
      for (const title of ["CI Dress Audit Print",undefined]) {
        const failure = await fabricMcp(title);
        assert.equal(failure.isError,true);
        for (const key of ["all","candidates","byKey","consumption"]) assert.equal(key in failure.structuredContent,false);
      }
      const productInfoFailure = await productInfoMcp("CI Dress Audit Print");
      assert.equal(productInfoFailure.isError,true);
      assert.equal("fabric_planner" in productInfoFailure.structuredContent,false);
      assert.equal("matching_styles" in productInfoFailure.structuredContent,false);
      assert.deepEqual(await db.portalSetting.findMany({orderBy:{key:"asc"}}),beforeFailure);
      assert.deepEqual(await db.supplierOrder.findMany({orderBy:{id:"asc"}}),beforeFailureOrders);
      await db.portalSetting.update({where:{key:pricingInfoKey},data:{value:reservationInfo}});
      assert.equal((await fabricPicker("pending=1",portalCookie)).status,200);
    } finally {
      // These rows and settings exist only in the disposable test database.
      await db.portalSetting.deleteMany({where:{key:pricingInfoKey}});
      await db.portalSetting.update({where:{key:fabricKey},data:{value:fabricBeforePicker}});
      await db.supplierOrder.delete({where:{id:reservationOrder.id}});
      await db.portalSetting.update({where:{key:userKey},data:{value:loginUsers}});
    }
    // The shared preorder API must use the same registered session as the portal.
    // Report reads use only the disposable database; no Shopify mutation is invoked.
    const preorderReport = (cookie) => handle(new Request(origin + "/api/preorder-report", { headers: { host: new URL(origin).host, ...(cookie ? {cookie} : {}) } }));
    assert.equal((await preorderReport()).status, 401, "anonymous preorder API denied");
    assert.equal((await preorderReport("supplier_portal_user=ci-admin; portal_user_id=ci-admin")).status, 401, "unsigned preorder API denied");
    assert.equal((await preorderReport(portalCookie)).status, 403, "signed admin without preorder page grant denied");
    await db.portalSetting.update({ where: {key:userKey}, data: {value:loginUsers.map(u => u.id === "ci-admin" ? {...u,pageAccess:{preorders:true}} : u)} });
    try {
      const grantedReport = await preorderReport(portalCookie);
      assert.equal(grantedReport.status, 200, "signed admin with preorder page grant can read report");
      assert.equal((await grantedReport.json()).ok, true);
      // Invalid empty body cannot enter any business mutation branch.
      const manage = (requestOrigin) => handle(new Request(origin + "/api/preorder-manage", {method:"POST",headers:{host:new URL(origin).host,cookie:portalCookie,"content-type":"application/json",...(requestOrigin ? {origin:requestOrigin} : {})},body:"{}"}));
      assert.ok([400,403].includes((await manage("https://invalid.example")).status), "cross-origin preorder mutation denied");
      assert.equal((await manage()).status,403,"missing-origin preorder mutation denied");
      const invalid = await manage(origin);
      assert.equal(invalid.status,400,"same-origin request reaches ordinary input validation");
      assert.equal((await invalid.json()).error,"Invalid production batch.");
    } finally {
      await db.portalSetting.update({where:{key:userKey},data:{value:loginUsers}});
    }
    assert.equal((await preorderReport(portalCookie)).status,403,"removed preorder grant takes effect");
    // Being signed in as an admin is not the same as having the Samples page grant.
    // First prove denial on the existing ungranted synthetic account.
    assert.equal((await portalAction(new URLSearchParams({ intent: "get_sample_full", sampleId: String(sample.id) }))).status, 403);
    assert.equal((await portalAction(sampleForm())).status, 403);
    assert.equal(await db.sample.count({ where: { id: sample.id } }), 1, "ungranted admin cannot delete sample");
    assert.equal(await db.sampleIteration.count({ where: { sampleId: sample.id } }), 1);
    assert.equal((await portalAction(new URLSearchParams({ intent: "vb_get_item", itemId: "2147483647" }))).status, 403, "admin cannot access superadmin-only board");
    // Grant only the Samples permission to the disposable user; no production permission changes.
    await db.portalSetting.update({ where: { key: userKey }, data: { value: loginUsers.map(u => u.id === "ci-admin" ? { ...u, pageAccess: { samples: true } } : u) } });
    try {
      const samplePage = await designPage("samples", portalCookie);
      assert.equal(samplePage.status, 200);
      const sampleBody = await samplePage.text();
      assert.match(sampleBody, /Synthetic sample/, "granted loader still returns records");
      assert.ok(!sampleBody.includes(passwordHash), "authenticated response must not expose password hashes");
      const allowed = await portalAction(sampleForm());
      assert.ok(allowed.status >= 200 && allowed.status < 400, "granted deletion must succeed");
      assert.equal(await db.sample.count({ where: { id: sample.id } }), 0, "explicitly granted signed-in workflow preserved");
    } finally {
      const logout = await portalAction(new URLSearchParams({intent:"portal_logout"}));
      assert.equal(logout.status,303);
      assert.equal(await db.portalLoginSession.count({where:{userId:"ci-admin"}}),0,"logout revoked registered session");
      const stale = await portalAction(new URLSearchParams({intent:"vb_get_item",itemId:"2147483647"}));
      assert.equal(stale.status,401,"revoked cookie no longer grants access");
      assert.equal((await preorderReport(portalCookie)).status,401,"revoked cookie cannot read preorder API");
      assert.equal((await countRequest("entityType=supplier_order",portalCookie)).status,401,"revoked cookie cannot read thread counts");
      await db.portalSetting.update({ where: { key: userKey }, data: { value: users } });
      delete process.env.PORTAL_SESSION_SECRET;
    }
    assert.equal(await db.sampleIteration.count({ where: { sampleId: sample.id } }), 0);

    const third = await connect("Synthetic Admin", password);
    await db.portalSetting.update({ where: { key: userKey }, data: { value: users.map(u => u.id === "ci-admin" ? { ...u, role: "user" } : u) } });
    assert.equal((await rpc("tools/list", {}, third.tokens.access_token)).status, 401);
    assert.equal((await refresh(third.client, third.tokens.refresh_token)).status, 400);
    assert.equal(await db.mcpPendingChange.count({ where: { status: "pending" } }), 0, "no pending synthetic changes");
    assert.deepEqual(await allMessages(), finalMessages, "demotion checks do not modify synthetic messages");
  } finally {
    await db.$disconnect();
  }
});
