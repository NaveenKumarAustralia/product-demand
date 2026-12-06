import assert from "node:assert/strict";
import test from "node:test";
import { approvalAuthorityMatches, recordStoredApproval, staffReplyScopeAllowed, storedReplyCellAllowed } from "./human-approval-record.js";

test("human approval authority rejects stale, ambiguous or unauthorized grants", () => {
  const now = new Date("2026-11-29T00:00:00Z");
  const user = { id: "owner", role: "admin", active: true };
  const change = { grantId: "grant", portalUserId: "owner" };
  const token = { ...change, scope: "portal:read portal:write", revokedAt: null, rotatedAt: null,
    refreshExpiresAt: new Date(now.getTime()+60000) };
  const check = (users: unknown, tokens: unknown, id = "owner") => approvalAuthorityMatches(users, tokens, change, id, now);
  assert.equal(check([user], [token]), true);
  assert.equal(check([{ ...user, role: "superadmin" }], [token]), true);
  assert.equal(check([user], [{ ...token, rotatedAt: now }, token]), true);
  for (const users of [null, [], [user,user], [{ ...user, role: "user" }], [{ ...user, active: false }], [{ ...user, active: "true" }]]) {
    assert.equal(check(users, [token]), false);
  }
  for (const tokens of [[], [token,token], [{ ...token, grantId: "wrong" }], [{ ...token, portalUserId: "wrong" }],
    [{ ...token, scope: "portal:read" }], [{ ...token, scope: "portal:write-extra" }],
    [{ ...token, revokedAt: now }], [{ ...token, rotatedAt: now }],
    [{ ...token, refreshExpiresAt: now }], [{ ...token, refreshExpiresAt: "bad" }],
    [{ ...token, rotatedAt: now, revokedAt: now }, token]]) {
    assert.equal(check([user], tokens), false);
  }
  assert.equal(check([user], [token], "other"), false);
});

test("invalid record input cannot start a database transaction", async () => {
  const db = { $transaction() { throw new Error("unexpected DB call"); } };
  for (const args of [["", "owner", "a".repeat(64)], ["id", "", "a".repeat(64)], ["id", "owner", "bad"]]) {
    assert.equal(await recordStoredApproval(db, args[0], args[1], args[2]), false);
  }
});


test("fabric reply permission follows current Fabric page grant", () => {
  const user = { id: "owner", name: "Synthetic owner", role: "admin", active: true };
  const check = (users: unknown) => staffReplyScopeAllowed(users, "owner", "fabric_row");
  const allowed = { ...user, pageAccess: { fabric: true } };
  assert.equal(check([allowed]), true);
  assert.equal(check([{ ...user, role: "superadmin" }]), true);
  for (const users of [[user], [{ ...user, pageAccess: { reorder: true } }],
    [{ ...allowed, pageAccess: { fabric: "true" } }], [{ ...allowed, active: false }],
    [{ ...allowed, role: "user" }], [allowed, allowed]]) assert.equal(check(users), false);
  const now = new Date("2026-11-29T00:00:00Z");
  const change = { grantId: "grant", portalUserId: "owner", kind: "staff_reply", before: { entityType: "fabric_row" } };
  const token = { grantId: "grant", portalUserId: "owner", scope: "portal:read portal:write",
    revokedAt: null, rotatedAt: null, refreshExpiresAt: new Date(now.getTime()+60000) };
  assert.equal(approvalAuthorityMatches([allowed], [token], change, "owner", now), true);
  assert.equal(approvalAuthorityMatches([user], [token], change, "owner", now), false);
  const newMessage = { ...change, kind: "fabric_staff_message", before: { entityKey: "synthetic-row" } };
  assert.equal(approvalAuthorityMatches([allowed], [token], newMessage, "owner", now), true);
  assert.equal(approvalAuthorityMatches([user], [token], newMessage, "owner", now), false);
  assert.equal(approvalAuthorityMatches([{ ...user, role: "superadmin" }], [token], newMessage, "owner", now), true);
});

test("first order approval disclosure uses current exact order, note, staff and department", async () => {
  const expected = {id:12,supplier:"JJ",productId:"product",productTitle:"Fixture",field:"notes",note:null};
  const change = {kind:"first_order_staff_message",status:"pending",portalUserId:"owner",before:expected,
    payload:{expected,message:"Check",recipients:[{id:"staff",name:"Staff One"}],
      postedText:"@StaffOne Check — sent by ChatGPT for Koku"}};
  const owner = {id:"owner",name:"Owner",role:"admin",active:true,pageAccess:{"jj-restock":true}};
  const staff = {id:"staff",name:"Staff One",role:"user",active:true,pageAccess:{"jj-restock":true}};
  const order = {...expected,notes:null,factoryNotes:"keep"};
  const check = (users, current=order, count=0, preview=change) => storedReplyCellAllowed({
    supplierOrder:{findUnique:async()=>current},portalMessage:{count:async()=>count}
  },users,"owner",preview);
  assert.equal(await check([owner,staff]),true);
  assert.equal(await check([{...owner,pageAccess:{restock:true}},staff]),false);
  assert.equal(await check([owner,{...staff,pageAccess:{restock:true}}]),false);
  assert.equal(await check([owner,{...staff,active:false}]),false);
  assert.equal(await check([owner,{...staff,name:"Renamed"}]),false);
  assert.equal(await check([owner,staff,staff]),false);
  assert.equal(await check([owner,staff],{...order,productId:"different"}),false);
  assert.equal(await check([owner,staff],{...order,notes:"existing"}),false);
  assert.equal(await check([owner,staff],order,1),false);
  assert.equal(await check([owner,staff],order,0,{...change,portalUserId:"other"}),false);
  assert.equal(await check([owner,staff],order,0,{...change,payload:{...change.payload,postedText:"tampered"}}),false);
});
