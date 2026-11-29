// Real PostgreSQL integration check. Deliberately excluded from test:mcp.
// Run only with the disposable CI PostgreSQL service; never use a live database.
import assert from "node:assert/strict";
import test from "node:test";
import { PrismaClient } from "@prisma/client";
import { claimPendingChange } from "../app/mcp/pending-change-claim.js";
import { claimWithStoredApproval } from "../app/mcp/human-approval-claim.js";
import { approvalPreviewDigest } from "../app/mcp/approval-preview-binding.js";
import { getSampleDetail, getVisionBoardDetail } from "../app/mcp/sample-vision-detail.js";
import { commitFabricSnapshot } from "../app/mcp/fabric-snapshot-store.js";
import { commitNewFabricStaffMessage, previewNewFabricStaffMessage, FABRIC_MESSAGE_SHEETS_KEY } from "../app/mcp/fabric-staff-message-store.js";

const localUrl = "postgresql://mcp_test:mcp_test@127.0.0.1:5432/mcp_audit_test?schema=public";
if (process.env.CI !== "true" || process.env.MCP_DISPOSABLE_DB !== "yes" || process.env.DATABASE_URL !== localUrl) {
  throw new Error("Refusing integration test outside the disposable CI database");
}
const db = new PrismaClient({ datasourceUrl: localUrl });
const key = "mcp-test-concurrency";
const staffKey = "supplier-portal-users-v1";
const expected = { entityKey: "test-fabric", sheetId: "test-sheet", name: "Synthetic fabric", fabricType: "Cotton", note: "" };
const recipients = [{ id: "test-staff", name: "TestStaff" }];
const staff = recipients.map(r => ({ ...r, active: true }));
const sheets = [{ gid: "test-sheet", name: "Synthetic", headers: ["Name", "Fabric Type", "Notes", "__rowKey"], rows: [["Synthetic fabric", "Cotton", "", "test-fabric", "900"]] }];
const normalize = value => Array.isArray(value) ? value : [];
const tags = (body, users) => users.filter(u => body.includes("@" + u.name));
const read = key => db.portalSetting.findUniqueOrThrow({ where: { key }, select: { value: true, updatedAt: true } });

test("real Postgres: compare-and-swap, read-only preview, atomic rollback and exact notifications", async () => {
  try {
    // Fail closed on reuse; no destructive cleanup or reset.
    assert.equal(await db.portalSetting.count(), 0, "expected a fresh disposable database");
    assert.equal(await db.portalMessage.count(), 0, "expected no existing conversations");
    await db.portalSetting.create({ data: { key, value: ["original"] } });
    const before = await read(key);
    const competing = await Promise.allSettled([
      commitFabricSnapshot(db.portalSetting, key, before, ["winner-a"]),
      commitFabricSnapshot(db.portalSetting, key, before, ["winner-b"])
    ]);
    assert.equal(competing.filter(r => r.status === "fulfilled").length, 1);
    assert.equal(competing.filter(r => r.status === "rejected").length, 1);
    assert.match(competing.find(r => r.status === "rejected").reason.message, /changed while saving/);
    assert.ok(["winner-a", "winner-b"].includes((await read(key)).value[0]));

    await db.portalSetting.createMany({ data: [{ key: FABRIC_MESSAGE_SHEETS_KEY, value: sheets }, { key: staffKey, value: staff }] });
    const snapshot = await read(FABRIC_MESSAGE_SHEETS_KEY);
    const args = [expected, "Test ETA?", recipients, normalize, tags];
    const preview = await previewNewFabricStaffMessage(db, ...args);
    assert.deepEqual(await read(FABRIC_MESSAGE_SHEETS_KEY), snapshot);
    assert.equal(await db.portalMessage.count(), 0);

    // Execute actual SQL writes inside Prisma's actual transaction, then
    // deliberately fail the notification step to verify rollback.
    const failingDb = { $transaction: (fn, opts) => db.$transaction(tx => fn({
      portalSetting: tx.portalSetting,
      portalMessage: {
        count: args => tx.portalMessage.count(args),
        createMany: async args => { await tx.portalMessage.createMany(args); throw new Error("injected notification failure"); }
      }
    }), opts) };
    await assert.rejects(commitNewFabricStaffMessage(failingDb, ...args), /injected notification failure/);
    assert.deepEqual(await read(FABRIC_MESSAGE_SHEETS_KEY), snapshot);
    assert.equal(await db.portalMessage.count(), 0);

    const committed = await commitNewFabricStaffMessage(db, ...args);
    assert.equal(committed.body, preview.body);
    const wanted = structuredClone(sheets);
    wanted[0].rows[0][2] = committed.body;
    assert.deepEqual((await read(FABRIC_MESSAGE_SHEETS_KEY)).value, wanted);
    const messages = await db.portalMessage.findMany();
    assert.equal(messages.length, 1);
    assert.equal(messages[0].userId, recipients[0].id);
    assert.equal(messages[0].entityKey, expected.entityKey);
    assert.equal(messages[0].body, committed.body);
    await assert.rejects(commitNewFabricStaffMessage(db, ...args), /changed since preview|Existing fabric/);
    assert.equal(await db.portalMessage.count(), 1);

    // Synthetic detail reads exercise real Prisma field selection, version
    // isolation, pagination and absence of record changes.
    const sample = await db.sample.create({ data: { name: "CI sample", iterations: { create: [
      { version: 1, name: "first", notes: "first note", images: ["synthetic-image"], taggedUsers: ["synthetic-user"] },
      { version: 2, name: "second", notes: "x".repeat(2100), thumbnail: "synthetic-thumbnail" }
    ] } } });
    const v1 = await db.visionBoard.create({ data: { name: "CI v1", items: { create: [{ name: "v1 item", fields: ["synthetic-field"], images: ["synthetic-image"] }] } } });
    const v2 = await db.visionBoardV2.create({ data: { name: "CI v2", items: { create: [{ name: "later", sortOrder: 2 }, { name: "earlier", sortOrder: 1, status: "under_consideration", thumbnail: "synthetic-thumbnail" }] } } });
    const beforeDetails = await Promise.all([db.sampleIteration.findMany({ where: { sampleId: sample.id }, orderBy: { id: "asc" } }), db.visionBoardItem.findMany({ where: { boardId: v1.id }, orderBy: { id: "asc" } }), db.visionBoardV2Item.findMany({ where: { boardId: v2.id }, orderBy: { id: "asc" } })]);
    const samplePage = await getSampleDetail(db, sample.id, 0, 1);
    assert.equal(samplePage.iterations[0].version, 2);
    assert.equal(samplePage.next_offset, 1);
    assert.match(samplePage.iterations[0].notes, /\[truncated\]$/);
    assert.equal(Object.hasOwn(samplePage.iterations[0], "thumbnail"), false);
    const sampleNext = await getSampleDetail(db, sample.id, 1, 1);
    assert.equal(sampleNext.iterations[0].version, 1);
    assert.equal(sampleNext.next_offset, null);
    assert.equal(Object.hasOwn(sampleNext.iterations[0], "images"), false);
    assert.equal(Object.hasOwn(sampleNext.iterations[0], "taggedUsers"), false);
    const oldBoard = await getVisionBoardDetail(db, v1.id, 1, 0, 10);
    assert.equal(oldBoard.items[0].name, "v1 item");
    assert.equal(Object.hasOwn(oldBoard.items[0], "fields"), false);
    assert.equal(Object.hasOwn(oldBoard.items[0], "images"), false);
    const newBoard = await getVisionBoardDetail(db, v2.id, 2, 0, 1);
    assert.equal(newBoard.items[0].name, "earlier");
    assert.equal(newBoard.items[0].status, "under_consideration");
    assert.equal(newBoard.next_offset, 1);
    assert.equal((await getVisionBoardDetail(db, v2.id, 2, 1, 1)).items[0].name, "later");
    assert.equal(await getSampleDetail(db, 2147483647, 0, 1), null);
    const afterDetails = await Promise.all([db.sampleIteration.findMany({ where: { sampleId: sample.id }, orderBy: { id: "asc" } }), db.visionBoardItem.findMany({ where: { boardId: v1.id }, orderBy: { id: "asc" } }), db.visionBoardV2Item.findMany({ where: { boardId: v2.id }, orderBy: { id: "asc" } })]);
    assert.deepEqual(afterDetails, beforeDetails);

    // Pending change claim: real SQL, synthetic rows only. No business executor.
    assert.equal(await db.mcpPendingChange.count(), 0);
    const principal = { grantId: "ci-grant", portalUserId: "ci-user" };
    const now = new Date();
    const valid = { ...principal, kind: "ci-test", payload: {}, summary: "Synthetic pending claim", expiresAt: new Date(now.getTime() + 60000) };
    await db.mcpPendingChange.createMany({ data: [
      { ...valid, id: "ci-claim-valid" },
      { ...valid, id: "ci-claim-expired", expiresAt: now },
      { ...valid, id: "ci-claim-cancelled", status: "cancelled" }
    ] });
    assert.equal((await claimPendingChange(db, "ci-claim-valid", { ...principal, grantId: "wrong" }, now)).count, 0);
    assert.equal((await claimPendingChange(db, "ci-claim-valid", { ...principal, portalUserId: "wrong" }, now)).count, 0);
    assert.equal((await claimPendingChange(db, "ci-claim-expired", principal, now)).count, 0);
    assert.equal((await claimPendingChange(db, "ci-claim-cancelled", principal, now)).count, 0);
    const claims = await Promise.all(Array.from({ length: 20 }, () => claimPendingChange(db, "ci-claim-valid", principal, now)));
    assert.equal(claims.reduce((total, result) => total + result.count, 0), 1);
    assert.equal((await claimPendingChange(db, "ci-claim-valid", principal, now)).count, 0);
    const statuses = await db.mcpPendingChange.findMany({ select: { id: true, status: true }, orderBy: { id: "asc" } });
    assert.deepEqual(statuses, [{ id: "ci-claim-cancelled", status: "cancelled" }, { id: "ci-claim-expired", status: "pending" }, { id: "ci-claim-valid", status: "executing" }]);

    // Stored consent prototype, not an authenticated human route. All records synthetic.
    assert.equal(await db.mcpHumanApproval.count(), 0);
    const consentPrincipal = { grantId: "ci-consent-grant", portalUserId: "ci-consent-user" };
    const consentNow = new Date();
    const consentBase = { ...consentPrincipal, kind: "ci-consent", payload: { quantity: 10 }, summary: "Synthetic consent", createdAt: new Date(consentNow.getTime()-1000), expiresAt: new Date(consentNow.getTime()+120000) };
    async function fixture(suffix, overrides = {}) {
      const row = await db.mcpPendingChange.create({ data: { ...consentBase, id: "ci-consent-" + suffix } });
      if (suffix !== "missing") await db.mcpHumanApproval.create({ data: {
        changeId: row.id, grantId: row.grantId, approverPortalUserId: row.portalUserId,
        digest: approvalPreviewDigest(row), approvedAt: consentNow,
        expiresAt: new Date(consentNow.getTime()+60000), ...overrides
      } });
      return row.id;
    }
    const absent = await fixture("missing");
    const revoked = await fixture("revoked", { revokedAt: consentNow });
    const expired = await fixture("expired", { expiresAt: consentNow });
    const used = await fixture("used", { consumedAt: consentNow });
    const tampered = await fixture("tampered");
    await db.mcpPendingChange.update({ where: { id: tampered }, data: { payload: { quantity: 99 } } });
    const cancelled = await fixture("cancelled");
    await db.mcpPendingChange.update({ where: { id: cancelled }, data: { status: "cancelled" } });
    const good = await fixture("good");
    assert.equal(await claimWithStoredApproval(db, good, { ...consentPrincipal, grantId: "wrong" }), false);
    assert.equal(await claimWithStoredApproval(db, good, { ...consentPrincipal, portalUserId: "wrong" }), false);
    for (const id of [absent, revoked, expired, used, tampered, cancelled]) {
      const before = await db.mcpPendingChange.findUniqueOrThrow({ where: { id } });
      const approvalBefore = await db.mcpHumanApproval.findUnique({ where: { changeId: id } });
      assert.equal(await claimWithStoredApproval(db, id, consentPrincipal), false);
      assert.deepEqual(await db.mcpPendingChange.findUniqueOrThrow({ where: { id } }), before);
      assert.deepEqual(await db.mcpHumanApproval.findUnique({ where: { changeId: id } }), approvalBefore);
    }
    // Force a failure after the real pending status update and prove rollback.
    const failConsume = { $transaction: (fn, opts) => db.$transaction(tx => fn({
      $queryRaw: tx.$queryRaw.bind(tx), mcpPendingChange: tx.mcpPendingChange,
      mcpHumanApproval: { findUnique: args => tx.mcpHumanApproval.findUnique(args), updateMany: async () => ({ count: 0 }) }
    }), opts) };
    await assert.rejects(claimWithStoredApproval(failConsume, good, consentPrincipal), /Approval consumption lost/);
    assert.equal((await db.mcpPendingChange.findUniqueOrThrow({ where: { id: good } })).status, "pending");
    assert.equal((await db.mcpHumanApproval.findUniqueOrThrow({ where: { changeId: good } })).consumedAt, null);
    const consentClaims = await Promise.all(Array.from({ length: 20 }, () => claimWithStoredApproval(db, good, consentPrincipal)));
    assert.equal(consentClaims.filter(Boolean).length, 1);
    assert.equal((await db.mcpPendingChange.findUniqueOrThrow({ where: { id: good } })).status, "executing");
    assert.ok((await db.mcpHumanApproval.findUniqueOrThrow({ where: { changeId: good } })).consumedAt instanceof Date);
    assert.equal(await claimWithStoredApproval(db, good, consentPrincipal), false);
  } finally {
    await db.$disconnect();
  }
});
