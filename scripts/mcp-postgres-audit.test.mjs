import { buildCollectionTaskMutationValue, commitCollectionTaskSnapshot } from "../app/mcp/collection-task-mutation-guard.js";
import { threadReadSnapshotFilter } from "../app/mcp/thread-read-snapshot.js";
import { sampleUnreadMentionFilter } from "../app/mcp/sample-note-notification-filter.js";
// Real PostgreSQL integration check. Deliberately excluded from test:mcp.
// Run only with the disposable CI PostgreSQL service; never use a live database.
import assert from "node:assert/strict";
import test from "node:test";
import { PrismaClient } from "@prisma/client";
import { rotateGrantToken, revokeGrantTokens } from "../app/mcp/grant-lifecycle.js";
import { createHash } from "node:crypto";
import { claimPendingChange } from "../app/mcp/pending-change-claim.js";
import { claimWithStoredApproval } from "../app/mcp/human-approval-claim.js";
import { recordStoredApproval } from "../app/mcp/human-approval-record.js";
import { approvalPreviewDigest } from "../app/mcp/approval-preview-binding.js";
import { getSampleDetail, getVisionBoardDetail } from "../app/mcp/sample-vision-detail.js";
import { commitFabricSnapshot } from "../app/mcp/fabric-snapshot-store.js";
import { commitNewFabricStaffMessage, previewNewFabricStaffMessage, FABRIC_MESSAGE_SHEETS_KEY, executeApprovedFabricMessage } from "../app/mcp/fabric-staff-message-store.js";

import { previewApprovedReply, executeApprovedReply } from "../app/mcp/staff-reply-store.js";
import { previewApprovedOrderAmendment, executeApprovedOrderAmendment } from "../app/mcp/order-amendment-store.js";
import { updateManualRestockQuantity } from "../app/mcp/manual-restock-quantity.js";
import { transitionManualRestockStatus } from "../app/mcp/manual-restock-status.js";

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
    const valid = { ...principal, kind: "create_order", payload: {}, summary: "Synthetic pending claim", expiresAt: new Date(now.getTime() + 60000) };
    await db.mcpPendingChange.createMany({ data: [
      { ...valid, id: "ci-claim-valid" },
      { ...valid, id: "ci-claim-expired", expiresAt: now },
      { ...valid, id: "ci-claim-cancelled", status: "cancelled" },
      ...["fabric_staff_message", "staff_reply", "first_order_staff_message", "unknown_future_kind"].map(kind => ({ ...valid, id: "ci-claim-blocked-" + kind, kind }))
    ] });
    assert.equal((await claimPendingChange(db, "ci-claim-valid", { ...principal, grantId: "wrong" }, now)).count, 0);
    assert.equal((await claimPendingChange(db, "ci-claim-valid", { ...principal, portalUserId: "wrong" }, now)).count, 0);
    assert.equal((await claimPendingChange(db, "ci-claim-expired", principal, now)).count, 0);
    assert.equal((await claimPendingChange(db, "ci-claim-cancelled", principal, now)).count, 0);
    for (const kind of ["fabric_staff_message", "staff_reply", "first_order_staff_message", "unknown_future_kind"]) {
      const id = "ci-claim-blocked-" + kind;
      assert.equal((await claimPendingChange(db, id, principal, now)).count, 0);
      assert.equal((await db.mcpPendingChange.findUniqueOrThrow({where:{id}})).status, "pending");
    }
    const claims = await Promise.all(Array.from({ length: 20 }, () => claimPendingChange(db, "ci-claim-valid", principal, now)));
    assert.equal(claims.reduce((total, result) => total + result.count, 0), 1);
    assert.equal((await claimPendingChange(db, "ci-claim-valid", principal, now)).count, 0);
    const statuses = await db.mcpPendingChange.findMany({ where: { id: { not: { startsWith: "ci-claim-blocked-" } } }, select: { id: true, status: true }, orderBy: { id: "asc" } });
    assert.deepEqual(statuses, [{ id: "ci-claim-cancelled", status: "cancelled" }, { id: "ci-claim-expired", status: "pending" }, { id: "ci-claim-valid", status: "executing" }]);

    // Stored consent prototype, not an authenticated human route. All records synthetic.
    assert.equal(await db.mcpHumanApproval.count(), 0);
    const consentUser = { id: "ci-consent-user", name: "CI consent", role: "admin", active: true };
    await db.portalSetting.update({ where: { key: staffKey }, data: { value: [...staff, consentUser] } });
    const consentToken = await db.mcpOAuthToken.create({ data: {
      grantId: "ci-consent-grant", portalUserId: consentUser.id, clientId: "ci-consent-client",
      scope: "portal:read portal:write", accessTokenHash: "ci-consent-access", refreshTokenHash: "ci-consent-refresh",
      accessExpiresAt: new Date(Date.now()+120000), refreshExpiresAt: new Date(Date.now()+240000)
    } });
    const consentPrincipal = { grantId: consentToken.grantId, portalUserId: consentUser.id };
    const bearerPrincipal = { ...consentPrincipal, tokenId: consentToken.id, clientId: consentToken.clientId };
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
    assert.equal(await claimWithStoredApproval(db, good, { ...bearerPrincipal, grantId: "wrong" }), false);
    assert.equal(await claimWithStoredApproval(db, good, { ...bearerPrincipal, portalUserId: "wrong" }), false);
    assert.equal(await claimWithStoredApproval(db, good, consentPrincipal), false);
    assert.equal(await claimWithStoredApproval(db, good, { ...bearerPrincipal, tokenId: consentToken.id + 10000 }), false);
    assert.equal(await claimWithStoredApproval(db, good, { ...bearerPrincipal, clientId: "wrong-client" }), false);
    for (const data of [{ scope: "portal:read" }, { revokedAt: new Date() }, { rotatedAt: new Date() }, { accessExpiresAt: new Date(0) }]) {
      await db.mcpOAuthToken.update({ where: { id: consentToken.id }, data });
      assert.equal(await claimWithStoredApproval(db, good, bearerPrincipal), false);
      await db.mcpOAuthToken.update({ where: { id: consentToken.id }, data: {
        scope: consentToken.scope, revokedAt: null, rotatedAt: null, accessExpiresAt: consentToken.accessExpiresAt
      } });
    }
    await db.portalSetting.update({ where: { key: staffKey }, data: { value: [...staff, { ...consentUser, role: "user" }] } });
    assert.equal(await claimWithStoredApproval(db, good, bearerPrincipal), false);
    await db.portalSetting.update({ where: { key: staffKey }, data: { value: [...staff, consentUser] } });
    assert.equal((await db.mcpPendingChange.findUniqueOrThrow({ where: { id: good } })).status, "pending");
    assert.equal((await db.mcpHumanApproval.findUniqueOrThrow({ where: { changeId: good } })).consumedAt, null);
    for (const id of [absent, revoked, expired, used, tampered, cancelled]) {
      const before = await db.mcpPendingChange.findUniqueOrThrow({ where: { id } });
      const approvalBefore = await db.mcpHumanApproval.findUnique({ where: { changeId: id } });
      assert.equal(await claimWithStoredApproval(db, id, bearerPrincipal), false);
      assert.deepEqual(await db.mcpPendingChange.findUniqueOrThrow({ where: { id } }), before);
      assert.deepEqual(await db.mcpHumanApproval.findUnique({ where: { changeId: id } }), approvalBefore);
    }
    // Force a failure after the real pending status update and prove rollback.
    const failConsume = { $transaction: (fn, opts) => db.$transaction(tx => fn({
      $queryRaw: tx.$queryRaw.bind(tx), mcpPendingChange: tx.mcpPendingChange,
      mcpHumanApproval: { findUnique: args => tx.mcpHumanApproval.findUnique(args), updateMany: async () => ({ count: 0 }) }
    }), opts) };
    await assert.rejects(claimWithStoredApproval(failConsume, good, bearerPrincipal), /Approval consumption lost/);
    assert.equal((await db.mcpPendingChange.findUniqueOrThrow({ where: { id: good } })).status, "pending");
    assert.equal((await db.mcpHumanApproval.findUniqueOrThrow({ where: { changeId: good } })).consumedAt, null);
    const consentClaims = await Promise.all(Array.from({ length: 20 }, () => claimWithStoredApproval(db, good, bearerPrincipal)));
    assert.equal(consentClaims.filter(Boolean).length, 1);
    assert.equal((await db.mcpPendingChange.findUniqueOrThrow({ where: { id: good } })).status, "executing");
    assert.ok((await db.mcpHumanApproval.findUniqueOrThrow({ where: { changeId: good } })).consumedAt instanceof Date);
    assert.equal(await claimWithStoredApproval(db, good, bearerPrincipal), false);

    // Record helper: synthetic authenticated identity only, not HTTP consent.
    const ownerId = "ci-record-owner", grantId = "ci-record-grant";
    const owner = { id: ownerId, name: "CI owner", role: "admin", active: true, pageAccess: { fabric: true } };
    await db.portalSetting.update({ where: { key: staffKey }, data: { value: [...staff, owner] } });
    const token = await db.mcpOAuthToken.create({ data: {
      grantId, clientId: "ci-client", portalUserId: ownerId, scope: "portal:read portal:write",
      accessTokenHash: "synthetic-access-hash", refreshTokenHash: "synthetic-refresh-hash",
      accessExpiresAt: new Date(Date.now()+60000), refreshExpiresAt: new Date(Date.now()+60000)
    } });
    const record = await db.mcpPendingChange.create({ data: {
      id: "ci-record", grantId, portalUserId: ownerId, kind: "ci-record",
      payload: { quantity: 10 }, summary: "Synthetic record", expiresAt: new Date(Date.now()+600000)
    } });
    const digest = approvalPreviewDigest(record);
    const attempt = () => recordStoredApproval(db, record.id, ownerId, digest);
    assert.equal(await recordStoredApproval(db, record.id, "wrong", digest), false);
    assert.equal(await recordStoredApproval(db, record.id, ownerId, "a".repeat(64)), false);
    await db.portalSetting.update({ where: { key: staffKey }, data: { value: [...staff, { ...owner, active: false }] } });
    assert.equal(await attempt(), false);
    await db.portalSetting.update({ where: { key: staffKey }, data: { value: [...staff, owner] } });
    await db.mcpOAuthToken.update({ where: { id: token.id }, data: { scope: "portal:read" } });
    assert.equal(await attempt(), false);
    await db.mcpOAuthToken.update({ where: { id: token.id }, data: { scope: token.scope, revokedAt: new Date() } });
    assert.equal(await attempt(), false);
    await db.mcpOAuthToken.update({ where: { id: token.id }, data: { revokedAt: null, refreshExpiresAt: new Date(0) } });
    assert.equal(await attempt(), false);
    await db.mcpOAuthToken.update({ where: { id: token.id }, data: { refreshExpiresAt: token.refreshExpiresAt } });
    assert.equal(await db.mcpHumanApproval.findUnique({ where: { changeId: record.id } }), null);
    assert.deepEqual(await db.mcpPendingChange.findUniqueOrThrow({ where: { id: record.id } }), record);
    const recordAttempts = await Promise.all(Array.from({ length: 20 }, attempt));
    assert.equal(recordAttempts.filter(Boolean).length, 1);
    const stored = await db.mcpHumanApproval.findUniqueOrThrow({ where: { changeId: record.id } });
    assert.equal(stored.digest, digest);
    assert.equal(stored.approverPortalUserId, ownerId);
    assert.equal(stored.grantId, grantId);
    assert.equal(stored.expiresAt.getTime()-stored.approvedAt.getTime(), 300000);
    assert.deepEqual(await db.mcpPendingChange.findUniqueOrThrow({ where: { id: record.id } }), record);
    assert.equal(await attempt(), false);

    // Atomic grant lifecycle prototype. No real credentials or live grants.
    const hash = s => createHash("sha256").update(s).digest("hex");
    const replacement = (key, scope = "portal:read portal:write") => ({
      clientId: "ci-lifecycle-client", portalUserId: ownerId, scope,
      accessTokenHash: hash(key + "-access"), refreshTokenHash: hash(key + "-refresh"),
      accessExpiresAt: new Date(Date.now()+120000), refreshExpiresAt: new Date(Date.now()+240000)
    });
    const root = key => db.mcpOAuthToken.create({ data: { grantId: key, ...replacement(key) } });
    const rollback = await root("ci-lifecycle-rollback");
    // Unique hash collision must roll back the old-token rotation.
    await assert.rejects(rotateGrantToken(db, rollback.grantId, rollback.id, replacement(rollback.grantId)));
    assert.deepEqual(await db.mcpOAuthToken.findUniqueOrThrow({ where: { id: rollback.id } }), rollback);
    assert.equal(await rotateGrantToken(db, rollback.grantId, rollback.id, replacement("rollback-new", "portal:read")), "rotated");
    const narrowed = await db.mcpOAuthToken.findFirstOrThrow({ where: { grantId: rollback.grantId, rotatedAt: null } });
    assert.equal(await rotateGrantToken(db, narrowed.grantId, narrowed.id, replacement("scope-escalation")), "denied");
    assert.equal(await revokeGrantTokens(db, rollback.grantId), true);
    assert.equal(await rotateGrantToken(db, narrowed.grantId, narrowed.id, replacement("revoked-new", "portal:read")), "denied");
    const racing = await root("ci-lifecycle-race");
    const results = await Promise.all([
      rotateGrantToken(db, racing.grantId, racing.id, replacement("race-new")),
      revokeGrantTokens(db, racing.grantId)
    ]);
    assert.equal(results[1], true);
    assert.ok(["denied", "rotated"].includes(results[0]));
    assert.equal(await db.mcpOAuthToken.count({ where: { grantId: racing.grantId, revokedAt: null } }), 0);
    // Consent claims and actual grant lifecycle share the stable grant root.
    // Either serialization order is valid; no claim after authority is lost.
    async function approvedFixture(t, suffix) {
      const row = await db.mcpPendingChange.create({ data: {
        id: "ci-authority-" + suffix, grantId: t.grantId, portalUserId: t.portalUserId,
        kind: "ci-authority-race", payload: { quantity: 10 }, summary: "Synthetic authority race",
        expiresAt: new Date(Date.now()+120000)
      } });
      assert.equal(await recordStoredApproval(db, row.id, t.portalUserId, approvalPreviewDigest(row)), true);
      return row;
    }
    const principalFor = t => ({ grantId: t.grantId, portalUserId: t.portalUserId, clientId: t.clientId, tokenId: t.id });
    for (const mode of ["revoke", "narrow"]) {
      const t = await root("ci-consent-race-" + mode);
      const first = await approvedFixture(t, mode + "-first");
      const second = await approvedFixture(t, mode + "-second");
      const [claimed, lifecycle] = await Promise.all([
        claimWithStoredApproval(db, first.id, principalFor(t)),
        mode === "revoke" ? revokeGrantTokens(db, t.grantId) :
          rotateGrantToken(db, t.grantId, t.id, replacement("ci-consent-narrow-successor", "portal:read"))
      ]);
      assert.equal(lifecycle, mode === "revoke" ? true : "rotated");
      const after = await db.mcpPendingChange.findUniqueOrThrow({ where: { id: first.id } });
      const consent = await db.mcpHumanApproval.findUniqueOrThrow({ where: { changeId: first.id } });
      assert.equal(after.status, claimed ? "executing" : "pending");
      assert.equal(consent.consumedAt instanceof Date, claimed);
      assert.equal(await claimWithStoredApproval(db, second.id, principalFor(t)), false);
      if (mode === "narrow") {
        const current = await db.mcpOAuthToken.findFirstOrThrow({ where: { grantId: t.grantId, rotatedAt: null } });
        assert.equal(current.scope, "portal:read");
        assert.equal(await claimWithStoredApproval(db, second.id, principalFor(current)), false);
      }
      assert.equal((await db.mcpPendingChange.findUniqueOrThrow({ where: { id: second.id } })).status, "pending");
      assert.equal((await db.mcpHumanApproval.findUniqueOrThrow({ where: { changeId: second.id } })).consumedAt, null);
    }
    // Actual fabric note, notifications, consent and outcome share one transaction.
    const atomicToken = await root("ci-atomic-fabric");
    const atomicPrincipal = principalFor(atomicToken);
    const atomicExpected = {...expected, entityKey:"test-fabric-atomic", name:"Synthetic atomic fabric"};
    const atomicSheets = structuredClone((await read(FABRIC_MESSAGE_SHEETS_KEY)).value);
    atomicSheets[0].rows.push([atomicExpected.name, "Cotton", "", atomicExpected.entityKey, "preserve-extra"]);
    await db.portalSetting.update({where:{key:FABRIC_MESSAGE_SHEETS_KEY},data:{value:atomicSheets}});
    const atomicChange = await db.mcpPendingChange.create({data:{
      id:"ci-atomic-fabric-write", grantId:atomicToken.grantId, portalUserId:atomicToken.portalUserId,
      kind:"fabric_staff_message", payload:{expected:atomicExpected,message:"Synthetic atomic ETA?",recipients},
      before:atomicExpected, summary:"Synthetic approved fabric message", expiresAt:new Date(Date.now()+120000)
    }});
    const atomicBefore = await read(FABRIC_MESSAGE_SHEETS_KEY);
    const messageBefore = await db.portalMessage.count();
    const auditWhere = {changeId:atomicChange.id,tool:"confirm_change",outcome:"applied"};
    const successAudits = () => db.mcpAuditLog.findMany({where:auditWhere});
    assert.equal((await successAudits()).length,0);
    const execute = client => executeApprovedFabricMessage(client, atomicChange.id, atomicPrincipal, normalize, tags);
    assert.equal(await execute(db), null);
    assert.deepEqual(await read(FABRIC_MESSAGE_SHEETS_KEY), atomicBefore);
    assert.equal(await db.portalMessage.count(), messageBefore);
    assert.equal(await recordStoredApproval(db, atomicChange.id, atomicToken.portalUserId, approvalPreviewDigest(atomicChange)), true);
    // Fail after real note and notification writes and before outcome persistence.
    const failOutcome = {$transaction:(fn,opts)=>db.$transaction(tx=>fn({
      $queryRaw:tx.$queryRaw.bind(tx), portalSetting:tx.portalSetting, portalMessage:tx.portalMessage,
      mcpHumanApproval:tx.mcpHumanApproval,
      mcpPendingChange:{
        findUnique:args=>tx.mcpPendingChange.findUnique(args),
        findUniqueOrThrow:args=>tx.mcpPendingChange.findUniqueOrThrow(args),
        updateMany:async args=>{
          if(args.data.status==="done") throw new Error("injected outcome failure");
          return tx.mcpPendingChange.updateMany(args);
        }
      }
    }),opts)};
    await assert.rejects(execute(failOutcome), /injected outcome failure/);
    assert.deepEqual(await read(FABRIC_MESSAGE_SHEETS_KEY), atomicBefore);
    assert.equal(await db.portalMessage.count(), messageBefore);
    assert.deepEqual(await db.mcpPendingChange.findUniqueOrThrow({where:{id:atomicChange.id}}),atomicChange);
    assert.equal((await db.mcpHumanApproval.findUniqueOrThrow({where:{changeId:atomicChange.id}})).consumedAt,null);
    assert.equal((await successAudits()).length,0);
    // Inject failure at the final mandatory audit write, after the real
    // note, notification, approval and outcome operations have executed.
    const failAudit = {$transaction:(fn,opts)=>db.$transaction(tx=>fn({
      $queryRaw:tx.$queryRaw.bind(tx), portalSetting:tx.portalSetting, portalMessage:tx.portalMessage,
      mcpHumanApproval:tx.mcpHumanApproval, mcpPendingChange:tx.mcpPendingChange,
      mcpAuditLog:{create:async args=>{
        assert.equal((await tx.mcpPendingChange.findUniqueOrThrow({where:{id:atomicChange.id}})).status,"done");
        assert.equal(await tx.portalMessage.count(),messageBefore+1);
        await tx.mcpAuditLog.create(args);
        throw new Error("injected audit failure");
      }}
    }),opts)};
    await assert.rejects(execute(failAudit), /injected audit failure/);
    assert.deepEqual(await read(FABRIC_MESSAGE_SHEETS_KEY),atomicBefore);
    assert.equal(await db.portalMessage.count(),messageBefore);
    assert.deepEqual(await db.mcpPendingChange.findUniqueOrThrow({where:{id:atomicChange.id}}),atomicChange);
    assert.equal((await db.mcpHumanApproval.findUniqueOrThrow({where:{changeId:atomicChange.id}})).consumedAt,null);
    assert.equal((await successAudits()).length,0);
    const applied = await execute(db);
    assert.equal(applied.entityId,atomicExpected.entityKey);
    const atomicAfter = structuredClone(atomicSheets);
    atomicAfter[0].rows.at(-1)[2]=applied.after.body;
    assert.deepEqual((await read(FABRIC_MESSAGE_SHEETS_KEY)).value,atomicAfter);
    assert.equal(await db.portalMessage.count(),messageBefore+1);
    assert.equal((await db.mcpPendingChange.findUniqueOrThrow({where:{id:atomicChange.id}})).status,"done");
    assert.ok((await db.mcpHumanApproval.findUniqueOrThrow({where:{changeId:atomicChange.id}})).consumedAt instanceof Date);
    const audits = await successAudits();
    assert.equal(audits.length,1);
    assert.equal(audits[0].grantId,atomicPrincipal.grantId);
    assert.equal(audits[0].clientId,atomicPrincipal.clientId);
    assert.equal(audits[0].portalUserId,atomicPrincipal.portalUserId);
    assert.equal(audits[0].entityType,"fabric_row");
    assert.equal(audits[0].entityId,atomicExpected.entityKey);
    assert.deepEqual(audits[0].input,atomicChange.payload);
    assert.deepEqual(audits[0].before,atomicChange.before);
    assert.deepEqual(audits[0].after,applied.after);
    assert.equal(await execute(db),null);
    assert.equal(await db.portalMessage.count(),messageBefore+1);
    assert.deepEqual(await successAudits(),audits);
    // Exercise the complete executor rather than the standalone claim.
    async function atomicFixture(suffix, token) {
      const target = {...expected, entityKey:"test-atomic-"+suffix, name:"Synthetic "+suffix};
      const currentSheets = structuredClone((await read(FABRIC_MESSAGE_SHEETS_KEY)).value);
      currentSheets[0].rows.push([target.name,"Cotton","",target.entityKey,"preserve-extra"]);
      await db.portalSetting.update({where:{key:FABRIC_MESSAGE_SHEETS_KEY},data:{value:currentSheets}});
      const row = await db.mcpPendingChange.create({data:{
        id:"ci-atomic-"+suffix, grantId:token.grantId, portalUserId:token.portalUserId,
        kind:"fabric_staff_message", payload:{expected:target,message:"Synthetic ETA?",recipients},
        before:target, summary:"Synthetic approved fabric message", expiresAt:new Date(Date.now()+120000)
      }});
      assert.equal(await recordStoredApproval(db,row.id,token.portalUserId,approvalPreviewDigest(row)),true);
      return {row,target,run:(p=principalFor(token))=>executeApprovedFabricMessage(db,row.id,p,normalize,tags)};
    }
    async function assertUntouched(f,before,count) {
      assert.deepEqual(await read(FABRIC_MESSAGE_SHEETS_KEY),before);
      assert.equal(await db.portalMessage.count(),count);
      assert.deepEqual(await db.mcpPendingChange.findUniqueOrThrow({where:{id:f.row.id}}),f.row);
      assert.equal((await db.mcpHumanApproval.findUniqueOrThrow({where:{changeId:f.row.id}})).consumedAt,null);
    }
    const stale = await atomicFixture("stale",await root("ci-atomic-stale"));
    const edited = structuredClone((await read(FABRIC_MESSAGE_SHEETS_KEY)).value);
    edited[0].rows.at(-1)[2]="Existing human note";
    await db.portalSetting.update({where:{key:FABRIC_MESSAGE_SHEETS_KEY},data:{value:edited}});
    const staleBefore = await read(FABRIC_MESSAGE_SHEETS_KEY), staleCount = await db.portalMessage.count();
    await assert.rejects(stale.run(),/changed since preview/);
    await assertUntouched(stale,staleBefore,staleCount);
    for (const mode of ["revoke","narrow"]) {
      const t=await root("ci-atomic-deny-"+mode);
      const f=await atomicFixture("deny-"+mode,t);
      const before=await read(FABRIC_MESSAGE_SHEETS_KEY), count=await db.portalMessage.count();
      if(mode==="revoke") assert.equal(await revokeGrantTokens(db,t.grantId),true);
      else {
        assert.equal(await rotateGrantToken(db,t.grantId,t.id,replacement("ci-atomic-deny-successor","portal:read")),"rotated");
        const successor=await db.mcpOAuthToken.findFirstOrThrow({where:{grantId:t.grantId,rotatedAt:null}});
        assert.equal(await f.run(principalFor(successor)),null);
      }
      assert.equal(await f.run(),null);
      await assertUntouched(f,before,count);
    }
    const duplicate=await atomicFixture("concurrent",await root("ci-atomic-concurrent"));
    const duplicateBefore=structuredClone((await read(FABRIC_MESSAGE_SHEETS_KEY)).value);
    const duplicateCount=await db.portalMessage.count();
    const attempts=await Promise.allSettled(Array.from({length:8},()=>duplicate.run()));
    const wins=attempts.filter(r=>r.status==="fulfilled" && r.value!==null);
    assert.equal(wins.length,1);
    for(const r of attempts.filter(r=>r.status==="rejected")) {
      // Serializable conflicts are safe failures, never retry an unknown outcome.
      assert.ok(r.reason.code==="P2034" || /40001/.test(String(r.reason.meta?.code)),String(r.reason));
    }
    duplicateBefore[0].rows.at(-1)[2]=wins[0].value.after.body;
    assert.deepEqual((await read(FABRIC_MESSAGE_SHEETS_KEY)).value,duplicateBefore);
    assert.equal(await db.portalMessage.count(),duplicateCount+1);
    assert.equal((await db.mcpPendingChange.findUniqueOrThrow({where:{id:duplicate.row.id}})).status,"done");
    assert.ok((await db.mcpHumanApproval.findUniqueOrThrow({where:{changeId:duplicate.row.id}})).consumedAt instanceof Date);
    assert.equal(await duplicate.run(),null);
    assert.equal(await db.portalMessage.count(),duplicateCount+1);
    assert.equal(await db.mcpAuditLog.count({where:{changeId:duplicate.row.id,tool:"confirm_change",outcome:"applied"}}),1);
    // Race the full approved business write against real grant changes.
    // Either lock acquisition order is legitimate; a losing execution must
    // leave the original note, notifications and approval unchanged.
    for (const mode of ["revoke", "narrow"]) {
      const t = await root("ci-full-race-" + mode);
      const f = await atomicFixture("full-race-" + mode, t);
      const follow = await atomicFixture("full-race-follow-" + mode, t);
      const before = await read(FABRIC_MESSAGE_SHEETS_KEY);
      const count = await db.portalMessage.count();
      const [execution, lifecycle] = await Promise.allSettled([
        f.run(),
        mode === "revoke" ? revokeGrantTokens(db, t.grantId) :
          rotateGrantToken(db, t.grantId, t.id, replacement("ci-full-race-successor", "portal:read"))
      ]);
      assert.equal(lifecycle.status, "fulfilled");
      assert.equal(lifecycle.value, mode === "revoke" ? true : "rotated");
      if (execution.status === "rejected") {
        assert.ok(execution.reason.code === "P2034" || /40001/.test(String(execution.reason.meta?.code)), String(execution.reason));
      }
      const applied = execution.status === "fulfilled" ? execution.value : null;
      if (applied) {
        const after = structuredClone(before.value);
        const targetRow = after[0].rows.find(r => r[3] === f.target.entityKey);
        assert.ok(targetRow);
        targetRow[2] = applied.after.body;
        assert.deepEqual((await read(FABRIC_MESSAGE_SHEETS_KEY)).value, after);
        assert.equal(await db.portalMessage.count(), count + 1);
        const notification = await db.portalMessage.findMany({where:{entityKey:f.target.entityKey}});
        assert.equal(notification.length, 1);
        assert.equal(notification[0].userId, recipients[0].id);
        assert.equal(notification[0].body, applied.after.body);
        assert.equal((await db.mcpPendingChange.findUniqueOrThrow({where:{id:f.row.id}})).status, "done");
        assert.ok((await db.mcpHumanApproval.findUniqueOrThrow({where:{changeId:f.row.id}})).consumedAt instanceof Date);
      } else {
        await assertUntouched(f, before, count);
      }
      // After authority change commits, no further writes may succeed,
      // even with an independently approved, still-pending preview.
      const settledBefore = await read(FABRIC_MESSAGE_SHEETS_KEY);
      const settledCount = await db.portalMessage.count();
      assert.equal(await f.run(), null);
      assert.equal(await follow.run(), null);
      if (mode === "narrow") {
        const successor = await db.mcpOAuthToken.findFirstOrThrow({where:{grantId:t.grantId,rotatedAt:null}});
        assert.equal(successor.scope, "portal:read");
        assert.equal(await follow.run(principalFor(successor)), null);
      }
      await assertUntouched(follow, settledBefore, settledCount);
    }
    // Atomic reply prototype: actual participant resolution and exact parent
    // binding; no legacy payload or external staff messaging.
    const replyToken=await root("ci-atomic-reply");
    const replyPrincipal=principalFor(replyToken);
    const parent=await db.portalMessage.create({data:{
      entityType:"fabric_row",entityKey:"ci-reply-only",orderId:0,field:"notes",
      userId:staff[0].id,userName:staff[0].name,fromName:owner.name,
      productTitle:"Synthetic reply fabric",body:"Original question"
    }});
    const body="Synthetic reply";
    const plan=await previewApprovedReply(db,parent.id,body,normalize,tags);
    assert.deepEqual(plan.recipients.map(r=>r.id).sort(),[owner.id,staff[0].id].sort());
    async function replyFixture(suffix){
      return db.mcpPendingChange.create({data:{
        id:"ci-reply-"+suffix,grantId:replyToken.grantId,portalUserId:replyToken.portalUserId,
        kind:"staff_reply",payload:{parentMessageId:parent.id,body,recipients:plan.recipients},
        before:plan.parent,summary:"Synthetic approved reply",expiresAt:new Date(Date.now()+120000)
      }});
    }
    const reply=await replyFixture("good");
    const runReply=(client=db)=>executeApprovedReply(client,reply.id,replyPrincipal,normalize,tags);
    const replyCount=await db.portalMessage.count();
    assert.equal(await runReply(),null);
    assert.equal(await db.portalMessage.count(),replyCount);
    assert.equal(await recordStoredApproval(db,reply.id,ownerId,approvalPreviewDigest(reply)),true);
    const failReplyAudit={$transaction:(fn,opts)=>db.$transaction(tx=>fn({
      $queryRaw:tx.$queryRaw.bind(tx),portalSetting:tx.portalSetting,portalMessage:tx.portalMessage,
      mcpPendingChange:tx.mcpPendingChange,mcpHumanApproval:tx.mcpHumanApproval,
      mcpAuditLog:{create:async args=>{
        await tx.mcpAuditLog.create(args);
        throw new Error("injected reply audit failure");
      }}
    }),opts)};
    await assert.rejects(runReply(failReplyAudit),/injected reply audit failure/);
    assert.equal(await db.portalMessage.count(),replyCount);
    assert.deepEqual(await db.mcpPendingChange.findUniqueOrThrow({where:{id:reply.id}}),reply);
    assert.equal((await db.mcpHumanApproval.findUniqueOrThrow({where:{changeId:reply.id}})).consumedAt,null);
    assert.equal(await db.mcpAuditLog.count({where:{changeId:reply.id}}),0);
    const replied=await runReply();
    assert.equal(replied.after.reply_ids.length,2);
    const copies=await db.portalMessage.findMany({where:{parentMessageId:parent.id}});
    assert.deepEqual(copies.map(r=>r.userId).sort(),plan.recipients.map(r=>r.id).sort());
    assert.ok(copies[0].logicalMessageId);
    assert.ok(copies.every(r=>r.logicalMessageId===copies[0].logicalMessageId));
    assert.equal((await db.portalMessage.findUniqueOrThrow({where:{id:parent.id}})).logicalMessageId,null);
    assert.ok(copies.every(r=>r.body===body && r.fromName==="ChatGPT" && r.readAt===null && r.entityKey===parent.entityKey));
    assert.deepEqual(await db.portalMessage.findUniqueOrThrow({where:{id:parent.id}}),parent);
    assert.equal(await runReply(),null);
    assert.equal(await db.mcpAuditLog.count({where:{changeId:reply.id,outcome:"applied"}}),1);
    const staleReply=await replyFixture("stale");
    assert.equal(await recordStoredApproval(db,staleReply.id,ownerId,approvalPreviewDigest(staleReply)),true);
    // Keep body unchanged while changing the target: old code checked body only.
    await db.portalMessage.update({where:{id:parent.id},data:{field:"different-notes"}});
    const countAfterEdit=await db.portalMessage.count();
    await assert.rejects(executeApprovedReply(db,staleReply.id,replyPrincipal,normalize,tags),/context or recipients changed/);
    assert.equal(await db.portalMessage.count(),countAfterEdit);
    assert.equal((await db.mcpHumanApproval.findUniqueOrThrow({where:{changeId:staleReply.id}})).consumedAt,null);
    await db.portalMessage.update({where:{id:parent.id},data:{field:parent.field}});
    const staleRecipients=await replyFixture("recipient");
    assert.equal(await recordStoredApproval(db,staleRecipients.id,ownerId,approvalPreviewDigest(staleRecipients)),true);
    await db.portalSetting.update({where:{key:staffKey},data:{value:[{...staff[0],active:false},owner]}});
    await assert.rejects(executeApprovedReply(db,staleRecipients.id,replyPrincipal,normalize,tags),/context or recipients changed/);
    assert.equal(await db.portalMessage.count(),countAfterEdit);
    assert.equal((await db.mcpHumanApproval.findUniqueOrThrow({where:{changeId:staleRecipients.id}})).consumedAt,null);
    await db.portalSetting.update({where:{key:staffKey},data:{value:[...staff,owner]}});
    // Synthetic, pre-cut order amendment only. No portal runtime caller yet.
    const amendToken=await root("ci-order-amend");
    const amendPrincipal=principalFor(amendToken);
    const shop="ci-order-shop";
    const order=await db.supplierOrder.create({data:{
      shop,supplier:"Karma East",productId:"ci-product",productTitle:"Synthetic order",
      totalQty:30,lines:{create:[
        {variantId:"ci-small",variantTitle:"S-M",sku:"KEEP-S",barcode:"KEEP-B",costPrice:3.5,qtyOrdered:10},
        {variantId:"ci-large",variantTitle:"L",sku:"KEEP-L",costPrice:4,qtyOrdered:10},
        {variantId:"ci-xl",variantTitle:"XL",sku:"KEEP-XL",qtyOrdered:10}
      ]}
    }});
    const orderRead=()=>db.supplierOrder.findUniqueOrThrow({where:{id:order.id},include:{lines:{orderBy:{id:"asc"}}}});
    const orderBefore=await orderRead();
    const orderActivity=()=>db.activityLog.findMany({where:{entity:"Restock Order",entityId:String(order.id)},orderBy:{id:"asc"}});
    const activityBefore=await orderActivity();
    const changes=[{size:"S/M",add:5},{size:"L",setTo:20}];
    const amendPlan=await previewApprovedOrderAmendment(db,shop,order.id,changes);
    assert.equal(amendPlan.totalAfter,45);
    assert.deepEqual(await orderRead(),orderBefore);
    await assert.rejects(previewApprovedOrderAmendment(db,"other-shop",order.id,changes),/authorized shop/);
    async function amendmentFixture(suffix){
      return db.mcpPendingChange.create({data:{
        id:"ci-order-amend-"+suffix,grantId:amendToken.grantId,portalUserId:amendToken.portalUserId,
        kind:"amend_quantities",payload:{orderId:order.id,changes,updates:amendPlan.updates,totalAfter:amendPlan.totalAfter},
        before:amendPlan.before,summary:"Synthetic order amendment",expiresAt:new Date(Date.now()+120000)
      }});
    }
    const amend=await amendmentFixture("good");
    const runAmend=(client=db)=>executeApprovedOrderAmendment(client,amend.id,amendPrincipal,shop);
    assert.equal(await runAmend(),null);
    assert.deepEqual(await orderRead(),orderBefore);
    assert.equal(await recordStoredApproval(db,amend.id,ownerId,approvalPreviewDigest(amend)),true);
    // Inject failures AFTER a real second size, second portal activity or audit write.
    // Roll back every quantity, both histories, outcome and consent.
    for(const mode of ["line","activity","audit"]){
      let count=0, activityCount=0;
      const failAmend={$transaction:(fn,opts)=>db.$transaction(tx=>fn({
        $queryRaw:tx.$queryRaw.bind(tx),portalSetting:tx.portalSetting,
        mcpPendingChange:tx.mcpPendingChange,mcpHumanApproval:tx.mcpHumanApproval,
        supplierOrder:tx.supplierOrder,productionCutRecord:tx.productionCutRecord,
        orderLine:{updateMany:async args=>{
          const result=await tx.orderLine.updateMany(args);
          if(++count===2 && mode==="line") throw new Error("injected amendment line failure");
          return result;
        }},
        activityLog:{create:async args=>{
          const result=await tx.activityLog.create(args);
          if(++activityCount===2 && mode==="activity") throw new Error("injected amendment activity failure");
          return result;
        }},
        mcpAuditLog:{create:async args=>{
          const result=await tx.mcpAuditLog.create(args);
          if(mode==="audit") throw new Error("injected amendment audit failure");
          return result;
        }}
      }),opts)};
      await assert.rejects(runAmend(failAmend),/injected amendment/);
      assert.deepEqual(await orderRead(),orderBefore);
      assert.deepEqual(await db.mcpPendingChange.findUniqueOrThrow({where:{id:amend.id}}),amend);
      assert.equal((await db.mcpHumanApproval.findUniqueOrThrow({where:{changeId:amend.id}})).consumedAt,null);
      assert.equal(await db.mcpAuditLog.count({where:{changeId:amend.id}}),0);
      assert.deepEqual(await orderActivity(),activityBefore);
    }
    const amended=await runAmend();
    assert.equal(amended.after.totalQty,45);
    const changedOrder=await orderRead();
    assert.deepEqual(changedOrder.lines.map(l=>l.qtyOrdered),[15,20,10]);
    assert.deepEqual(changedOrder.lines.map(({qtyOrdered,...l})=>l),orderBefore.lines.map(({qtyOrdered,...l})=>l));
    assert.equal(await db.productionCutRecord.count({where:{supplierOrderId:order.id}}),0);
    assert.equal(await runAmend(),null);
    assert.ok((await db.mcpHumanApproval.findUniqueOrThrow({where:{changeId:amend.id}})).consumedAt);
    assert.equal(await db.mcpAuditLog.count({where:{changeId:amend.id,outcome:"applied"}}),1);
    const activityAfter=await orderActivity();
    assert.deepEqual(activityAfter.slice(0,activityBefore.length),activityBefore);
    assert.deepEqual(activityAfter.slice(activityBefore.length).map(({id,createdAt,...row})=>row),
      [{field:"Qty (S/M)",toValue:"15"},{field:"Qty (L)",toValue:"20"}].map(row=>({
        ...row,userName:`ChatGPT (approved by ${amendPrincipal.portalUserName || amendPrincipal.portalUserId})`,
        action:"Updated",entity:"Restock Order",entityId:String(order.id),entityName:order.productTitle
      })));
    assert.equal(await runAmend(),null);
    assert.deepEqual(await orderActivity(),activityAfter);
    // Concurrent writer regression: the staff-side transaction holds the
    // parent row while the connector begins its serializable transaction.
    // Quantity uses the actual manual portal helper; status uses the review-only status/cut helper.
    for (const mode of ["quantity", "status"]) {
      const concurrentOrder = await db.supplierOrder.create({data:{
        shop,supplier:"Karma East",productId:"ci-concurrent-"+mode,
        productTitle:"Synthetic concurrent "+mode,totalQty:20,
        lines:{create:[
          {variantId:"ci-concurrent-small-"+mode,variantTitle:"S",qtyOrdered:10},
          {variantId:"ci-concurrent-large-"+mode,variantTitle:"L",qtyOrdered:10}
        ]}
      },include:{lines:{orderBy:{id:"asc"}}}});
      const requested=[{size:"L",add:5}];
      const preview=await previewApprovedOrderAmendment(db,shop,concurrentOrder.id,requested);
      const pending=await db.mcpPendingChange.create({data:{
        id:"ci-order-concurrent-"+mode,grantId:amendToken.grantId,portalUserId:amendToken.portalUserId,
        kind:"amend_quantities",payload:{orderId:concurrentOrder.id,changes:requested,updates:preview.updates,totalAfter:preview.totalAfter},
        before:preview.before,summary:"Synthetic concurrent amendment",expiresAt:new Date(Date.now()+120000)
      }});
      assert.equal(await recordStoredApproval(db,pending.id,ownerId,approvalPreviewDigest(pending)),true);
      let staffReady,releaseStaff,connectorAtParent;
      const ready=new Promise(resolve=>{staffReady=resolve;});
      const release=new Promise(resolve=>{releaseStaff=resolve;});
      const atParent=new Promise(resolve=>{connectorAtParent=resolve;});
      const heldDb={$transaction:(fn,opts)=>db.$transaction(async tx=>{
        const result=await fn(tx);
        staffReady();
        await release;
        return result;
      },opts)};
      const staffWrite=(mode==="quantity"
        ? updateManualRestockQuantity(heldDb,{
            orderId:concurrentOrder.id,expectedOrder:concurrentOrder,size:"S",
            equivalents:["S"],qtyOrdered:12,matchingVariant:null
          }).then(previous=>assert.equal(previous,10))
        : transitionManualRestockStatus(heldDb,{
            orderId:concurrentOrder.id,expectedShop:shop,newStatus:"in_shipment",actorName:"Synthetic staff"
          }).then(result=>assert.equal(result.previousStatus,"on_order"))
      ).then(()=>({ok:true}),error=>({ok:false,error}));
      let attempt;
      try {
        const start=await Promise.race([ready.then(()=>true),staffWrite.then(()=>false)]);
        assert.equal(start,true,"staff transaction must acquire and hold parent lock");
        const observed={$transaction:(fn,opts)=>db.$transaction(tx=>fn({
          $queryRaw:(strings,...values)=>{
            if(strings.join("").includes('FROM "SupplierOrder"')) connectorAtParent();
            return tx.$queryRaw(strings,...values);
          },
          portalSetting:tx.portalSetting,mcpPendingChange:tx.mcpPendingChange,
          mcpHumanApproval:tx.mcpHumanApproval,supplierOrder:tx.supplierOrder,
          productionCutRecord:tx.productionCutRecord,orderLine:tx.orderLine,
          activityLog:tx.activityLog,mcpAuditLog:tx.mcpAuditLog
        }),opts)};
        attempt=executeApprovedOrderAmendment(observed,pending.id,amendPrincipal,shop)
          .then(value=>({ok:true,value}),error=>({ok:false,error}));
        const reached=await Promise.race([atParent.then(()=>true),attempt.then(()=>false)]);
        assert.equal(reached,true,"connector must reach parent lock while staff holds it");
      } finally {
        releaseStaff();
        await staffWrite;
        if(attempt) await attempt;
      }
      const staffResult=await staffWrite;
      assert.equal(staffResult.ok,true,staffResult.error?.message);
      const rejected=await attempt;
      assert.equal(rejected.ok,false,"stale concurrent amendment must reject");
      assert.ok(rejected.error?.code==="P2034" ||
        /could not serialize access|changed since preview|manual amendment/i.test(rejected.error?.message??""),
        rejected.error?.message);
      const current=await db.supplierOrder.findUniqueOrThrow({where:{id:concurrentOrder.id},include:{lines:{orderBy:{id:"asc"}}}});
      assert.equal(current.totalQty,mode==="quantity"?22:20);
      assert.deepEqual(current.lines.map(l=>l.qtyOrdered),mode==="quantity"?[12,10]:[10,10]);
      assert.equal(current.supplierStatus,mode==="status"?"in_shipment":"on_order");
      const concurrentCut=await db.productionCutRecord.findUnique({where:{supplierOrderId:concurrentOrder.id}});
      if(mode==="status"){
        assert.equal(concurrentCut.qty,20);
        assert.equal(concurrentCut.createdByName,"Synthetic staff");
        assert.deepEqual(concurrentCut.productionDate,current.productionDate);
      } else assert.equal(concurrentCut,null);
      assert.deepEqual(await db.mcpPendingChange.findUniqueOrThrow({where:{id:pending.id}}),pending);
      assert.equal((await db.mcpHumanApproval.findUniqueOrThrow({where:{changeId:pending.id}})).consumedAt,null);
      assert.equal(await db.mcpAuditLog.count({where:{changeId:pending.id}}),0);
      assert.equal(await db.activityLog.count({where:{entity:"Restock Order",entityId:String(concurrentOrder.id)}}),0);
    }
    // Actual manual helper: alias merge, metadata, new size and stale identity.
    const manualOrder=await db.supplierOrder.create({data:{
      shop,supplier:"Karma East",productId:"ci-manual",productTitle:"Synthetic manual order",
      totalQty:20,lines:{create:[
        {variantId:"ci-manual-slash",variantTitle:"S/M",sku:"KEEP",barcode:"KEEP-B",costPrice:3,qtyOrdered:8},
        {variantId:"ci-manual-hyphen",variantTitle:"S-M",qtyOrdered:2},
        {variantId:"ci-manual-large",variantTitle:"L",qtyOrdered:10}
      ]}
    }});
    const manualRead=()=>db.supplierOrder.findUniqueOrThrow({where:{id:manualOrder.id},include:{lines:{orderBy:{id:"asc"}}}});
    const argsManual={orderId:manualOrder.id,expectedOrder:manualOrder,size:"S/M",equivalents:["S/M","S-M"],qtyOrdered:13,matchingVariant:null};
    assert.equal(await updateManualRestockQuantity(db,argsManual),8);
    const afterManual=await manualRead();
    assert.equal(afterManual.totalQty,23);
    assert.deepEqual(afterManual.lines.map(l=>l.qtyOrdered),[13,0,10]);
    assert.equal(afterManual.lines[0].sku,"KEEP");
    assert.equal(afterManual.lines[0].barcode,"KEEP-B");
    assert.equal(afterManual.lines[0].costPrice,3);
    await assert.rejects(updateManualRestockQuantity(db,{...argsManual,expectedOrder:{...manualOrder,productId:"stale"}}),/product changed/);
    assert.deepEqual(await manualRead(),afterManual);
    await Promise.all([
      updateManualRestockQuantity(db,{...argsManual,qtyOrdered:15}),
      updateManualRestockQuantity(db,{...argsManual,size:"XL",equivalents:["XL"],qtyOrdered:5,matchingVariant:{id:"ci-manual-xl",sku:"NEW"}})
    ]);
    const combined=await manualRead();
    assert.equal(combined.totalQty,30);
    assert.deepEqual(combined.lines.map(l=>l.qtyOrdered),[15,0,10,5]);
    assert.equal(combined.lines[3].sku,"NEW");
    // Review-only status helper: real PostgreSQL rollback, direct Ready entry,
    // same-status idempotency, date preservation, and manual-fabric semantics.
    const statusOrder=await db.supplierOrder.create({data:{
      shop,supplier:"Karma East",productId:"ci-status-helper",productTitle:"Synthetic status helper",
      totalQty:12,fabricConsumed:false,lines:{create:[
        {variantId:"ci-status-small",variantTitle:"S",qtyOrdered:12}
      ]}
    }});
    const statusRead=()=>db.supplierOrder.findUniqueOrThrow({where:{id:statusOrder.id}});
    const cutRead=()=>db.productionCutRecord.findUnique({where:{supplierOrderId:statusOrder.id}});
    const statusArgs={orderId:statusOrder.id,expectedShop:shop,newStatus:"ready",actorName:"Synthetic staff"};
    const beforeStatus=await statusRead();
    await assert.rejects(transitionManualRestockStatus(db,{...statusArgs,expectedShop:"wrong-shop"}),/shop mismatch/);
    assert.deepEqual(await statusRead(),beforeStatus);
    const failingCutDb={$transaction:(fn,opts)=>db.$transaction(tx=>fn({
      $queryRaw:(strings,...values)=>tx.$queryRaw(strings,...values),
      supplierOrder:tx.supplierOrder,productionCutRecord:{
        findUnique:(args)=>tx.productionCutRecord.findUnique(args),
        create:async(args)=>{await tx.productionCutRecord.create(args);throw new Error("injected cut failure");}
      }
    }),opts)};
    await assert.rejects(transitionManualRestockStatus(failingCutDb,statusArgs),/injected cut failure/);
    assert.deepEqual(await statusRead(),beforeStatus);
    assert.equal(await cutRead(),null);
    assert.equal((await transitionManualRestockStatus(db,statusArgs)).previousStatus,"on_order");
    const firstCut=await cutRead();
    assert.equal(firstCut.qty,12);
    assert.equal((await statusRead()).supplierStatus,"ready");
    assert.deepEqual((await statusRead()).productionDate,firstCut.productionDate);
    assert.equal((await statusRead()).fabricConsumed,false);
    assert.equal((await statusRead()).fabricConsumedMeters,beforeStatus.fabricConsumedMeters);
    await transitionManualRestockStatus(db,statusArgs);
    await transitionManualRestockStatus(db,{...statusArgs,newStatus:"in_shipment"});
    const sameCut=await cutRead();
    assert.equal(sameCut.id,firstCut.id);
    assert.deepEqual(sameCut.productionDate,firstCut.productionDate);
    // Existing reversal behavior tested only on the disposable synthetic order.
    await transitionManualRestockStatus(db,{...statusArgs,newStatus:"on_order"});
    assert.equal(await cutRead(),null);
    assert.equal((await statusRead()).productionDate,null);
    // Already-in-production orders with no cut are not silently backfilled.
    await db.supplierOrder.update({where:{id:statusOrder.id},data:{supplierStatus:"ready"}});
    await transitionManualRestockStatus(db,{...statusArgs,newStatus:"in_shipment"});
    assert.equal(await cutRead(),null);
    // Fresh previews after success; stale changes must preserve external edits.
    for(const mode of ["quantity","shipment","cut"]){
      const fresh=await previewApprovedOrderAmendment(db,shop,order.id,[{size:"XL",add:5}]);
      const row=await db.mcpPendingChange.create({data:{
        id:"ci-order-amend-stale-"+mode,grantId:amendToken.grantId,portalUserId:amendToken.portalUserId,
        kind:"amend_quantities",payload:{orderId:order.id,changes:[{size:"XL",add:5}],updates:fresh.updates,totalAfter:fresh.totalAfter},
        before:fresh.before,summary:"Synthetic stale amendment",expiresAt:new Date(Date.now()+120000)
      }});
      assert.equal(await recordStoredApproval(db,row.id,ownerId,approvalPreviewDigest(row)),true);
      if(mode==="quantity") await db.$transaction([
        db.orderLine.update({where:{id:changedOrder.lines[0].id},data:{qtyOrdered:{increment:1}}}),
        db.supplierOrder.update({where:{id:order.id},data:{totalQty:{increment:1}}})
      ]);
      if(mode==="shipment") await db.supplierOrder.update({where:{id:order.id},data:{supplierStatus:"in_shipment"}});
      if(mode==="cut") await db.productionCutRecord.create({data:{
        shop,supplierOrderId:order.id,productTitle:order.productTitle,qty:46,productionDate:new Date()
      }});
      const external=await orderRead();
      await assert.rejects(executeApprovedOrderAmendment(db,row.id,amendPrincipal,shop),/changed since preview|manual amendment/);
      assert.deepEqual(await orderRead(),external);
      assert.equal((await db.mcpHumanApproval.findUniqueOrThrow({where:{changeId:row.id}})).consumedAt,null);
      assert.equal(await db.mcpAuditLog.count({where:{changeId:row.id}}),0);
      assert.deepEqual(await orderActivity(),activityAfter);
      if(mode==="shipment") await db.supplierOrder.update({where:{id:order.id},data:{supplierStatus:"on_order"}});
    }
    // Legacy sample-note cleanup must not delete unread replies or unrelated
    // notifications. Keep the parent read so this test isolates reply retention;
    // retaining referenced unread parents requires a separate lifecycle change.
    const sampleMessage = { orderId: 910001, field: "sample_notes", userId: "ci-sample-staff", userName: "Synthetic staff", body: "synthetic note" };
    const sampleParent = await db.portalMessage.create({data:{...sampleMessage,readAt:new Date()}});
    const sampleReply = await db.portalMessage.create({data:{...sampleMessage,parentMessageId:sampleParent.id,body:"synthetic unread reply"}});
    const staleSampleMention = await db.portalMessage.create({data:sampleMessage});
    const unrelatedSampleMention = await db.portalMessage.create({data:{...sampleMessage,orderId:910002}});
    const otherFieldMention = await db.portalMessage.create({data:{...sampleMessage,field:"notes"}});
    assert.equal((await db.portalMessage.deleteMany({where:sampleUnreadMentionFilter(sampleMessage.orderId)})).count,1);
    assert.equal(await db.portalMessage.findUnique({where:{id:staleSampleMention.id}}),null);
    for (const preserved of [sampleParent,sampleReply,unrelatedSampleMention,otherFieldMention]) {
      assert.deepEqual(await db.portalMessage.findUnique({where:{id:preserved.id}}),preserved);
    }
    // A message arriving after the thread read must remain unread.
    const receiptCell = { orderId: 910003, field: "notes", entityType: "supplier_order", entityKey: null };
    const receiptOwner = "ci-receipt-staff";
    const receiptData = { ...receiptCell, userId: receiptOwner, userName: "Synthetic staff", body: "snapshot" };
    const visible = await db.portalMessage.create({data:receiptData});
    const otherOwner = await db.portalMessage.create({data:{...receiptData,userId:"ci-other-receipt-staff"}});
    const receiptSnapshot = await db.portalMessage.findMany({where:receiptCell});
    const later = await db.portalMessage.create({data:{...receiptData,body:"arrived later"}});
    assert.equal((await db.portalMessage.updateMany({
      where:{...receiptCell,...threadReadSnapshotFilter(receiptSnapshot,receiptOwner)},data:{readAt:new Date()}
    })).count,1);
    assert.ok((await db.portalMessage.findUniqueOrThrow({where:{id:visible.id}})).readAt);
    for (const untouched of [otherOwner,later]) {
      assert.deepEqual(await db.portalMessage.findUnique({where:{id:untouched.id}}),untouched);
    }
    // Exercise the same collection-task commit helper the portal calls.
    // No live database or existing collection data is used.
    const collectionKey = "ci-collection-task-cas";
    const taskA = {id:"a",scopeType:"group",scopeId:"ci",text:"A",future:{keep:1}};
    const taskB = {id:"b",scopeType:"group",scopeId:"ci",text:"B",future:true};
    const rawCollection = {tasks:[taskA,taskB],futureWrapper:{keep:true}};
    const otherCollection = {tasks:[{...taskA,text:"competing initial create"}]};
    assert.equal(await db.portalSetting.findUnique({where:{key:collectionKey}}),null);
    const initialRace = await Promise.allSettled([
      commitCollectionTaskSnapshot(db,collectionKey,null,rawCollection),
      commitCollectionTaskSnapshot(db,collectionKey,null,otherCollection)
    ]);
    assert.equal(initialRace.filter(r=>r.status==="fulfilled").length,1);
    const initialFailure = initialRace.find(r=>r.status==="rejected");
    assert.equal(initialFailure.reason.code,"P2002");
    assert.deepEqual((await read(collectionKey)).value,initialRace[0].status==="fulfilled"?rawCollection:otherCollection);
    // Initialize a known synthetic value using the same guarded update.
    await commitCollectionTaskSnapshot(db,collectionKey,await read(collectionKey),rawCollection);
    const shared = await read(collectionKey);
    const proposals = [
      buildCollectionTaskMutationValue(shared.value,{kind:"update",index:0,patch:{done:true}}),
      buildCollectionTaskMutationValue(shared.value,{kind:"update",index:1,patch:{text:"B changed"}})
    ];
    const collectionRace = await Promise.allSettled(proposals.map(value=>commitCollectionTaskSnapshot(db,collectionKey,shared,value)));
    assert.equal(collectionRace.filter(r=>r.status==="fulfilled").length,1);
    assert.match(collectionRace.find(r=>r.status==="rejected").reason.message,/refresh and try again/);
    const won = await read(collectionKey);
    assert.deepEqual(won.value,proposals[collectionRace.findIndex(r=>r.status==="fulfilled")]);
    // The raw value guard must also reject a mismatched JSON snapshot even
    // when the timestamp is still identical.
    await assert.rejects(commitCollectionTaskSnapshot(db,collectionKey,{...won,value:otherCollection},rawCollection),/refresh and try again/);
    assert.deepEqual(await read(collectionKey),won);
    const notificationData = {orderId:0,field:"task",entityType:"collection_task",entityKey:"group:ci-cas",userId:"ci-task-assignee",userName:"Synthetic",body:"Synthetic collection assignment"};
    const notifyWhere = {entityType:notificationData.entityType,entityKey:notificationData.entityKey};
    assert.equal(await db.portalMessage.count({where:notifyWhere}),0);
    const afterAssignment = buildCollectionTaskMutationValue(won.value,{kind:"update",index:0,patch:{assigneeId:"ci-task-assignee"}});
    await assert.rejects(commitCollectionTaskSnapshot(db,collectionKey,won,afterAssignment,async tx=>{
      await tx.portalMessage.create({data:notificationData});
      throw new Error("injected collection notification failure");
    }),/injected collection notification failure/);
    assert.deepEqual(await read(collectionKey),won);
    assert.equal(await db.portalMessage.count({where:notifyWhere}),0);
    await commitCollectionTaskSnapshot(db,collectionKey,won,afterAssignment,async tx=>{await tx.portalMessage.create({data:notificationData});});
    assert.deepEqual((await read(collectionKey)).value,afterAssignment);
    assert.equal(await db.portalMessage.count({where:notifyWhere}),1);
    await assert.rejects(commitCollectionTaskSnapshot(db,collectionKey,won,rawCollection,async tx=>{await tx.portalMessage.create({data:notificationData});}),/refresh and try again/);
    assert.equal(await db.portalMessage.count({where:notifyWhere}),1);
    assert.deepEqual((await read(collectionKey)).value,afterAssignment);
    console.log("Collection task CAS: initial insert race, stale edits, JSON guard, metadata, and notification rollback verified");
    const replay = await root("ci-lifecycle-replay");
    const race = await Promise.all(Array.from({ length: 20 }, (_, i) =>
      rotateGrantToken(db, replay.grantId, replay.id, replacement("replay-new-" + i))));
    assert.equal(race.filter(r => r === "rotated").length, 1);
    assert.equal(race.filter(r => r === "replayed").length, 1);
    assert.equal(await db.mcpOAuthToken.count({ where: { grantId: replay.grantId, revokedAt: null } }), 0);
    assert.equal(await db.mcpOAuthToken.count({ where: { grantId: replay.grantId } }), 2);
  } finally {
    await db.$disconnect();
  }
});
