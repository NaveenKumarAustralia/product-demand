// ONE-TIME: put back the full RRP on Collections rows left at the Boxing Day 2026
// sale price. Runs at startup; delete it (and its call in "setup") afterwards.
// A row is changed only while it still has the exact sale price listed here. The
// sheet is copied to CollectionRowsBackup first. Nothing is sent to Shopify.
import { PrismaClient } from "@prisma/client";

// collectionId: [[row key, sale price, full RRP], ...]
const FIXES = {
  65: [["76034c42-236b-4f15-bf3f-a51f529fcbf1", 23.2, 29], ["6fd68a17-f6f9-44ad-a663-06089197ae94", 23.2, 29], ["448c2d82-0282-4c85-964c-dd3e35076095", 23.2, 29], ["c78004f0-21df-4215-9d45-e08709f281b5", 31.2, 39], ["3fab2649-d3ec-4db5-ba4e-77cc8dc5a039", 31.2, 39], ["848d00d5-cda9-48b2-8e64-a410d9012422", 31.2, 39], ["daaaf390-cc68-42a8-b19e-285e593a7e9e", 17.6, 22], ["47c7f45a-0329-4b05-990c-d105c3dc96d1", 17.6, 22], ["32b72341-d2da-41ff-baba-33b597571929", 17.6, 22], ["f17c06c8-7a3b-4b4f-950c-2f05669439b2", 19.2, 24], ["33d8c9bc-aea5-4987-8708-fe79a7e85ce3", 19.2, 24]],
  58: [["r_3jtgvtn", 71.2, 89], ["r_ecax14f", 79.2, 99], ["r_je4nl1w", 79.2, 99]],
  126: [["r_06be66r", 55.2, 69], ["r_do4m1ws", 87.2, 109], ["r_lorvls8", 71.2, 89], ["r_u95n8s9", 63.2, 79], ["r_ww8x2fk", 63.2, 79], ["r_jzt6lrt", 55.2, 69]],
  102: [["80b43065-49e4-4a09-9a01-0b49598b91b5", 63.2, 79], ["cab25b23-a4f6-44c5-8ed8-b7dd1c528ec2", 79.2, 99]],
  113: [["3e53b8c5-f847-4423-9ff9-1fbc35cd420c", 79.2, 99], ["f7e898e1-c7f0-444e-af3c-c6b9c79f9f76", 55.2, 69], ["84dc5588-03dc-4bc1-ba8a-5c8a4f45ab2f", 79.2, 99], ["9a79def4-3e17-4a06-9c70-25f3fbe124f9", 55.2, 69], ["fbb85c00-0aa3-41a4-98fa-15e13d16cd01", 55.2, 69], ["r_gra701c", 63.2, 79], ["r_56nfti4", 71.2, 89], ["r_4kj8om5", 71.2, 89], ["r_1l6eiod", 79.2, 99], ["r_dophvz1", 71.2, 89]],
  88: [["c9bad026-f4f0-4cfe-868f-aee26daea7d3", 36.0, 45], ["1260ef7f-f3ac-40a6-a103-b84cf032abdd", 36.0, 45], ["d5a85d00-6ecd-404b-a666-46148479f196", 36.0, 45], ["f9fee397-5fab-4eca-a67e-6a4843401da9", 36.0, 45], ["388e1285-c0d2-4590-819e-54e432d99061", 36.0, 45], ["3040bd1a-e104-45ea-a08f-6e7c436946b5", 36.0, 45], ["7ea64a78-b841-4d54-bf8d-625b56aadac9", 36.0, 45], ["aee244a6-d8fb-4747-8e43-b7939c867f82", 36.0, 45], ["e5d9b6b7-393e-49c5-8537-c5f2685d8e09", 39.2, 49], ["13d1e373-4b51-4da9-ade8-36d941603cbc", 39.2, 49], ["cc3f881e-b121-46e0-b1aa-71cf2e2d68e3", 39.2, 49]],
  84: [["r_gh5mh56", 71.2, 89], ["r_5ly43wd", 55.2, 69], ["r_rgdxpwe", 55.2, 69], ["r_0jrytuj", 63.2, 79], ["r_blfbhz8", 63.2, 79], ["r_om9u7ty", 79.2, 99], ["0b8c8103-045d-40b2-a6dd-9bd7a432b26b", 63.2, 79], ["r_h92mrqe", 87.2, 109], ["r_nti61zn", 55.2, 69], ["r_4o3x8l6", 55.2, 69], ["r_e6q96as", 63.2, 79], ["r_om8jfum", 55.2, 69], ["r_g6uprof", 63.2, 79], ["r_bo8bs51", 63.2, 79], ["r_q8efmgy", 63.2, 79], ["r_q64yh63", 71.2, 89], ["r_kikjwjn", 87.2, 109]],
  117: [["767f0fce-34ee-4824-95ef-9bd56c29a846", 79.2, 99], ["6a9295d9-745c-4abd-a043-01cef56691ea", 71.2, 89], ["e82278fc-7473-43f3-a364-0e704c51ddf7", 87.2, 109], ["a96917b8-2cd4-4571-92b3-a745552f4023", 55.2, 69], ["r_fj8muks", 79.2, 99], ["r_hrjpgut", 87.2, 109], ["00587c6d-ad8e-41a3-9336-efc795469da5", 79.2, 99], ["r_z2lq422", 71.2, 89], ["r_70j11f3", 55.2, 69], ["f7fee966-6cec-43a3-ab30-35ccf184f194", 87.2, 109], ["97fb2494-5b36-47c3-aaac-e4f738249d25", 79.2, 99], ["1f429e69-327b-4b65-9103-fd1bc9736046", 55.2, 69], ["9aec3eca-801e-4b5c-a882-948ea4db03bd", 63.2, 79], ["7ac20cfc-6e9e-4ec3-8aab-ad1267fe36b9", 55.2, 69]],
  125: [["b22c3438-4664-4fba-a8b5-77c62a3e502f", 71.2, 89], ["51834bbe-4dea-41d3-89d4-745c9430551d", 63.2, 79], ["26175268-eae9-42d8-8162-1892beecbc1f", 63.2, 79], ["09fbadab-f13b-421e-bf93-8ee9c63a3555", 63.2, 79], ["582f6a72-3d06-431c-85c6-bb89fdcda9a7", 63.2, 79], ["r_0d6qnol", 63.2, 79], ["7106d1a3-3e72-4bf1-865a-fd0f088bbe96", 63.2, 79], ["r_atxvydz", 79.2, 99], ["4864d558-5ac9-43a7-bc36-2eee7fa0beb8", 79.2, 99], ["6a7a59b6-7522-4a6b-8638-e525e45a2104", 71.2, 89], ["r_iskgay3", 79.2, 99], ["e8e24777-c901-43b0-9848-108f1f5cf793", 55.2, 69], ["d5b33cb1-fdbd-445b-95b3-efd3c2576f30", 63.2, 79], ["23c590d2-d7bf-4995-8f8c-3659f48cf1be", 55.2, 69], ["aa933368-18ab-4705-b49d-70514c48f9e5", 63.2, 79], ["r_l2rfcbh", 71.2, 89], ["r_ryye6rl", 79.2, 99]],
  114: [["dc282a65-87e8-43a6-b8d0-cb9af8062e68", 55.2, 69], ["ee7bcf94-702b-433b-b6a0-a28568c6c155", 87.2, 109], ["8a06d16f-67b5-45f0-acd3-f78c2fd8534d", 55.2, 69], ["94a06f6c-2bf8-4142-81d7-35b07b63586d", 79.2, 99], ["19332426-dfba-489f-8c2b-62be82b82d82", 79.2, 99], ["82ac3238-7ac7-46bf-b699-086d599fca00", 79.2, 99], ["r_54kk682", 79.2, 99]],
  76: [["r_atp9q0a", 63.2, 79]],
  93: [["r_hzva5xh", 47.2, 59], ["r_l50b7u1", 47.2, 59], ["r_cywiaf3", 47.2, 59], ["r_4a4ehg7", 47.2, 59], ["r_zjj5i2p", 47.2, 59]],
  99: [["r_yng8smu", 47.2, 59], ["r_fenbdym", 47.2, 59], ["r_pu237b0", 47.2, 59]],
  81: [["r_gx4vm3s", 63.2, 79]]
};

const prisma = new PrismaClient();
let fixed = 0, skipped = 0;
try {
  for (const [collectionId, list] of Object.entries(FIXES)) {
    await prisma.$transaction(async (tx) => {
      const id = Number(collectionId);
      const [sheet] = await tx.$queryRaw`SELECT "rows", "updatedAt" FROM "Collection" WHERE "id" = ${id} FOR UPDATE`;
      if (!sheet || !Array.isArray(sheet.rows)) { skipped += list.length; return; }
      const byKey = new Map(list.map(([key, wrong, right]) => [key, { wrong, right }]));
      let n = 0;
      const rows = sheet.rows.map((row) => {
        const fix = byKey.get(row?.__rowKey);
        if (!fix || Number(row.price) !== fix.wrong) return row;
        n += 1;
        return { ...row, price: String(fix.right) };
      });
      if (n) {
        await tx.$executeRaw`INSERT INTO "CollectionRowsBackup" ("collectionId", "version", "rows", "rowCount", "savedBy", "reason")
          VALUES (${id}, ${sheet.updatedAt}, ${JSON.stringify(sheet.rows)}::jsonb, ${sheet.rows.length}, 'Claude', 'before-rrp-correction')`;
        await tx.collection.update({ where: { id }, data: { rows, updatedAt: new Date() } });
      }
      fixed += n; skipped += list.length - n;
      console.log(`[rrp correction] sheet ${id}: ${n} of ${list.length} fixed`);
    }, { timeout: 30000 });
  }
} finally {
  console.log(`[rrp correction] done: ${fixed} fixed, ${skipped} skipped`);
  await prisma.$disconnect();
}
