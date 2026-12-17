// Shared by the partner page (browser) and partner.server.ts.
export const PARTNER_STAGES = ["waiting", "cutting", "stitching", "finishing", "checking", "ironing", "labelling", "packing", "ready"] as const;
export type PartnerStage = typeof PARTNER_STAGES[number];
