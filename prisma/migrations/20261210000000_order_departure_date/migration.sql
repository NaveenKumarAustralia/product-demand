-- AlterTable: date the order should leave the factory (Est. Departure). Null when not set.
ALTER TABLE "SupplierOrder" ADD COLUMN "departureDate" TIMESTAMP(3);
