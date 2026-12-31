ALTER TABLE "orders" ADD COLUMN "claimed_codes" text[] DEFAULT '{}' NOT NULL;--> statement-breakpoint
-- Only the last code was kept. The ones before it still count towards the limit.
UPDATE "orders" SET "claimed_codes" = array_fill('EARLIER'::text, ARRAY[greatest("claims" - 1, 0)]) || "claimed_code" WHERE "claimed_code" IS NOT NULL;