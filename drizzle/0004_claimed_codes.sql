ALTER TABLE "orders" ADD COLUMN "claimed_codes" text[] DEFAULT '{}' NOT NULL;--> statement-breakpoint
UPDATE "orders" SET "claimed_codes" = ARRAY["claimed_code"] WHERE "claimed_code" IS NOT NULL;