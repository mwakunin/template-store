ALTER TABLE "payments" ADD COLUMN "opened_order" boolean DEFAULT false NOT NULL;--> statement-breakpoint
-- Only the payment that opened an order was settled before the order became paid.
UPDATE "payments" p SET "opened_order" = true FROM "orders" o WHERE o."id" = p."order_id" AND p."status" = 'paid' AND p."settled_at" <= o."paid_at";