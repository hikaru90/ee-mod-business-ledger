-- The business ledger's tables: invoices sent and received. A draft may change or be discarded; once
-- final its content never changes again (§ 146 (4) AO): a mistake is a cancellation plus a new
-- invoice. Payments are entries of their own, taken back by a reversing entry, never edited. Actors
-- are jsonb snapshots. The sealed archive and the tamper-proof ledger are the core's: every write adds
-- its entry (ledger_entries) and its archive work (archive_tasks) in the same transaction, handed to
-- the core right after (server/outbox.ts).
-- Links within a table (cancels, cancelled by, reverses) carry no foreign key: a company import sets
-- such keys with an UPDATE after the rows, which these tables refuse. The service writes both sides.
CREATE TABLE "invoice_settings" (
	"id" integer PRIMARY KEY DEFAULT 1 NOT NULL,
	"seller" jsonb,
	"small_business" boolean DEFAULT false NOT NULL,
	"number_prefix" text DEFAULT 'RE-' NOT NULL,
	"payment_days" integer DEFAULT 14 NOT NULL,
	"updated_at" timestamptz DEFAULT now() NOT NULL,
	CONSTRAINT "invoice_settings_singleton" CHECK ("id" = 1)
);
--> statement-breakpoint
CREATE TABLE "invoice_counters" (
	"year" integer PRIMARY KEY NOT NULL,
	"last" integer NOT NULL
);
--> statement-breakpoint
CREATE TABLE "invoices" (
	"id" uuid PRIMARY KEY DEFAULT gen_random_uuid() NOT NULL,
	"direction" text NOT NULL,
	"kind" text DEFAULT 'invoice' NOT NULL,
	"status" text DEFAULT 'draft' NOT NULL,
	"number" text,
	"counterparty" text,
	"issue_date" date,
	"due_date" date,
	"currency" text DEFAULT 'EUR' NOT NULL,
	"net_cents" bigint DEFAULT 0 NOT NULL,
	"tax_cents" bigint DEFAULT 0 NOT NULL,
	"gross_cents" bigint DEFAULT 0 NOT NULL,
	"content" jsonb NOT NULL,
	"seller" jsonb,
	"suggestions" jsonb DEFAULT '{}'::jsonb NOT NULL,
	"suggestions_failed" boolean DEFAULT false NOT NULL,
	"read_from" text,
	"read_problems" jsonb DEFAULT '[]'::jsonb NOT NULL,
	"filename" text,
	"archive_document_id" uuid,
	"cancels_id" uuid,
	"cancelled_by_id" uuid,
	"cancel_reason" text,
	"finalized_at" timestamptz,
	"finalized_by" jsonb,
	"filed_at" timestamptz,
	"filed_by" jsonb,
	"created_at" timestamptz DEFAULT now() NOT NULL,
	"created_by" jsonb NOT NULL,
	"updated_at" timestamptz DEFAULT now() NOT NULL,
	CONSTRAINT "invoices_direction_check" CHECK ("direction" IN ('out', 'in')),
	CONSTRAINT "invoices_kind_check" CHECK ("kind" IN ('invoice', 'cancellation')),
	CONSTRAINT "invoices_status_check" CHECK ("status" IN ('draft', 'final', 'cancelled')),
	CONSTRAINT "invoices_final_check" CHECK ("status" = 'draft' OR ("finalized_at" IS NOT NULL AND "finalized_by" IS NOT NULL AND "issue_date" IS NOT NULL AND (("direction" = 'in' AND "archive_document_id" IS NOT NULL) OR ("direction" = 'out' AND "number" IS NOT NULL AND "seller" IS NOT NULL)))),
	CONSTRAINT "invoices_net_tax_check" CHECK ("net_cents" + "tax_cents" = "gross_cents" OR "status" = 'draft')
);
--> statement-breakpoint
CREATE UNIQUE INDEX "invoices_out_number_unique" ON "invoices" ("number") WHERE "direction" = 'out';
--> statement-breakpoint
CREATE UNIQUE INDEX "invoices_in_document_unique" ON "invoices" ("archive_document_id") WHERE "direction" = 'in' AND "status" <> 'cancelled';
--> statement-breakpoint
CREATE UNIQUE INDEX "invoices_cancels_unique" ON "invoices" ("cancels_id") WHERE "cancels_id" IS NOT NULL;
--> statement-breakpoint
CREATE INDEX "invoices_direction_date_idx" ON "invoices" ("direction", "issue_date");
--> statement-breakpoint
CREATE TABLE "invoice_payments" (
	"id" uuid PRIMARY KEY DEFAULT gen_random_uuid() NOT NULL,
	"invoice_id" uuid NOT NULL REFERENCES "invoices"("id"),
	"paid_on" date NOT NULL,
	"amount_cents" bigint NOT NULL,
	"account" text NOT NULL,
	"note" text,
	"reverses_id" uuid,
	"created_at" timestamptz DEFAULT now() NOT NULL,
	"created_by" jsonb NOT NULL,
	CONSTRAINT "invoice_payments_reverses_unique" UNIQUE ("reverses_id"),
	CONSTRAINT "invoice_payments_amount_check" CHECK ("amount_cents" <> 0)
);
--> statement-breakpoint
CREATE INDEX "invoice_payments_invoice_idx" ON "invoice_payments" ("invoice_id");
--> statement-breakpoint
CREATE FUNCTION invoices_guard() RETURNS trigger
LANGUAGE plpgsql AS $$
DECLARE
	may_change text[] := ARRAY['status', 'cancelled_by_id', 'cancel_reason', 'filed_at', 'filed_by', 'updated_at'];
BEGIN
	IF TG_OP = 'TRUNCATE' THEN
		RAISE EXCEPTION 'invoices cannot be deleted (GoBD, § 146 (4) AO)';
	END IF;
	IF TG_OP = 'DELETE' THEN
		IF OLD.status <> 'draft' THEN
			RAISE EXCEPTION 'invoice % is final and cannot be deleted (GoBD, § 146 (4) AO)', OLD.id;
		END IF;
		RETURN OLD;
	END IF;
	IF NEW.id <> OLD.id OR NEW.direction <> OLD.direction OR NEW.created_at <> OLD.created_at OR NEW.created_by <> OLD.created_by THEN
		RAISE EXCEPTION 'what an invoice is and who created it never changes';
	END IF;
	IF OLD.status = 'draft' THEN
		IF NEW.status = 'cancelled' THEN
			RAISE EXCEPTION 'a draft is discarded, not cancelled';
		END IF;
		RETURN NEW;
	END IF;
	-- The archive takes the file right after the invoice became final: its document is set once.
	IF OLD.archive_document_id IS NULL THEN
		may_change := may_change || 'archive_document_id'::text;
	END IF;
	IF (to_jsonb(NEW) - may_change) IS DISTINCT FROM (to_jsonb(OLD) - may_change) THEN
		RAISE EXCEPTION 'invoice % is final: its content never changes again (GoBD, § 146 (4) AO)', OLD.id;
	END IF;
	IF NEW.status <> OLD.status AND NOT (OLD.status = 'final' AND NEW.status = 'cancelled') THEN
		RAISE EXCEPTION 'invoice %: % cannot become %', OLD.id, OLD.status, NEW.status;
	END IF;
	IF OLD.status = 'cancelled' AND (NEW.cancelled_by_id IS DISTINCT FROM OLD.cancelled_by_id OR NEW.cancel_reason IS DISTINCT FROM OLD.cancel_reason) THEN
		RAISE EXCEPTION 'the cancellation of invoice % never changes again', OLD.id;
	END IF;
	RETURN NEW;
END;
$$;
--> statement-breakpoint
CREATE FUNCTION invoice_payments_append_only() RETURNS trigger
LANGUAGE plpgsql AS $$
BEGIN
	RAISE EXCEPTION 'invoice_payments is append-only: take a payment back with a reversing entry (GoBD, § 146 (4) AO)';
END;
$$;
--> statement-breakpoint
CREATE FUNCTION invoice_counters_guard() RETURNS trigger
LANGUAGE plpgsql AS $$
BEGIN
	IF TG_OP = 'UPDATE' AND NEW.year = OLD.year AND NEW.last = OLD.last + 1 THEN
		RETURN NEW;
	END IF;
	RAISE EXCEPTION 'invoice numbers only count up by one';
END;
$$;
--> statement-breakpoint
CREATE TABLE "ledger_entries" (
	"id" uuid PRIMARY KEY NOT NULL,
	"n" bigserial NOT NULL,
	"at" timestamptz DEFAULT now() NOT NULL,
	"actor" jsonb NOT NULL,
	"kind" text NOT NULL,
	"subject_id" text,
	"payload" jsonb NOT NULL,
	"ledger_seq" bigint
);
--> statement-breakpoint
CREATE UNIQUE INDEX "ledger_entries_n_unique" ON "ledger_entries" ("n");
--> statement-breakpoint
CREATE INDEX "ledger_entries_subject_idx" ON "ledger_entries" ("subject_id", "n");
--> statement-breakpoint
CREATE INDEX "ledger_entries_waiting_idx" ON "ledger_entries" ("n") WHERE "ledger_seq" IS NULL;
--> statement-breakpoint
CREATE TABLE "archive_tasks" (
	"n" bigserial PRIMARY KEY NOT NULL,
	"kind" text NOT NULL,
	"invoice_id" uuid,
	"document_id" uuid,
	"actor" jsonb NOT NULL,
	"payload" jsonb NOT NULL,
	"file" text,
	"created_at" timestamptz DEFAULT now() NOT NULL,
	CONSTRAINT "archive_tasks_kind_check" CHECK (("kind" = 'put' AND "invoice_id" IS NOT NULL AND "file" IS NOT NULL) OR ("kind" IN ('amend', 'void') AND "document_id" IS NOT NULL))
);
--> statement-breakpoint
CREATE UNIQUE INDEX "archive_tasks_put_unique" ON "archive_tasks" ("invoice_id") WHERE "kind" = 'put';
--> statement-breakpoint
CREATE FUNCTION ledger_entries_guard() RETURNS trigger
LANGUAGE plpgsql AS $$
BEGIN
	IF TG_OP = 'UPDATE' AND OLD.ledger_seq IS NULL AND (to_jsonb(NEW) - 'ledger_seq') = (to_jsonb(OLD) - 'ledger_seq') THEN
		RETURN NEW;
	END IF;
	RAISE EXCEPTION 'ledger_entries is append-only (GoBD, § 146 (4) AO)';
END;
$$;
--> statement-breakpoint
CREATE FUNCTION archive_tasks_guard() RETURNS trigger
LANGUAGE plpgsql AS $$
BEGIN
	IF OLD.kind = 'put' AND NOT EXISTS (SELECT 1 FROM invoices WHERE id = OLD.invoice_id AND archive_document_id IS NOT NULL) THEN
		RAISE EXCEPTION 'the file of invoice % is not in the archive yet: it cannot be dropped', OLD.invoice_id;
	END IF;
	RETURN OLD;
END;
$$;
--> statement-breakpoint
CREATE TRIGGER "invoices_guard" BEFORE UPDATE OR DELETE ON "invoices" FOR EACH ROW EXECUTE FUNCTION invoices_guard();
--> statement-breakpoint
CREATE TRIGGER "invoices_no_truncate" BEFORE TRUNCATE ON "invoices" FOR EACH STATEMENT EXECUTE FUNCTION invoices_guard();
--> statement-breakpoint
CREATE TRIGGER "invoice_payments_no_update_delete" BEFORE UPDATE OR DELETE ON "invoice_payments" FOR EACH ROW EXECUTE FUNCTION invoice_payments_append_only();
--> statement-breakpoint
CREATE TRIGGER "invoice_payments_no_truncate" BEFORE TRUNCATE ON "invoice_payments" FOR EACH STATEMENT EXECUTE FUNCTION invoice_payments_append_only();
--> statement-breakpoint
CREATE TRIGGER "invoice_counters_guard" BEFORE UPDATE OR DELETE ON "invoice_counters" FOR EACH ROW EXECUTE FUNCTION invoice_counters_guard();
--> statement-breakpoint
CREATE TRIGGER "invoice_counters_no_truncate" BEFORE TRUNCATE ON "invoice_counters" FOR EACH STATEMENT EXECUTE FUNCTION invoice_counters_guard();
--> statement-breakpoint
CREATE TRIGGER "ledger_entries_guard" BEFORE UPDATE OR DELETE ON "ledger_entries" FOR EACH ROW EXECUTE FUNCTION ledger_entries_guard();
--> statement-breakpoint
CREATE TRIGGER "ledger_entries_no_truncate" BEFORE TRUNCATE ON "ledger_entries" FOR EACH STATEMENT EXECUTE FUNCTION ledger_entries_guard();
--> statement-breakpoint
CREATE TRIGGER "archive_tasks_guard" BEFORE DELETE ON "archive_tasks" FOR EACH ROW EXECUTE FUNCTION archive_tasks_guard();
