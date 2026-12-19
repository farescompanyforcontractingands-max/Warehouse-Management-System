-- Benban WMS - Phase 1 database foundation for Supabase PostgreSQL
-- Status: schema foundation only. Review and test in a disposable project before production use.

begin;

create extension if not exists pgcrypto;

-- 1) Enumerations
create type public.app_role as enum ('admin','supervisor','storekeeper','viewer');
create type public.document_type as enum (
  'opening_balance','receipt','issue','return','transfer_out','transfer_in',
  'inspection','repair','disposal','stock_adjustment'
);
create type public.document_status as enum ('draft','posted','cancelled');
create type public.item_condition as enum (
  'new_unused','used_working','under_inspection','under_repair','damaged','missing'
);
create type public.stock_bucket as enum ('usable','custody','inspection','repair','damaged','missing','disposed');

-- 2) User profiles and access roles. User rows are created from Supabase Auth users.
create table public.profiles (
  user_id uuid primary key references auth.users(id) on delete cascade,
  display_name text not null,
  role public.app_role not null default 'viewer',
  is_active boolean not null default true,
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);

create table public.warehouses (
  warehouse_id uuid primary key default gen_random_uuid(),
  warehouse_code text not null unique,
  warehouse_name text not null,
  is_active boolean not null default true,
  created_at timestamptz not null default now(),
  constraint warehouses_code_allowed check (warehouse_code in ('AESO','ABESO'))
);

create table public.employees (
  employee_id uuid primary key default gen_random_uuid(),
  employee_code text unique,
  employee_name text not null,
  department text,
  employee_type text not null default 'electrical',
  is_active boolean not null default true,
  created_at timestamptz not null default now()
);

-- Item ID is the immutable system key. Item Code is searchable but deliberately NOT unique
-- because the legacy workbook contains repeated codes that must be reviewed, not auto-merged.
create table public.items (
  item_id uuid primary key default gen_random_uuid(),
  legacy_item_id text unique,
  item_code text,
  item_name text not null,
  description text,
  unit text,
  category text,
  manufacturer text,
  model text,
  serial_tracking boolean not null default false,
  qr_token uuid not null default gen_random_uuid() unique,
  is_active boolean not null default true,
  source_file text,
  source_sheet text,
  source_row integer,
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);
create index items_code_idx on public.items (item_code);
create index items_name_idx on public.items using gin (to_tsvector('simple', coalesce(item_name,'')));

-- 3) Header-level movement documents. One Ref No. can contain multiple item lines.
create table public.movement_documents (
  document_id uuid primary key default gen_random_uuid(),
  ref_no text,
  document_type public.document_type not null,
  document_status public.document_status not null default 'draft',
  movement_date timestamptz not null default now(),
  warehouse_id uuid not null references public.warehouses(warehouse_id),
  destination_warehouse_id uuid references public.warehouses(warehouse_id),
  recipient_employee_id uuid references public.employees(employee_id),
  delivered_by_user_id uuid references public.profiles(user_id),
  received_by_name text,
  delivered_by_name text,
  site_location text,
  purpose text,
  remarks text,
  transfer_ref text,
  source_document_id uuid references public.movement_documents(document_id),
  created_by uuid references public.profiles(user_id),
  posted_by uuid references public.profiles(user_id),
  posted_at timestamptz,
  cancelled_by uuid references public.profiles(user_id),
  cancelled_at timestamptz,
  cancellation_reason text,
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now(),
  constraint ref_required_when_posted check (document_status <> 'posted' or nullif(btrim(ref_no),'') is not null),
  constraint transfer_destination_required check (
    document_type not in ('transfer_out','transfer_in') or destination_warehouse_id is not null
  ),
  constraint transfer_not_same_warehouse check (
    destination_warehouse_id is null or destination_warehouse_id <> warehouse_id
  ),
  constraint cancellation_reason_required check (
    document_status <> 'cancelled' or nullif(btrim(cancellation_reason),'') is not null
  )
);
create unique index movement_documents_ref_unique
  on public.movement_documents (upper(btrim(ref_no)))
  where ref_no is not null and btrim(ref_no) <> '';
create index movement_documents_date_idx on public.movement_documents (movement_date desc);
create index movement_documents_warehouse_idx on public.movement_documents (warehouse_id, movement_date desc);
create index movement_documents_transfer_idx on public.movement_documents (transfer_ref) where transfer_ref is not null;

-- 4) Detail lines: multiple items per document; all quantities positive.
create table public.movement_lines (
  line_id uuid primary key default gen_random_uuid(),
  document_id uuid not null references public.movement_documents(document_id) on delete restrict,
  line_no integer not null,
  item_id uuid not null references public.items(item_id),
  quantity numeric(14,3) not null,
  condition public.item_condition not null default 'new_unused',
  serial_no text,
  line_remarks text,
  created_at timestamptz not null default now(),
  constraint movement_lines_quantity_positive check (quantity > 0),
  constraint movement_lines_line_no_positive check (line_no > 0),
  unique (document_id, line_no)
);
create index movement_lines_item_idx on public.movement_lines (item_id);

-- 5) Append-only stock ledger. Each posted line should create one or more bucket deltas.
-- Positive delta adds to a bucket; negative delta removes from it.
create table public.stock_ledger (
  ledger_id bigint generated always as identity primary key,
  document_id uuid not null references public.movement_documents(document_id) on delete restrict,
  line_id uuid not null references public.movement_lines(line_id) on delete restrict,
  item_id uuid not null references public.items(item_id),
  warehouse_id uuid not null references public.warehouses(warehouse_id),
  bucket public.stock_bucket not null,
  quantity_delta numeric(14,3) not null,
  movement_date timestamptz not null,
  posted_by uuid references public.profiles(user_id),
  created_at timestamptz not null default now(),
  constraint ledger_nonzero_delta check (quantity_delta <> 0),
  unique (line_id, warehouse_id, bucket)
);
create index stock_ledger_item_warehouse_idx on public.stock_ledger (item_id, warehouse_id, bucket);
create index stock_ledger_date_idx on public.stock_ledger (movement_date desc);

-- 6) Import staging preserves every source row, including incomplete/duplicate records.
create table public.import_staging (
  staging_id bigint generated always as identity primary key,
  import_batch_id uuid not null default gen_random_uuid(),
  source_file text not null,
  source_sheet text not null,
  source_row integer not null,
  raw_record jsonb not null,
  proposed_item_id uuid references public.items(item_id),
  validation_status text not null default 'pending',
  validation_notes text,
  imported_at timestamptz,
  created_at timestamptz not null default now(),
  unique (import_batch_id, source_sheet, source_row)
);
create index import_staging_batch_idx on public.import_staging (import_batch_id, validation_status);

-- 7) Audit trail for important business records.
create table public.audit_log (
  audit_id bigint generated always as identity primary key,
  table_name text not null,
  record_pk text not null,
  action text not null,
  old_data jsonb,
  new_data jsonb,
  changed_by uuid references public.profiles(user_id),
  changed_at timestamptz not null default now()
);

-- 8) Stock summary view. Usable, custody, inspection, repair and damaged remain separate.
create view public.v_stock_balances as
select
  l.item_id,
  i.item_code,
  i.item_name,
  l.warehouse_id,
  w.warehouse_code,
  w.warehouse_name,
  coalesce(sum(l.quantity_delta) filter (where l.bucket = 'usable'),0) as usable_qty,
  coalesce(sum(l.quantity_delta) filter (where l.bucket = 'custody'),0) as custody_qty,
  coalesce(sum(l.quantity_delta) filter (where l.bucket = 'inspection'),0) as inspection_qty,
  coalesce(sum(l.quantity_delta) filter (where l.bucket = 'repair'),0) as repair_qty,
  coalesce(sum(l.quantity_delta) filter (where l.bucket = 'damaged'),0) as damaged_qty,
  coalesce(sum(l.quantity_delta) filter (where l.bucket = 'missing'),0) as missing_qty,
  coalesce(sum(l.quantity_delta) filter (where l.bucket = 'disposed'),0) as disposed_qty
from public.stock_ledger l
join public.items i on i.item_id = l.item_id
join public.warehouses w on w.warehouse_id = l.warehouse_id
group by l.item_id, i.item_code, i.item_name, l.warehouse_id, w.warehouse_code, w.warehouse_name;

-- 9) Seed the two fixed warehouses. Safe to run more than once.
insert into public.warehouses (warehouse_code, warehouse_name)
values ('AESO','AESO Warehouse'), ('ABESO','ABESO Warehouse')
on conflict (warehouse_code) do update set warehouse_name = excluded.warehouse_name;

-- 10) Row Level Security is enabled, but policies are intentionally NOT opened broadly.
-- Access policies and secure posting RPC must be added and tested before connecting the live UI.
alter table public.profiles enable row level security;
alter table public.warehouses enable row level security;
alter table public.employees enable row level security;
alter table public.items enable row level security;
alter table public.movement_documents enable row level security;
alter table public.movement_lines enable row level security;
alter table public.stock_ledger enable row level security;
alter table public.import_staging enable row level security;
alter table public.audit_log enable row level security;

commit;

-- IMPORTANT NEXT IMPLEMENTATION TASKS:
-- A) Add audited role-aware RLS policies for admin/supervisor/storekeeper/viewer.
-- B) Add a SECURITY DEFINER posting function that validates stock availability and atomically
--    writes the correct ledger deltas for every document_type and item_condition.
-- C) Enforce issue/return/transfer rules, paired transfer refs, and prevent edits/deletes to posted docs.
-- D) Test all movement scenarios and import reconciliation in a disposable Supabase project.
