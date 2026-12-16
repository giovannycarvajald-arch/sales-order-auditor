-- Sales Order Auditor shared audit history
-- Run this script in Supabase SQL Editor for the dedicated project.
create extension if not exists pgcrypto;

create table if not exists public.audit_records (
  id uuid primary key default gen_random_uuid(),
  document_type text not null default 'so' check (document_type in ('so','quote')),
  document_number text not null,
  customer text,
  salesperson text,
  sold_to text,
  ship_to text,
  sold_to_well text,
  ship_to_well text,
  pad_key text,
  delivery_date date,
  delivery_time time,
  has_delivery_charge boolean not null default false,
  delivery_charge_items jsonb not null default '[]'::jsonb,
  line_items jsonb not null default '[]'::jsonb,
  subtotal numeric(14,2),
  tax numeric(14,2),
  total numeric(14,2),
  audit_status text not null default 'REVIEW' check (audit_status in ('APPROVED','NOT APPROVED','REVIEW')),
  error_count integer not null default 0,
  audited_by uuid not null references auth.users(id) on delete restrict,
  created_at timestamptz not null default now(),
  constraint audit_records_document_unique unique (document_type, document_number)
);

create index if not exists audit_records_customer_idx on public.audit_records (lower(customer));
create index if not exists audit_records_pad_delivery_idx on public.audit_records (lower(pad_key), delivery_date, delivery_time);
create index if not exists audit_records_well_idx on public.audit_records (lower(ship_to_well));

alter table public.audit_records enable row level security;

drop policy if exists "Authenticated users can read audit history" on public.audit_records;
create policy "Authenticated users can read audit history"
  on public.audit_records for select to authenticated
  using (true);

drop policy if exists "Authenticated users can add audit records" on public.audit_records;
create policy "Authenticated users can add audit records"
  on public.audit_records for insert to authenticated
  with check (auth.uid() = audited_by);

drop policy if exists "Authenticated users can update audit records" on public.audit_records;
create policy "Authenticated users can update audit records"
  on public.audit_records for update to authenticated
  using (true)
  with check (true);

grant select, insert, update on public.audit_records to authenticated;


-- Shared configuration documents: any authenticated user may read or replace them.
insert into storage.buckets (id, name, public, file_size_limit, allowed_mime_types)
values (
  'shared-config',
  'shared-config',
  false,
  52428800,
  array[
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    'application/vnd.ms-excel',
    'text/csv',
    'application/pdf',
    'application/octet-stream'
  ]
)
on conflict (id) do update set
  public = false,
  file_size_limit = excluded.file_size_limit,
  allowed_mime_types = excluded.allowed_mime_types;

drop policy if exists "Authenticated users can read shared config files" on storage.objects;
create policy "Authenticated users can read shared config files"
  on storage.objects for select to authenticated
  using (bucket_id = 'shared-config');

drop policy if exists "Authenticated users can upload shared config files" on storage.objects;
create policy "Authenticated users can upload shared config files"
  on storage.objects for insert to authenticated
  with check (bucket_id = 'shared-config');

drop policy if exists "Authenticated users can replace shared config files" on storage.objects;
create policy "Authenticated users can replace shared config files"
  on storage.objects for update to authenticated
  using (bucket_id = 'shared-config')
  with check (bucket_id = 'shared-config');

drop policy if exists "Authenticated users can delete shared config files" on storage.objects;
create policy "Authenticated users can delete shared config files"
  on storage.objects for delete to authenticated
  using (bucket_id = 'shared-config');
