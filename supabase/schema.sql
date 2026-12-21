-- ==========================================================
-- Mazibuko Civil Works (MCW) - Supabase Quotes Schema
-- Auto-generates sequential Quote Reference Numbers (MCW-2026-001)
-- ==========================================================

-- 1. Sequence for clean sequential quote numbers
create sequence if not exists public.mcw_quote_seq start 1;

-- 2. Function to format reference_number as MCW-YYYY-NNN
create or replace function public.generate_quote_ref()
returns trigger
language plpgsql
as $$
begin
  if new.reference_number is null or new.reference_number = '' then
    new.reference_number :=
      'MCW-' || to_char(now(), 'YYYY') || '-' ||
      lpad(nextval('public.mcw_quote_seq')::text, 3, '0');
  end if;
  return new;
end;
$$;

-- 3. Quotes table
create table if not exists public.quotes (
  id uuid primary key default gen_random_uuid(),
  reference_number text unique not null,
  customer_name text not null,
  phone text not null,
  email text,
  service text not null,
  load_or_size text,
  distance_band text,
  estimated_total numeric(10, 2),
  notes text,
  status text not null default 'New',
  created_at timestamptz not null default now()
);

-- 4. Trigger to assign MCW-YYYY-NNN automatically before insert
drop trigger if exists trg_set_quote_ref on public.quotes;
create trigger trg_set_quote_ref
before insert on public.quotes
for each row
execute function public.generate_quote_ref();

-- 5. Row Level Security (RLS)
alter table public.quotes enable row level security;

-- Public visitors can submit new quote requests
drop policy if exists "Allow public quote inserts" on public.quotes;
create policy "Allow public quote inserts"
on public.quotes for insert
to anon
with check (true);

-- Allow returning the newly generated reference_number on insert (optional via anon select on own row or authenticated only)
drop policy if exists "Allow authenticated read" on public.quotes;
create policy "Allow authenticated read"
on public.quotes for select
to authenticated
using (true);
