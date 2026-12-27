-- =====================================================================
-- ZeraSalon SaaS — Mã SQL khởi tạo Cơ sở dữ liệu trên Supabase
-- Hướng dẫn: Vào Supabase Dashboard -> SQL Editor -> New Query -> Dán & Run
-- =====================================================================

-- 1. Bảng quản lý toàn bộ Chủ Salon (Multi-Tenant)
create table if not exists public.zera_tenants (
  id text primary key,
  salon_code text unique not null,
  salon_name text not null,
  owner_name text not null,
  phone text default '',
  plan text default 'Dùng thử 14 ngày',
  status text default 'active', -- 'active' | 'locked'
  expires_at date,
  auto_lock_minutes integer default 15,
  users jsonb not null default '[]'::jsonb,
  audit_logs jsonb not null default '[]'::jsonb,
  created_at timestamptz default now(),
  updated_at timestamptz default now()
);

create index if not exists idx_zera_tenants_code on public.zera_tenants (lower(salon_code));

-- 2. Bảng lưu dữ liệu nghiệp vụ tách biệt của từng Salon
create table if not exists public.zera_salon_states (
  tenant_id text primary key references public.zera_tenants(id) on delete cascade,
  data jsonb not null default '{}'::jsonb,
  updated_at timestamptz default now()
);

-- 3. Bật Row Level Security (RLS)
alter table public.zera_tenants enable row level security;
alter table public.zera_salon_states enable row level security;

-- Chính sách truy cập cho bản Web Client (Anon Key)
-- Lưu ý: Khi mở rộng quy mô lớn, khuyến nghị nâng cấp dùng Supabase Auth JWT + Edge Functions
drop policy if exists "zera_tenants_all" on public.zera_tenants;
create policy "zera_tenants_all" on public.zera_tenants
  for all using (true) with check (true);

drop policy if exists "zera_salon_states_all" on public.zera_salon_states;
create policy "zera_salon_states_all" on public.zera_salon_states
  for all using (true) with check (true);

grant usage on schema public to anon, authenticated;
grant all on table public.zera_tenants to anon, authenticated;
grant all on table public.zera_salon_states to anon, authenticated;

-- 4. Bảng đơn thanh toán gia hạn gói (đồng bộ tự động với SePay)
create table if not exists public.zera_payment_orders (
  id text primary key,
  order_code text unique not null,
  tenant_id text not null references public.zera_tenants(id) on delete cascade,
  salon_code text not null,
  salon_name text not null,
  plan_key text not null,
  plan_name text not null,
  days integer not null default 30,
  amount integer not null,
  status text not null default 'pending', -- 'pending' | 'paid' | 'cancelled'
  sepay_tx_id text default '',
  paid_at timestamptz,
  created_at timestamptz default now()
);

create index if not exists idx_zera_orders_code on public.zera_payment_orders (order_code);
create index if not exists idx_zera_orders_tenant on public.zera_payment_orders (tenant_id);

alter table public.zera_payment_orders enable row level security;
drop policy if exists "zera_orders_all" on public.zera_payment_orders;
create policy "zera_orders_all" on public.zera_payment_orders
  for all using (true) with check (true);

grant all on table public.zera_payment_orders to anon, authenticated;
