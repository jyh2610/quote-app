-- Run this once in the Supabase SQL Editor (Project -> SQL Editor -> New query)
-- to create the table the quote app saves/loads quotes from.

create table if not exists public.quotes (
  id uuid primary key default gen_random_uuid(),
  name text not null,
  header jsonb not null,
  groups jsonb not null,
  freight text not null default '1000',
  margin_rate text not null default '15',
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);

-- Gated by login (Supabase Auth), not per-user ownership: any signed-in
-- account can read/write/delete any row, so the whole team shares one quote
-- list. Accounts are created directly in the dashboard (Authentication ->
-- Users -> Add user) — there's no sign-up form in the app.
alter table public.quotes enable row level security;

drop policy if exists "public can read quotes" on public.quotes;
drop policy if exists "public can insert quotes" on public.quotes;
drop policy if exists "public can update quotes" on public.quotes;
drop policy if exists "public can delete quotes" on public.quotes;

drop policy if exists "authenticated can read quotes" on public.quotes;
create policy "authenticated can read quotes" on public.quotes
  for select using (auth.uid() is not null);

drop policy if exists "authenticated can insert quotes" on public.quotes;
create policy "authenticated can insert quotes" on public.quotes
  for insert with check (auth.uid() is not null);

drop policy if exists "authenticated can update quotes" on public.quotes;
create policy "authenticated can update quotes" on public.quotes
  for update using (auth.uid() is not null);

drop policy if exists "authenticated can delete quotes" on public.quotes;
create policy "authenticated can delete quotes" on public.quotes
  for delete using (auth.uid() is not null);

-- Keep updated_at current on every edit.
create or replace function public.set_updated_at()
returns trigger as $$
begin
  new.updated_at = now();
  return new;
end;
$$ language plpgsql;

drop trigger if exists quotes_set_updated_at on public.quotes;
create trigger quotes_set_updated_at
  before update on public.quotes
  for each row execute function public.set_updated_at();

-- Email address book, used by the "관리" (admin) page. Same shared-team
-- access model as quotes: any signed-in account can read/write/delete any
-- row.
create table if not exists public.contacts (
  id uuid primary key default gen_random_uuid(),
  label text not null default '',
  email text not null,
  created_at timestamptz not null default now()
);

alter table public.contacts enable row level security;

drop policy if exists "authenticated can read contacts" on public.contacts;
create policy "authenticated can read contacts" on public.contacts
  for select using (auth.uid() is not null);

drop policy if exists "authenticated can insert contacts" on public.contacts;
create policy "authenticated can insert contacts" on public.contacts
  for insert with check (auth.uid() is not null);

drop policy if exists "authenticated can delete contacts" on public.contacts;
create policy "authenticated can delete contacts" on public.contacts
  for delete using (auth.uid() is not null);

-- ===== 삭제된 견적서 보관 (archive_deleted_quotes.sql 과 동일) =====
-- 삭제한 견적서를 지우지 않고 보관하는 휴지통 테이블 + 트리거.
-- Supabase SQL Editor에서 한 번 실행하세요. (여러 번 실행해도 안전합니다)

create table if not exists public.deleted_quotes (
  archive_id uuid primary key default gen_random_uuid(),
  id uuid not null,                 -- 원래 quotes.id
  name text not null,
  header jsonb not null,
  groups jsonb not null,
  freight text,
  margin_rate text,
  created_at timestamptz,
  updated_at timestamptz,
  deleted_at timestamptz not null default now(),
  deleted_by uuid default auth.uid(),
  deleted_by_email text,
  restored_at timestamptz
);

create index if not exists deleted_quotes_deleted_at_idx
  on public.deleted_quotes (deleted_at desc);

-- quotes 행이 삭제되기 직전에 내용을 그대로 복사해 둔다.
-- security definer: 앱 계정에는 insert 권한을 따로 주지 않고 트리거만 기록한다.
create or replace function public.archive_deleted_quote()
returns trigger
language plpgsql
security definer
set search_path = public
as $$
begin
  insert into public.deleted_quotes
    (id, name, header, groups, freight, margin_rate, created_at, updated_at, deleted_by_email)
  values
    (old.id, old.name, old.header, old.groups, old.freight, old.margin_rate,
     old.created_at, old.updated_at, auth.jwt() ->> 'email');
  return old;
end;
$$;

revoke execute on function public.archive_deleted_quote() from public, anon, authenticated;

drop trigger if exists quotes_archive_on_delete on public.quotes;
create trigger quotes_archive_on_delete
  before delete on public.quotes
  for each row execute function public.archive_deleted_quote();

-- 로그인한 계정은 보관함을 조회하고 "복구됨" 표시만 갱신할 수 있다.
-- insert/delete 정책이 없으므로 앱에서 보관 기록을 만들거나 영구 삭제할 수 없다.
alter table public.deleted_quotes enable row level security;

drop policy if exists "authenticated can read deleted quotes" on public.deleted_quotes;
create policy "authenticated can read deleted quotes" on public.deleted_quotes
  for select using (auth.uid() is not null);

drop policy if exists "authenticated can mark restored" on public.deleted_quotes;
create policy "authenticated can mark restored" on public.deleted_quotes
  for update using (auth.uid() is not null) with check (auth.uid() is not null);
