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
