-- Preparación sin datos privados. Ejecutar después de revisar el proyecto existente.
-- La autorización inicial se agrega directamente en Supabase, NUNCA en GitHub.
begin;
create schema if not exists abg_sync_private;
revoke all on schema abg_sync_private from public, anon, authenticated;
grant usage on schema abg_sync_private to authenticated;
create table if not exists abg_sync_private.members (
  email text primary key check (email=lower(trim(email))),
  can_write boolean not null default false
);
alter table abg_sync_private.members enable row level security;
revoke all on abg_sync_private.members from public, anon, authenticated;
-- Consulta limitada a la identidad verificada actual; no expone datos de auth.users.
create or replace function abg_sync_private.authorized(require_write boolean)
returns boolean language sql stable security definer set search_path = '' as $$
  select auth.uid() is not null and exists (
    select 1 from auth.users u
    join abg_sync_private.members m on m.email=lower(u.email)
    where u.id=auth.uid() and u.email_confirmed_at is not null
      and (not require_write or m.can_write)
  );
$$;
revoke all on function abg_sync_private.authorized(boolean) from public, anon, authenticated;
grant execute on function abg_sync_private.authorized(boolean) to authenticated;
create table public.abg_operational_state (
  workspace text primary key check(workspace='ABG'),
  revision uuid not null default gen_random_uuid(),
  payload jsonb check(payload is null or jsonb_typeof(payload)='object'),
  updated_at timestamptz not null default now()
);
alter table public.abg_operational_state enable row level security;
revoke all on public.abg_operational_state from public, anon, authenticated;
grant select on public.abg_operational_state to authenticated;
grant update(payload,revision) on public.abg_operational_state to authenticated;
create policy abg_select on public.abg_operational_state for select to authenticated
using (workspace='ABG' and (select abg_sync_private.authorized(false)));
create policy abg_update on public.abg_operational_state for update to authenticated
using (workspace='ABG' and (select abg_sync_private.authorized(true)))
with check (workspace='ABG' and (select abg_sync_private.authorized(true)));
create function abg_sync_private.set_updated() returns trigger language plpgsql
set search_path='' as $$ begin new.updated_at=now(); return new; end; $$;
revoke all on function abg_sync_private.set_updated() from public,anon,authenticated;
create trigger abg_state_updated before update on public.abg_operational_state
for each row execute function abg_sync_private.set_updated();
insert into public.abg_operational_state(workspace) values ('ABG');
commit;
-- Añadir la cuenta verificada autorizada desde SQL Editor (no versionar su correo).
-- No ejecutar hasta confirmar qué cuenta está autorizada.
