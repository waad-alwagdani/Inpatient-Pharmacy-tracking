-- Accounts — Pharmacy Tracker by WaadAlwagdani
-- Sign-in uses Supabase Auth (username → internal e-mail <username>@staff.pharmacytracker.app, never shown).
-- Sign-up needs the employee number + full name that match «employees»; new accounts wait for the owner's approval.

create table if not exists public.profiles (
  id           uuid primary key references auth.users(id) on delete cascade,
  username     text not null unique check (username ~ '^[a-z0-9._-]{3,30}$'),
  emp_no       text unique references public.employees(emp_no) on update cascade,
  full_name    text not null,
  sys_role     text not null default 'PHARMACIST'
               check (sys_role in ('OWNER','PHARMACY_SUPERVISOR','DEPT_SUPERVISOR','PHARMACIST','NURSE','QUALITY')),
  stations     text[] not null default '{}',
  extra_pages  text[] not null default '{}',
  ward         text not null default '',
  status       text not null default 'pending' check (status in ('pending','active','suspended','terminated')),
  created_at   timestamptz not null default now(),
  updated_at   timestamptz not null default now()
);
drop trigger if exists profiles_touch on public.profiles;
create trigger profiles_touch before update on public.profiles for each row execute function public.touch_updated_at();

create table if not exists public.audit_log (
  id         bigint generated always as identity primary key,
  at         timestamptz not null default now(),
  event      text not null,
  actor      uuid,
  target     uuid,
  detail     text not null default ''
);

-- same rule as before: same normalized full name, or same first and last name
create or replace function public.name_matches(typed text, registered text) returns boolean
language sql immutable as $$
  with a as (select regexp_replace(lower(trim(coalesce(typed,''))), '\s+', ' ', 'g') t),
       b as (select regexp_replace(lower(trim(coalesce(registered,''))), '\s+', ' ', 'g') r)
  select array_length(string_to_array((select t from a), ' '),1) >= 2 and (
    (select t from a) = (select r from b)
    or (split_part((select t from a),' ',1) = split_part((select r from b),' ',1)
        and reverse(split_part(reverse((select t from a)),' ',1)) = reverse(split_part(reverse((select r from b)),' ',1))
        and array_length(string_to_array((select r from b), ' '),1) >= 2))
$$;

-- runs when a sign-up creates the auth user: checks the employee, creates a pending profile (or refuses the sign-up)
create or replace function public.handle_new_user() returns trigger
language plpgsql security definer set search_path = public as $$
declare
  m jsonb := coalesce(new.raw_user_meta_data, '{}'::jsonb);
  e record;
  uname text := lower(split_part(new.email, '@', 1));
begin
  select * into e from employees where emp_no = trim(m->>'emp_no') and active;
  if not found or not name_matches(m->>'full_name', e.full_name) then raise exception 'EMPLOYEE_NOT_FOUND'; end if;
  if exists (select 1 from profiles where emp_no = e.emp_no and status <> 'terminated') then raise exception 'ALREADY_REGISTERED'; end if;
  insert into profiles(id, username, emp_no, full_name) values (new.id, uname, e.emp_no, e.full_name);
  insert into audit_log(event, actor, target, detail) values ('signup_requested', new.id, new.id, e.emp_no);
  return new;
end $$;
drop trigger if exists on_auth_user_created on auth.users;
create trigger on_auth_user_created after insert on auth.users for each row execute function public.handle_new_user();

-- helpers for policies
create or replace function public.me() returns public.profiles
language sql stable security definer set search_path = public as $$ select * from profiles where id = auth.uid() $$;
create or replace function public.is_owner() returns boolean
language sql stable security definer set search_path = public as $$
  select exists (select 1 from profiles where id = auth.uid() and sys_role = 'OWNER' and status = 'active') $$;

alter table public.profiles  enable row level security;
alter table public.audit_log enable row level security;
grant select on public.profiles to authenticated;
grant update (full_name, sys_role, stations, extra_pages, ward, status) on public.profiles to authenticated;
grant select on public.audit_log to authenticated;
grant select, insert, update, delete on public.profiles, public.audit_log to service_role;

drop policy if exists profiles_self on public.profiles;
create policy profiles_self on public.profiles for select using (id = auth.uid() or public.is_owner());
drop policy if exists profiles_owner_update on public.profiles;
create policy profiles_owner_update on public.profiles for update using (public.is_owner()) with check (public.is_owner());
drop policy if exists audit_owner on public.audit_log;
create policy audit_owner on public.audit_log for select using (public.is_owner());

-- employees: the owner manages the roster from the platform; signed-in staff never read it directly
grant select, insert, update on public.employees to authenticated;
drop policy if exists employees_owner on public.employees;
create policy employees_owner on public.employees for all using (public.is_owner()) with check (public.is_owner());

select 'ok' as done;
