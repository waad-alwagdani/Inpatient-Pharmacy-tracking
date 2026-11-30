-- Pharmacy Tracker by WaadAlwagdani — core schema (phase 1)
-- Items keep their printed serial numbers exactly (labels: …/exec?drug=<serial>).

create table if not exists public.departments (
  id         bigint generated always as identity primary key,
  name       text not null unique,
  grp        text not null default '',
  sort_order int  not null default 0
);

create table if not exists public.items (
  serial      text primary key check (serial ~ '^[0-9A-Za-z-]{1,20}$'),
  name        text not null,
  strength    text not null default '',
  form        text not null default '',
  item_group  text not null default 'other' check (item_group in ('unit','other')),
  expiry      text not null default '',
  status      text not null default 'متوفر' check (status in ('متوفر','كمية محدودة','غير متوفر')),
  lasa        boolean not null default false,
  high_alert  boolean not null default false,
  hazardous   boolean not null default false,
  edu         text not null default '',
  edu_ar      text not null default '',
  updated_at  timestamptz not null default now()
);

create table if not exists public.employees (
  emp_no      text primary key,
  full_name   text not null,
  department  text not null default '',
  specialty   text not null default '',
  active      boolean not null default true,
  updated_at  timestamptz not null default now()
);

create table if not exists public.oos_reports (
  id            bigint generated always as identity primary key,
  created_at    timestamptz not null default now(),
  serial        text not null references public.items(serial) on update cascade,
  item_name     text not null default '',
  reporter_name text not null,
  emp_no        text references public.employees(emp_no) on update cascade,
  valid         boolean not null default false,
  note          text not null default '',
  status        text not null default 'Open' check (status in ('Open','Refilled','Unavailable')),
  closed_at     timestamptz,
  closed_by     text
);

-- keep updated_at current (used by the 5-minute copy to Google Sheets)
create or replace function public.touch_updated_at() returns trigger language plpgsql as $$
begin new.updated_at := now(); return new; end $$;
drop trigger if exists items_touch on public.items;
create trigger items_touch before update on public.items for each row execute function public.touch_updated_at();
drop trigger if exists employees_touch on public.employees;
create trigger employees_touch before update on public.employees for each row execute function public.touch_updated_at();

-- Row Level Security: nothing is readable or writable unless a policy below allows it.
alter table public.departments enable row level security;
alter table public.items       enable row level security;
alter table public.employees   enable row level security;
alter table public.oos_reports enable row level security;

-- Public item page (QR scan): items and departments are readable by anyone. Employees and reports are not.
grant select on public.items, public.departments to anon, authenticated;
drop policy if exists items_read on public.items;
create policy items_read on public.items for select using (true);
drop policy if exists departments_read on public.departments;
create policy departments_read on public.departments for select using (true);

-- Out-of-stock report from the item page: full name required; a name found in Employees is valid, otherwise spam.
-- Runs with owner rights so the page never sees the employee list.
create or replace function public.submit_oos(p_serial text, p_name text, p_note text default '')
returns json language plpgsql security definer set search_path = public as $$
declare
  n text := regexp_replace(lower(trim(coalesce(p_name,''))), '\s+', ' ', 'g');
  parts text[] := string_to_array(n, ' ');
  e record; it record;
begin
  if array_length(parts,1) is null or array_length(parts,1) < 2 then raise exception 'FULL_NAME_REQUIRED'; end if;
  select * into it from items where serial = p_serial; if not found then raise exception 'NOT_FOUND'; end if;
  select * into e from employees
   where active and (regexp_replace(lower(trim(full_name)), '\s+', ' ', 'g') = n
     or (split_part(regexp_replace(lower(trim(full_name)), '\s+', ' ', 'g'), ' ', 1) = parts[1]
         and reverse(split_part(reverse(regexp_replace(lower(trim(full_name)), '\s+', ' ', 'g')), ' ', 1)) = parts[array_length(parts,1)]))
   limit 1;
  insert into oos_reports(serial, item_name, reporter_name, emp_no, valid, note)
  values (p_serial, it.name || ' ' || it.strength, left(trim(p_name), 80), e.emp_no, e.emp_no is not null, left(coalesce(p_note,''), 300));
  return json_build_object('ok', true);
end $$;
revoke all on function public.submit_oos(text,text,text) from public;
grant execute on function public.submit_oos(text,text,text) to anon, authenticated;
