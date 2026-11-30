-- Out-of-stock reports: public page, so limit floods (max 60 per 10 minutes overall, 3 per item per name per hour).
create or replace function public.submit_oos(p_serial text, p_name text, p_note text default '')
returns json language plpgsql security definer set search_path = public as $$
declare
  n text := regexp_replace(lower(trim(coalesce(p_name,''))), '\s+', ' ', 'g');
  parts text[] := string_to_array(n, ' ');
  e record; it record;
begin
  if array_length(parts,1) is null or array_length(parts,1) < 2 then raise exception 'FULL_NAME_REQUIRED'; end if;
  select * into it from items where serial = p_serial; if not found then raise exception 'NOT_FOUND'; end if;
  if (select count(*) from oos_reports where created_at > now() - interval '10 minutes') >= 60 then raise exception 'TOO_MANY'; end if;
  if (select count(*) from oos_reports where serial = p_serial and lower(reporter_name) = lower(left(trim(p_name),80))
      and created_at > now() - interval '1 hour') >= 3 then raise exception 'TOO_MANY'; end if;
  select * into e from employees
   where active and (regexp_replace(lower(trim(full_name)), '\s+', ' ', 'g') = n
     or (split_part(regexp_replace(lower(trim(full_name)), '\s+', ' ', 'g'), ' ', 1) = parts[1]
         and reverse(split_part(reverse(regexp_replace(lower(trim(full_name)), '\s+', ' ', 'g')), ' ', 1)) = parts[array_length(parts,1)]))
   limit 1;
  insert into oos_reports(serial, item_name, reporter_name, emp_no, valid, note)
  values (p_serial, trim(it.name || ' ' || it.strength), left(trim(p_name), 80), e.emp_no, e.emp_no is not null, left(coalesce(p_note,''), 300));
  return json_build_object('ok', true, 'drug', trim(it.name || ' ' || it.strength));
end $$;
revoke all on function public.submit_oos(text,text,text) from public;
grant execute on function public.submit_oos(text,text,text) to anon, authenticated;

-- copy to Google Sheets: rows not yet copied
alter table public.oos_reports add column if not exists synced boolean not null default false;
select 'ok' as done;
