create table if not exists byod_supervisors (
  email text primary key check (email = lower(email)),
  name text
);
create table if not exists byod_requests (
  id bigint generated always as identity primary key,
  request_id text unique generated always as ('BYOD-' || lpad(id::text, 6, '0')) stored,
  submission_key text unique not null,
  name text not null, email text not null, phone text, department text not null,
  device_type text not null, device_model text not null, os text,
  mac_address text not null, serial_number text not null,
  supervisor_name text not null, supervisor_email text not null,
  status text not null default 'pending'
    check (status in ('pending','approved','declined','rejected','compliant','non_compliant','revoked')),
  remarks text, token_hash text unique, token_expires timestamptz,
  notified boolean not null default false, email_error text,
  created_at timestamptz not null default now(),
  decided_at timestamptz, inspection_date date, inspected_at timestamptz
);
-- RLS on with no policies: only the server's secret key can read or write.
alter table byod_supervisors enable row level security;
alter table byod_requests enable row level security;
