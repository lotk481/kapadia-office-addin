create table if not exists practicepanther_tokens (
  id text primary key,
  access_token text not null,
  refresh_token text,
  expires_at timestamptz,
  updated_at timestamptz not null default now()
);

create table if not exists practicepanther_oauth_state (
  state text primary key,
  created_at timestamptz not null default now()
);
