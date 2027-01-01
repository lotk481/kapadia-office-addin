create table if not exists clauses (
  id text primary key,
  category text not null,
  title text not null,
  body text not null,
  updated_at timestamptz not null default now()
);

create table if not exists filing_log (
  id text primary key,
  matter_number text not null,
  folder text not null,
  filename text not null,
  source text not null,
  created_at timestamptz not null default now()
);
