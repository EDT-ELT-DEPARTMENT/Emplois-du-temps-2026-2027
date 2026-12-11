create table if not exists public.lab_enseignants (
    enseignant_id text primary key,
    enseignant_nom text not null,
    token_hash text not null unique,
    tp_titre text not null default 'TP — Circuits résistifs',
    tp_code text not null default 'circuits_resistifs',
    acces_ouvert boolean not null default true,
    montage text not null default 'parallele' check (montage in ('parallele','serie')),
    verrouiller_montage boolean not null default true,
    temps_cible_min integer not null default 30 check (temps_cible_min between 1 and 180),
    promotions_autorisees jsonb not null default '[]'::jsonb,
    updated_at timestamptz not null default now()
);
create table if not exists public.lab_seances (
    id uuid primary key default gen_random_uuid(),
    enseignant_id text not null references public.lab_enseignants(enseignant_id) on delete cascade,
    matricule text not null,
    etudiant text not null,
    promotion text not null,
    tp_code text not null,
    tp_titre text not null,
    montage text not null,
    statut text not null default 'EN_COURS' check (statut in ('EN_COURS','TERMINE','NOTE')),
    payload jsonb not null default '{}'::jsonb,
    rapport_json jsonb not null default '{}'::jsonb,
    note_auto numeric(5,2),
    note_enseignant numeric(5,2) check (note_enseignant between 0 and 20),
    observation text,
    date_debut timestamptz not null default now(),
    date_validation timestamptz,
    date_notation timestamptz
);
create table if not exists public.lab_tps (
    id uuid primary key default gen_random_uuid(),
    enseignant_id text not null references public.lab_enseignants(enseignant_id) on delete cascade,
    edt_code text not null,
    tp_titre text not null,
    promotion text not null,
    groupe text not null default '',
    jour text not null default '',
    horaire text not null default '',
    lieu text not null default '',
    html_content text not null,
    acces_ouvert boolean not null default true,
    montage text not null default 'parallele' check (montage in ('parallele','serie')),
    verrouiller_montage boolean not null default true,
    temps_cible_min integer not null default 30 check (temps_cible_min between 1 and 180),
    created_at timestamptz not null default now(),
    updated_at timestamptz not null default now(),
    unique (enseignant_id, edt_code, promotion, groupe)
);
alter table public.lab_seances add column if not exists tp_id uuid references public.lab_tps(id) on delete cascade;
create index if not exists lab_seances_enseignant_idx on public.lab_seances(enseignant_id,date_debut desc);
create index if not exists lab_seances_matricule_idx on public.lab_seances(matricule,date_debut desc);
create index if not exists lab_tps_enseignant_idx on public.lab_tps(enseignant_id,promotion);
alter table public.lab_enseignants enable row level security;
alter table public.lab_tps enable row level security;
alter table public.lab_seances enable row level security;
-- Aucun accès anon : les opérations passent exclusivement par le serveur Streamlit.
