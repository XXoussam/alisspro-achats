-- Supabase : SQL Editor > New query > collez tout ce fichier > Run (une seule fois).
-- Conversations et messages de l'assistant ; chaque utilisateur ne voit que les siens (row level security).

create table if not exists public.conversations (
  id uuid primary key default gen_random_uuid(),
  user_id uuid not null default auth.uid() references auth.users on delete cascade,
  titre text not null,
  maj timestamptz not null default now()
);

create table if not exists public.messages (
  id bigint generated always as identity primary key,
  conversation_id uuid not null references public.conversations on delete cascade,
  user_id uuid not null default auth.uid() references auth.users on delete cascade,
  role text not null check (role in ('user', 'assistant')),
  content text not null,
  cache boolean not null default false,
  created_at timestamptz not null default now()
);

create index if not exists messages_conversation on public.messages (conversation_id, id);
create index if not exists conversations_user on public.conversations (user_id, maj desc);

alter table public.conversations enable row level security;
alter table public.messages enable row level security;

create policy "ses conversations" on public.conversations for all to authenticated
  using (user_id = auth.uid()) with check (user_id = auth.uid());

-- a message may only go into one of the user's own conversations
create policy "ses messages" on public.messages for all to authenticated
  using (user_id = auth.uid())
  with check (user_id = auth.uid() and exists (
    select 1 from public.conversations c where c.id = conversation_id and c.user_id = auth.uid()));
