-- Allow manually registered company contacts to be stored in public.users
-- with arbitrary UUID ids that are not tied to auth.users.

alter table public.users
  drop constraint if exists users_id_fkey;

