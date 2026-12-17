-- Existing rounds and clients through 7.1.2 use the original class-link policy.
ALTER TABLE rounds ADD COLUMN sluz_only INTEGER NOT NULL DEFAULT 0 CHECK (sluz_only IN (0, 1));
