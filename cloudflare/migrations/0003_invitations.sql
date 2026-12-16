CREATE TABLE invitations (
  token_hash TEXT PRIMARY KEY,
  round_id TEXT NOT NULL REFERENCES rounds(id) ON DELETE CASCADE
);
CREATE INDEX invitations_round ON invitations(round_id);
ALTER TABLE responses ADD COLUMN invitation_hash TEXT;
CREATE UNIQUE INDEX responses_invitation ON responses(invitation_hash) WHERE invitation_hash IS NOT NULL;
