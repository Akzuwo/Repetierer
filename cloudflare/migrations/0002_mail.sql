CREATE TABLE IF NOT EXISTS mail_daily (
 day TEXT PRIMARY KEY,
 used INTEGER NOT NULL DEFAULT 0 CHECK(used BETWEEN 0 AND 200)
);
CREATE TABLE IF NOT EXISTS mail_jobs (
 id TEXT PRIMARY KEY,
 teacher_id TEXT NOT NULL REFERENCES teachers(id),
 payload_hash TEXT NOT NULL,
 day TEXT NOT NULL REFERENCES mail_daily(day),
 status TEXT NOT NULL CHECK(status IN ('sending','sent','failed','unknown')),
 message_id TEXT,
 created_at INTEGER NOT NULL
);
CREATE INDEX IF NOT EXISTS mail_jobs_created ON mail_jobs(created_at);
CREATE TRIGGER IF NOT EXISTS mail_reserve AFTER INSERT ON mail_jobs
BEGIN
 UPDATE mail_daily SET used = used + 1 WHERE day = NEW.day;
END;
