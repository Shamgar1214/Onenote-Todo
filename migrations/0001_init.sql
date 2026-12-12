-- Signed-in Microsoft account and its tokens (one row: this is a one-person app).
CREATE TABLE auth (
  id INTEGER PRIMARY KEY CHECK (id = 1),
  account TEXT NOT NULL,
  refresh_enc TEXT NOT NULL,      -- refresh token, AES-GCM encrypted with SESSION_SECRET
  access_token TEXT,
  access_exp INTEGER              -- epoch ms
);

CREATE TABLE settings (key TEXT PRIMARY KEY, value TEXT NOT NULL);

-- OneNote sections you chose to track. Every page in them that has a to-do becomes a group.
CREATE TABLE sections (
  id TEXT PRIMARY KEY,
  name TEXT NOT NULL,
  notebook TEXT NOT NULL,
  tracked INTEGER NOT NULL DEFAULT 0
);

-- One row per OneNote page in a tracked section. Pages with to-dos show up as groups.
CREATE TABLE pages (
  page_id TEXT PRIMARY KEY,
  section_id TEXT NOT NULL,
  title TEXT NOT NULL,
  web_url TEXT,
  modified TEXT,                  -- OneNote's lastModifiedDateTime (a hint only; it can lag)
  content_hash TEXT,              -- hash of the page's to-dos at the last pull
  last_pulled TEXT,
  last_viewed TEXT,               -- when the app last showed this page; recently viewed pages are re-read every sync
  has_todos INTEGER NOT NULL DEFAULT 0,
  hidden INTEGER NOT NULL DEFAULT 0,
  gone INTEGER NOT NULL DEFAULT 0,
  push_lock INTEGER               -- ms timestamp until which one push owns this page (OneNote ids change after every write)
);
CREATE INDEX pages_section ON pages(section_id);

CREATE TABLE items (
  id TEXT PRIMARY KEY,
  page_id TEXT NOT NULL,
  data_id TEXT,                   -- our stable id on the OneNote paragraph (td-...)
  gen_id TEXT,                    -- OneNote's generated id at the last read (changes after edits)
  text TEXT NOT NULL,
  done INTEGER NOT NULL DEFAULT 0,
  heading TEXT NOT NULL DEFAULT '',
  position INTEGER NOT NULL DEFAULT 0,
  base_text TEXT NOT NULL DEFAULT '',
  base_done INTEGER NOT NULL DEFAULT 0,
  dirty_text INTEGER NOT NULL DEFAULT 0,
  dirty_done INTEGER NOT NULL DEFAULT 0,
  pending_create INTEGER NOT NULL DEFAULT 0,
  conflict_text TEXT,
  deleted INTEGER NOT NULL DEFAULT 0,
  hidden INTEGER NOT NULL DEFAULT 0,
  ink_key TEXT,
  ink_synced INTEGER NOT NULL DEFAULT 0,
  updated_at TEXT NOT NULL
);
CREATE INDEX items_page ON items(page_id);

CREATE TABLE sync_log (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  at TEXT NOT NULL,
  kind TEXT NOT NULL,
  detail TEXT NOT NULL
);

-- Handwriting pictures (PNG), so they can go into OneNote under their to-do.
CREATE TABLE ink (
  key TEXT PRIMARY KEY,
  png BLOB NOT NULL,
  created TEXT NOT NULL
);
