CREATE TABLE IF NOT EXISTS round_records (
	id TEXT PRIMARY KEY NOT NULL,
	mode TEXT NOT NULL CHECK (mode IN ('screen', 'field')),
	date TEXT NOT NULL,
	name TEXT NOT NULL,
	course TEXT NOT NULL DEFAULT '',
	score INTEGER NOT NULL CHECK (score BETWEEN 40 AND 180)
);

CREATE INDEX IF NOT EXISTS round_records_mode_date_name
	ON round_records (mode, date, name);

CREATE TABLE IF NOT EXISTS members (
	name TEXT PRIMARY KEY NOT NULL,
	nicknames_json TEXT NOT NULL DEFAULT '[]' CHECK (json_valid(nicknames_json)),
	region TEXT NOT NULL DEFAULT ''
);

CREATE TABLE IF NOT EXISTS app_metadata (
	key TEXT PRIMARY KEY NOT NULL,
	value TEXT NOT NULL
);
