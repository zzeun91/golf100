CREATE TABLE team_plans (
	id TEXT PRIMARY KEY NOT NULL,
	game_date TEXT NOT NULL,
	mode TEXT NOT NULL CHECK (mode IN ('screen', 'field')),
	balance_handicap INTEGER NOT NULL CHECK (balance_handicap IN (0, 1)),
	balance_gender INTEGER NOT NULL CHECK (balance_gender IN (0, 1)),
	teams_json TEXT NOT NULL CHECK (json_valid(teams_json)),
	revision INTEGER NOT NULL DEFAULT 1,
	created_at TEXT NOT NULL,
	updated_at TEXT NOT NULL
);

CREATE INDEX team_plans_game_date ON team_plans (game_date DESC, created_at DESC);
