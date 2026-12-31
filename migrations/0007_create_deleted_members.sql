CREATE TABLE deleted_members (
	name_key TEXT PRIMARY KEY NOT NULL,
	name TEXT NOT NULL,
	nicknames_json TEXT NOT NULL DEFAULT '[]' CHECK (json_valid(nicknames_json))
);
