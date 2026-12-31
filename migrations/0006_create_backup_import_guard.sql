CREATE TABLE backup_import_guard (
	unchanged INTEGER NOT NULL CONSTRAINT backup_snapshot_unchanged CHECK (unchanged = 1)
);
