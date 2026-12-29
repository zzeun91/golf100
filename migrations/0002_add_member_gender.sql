ALTER TABLE members
	ADD COLUMN gender TEXT NOT NULL DEFAULT 'unknown'
	CHECK (gender IN ('male', 'female', 'unknown'));
