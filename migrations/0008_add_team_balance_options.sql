ALTER TABLE team_plans ADD COLUMN handicap_balance TEXT NOT NULL DEFAULT 'sum' CHECK (handicap_balance IN ('sum', 'average', 'none'));
ALTER TABLE team_plans ADD COLUMN gender_balance TEXT NOT NULL DEFAULT 'balanced' CHECK (gender_balance IN ('balanced', 'grouped', 'none'));
UPDATE team_plans SET handicap_balance = CASE WHEN balance_handicap = 1 THEN 'sum' ELSE 'none' END,
	gender_balance = CASE WHEN balance_gender = 1 THEN 'balanced' ELSE 'none' END;
