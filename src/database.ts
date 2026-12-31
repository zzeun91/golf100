import { initialMembers } from "./initial-members";
import { initialRecords } from "./initial-records";
import { parseTeamGroups } from "./team-builder";
import type { GenderBalance, HandicapBalance, TeamParticipant } from "./team-builder";

export type HandicapMode = "screen" | "field";
export type MemberGender = "male" | "female" | "unknown";

export type RoundRecord = {
	id: string;
	date: string;
	name: string;
	course: string;
	score: number;
};

export type ClubMember = {
	name: string;
	nicknames: Array<string>;
	region: string;
	gender: MemberGender;
	handicap: number | null;
};

export type TeamPlanInput = {
	date: string;
	mode: HandicapMode;
	balanceHandicap: boolean;
	balanceGender: boolean;
	handicapBalance: HandicapBalance;
	genderBalance: GenderBalance;
	teams: Array<Array<TeamParticipant>>;
};

export type TeamPlan = TeamPlanInput & {
	id: string;
	revision: number;
	createdAt: string;
	updatedAt: string;
};

export type DeletedMember = { nameKey: string; name: string; nicknames: Array<string> };

export class ReservedMemberError extends Error {
	constructor(name: string) {
		super("삭제된 회원 '" + name + "'의 이름 또는 닉네임은 보존된 기록에 사용 중입니다.");
	}
}

async function readDeletedMembers(database: D1Database): Promise<Array<DeletedMember>> {
	const rows = await database
		.prepare("SELECT name_key, name, nicknames_json FROM deleted_members")
		.all<{ name_key: string; name: string; nicknames_json: string }>();
	return rows.results.map((row) => ({
		nameKey: row.name_key,
		name: row.name,
		nicknames: parseNicknames(row.nicknames_json),
	}));
}

function assertIdentifiersAvailable(
	member: ClubMember,
	deletedMembers: Array<DeletedMember>,
): void {
	const nameKey = member.name.trim().toLocaleLowerCase("ko");
	const identifiers = new Set(
		[member.name, ...member.nicknames].map((name) => name.trim().toLocaleLowerCase("ko")),
	);
	for (const deleted of deletedMembers) {
		if (
			deleted.nameKey !== nameKey &&
			[deleted.name, ...deleted.nicknames].some((name) =>
				identifiers.has(name.trim().toLocaleLowerCase("ko")),
			)
		) {
			throw new ReservedMemberError(deleted.name);
		}
	}
}

type TeamPlanRow = {
	id: string;
	game_date: string;
	mode: HandicapMode;
	balance_handicap: number;
	balance_gender: number;
	handicap_balance: HandicapBalance;
	gender_balance: GenderBalance;
	teams_json: string;
	revision: number;
	created_at: string;
	updated_at: string;
};

type RoundRow = RoundRecord & { mode: HandicapMode };
type MemberRow = {
	name: string;
	nicknames_json: string;
	region: string;
	gender: MemberGender;
	handicap: number | null;
};

const recordSeedVersion = "g-handicap-2026-12-28-v1";
const memberSeedVersion = "g-handicap-members-2026-12-28-v1";
const recordSeedKey = "initial-records";
const memberSeedKey = "initial-members";
const initialRecordsById = new Map(initialRecords.map((record) => [record.id, record]));
const initialMembersByName = new Map(initialMembers.map((member) => [member.name, member]));

export async function readTeamPlans(database: D1Database): Promise<Array<TeamPlan>> {
	const result = await database
		.prepare("SELECT * FROM team_plans ORDER BY game_date DESC, created_at DESC, id DESC")
		.all<TeamPlanRow>();
	return result.results.map((row) => {
		const teams = parseTeamGroups(JSON.parse(row.teams_json));
		if (!teams) {
			throw new Error("D1에 저장된 팀 편성 정보가 올바르지 않습니다.");
		}
		return {
			id: row.id,
			date: row.game_date,
			mode: row.mode,
			balanceHandicap: row.balance_handicap === 1,
			balanceGender: row.balance_gender === 1,
			handicapBalance: row.handicap_balance,
			genderBalance: row.gender_balance,
			teams,
			revision: row.revision,
			createdAt: row.created_at,
			updatedAt: row.updated_at,
		};
	});
}

export async function createTeamPlan(database: D1Database, plan: TeamPlanInput): Promise<TeamPlan> {
	const id = crypto.randomUUID();
	const now = new Date().toISOString();
	await database
		.prepare(
			"INSERT INTO team_plans (id, game_date, mode, balance_handicap, balance_gender, handicap_balance, gender_balance, teams_json, revision, created_at, updated_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, 1, ?, ?)",
		)
		.bind(
			id,
			plan.date,
			plan.mode,
			Number(plan.balanceHandicap),
			Number(plan.balanceGender),
			plan.handicapBalance,
			plan.genderBalance,
			JSON.stringify(plan.teams),
			now,
			now,
		)
		.run();
	return { ...plan, id, revision: 1, createdAt: now, updatedAt: now };
}

export async function updateTeamPlan(
	database: D1Database,
	id: string,
	revision: number,
	plan: TeamPlanInput,
): Promise<"updated" | "conflict" | "missing"> {
	const result = await database
		.prepare(
			"UPDATE team_plans SET game_date = ?, mode = ?, balance_handicap = ?, balance_gender = ?, handicap_balance = ?, gender_balance = ?, teams_json = ?, revision = revision + 1, updated_at = ? WHERE id = ? AND revision = ?",
		)
		.bind(
			plan.date,
			plan.mode,
			Number(plan.balanceHandicap),
			Number(plan.balanceGender),
			plan.handicapBalance,
			plan.genderBalance,
			JSON.stringify(plan.teams),
			new Date().toISOString(),
			id,
			revision,
		)
		.run();
	if (result.meta.changes > 0) {
		return "updated";
	}
	const existing = await database
		.prepare("SELECT id FROM team_plans WHERE id = ?")
		.bind(id)
		.first();
	return existing ? "conflict" : "missing";
}

export async function deleteTeamPlan(
	database: D1Database,
	id: string,
	revision: number,
): Promise<"deleted" | "conflict" | "missing"> {
	const result = await database
		.prepare("DELETE FROM team_plans WHERE id = ? AND revision = ?")
		.bind(id, revision)
		.run();
	if (result.meta.changes > 0) {
		return "deleted";
	}
	const existing = await database
		.prepare("SELECT id FROM team_plans WHERE id = ?")
		.bind(id)
		.first();
	return existing ? "conflict" : "missing";
}

function parseNicknames(serialized: string): Array<string> {
	const value: unknown = JSON.parse(serialized);
	if (!Array.isArray(value)) {
		throw new Error("D1에 저장된 닉네임 목록이 올바르지 않습니다.");
	}
	const nicknames: Array<string> = [];
	for (const nickname of value) {
		if (typeof nickname !== "string") {
			throw new Error("D1에 저장된 닉네임 목록이 올바르지 않습니다.");
		}
		nicknames.push(nickname);
	}
	return nicknames;
}

async function runBatches(
	database: D1Database,
	statements: Array<D1PreparedStatement>,
): Promise<void> {
	for (let index = 0; index < statements.length; index += 50) {
		await database.batch(statements.slice(index, index + 50));
	}
}

export async function seedInitialData(database: D1Database): Promise<void> {
	const result = await database
		.prepare("SELECT key, value FROM app_metadata WHERE key IN (?, ?)")
		.bind(recordSeedKey, memberSeedKey)
		.all<{ key: string; value: string }>();
	const versions = new Map(result.results.map((row) => [row.key, row.value]));
	const statements: Array<D1PreparedStatement> = [];

	if (versions.get(recordSeedKey) !== recordSeedVersion) {
		for (const record of initialRecords) {
			statements.push(
				database
					.prepare(
						"INSERT OR IGNORE INTO round_records (id, mode, date, name, course, score) VALUES (?, 'screen', ?, ?, ?, ?)",
					)
					.bind(record.id, record.date, record.name, record.course || "", record.score),
			);
		}
		statements.push(
			database
				.prepare(
					"INSERT INTO app_metadata (key, value) VALUES (?, ?) ON CONFLICT(key) DO UPDATE SET value = excluded.value",
				)
				.bind(recordSeedKey, recordSeedVersion),
		);
	}

	if (versions.get(memberSeedKey) !== memberSeedVersion) {
		for (const member of initialMembers) {
			statements.push(
				database
					.prepare(
						"INSERT OR IGNORE INTO members (name, nicknames_json, region) SELECT ?, ?, '' WHERE NOT EXISTS (SELECT 1 FROM deleted_members WHERE name_key = ?)",
					)
					.bind(
						member.name,
						JSON.stringify(member.nicknames),
						member.name.trim().toLocaleLowerCase("ko"),
					),
			);
		}
		statements.push(
			database
				.prepare(
					"INSERT INTO app_metadata (key, value) VALUES (?, ?) ON CONFLICT(key) DO UPDATE SET value = excluded.value",
				)
				.bind(memberSeedKey, memberSeedVersion),
		);
	}

	await runBatches(database, statements);
}

export async function readState(
	database: D1Database,
	mode: HandicapMode,
): Promise<{ records: Array<RoundRecord>; members: Array<ClubMember> }> {
	await seedInitialData(database);
	const [recordResult, memberResult] = await Promise.all([
		database
			.prepare(
				"SELECT id, date, name, course, score, mode FROM round_records WHERE mode = ? ORDER BY date, name",
			)
			.bind(mode)
			.all<RoundRow>(),
		database
			.prepare(
				"SELECT name, nicknames_json, region, gender, handicap FROM members WHERE status = 'active' ORDER BY name",
			)
			.all<MemberRow>(),
	]);

	return {
		records: recordResult.results.map(({ id, date, name, course, score }) => ({
			id,
			date,
			name,
			course,
			score,
		})),
		members: memberResult.results.map((member) => ({
			name: member.name,
			nicknames: parseNicknames(member.nicknames_json),
			region: member.region,
			gender: member.gender,
			handicap: member.handicap,
		})),
	};
}

export async function readRetiredMembers(database: D1Database): Promise<Array<ClubMember>> {
	await seedInitialData(database);
	const result = await database
		.prepare(
			"SELECT name, nicknames_json, region, gender, handicap FROM members WHERE status = 'retired' ORDER BY name",
		)
		.all<MemberRow>();
	return result.results.map((member) => ({
		name: member.name,
		nicknames: parseNicknames(member.nicknames_json),
		region: member.region,
		gender: member.gender,
		handicap: member.handicap,
	}));
}

export async function setMemberRetired(
	database: D1Database,
	name: string,
	retired: boolean,
): Promise<boolean> {
	await seedInitialData(database);
	const result = await database
		.prepare("UPDATE members SET status = ? WHERE name = ?")
		.bind(retired ? "retired" : "active", name)
		.run();
	return result.meta.changes > 0;
}

export async function migrateLocalData(
	database: D1Database,
	mode: HandicapMode,
	records: Array<RoundRecord>,
	members: Array<ClubMember>,
	deletedRecordIds: Array<string>,
): Promise<void> {
	await seedInitialData(database);
	const deletedMembers = await readDeletedMembers(database);
	for (const member of members) {
		if (
			!deletedMembers.some(
				(deleted) => deleted.nameKey === member.name.trim().toLocaleLowerCase("ko"),
			)
		) {
			assertIdentifiersAvailable(member, deletedMembers);
		}
	}
	const statements: Array<D1PreparedStatement> = [];
	const localRecordIds = new Set(records.map((record) => record.id));

	for (const record of records) {
		const baseline = mode === "screen" ? initialRecordsById.get(record.id) : undefined;
		if (baseline) {
			if (
				record.date !== baseline.date ||
				record.name !== baseline.name ||
				record.course !== (baseline.course || "") ||
				record.score !== baseline.score
			) {
				statements.push(
					database
						.prepare(
							"UPDATE round_records SET date = ?, name = ?, course = ?, score = ? WHERE id = ? AND mode = 'screen' AND date = ? AND name = ? AND course = ? AND score = ?",
						)
						.bind(
							record.date,
							record.name,
							record.course,
							record.score,
							baseline.id,
							baseline.date,
							baseline.name,
							baseline.course || "",
							baseline.score,
						),
				);
			}
			continue;
		}

		statements.push(
			database
				.prepare(
					"INSERT OR IGNORE INTO round_records (id, mode, date, name, course, score) VALUES (?, ?, ?, ?, ?, ?)",
				)
				.bind(record.id, mode, record.date, record.name, record.course, record.score),
		);
	}

	if (mode === "screen") {
		for (const id of deletedRecordIds) {
			const baseline = initialRecordsById.get(id);
			if (!baseline || localRecordIds.has(id)) {
				continue;
			}
			statements.push(
				database
					.prepare(
						"DELETE FROM round_records WHERE id = ? AND mode = 'screen' AND date = ? AND name = ? AND course = ? AND score = ?",
					)
					.bind(baseline.id, baseline.date, baseline.name, baseline.course || "", baseline.score),
			);
		}
	}

	for (const member of members) {
		const baseline = initialMembersByName.get(member.name);
		if (baseline) {
			const baselineNicknames = JSON.stringify(baseline.nicknames);
			if (
				JSON.stringify(member.nicknames) !== baselineNicknames ||
				member.region !== "" ||
				member.gender !== "unknown"
			) {
				statements.push(
					database
						.prepare(
							"UPDATE members SET nicknames_json = ?, region = ?, gender = ? WHERE name = ? AND nicknames_json = ? AND region = '' AND gender = 'unknown'",
						)
						.bind(
							JSON.stringify(member.nicknames),
							member.region,
							member.gender,
							member.name,
							baselineNicknames,
						),
				);
			}
			continue;
		}

		statements.push(
			database
				.prepare(
					"INSERT OR IGNORE INTO members (name, nicknames_json, region, gender, handicap) SELECT ?, ?, ?, ?, ? WHERE NOT EXISTS (SELECT 1 FROM deleted_members WHERE name_key = ?)",
				)
				.bind(
					member.name,
					JSON.stringify(member.nicknames),
					member.region,
					member.gender,
					member.handicap,
					member.name.trim().toLocaleLowerCase("ko"),
				),
		);
	}

	await runBatches(database, statements);
}

export async function saveRecord(
	database: D1Database,
	mode: HandicapMode,
	record: RoundRecord,
): Promise<boolean> {
	await seedInitialData(database);
	const retiredRows = await database
		.prepare("SELECT name, nicknames_json FROM members WHERE status = 'retired'")
		.all<{ name: string; nicknames_json: string }>();
	const retiredIdentifiers = new Set(
		retiredRows.results
			.flatMap((member) => [member.name, ...parseNicknames(member.nicknames_json)])
			.map((value) => value.trim().toLocaleLowerCase("ko")),
	);
	const normalizedName = record.name.trim().toLocaleLowerCase("ko");
	if (retiredIdentifiers.has(normalizedName)) {
		const existing = await database
			.prepare("SELECT name FROM round_records WHERE id = ? AND mode = ?")
			.bind(record.id, mode)
			.first<{ name: string }>();
		if (!existing || !retiredIdentifiers.has(existing.name.trim().toLocaleLowerCase("ko"))) {
			return false;
		}
	}
	await database
		.prepare(
			"INSERT INTO round_records (id, mode, date, name, course, score) VALUES (?, ?, ?, ?, ?, ?) ON CONFLICT(id) DO UPDATE SET mode = excluded.mode, date = excluded.date, name = excluded.name, course = excluded.course, score = excluded.score",
		)
		.bind(record.id, mode, record.date, record.name, record.course, record.score)
		.run();
	return true;
}

export async function deleteRecord(
	database: D1Database,
	mode: HandicapMode,
	id: string,
): Promise<void> {
	await seedInitialData(database);
	await database
		.prepare("DELETE FROM round_records WHERE id = ? AND mode = ?")
		.bind(id, mode)
		.run();
}

export async function saveMember(
	database: D1Database,
	member: ClubMember,
	updateGender = true,
	updateHandicap = true,
): Promise<boolean> {
	await seedInitialData(database);
	assertIdentifiersAvailable(member, await readDeletedMembers(database));
	const result = await database
		.prepare(
			"INSERT INTO members (name, nicknames_json, region, gender, handicap) SELECT ?, ?, ?, ?, ? WHERE NOT EXISTS (SELECT 1 FROM deleted_members WHERE name_key = ?) ON CONFLICT(name) DO UPDATE SET nicknames_json = excluded.nicknames_json, region = excluded.region, gender = CASE WHEN ? THEN excluded.gender ELSE gender END, handicap = CASE WHEN ? THEN excluded.handicap ELSE handicap END",
		)
		.bind(
			member.name,
			JSON.stringify(member.nicknames),
			member.region,
			member.gender,
			member.handicap,
			member.name.trim().toLocaleLowerCase("ko"),
			updateGender ? 1 : 0,
			updateHandicap ? 1 : 0,
		)
		.run();
	return result.meta.changes > 0;
}

export async function createMember(database: D1Database, member: ClubMember): Promise<boolean> {
	await seedInitialData(database);
	const deletedMembers = await readDeletedMembers(database);
	assertIdentifiersAvailable(member, deletedMembers);
	const existing = await database
		.prepare("SELECT name, nicknames_json FROM members")
		.all<{ name: string; nicknames_json: string }>();
	const identifiers = new Set(
		[member.name, ...member.nicknames].map((value) => value.trim().toLocaleLowerCase("ko")),
	);
	for (const row of existing.results) {
		if (identifiers.has(row.name.trim().toLocaleLowerCase("ko"))) {
			return false;
		}
		if (
			parseNicknames(row.nicknames_json).some((nickname) =>
				identifiers.has(nickname.toLocaleLowerCase("ko")),
			)
		) {
			return false;
		}
	}
	const previous = deletedMembers.find(
		(item) => item.nameKey === member.name.trim().toLocaleLowerCase("ko"),
	);
	const relinked: Array<{ id: string; name: string }> = [];
	if (previous) {
		const previousIdentifiers = new Set(
			[previous.name, ...previous.nicknames].map((name) => name.trim().toLocaleLowerCase("ko")),
		);
		const currentIdentifiers = new Set(
			[member.name, ...member.nicknames].map((name) => name.trim().toLocaleLowerCase("ko")),
		);
		const records = await database
			.prepare("SELECT id, name FROM round_records")
			.all<{ id: string; name: string }>();
		for (const record of records.results) {
			const nameKey = record.name.trim().toLocaleLowerCase("ko");
			if (previousIdentifiers.has(nameKey) && !currentIdentifiers.has(nameKey)) {
				relinked.push({ id: record.id, name: member.name });
			}
		}
	}
	await database.batch([
		database
			.prepare(
				"UPDATE round_records SET name = json_extract(changes.value, '$.name') FROM json_each(?) AS changes WHERE round_records.id = json_extract(changes.value, '$.id')",
			)
			.bind(JSON.stringify(relinked)),
		database
			.prepare("DELETE FROM deleted_members WHERE name_key = ?")
			.bind(member.name.trim().toLocaleLowerCase("ko")),
		database
			.prepare(
				"INSERT INTO members (name, nicknames_json, region, gender, handicap) VALUES (?, ?, ?, ?, ?)",
			)
			.bind(
				member.name,
				JSON.stringify(member.nicknames),
				member.region,
				member.gender,
				member.handicap,
			),
	]);
	return true;
}
