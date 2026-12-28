import { initialMembers } from "./initial-members";
import { initialRecords } from "./initial-records";

export type HandicapMode = "screen" | "field";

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
};

type RoundRow = RoundRecord & { mode: HandicapMode };
type MemberRow = { name: string; nicknames_json: string; region: string };

const recordSeedVersion = "g-handicap-2026-12-28-v1";
const memberSeedVersion = "g-handicap-members-2026-12-28-v1";
const recordSeedKey = "initial-records";
const memberSeedKey = "initial-members";
const initialRecordsById = new Map(initialRecords.map((record) => [record.id, record]));
const initialMembersByName = new Map(initialMembers.map((member) => [member.name, member]));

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
					.prepare("INSERT OR IGNORE INTO members (name, nicknames_json, region) VALUES (?, ?, '')")
					.bind(member.name, JSON.stringify(member.nicknames)),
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
			.prepare("SELECT name, nicknames_json, region FROM members ORDER BY name")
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
		})),
	};
}

export async function migrateLocalData(
	database: D1Database,
	mode: HandicapMode,
	records: Array<RoundRecord>,
	members: Array<ClubMember>,
	deletedRecordIds: Array<string>,
): Promise<void> {
	await seedInitialData(database);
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
			if (JSON.stringify(member.nicknames) !== baselineNicknames || member.region !== "") {
				statements.push(
					database
						.prepare(
							"UPDATE members SET nicknames_json = ?, region = ? WHERE name = ? AND nicknames_json = ? AND region = ''",
						)
						.bind(JSON.stringify(member.nicknames), member.region, member.name, baselineNicknames),
				);
			}
			continue;
		}

		statements.push(
			database
				.prepare("INSERT OR IGNORE INTO members (name, nicknames_json, region) VALUES (?, ?, ?)")
				.bind(member.name, JSON.stringify(member.nicknames), member.region),
		);
	}

	await runBatches(database, statements);
}

export async function saveRecord(
	database: D1Database,
	mode: HandicapMode,
	record: RoundRecord,
): Promise<void> {
	await seedInitialData(database);
	await database
		.prepare(
			"INSERT INTO round_records (id, mode, date, name, course, score) VALUES (?, ?, ?, ?, ?, ?) ON CONFLICT(id) DO UPDATE SET mode = excluded.mode, date = excluded.date, name = excluded.name, course = excluded.course, score = excluded.score",
		)
		.bind(record.id, mode, record.date, record.name, record.course, record.score)
		.run();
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

export async function saveMember(database: D1Database, member: ClubMember): Promise<void> {
	await seedInitialData(database);
	await database
		.prepare(
			"INSERT INTO members (name, nicknames_json, region) VALUES (?, ?, ?) ON CONFLICT(name) DO UPDATE SET nicknames_json = excluded.nicknames_json, region = excluded.region",
		)
		.bind(member.name, JSON.stringify(member.nicknames), member.region)
		.run();
}
