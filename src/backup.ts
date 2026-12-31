import { seedInitialData } from "./database";
import type { ClubMember, DeletedMember, HandicapMode, RoundRecord, TeamPlan } from "./database";
import { parseTeamGroups } from "./team-builder";

type BackupMember = ClubMember & { status: "active" | "retired" };
type BackupRecord = RoundRecord & { mode: HandicapMode };
export type Backup = {
	version: 1;
	exportedAt: string;
	members: Array<BackupMember>;
	records: Array<BackupRecord>;
	teamPlans: Array<TeamPlan>;
};
type Snapshot = { members: string; records: string; teamPlans: string; deletedMembers: string };
type Choice = "skip" | "overwrite" | "add" | "delete";
type Conflict = {
	key: string;
	type: "member" | "record" | "teamPlan";
	incoming: BackupMember | BackupRecord | TeamPlan | null;
	existing: BackupMember | BackupRecord | TeamPlan | null;
	choices: Array<Choice>;
};
type ImportPlan = {
	members: Array<BackupMember>;
	records: Array<BackupRecord>;
	teamPlans: Array<TeamPlan>;
	excludedNicknames: Array<{ member: string; nickname: string; reason: string }>;
	relinkedRecords: Array<{ id: string; from: string; name: string }>;
	deletedMembers: Array<DeletedMember>;
	unregisteredRecords: Array<{ date: string; name: string; score: number; mode: HandicapMode }>;
};
type BackupProperties = {
	name?: unknown;
	nameKey?: unknown;
	nicknames?: unknown;
	region?: unknown;
	gender?: unknown;
	handicap?: unknown;
	status?: unknown;
	id?: unknown;
	mode?: unknown;
	date?: unknown;
	course?: unknown;
	score?: unknown;
	balanceHandicap?: unknown;
	balanceGender?: unknown;
	handicapBalance?: unknown;
	genderBalance?: unknown;
	revision?: unknown;
	createdAt?: unknown;
	updatedAt?: unknown;
	teams?: unknown;
	version?: unknown;
	exportedAt?: unknown;
	members?: unknown;
	records?: unknown;
	teamPlans?: unknown;
	backup?: unknown;
	token?: unknown;
	decisions?: unknown;
};

export class BackupError extends Error {
	constructor(
		readonly status: number,
		message: string,
	) {
		super(message);
	}
}

function isObject(value: unknown): value is BackupProperties {
	return typeof value === "object" && value !== null && !Array.isArray(value);
}

function isNickname(value: unknown): value is string {
	return typeof value === "string" && !!value.trim() && value.length <= 30;
}

function normalize(value: string): string {
	return value.trim().toLocaleLowerCase("ko");
}

function isDate(value: unknown): value is string {
	if (typeof value !== "string" || !/^\d{4}-\d{2}-\d{2}$/.test(value)) {
		return false;
	}
	const date = new Date(value + "T00:00:00.000Z");
	return Number.isFinite(date.getTime()) && date.toISOString().slice(0, 10) === value;
}

function isMode(value: unknown): value is HandicapMode {
	return value === "screen" || value === "field";
}

function isTimestamp(value: unknown): value is string {
	return typeof value === "string" && Number.isFinite(Date.parse(value));
}

function parseBackupMember(value: unknown): BackupMember {
	if (
		!isObject(value) ||
		typeof value.name !== "string" ||
		!value.name.trim() ||
		value.name.length > 30 ||
		!Array.isArray(value.nicknames) ||
		value.nicknames.length > 50 ||
		!value.nicknames.every(isNickname) ||
		typeof value.region !== "string" ||
		value.region.length > 50 ||
		(value.gender !== "male" && value.gender !== "female" && value.gender !== "unknown") ||
		(value.handicap !== null &&
			(typeof value.handicap !== "number" || !Number.isFinite(value.handicap))) ||
		(value.status !== "active" && value.status !== "retired")
	) {
		throw new BackupError(400, "백업 파일의 회원 정보가 올바르지 않습니다.");
	}
	const rawNicknames: Array<unknown> = value.nicknames;
	const nicknames = rawNicknames.filter(isNickname);
	return {
		name: value.name.trim(),
		nicknames,
		region: value.region,
		gender: value.gender,
		handicap: value.handicap,
		status: value.status,
	};
}

function parseBackupRecord(value: unknown): BackupRecord {
	if (
		!isObject(value) ||
		typeof value.id !== "string" ||
		!value.id ||
		value.id.length > 100 ||
		!isMode(value.mode) ||
		!isDate(value.date) ||
		typeof value.name !== "string" ||
		!value.name.trim() ||
		value.name.length > 30 ||
		typeof value.course !== "string" ||
		value.course.length > 60 ||
		typeof value.score !== "number" ||
		!Number.isInteger(value.score) ||
		value.score < 40 ||
		value.score > 180
	) {
		throw new BackupError(400, "백업 파일의 라운드 기록이 올바르지 않습니다.");
	}
	return {
		id: value.id,
		mode: value.mode,
		date: value.date,
		name: value.name.trim(),
		course: value.course,
		score: value.score,
	};
}

function parseBackupTeamPlan(value: unknown): TeamPlan {
	if (
		!isObject(value) ||
		typeof value.id !== "string" ||
		!value.id ||
		value.id.length > 100 ||
		!isDate(value.date) ||
		!isMode(value.mode) ||
		typeof value.balanceHandicap !== "boolean" ||
		typeof value.balanceGender !== "boolean" ||
		typeof value.revision !== "number" ||
		!Number.isSafeInteger(value.revision) ||
		value.revision < 1 ||
		!isTimestamp(value.createdAt) ||
		!isTimestamp(value.updatedAt)
	) {
		throw new BackupError(400, "백업 파일의 팀 편성 정보가 올바르지 않습니다.");
	}
	const teams = parseTeamGroups(value.teams);
	const handicapBalance = value.handicapBalance ?? (value.balanceHandicap ? "sum" : "none");
	const genderBalance = value.genderBalance ?? (value.balanceGender ? "balanced" : "none");
	if (
		!teams ||
		(handicapBalance !== "sum" && handicapBalance !== "average" && handicapBalance !== "none") ||
		(genderBalance !== "balanced" && genderBalance !== "grouped" && genderBalance !== "none") ||
		value.balanceHandicap !== (handicapBalance !== "none") ||
		value.balanceGender !== (genderBalance !== "none")
	) {
		throw new BackupError(400, "백업 파일의 팀 편성 정보가 올바르지 않습니다.");
	}
	return {
		id: value.id,
		date: value.date,
		mode: value.mode,
		balanceHandicap: value.balanceHandicap,
		balanceGender: value.balanceGender,
		handicapBalance,
		genderBalance,
		teams,
		revision: value.revision,
		createdAt: value.createdAt,
		updatedAt: value.updatedAt,
	};
}

export function parseBackup(value: unknown, requireDistinctMembers = true): Backup {
	if (
		!isObject(value) ||
		value.version !== 1 ||
		!isTimestamp(value.exportedAt) ||
		!Array.isArray(value.members) ||
		!Array.isArray(value.records) ||
		!Array.isArray(value.teamPlans)
	) {
		throw new BackupError(400, "지원하지 않는 백업 파일 형식입니다.");
	}
	const members = value.members.map(parseBackupMember);
	const records = value.records.map(parseBackupRecord);
	const teamPlans = value.teamPlans.map(parseBackupTeamPlan);
	const names = new Set<string>();
	const aliases = new Map<string, string>();
	for (const member of members) {
		const key = normalize(member.name);
		if (requireDistinctMembers && names.has(key)) {
			throw new BackupError(400, "백업 파일에 중복된 회원 이름이 있습니다: " + member.name);
		}
		names.add(key);
		for (const name of [member.name, ...member.nicknames]) {
			const alias = normalize(name);
			const owner = aliases.get(alias);
			if (requireDistinctMembers && owner && owner !== key) {
				throw new BackupError(
					400,
					"백업 파일에서 여러 회원이 같은 이름 또는 닉네임을 사용합니다: " + name,
				);
			}
			aliases.set(alias, key);
		}
	}
	for (const [label, ids] of [
		["라운드 기록", records.map((record) => record.id)],
		["팀 편성", teamPlans.map((plan) => plan.id)],
	] as const) {
		if (new Set(ids).size !== ids.length) {
			throw new BackupError(400, "백업 파일에 중복된 " + label + " ID가 있습니다.");
		}
	}
	return { version: 1, exportedAt: value.exportedAt, members, records, teamPlans };
}

const snapshotQuery = `SELECT
	(SELECT json_group_array(json_object('name', name, 'nicknames', json(nicknames_json), 'region', region, 'gender', gender, 'handicap', handicap, 'status', status)) FROM (SELECT * FROM members ORDER BY name)) AS members,
	(SELECT json_group_array(json_object('id', id, 'mode', mode, 'date', date, 'name', name, 'course', course, 'score', score)) FROM (SELECT * FROM round_records ORDER BY id)) AS records,
	(SELECT json_group_array(json_object('id', id, 'date', game_date, 'mode', mode, 'balanceHandicap', json(CASE WHEN balance_handicap = 1 THEN 'true' ELSE 'false' END), 'balanceGender', json(CASE WHEN balance_gender = 1 THEN 'true' ELSE 'false' END), 'handicapBalance', handicap_balance, 'genderBalance', gender_balance, 'teams', json(teams_json), 'revision', revision, 'createdAt', created_at, 'updatedAt', updated_at)) FROM (SELECT * FROM team_plans ORDER BY id)) AS teamPlans,
	(SELECT json_group_array(json_object('nameKey', name_key, 'name', name, 'nicknames', json(nicknames_json))) FROM (SELECT * FROM deleted_members ORDER BY name_key)) AS deletedMembers`;

async function readSnapshot(database: D1Database): Promise<Snapshot> {
	await seedInitialData(database);
	const snapshot = await database.prepare(snapshotQuery).first<Snapshot>();
	if (!snapshot) {
		throw new Error("공유 저장소 스냅샷을 읽을 수 없습니다.");
	}
	return snapshot;
}

function backupFromSnapshot(snapshot: Snapshot): Backup {
	const members: unknown = JSON.parse(snapshot.members);
	const records: unknown = JSON.parse(snapshot.records);
	const teamPlans: unknown = JSON.parse(snapshot.teamPlans);
	return parseBackup(
		{
			version: 1,
			exportedAt: new Date().toISOString(),
			members,
			records,
			teamPlans,
		},
		false,
	);
}

function deletedMembersFromSnapshot(snapshot: Snapshot): Array<DeletedMember> {
	const items: unknown = JSON.parse(snapshot.deletedMembers);
	if (!Array.isArray(items)) {
		throw new Error("삭제된 회원 정보를 읽을 수 없습니다.");
	}
	return items.map((item: unknown) => {
		if (
			!isObject(item) ||
			typeof item.nameKey !== "string" ||
			typeof item.name !== "string" ||
			!Array.isArray(item.nicknames) ||
			!item.nicknames.every(isNickname)
		) {
			throw new Error("삭제된 회원 정보가 올바르지 않습니다.");
		}
		return { nameKey: item.nameKey, name: item.name, nicknames: item.nicknames.filter(isNickname) };
	});
}

async function snapshotToken(snapshot: Snapshot): Promise<string> {
	const bytes = new TextEncoder().encode(JSON.stringify(snapshot));
	const digest = await crypto.subtle.digest("SHA-256", bytes);
	return Array.from(new Uint8Array(digest), (byte) => byte.toString(16).padStart(2, "0")).join("");
}

export async function exportBackup(database: D1Database): Promise<Backup> {
	return backupFromSnapshot(await readSnapshot(database));
}

function membersEqual(left: BackupMember, right: BackupMember): boolean {
	return (
		normalize(left.name) === normalize(right.name) &&
		left.region === right.region &&
		left.gender === right.gender &&
		left.handicap === right.handicap &&
		left.status === right.status &&
		JSON.stringify(left.nicknames.slice().sort()) === JSON.stringify(right.nicknames.slice().sort())
	);
}

function recordsEqual(left: BackupRecord, right: BackupRecord): boolean {
	return (
		left.mode === right.mode &&
		left.date === right.date &&
		left.name === right.name &&
		left.course === right.course &&
		left.score === right.score
	);
}

function plansEqual(left: TeamPlan, right: TeamPlan): boolean {
	return (
		left.date === right.date &&
		left.mode === right.mode &&
		left.balanceHandicap === right.balanceHandicap &&
		left.balanceGender === right.balanceGender &&
		left.handicapBalance === right.handicapBalance &&
		left.genderBalance === right.genderBalance &&
		JSON.stringify(left.teams) === JSON.stringify(right.teams)
	);
}

function findConflicts(
	backup: Backup,
	existing: Backup,
	deletedMembers: Array<DeletedMember>,
): Array<Conflict> {
	const conflicts: Array<Conflict> = [];
	const members = new Map<string, BackupMember>();
	const aliases = new Map<string, BackupMember>();
	for (const member of existing.members) {
		const key = normalize(member.name);
		if (members.has(key)) {
			throw new BackupError(
				409,
				"기존 회원의 이름이 중복되어 있습니다. 먼저 수정해 주세요: " + member.name,
			);
		}
		members.set(key, member);
		for (const name of [member.name, ...member.nicknames]) {
			const key = normalize(name);
			const owner = aliases.get(key);
			if (owner && normalize(owner.name) !== normalize(member.name)) {
				throw new BackupError(
					409,
					"기존 회원의 이름 또는 닉네임이 중복되어 있습니다. 먼저 수정해 주세요: " + name,
				);
			}
			aliases.set(key, member);
		}
	}
	for (const [index, member] of backup.members.entries()) {
		const key = normalize(member.name);
		const matched = members.get(key);
		const aliasOwner = aliases.get(key);
		const deletedOwner = deletedMembers.find(
			(deleted) =>
				deleted.nameKey !== key &&
				[deleted.name, ...deleted.nicknames].some((alias) => normalize(alias) === key),
		);
		if (!matched && deletedOwner) {
			throw new BackupError(
				409,
				"백업 회원 이름 '" +
					member.name +
					"'은(는) 삭제된 회원 '" +
					deletedOwner.name +
					"'의 기록에 사용 중입니다.",
			);
		}
		if (!matched && aliasOwner) {
			throw new BackupError(
				409,
				"백업 회원 이름 '" +
					member.name +
					"'이(가) 기존 회원 '" +
					aliasOwner.name +
					"'의 닉네임입니다. 기존 닉네임을 먼저 수정해 주세요.",
			);
		}
		if (!matched) {
			conflicts.push({
				key: "member:" + index,
				type: "member",
				incoming: member,
				existing: null,
				choices: ["skip", "add"],
			});
		} else if (!membersEqual(member, matched)) {
			conflicts.push({
				key: "member:" + index,
				type: "member",
				incoming: member,
				existing: matched,
				choices: ["skip", "overwrite"],
			});
		}
	}
	const incomingNames = new Set(backup.members.map((member) => normalize(member.name)));
	for (const [index, member] of existing.members.entries()) {
		if (!incomingNames.has(normalize(member.name))) {
			conflicts.push({
				key: "member-existing:" + index,
				type: "member",
				incoming: null,
				existing: member,
				choices: ["skip", "delete"],
			});
		}
	}
	const records = new Map(existing.records.map((record) => [record.id, record]));
	for (const [index, record] of backup.records.entries()) {
		const matched = records.get(record.id);
		if (matched && !recordsEqual(record, matched)) {
			conflicts.push({
				key: "record:" + index,
				type: "record",
				incoming: record,
				existing: matched,
				choices: ["skip", "overwrite", "add"],
			});
		}
	}
	const plans = new Map(existing.teamPlans.map((plan) => [plan.id, plan]));
	for (const [index, plan] of backup.teamPlans.entries()) {
		const matched = plans.get(plan.id);
		if (matched && !plansEqual(plan, matched)) {
			conflicts.push({
				key: "teamPlan:" + index,
				type: "teamPlan",
				incoming: plan,
				existing: matched,
				choices: ["skip", "overwrite", "add"],
			});
		}
	}
	return conflicts;
}

function makeImportPlan(
	backup: Backup,
	existing: Backup,
	conflicts: Array<Conflict>,
	decisions: unknown,
	previouslyDeleted: Array<DeletedMember>,
): ImportPlan {
	if (!isObject(decisions)) {
		throw new BackupError(400, "충돌 항목의 처리 방법을 선택해 주세요.");
	}
	const choices = new Map<string, Choice>();
	for (const conflict of conflicts) {
		const choice: unknown = Object.getOwnPropertyDescriptor(decisions, conflict.key)?.value;
		if (typeof choice !== "string" || !conflict.choices.some((allowed) => allowed === choice)) {
			throw new BackupError(400, "모든 충돌 항목의 처리 방법을 선택해 주세요.");
		}
		if (choice === "skip" || choice === "overwrite" || choice === "add" || choice === "delete") {
			choices.set(conflict.key, choice);
		}
	}
	const existingMembers = new Map(
		existing.members.map((member) => [normalize(member.name), member]),
	);
	const targetMembers = new Map(existingMembers);
	const deletedMembers = existing.members.flatMap((member, index) =>
		choices.get("member-existing:" + index) === "delete"
			? [{ name: member.name, nameKey: normalize(member.name), nicknames: member.nicknames }]
			: [],
	);
	const deletedKeys = new Set(deletedMembers.map((member) => member.nameKey));
	const reservedDeletedAliases = new Map<string, string>();
	const restoringKeys = new Set(
		backup.members.flatMap((member, index) =>
			choices.get("member:" + index) === "add" ? [normalize(member.name)] : [],
		),
	);
	for (const member of previouslyDeleted) {
		if (!restoringKeys.has(member.nameKey)) {
			for (const alias of [member.name, ...member.nicknames]) {
				reservedDeletedAliases.set(normalize(alias), member.name);
			}
		}
	}
	for (const member of existing.members) {
		if (!deletedKeys.has(normalize(member.name))) {
			continue;
		}
		targetMembers.delete(normalize(member.name));
		for (const alias of [member.name, ...member.nicknames]) {
			reservedDeletedAliases.set(normalize(alias), member.name);
		}
	}
	const selectedMembers: Array<BackupMember> = [];
	for (const [index, member] of backup.members.entries()) {
		const choice = choices.get("member:" + index);
		if (choice !== "overwrite" && choice !== "add") {
			continue;
		}
		const matched = existingMembers.get(normalize(member.name));
		const selected = {
			...member,
			name: matched ? matched.name : member.name,
			nicknames: [] as Array<string>,
		};
		selectedMembers.push(selected);
		targetMembers.set(normalize(selected.name), selected);
	}
	const owners = new Map<string, string>();
	for (const member of targetMembers.values()) {
		owners.set(normalize(member.name), normalize(member.name));
	}
	for (const member of targetMembers.values()) {
		for (const nickname of member.nicknames) {
			owners.set(normalize(nickname), normalize(member.name));
		}
	}
	const excludedNicknames: ImportPlan["excludedNicknames"] = [];
	for (const member of selectedMembers) {
		const incoming = backup.members.find((item) => normalize(item.name) === normalize(member.name));
		if (!incoming) {
			throw new Error("가져올 회원을 찾을 수 없습니다.");
		}
		const seen = new Set<string>();
		for (const nickname of incoming.nicknames) {
			const key = normalize(nickname);
			const owner = owners.get(key);
			const deletedOwner = reservedDeletedAliases.get(key);
			if (
				key === normalize(member.name) ||
				seen.has(key) ||
				deletedOwner ||
				(owner && owner !== normalize(member.name))
			) {
				const ownerMember = owner ? targetMembers.get(owner) : undefined;
				const reason =
					key === normalize(member.name)
						? "회원 이름과 중복"
						: seen.has(key)
							? "같은 회원의 닉네임이 중복"
							: (deletedOwner || (ownerMember ? ownerMember.name : "다른 회원")) +
								"의 이름·닉네임과 중복";
				excludedNicknames.push({ member: member.name, nickname, reason });
				continue;
			}
			seen.add(key);
			owners.set(key, normalize(member.name));
			member.nicknames.push(nickname);
		}
	}
	const sourceOwners = new Map<string, string>();
	const sourceMembers = new Map<string, BackupMember>();
	for (const member of backup.members) {
		sourceMembers.set(normalize(member.name), member);
		for (const alias of [member.name, ...member.nicknames]) {
			sourceOwners.set(normalize(alias), normalize(member.name));
		}
	}
	const existingOwners = new Map<string, { name: string }>();
	for (const member of existing.members) {
		for (const alias of [member.name, ...member.nicknames]) {
			existingOwners.set(normalize(alias), member);
		}
	}
	for (const member of previouslyDeleted) {
		if (restoringKeys.has(member.nameKey)) {
			for (const alias of [member.name, ...member.nicknames]) {
				if (!existingOwners.has(normalize(alias))) {
					existingOwners.set(normalize(alias), member);
				}
			}
		}
	}
	function resolveName(name: string): string {
		const key = normalize(name);
		const sourceOwner = sourceOwners.get(key);
		if (!sourceOwner) {
			const previousOwner = existingOwners.get(key);
			return previousOwner && owners.get(key) !== normalize(previousOwner.name)
				? previousOwner.name
				: name;
		}
		const target = targetMembers.get(sourceOwner);
		if (!target) {
			const source = sourceMembers.get(sourceOwner);
			if (!source) {
				throw new Error("가져온 기록의 회원을 찾을 수 없습니다.");
			}
			return source.name;
		}
		return owners.get(normalize(name)) === normalize(target.name) ? name : target.name;
	}
	const existingRecords = new Map(existing.records.map((record) => [record.id, record]));
	const unregisteredRecords: ImportPlan["unregisteredRecords"] = [];
	const records = backup.records.flatMap((record, index) => {
		const choice = choices.get("record:" + index);
		if (
			choice === "skip" ||
			(existingRecords.has(record.id) && choice !== "overwrite" && choice !== "add")
		) {
			return [];
		}
		const sourceOwner = sourceOwners.get(normalize(record.name));
		if (sourceOwner && !targetMembers.has(sourceOwner)) {
			unregisteredRecords.push({
				date: record.date,
				name: sourceMembers.get(sourceOwner)?.name || record.name,
				score: record.score,
				mode: record.mode,
			});
		}
		return [
			{
				...record,
				id: choice === "add" ? crypto.randomUUID() : record.id,
				name: resolveName(record.name),
			},
		];
	});
	const overwrittenRecordIds = new Set(records.map((record) => record.id));
	const relinkedRecords = existing.records.flatMap((record) => {
		const key = normalize(record.name);
		const previousOwner = existingOwners.get(key);
		if (
			!previousOwner ||
			(deletedKeys.has(normalize(previousOwner.name)) && key === normalize(previousOwner.name)) ||
			owners.get(key) === normalize(previousOwner.name) ||
			overwrittenRecordIds.has(record.id)
		) {
			return [];
		}
		return [{ id: record.id, from: record.name, name: previousOwner.name }];
	});
	const existingPlans = new Map(existing.teamPlans.map((plan) => [plan.id, plan]));
	const now = new Date().toISOString();
	const teamPlans = backup.teamPlans.flatMap((plan, index) => {
		const choice = choices.get("teamPlan:" + index);
		if (
			choice === "skip" ||
			(existingPlans.has(plan.id) && choice !== "overwrite" && choice !== "add")
		) {
			return [];
		}
		const previous = existingPlans.get(plan.id);
		const teams = parseTeamGroups(
			plan.teams.map((team) =>
				team.map((member) => ({ ...member, name: resolveName(member.name) })),
			),
		);
		if (!teams) {
			throw new BackupError(
				400,
				"회원 이름을 연결하면 팀 편성에 중복 회원이 생깁니다. 백업 내용을 확인해 주세요.",
			);
		}
		return [
			{
				...plan,
				id: choice === "add" ? crypto.randomUUID() : plan.id,
				teams,
				revision: choice === "overwrite" && previous ? previous.revision + 1 : 1,
				createdAt: choice === "overwrite" && previous ? previous.createdAt : plan.createdAt,
				updatedAt: now,
			},
		];
	});
	return {
		members: selectedMembers,
		records,
		teamPlans,
		excludedNicknames,
		relinkedRecords,
		deletedMembers,
		unregisteredRecords,
	};
}

export async function previewBackup(
	database: D1Database,
	value: unknown,
): Promise<{
	token: string;
	conflicts: Array<Conflict>;
	summary?: {
		members: number;
		records: number;
		teamPlans: number;
		excludedNicknames: ImportPlan["excludedNicknames"];
		relinkedRecords: ImportPlan["relinkedRecords"];
		deletedMembers: ImportPlan["deletedMembers"];
		unregisteredRecords: ImportPlan["unregisteredRecords"];
	};
}> {
	if (!isObject(value)) {
		throw new BackupError(400, "백업 파일이 필요합니다.");
	}
	const backup = parseBackup(value.backup);
	const snapshot = await readSnapshot(database);
	const token = await snapshotToken(snapshot);
	if (value.token !== undefined && value.token !== token) {
		throw new BackupError(
			409,
			"다른 기기에서 데이터가 변경되었습니다. 백업 파일을 다시 확인해 주세요.",
		);
	}
	const existing = backupFromSnapshot(snapshot);
	const deletedMembers = deletedMembersFromSnapshot(snapshot);
	const conflicts = findConflicts(backup, existing, deletedMembers);
	if (value.decisions === undefined) {
		return { token, conflicts };
	}
	const plan = makeImportPlan(backup, existing, conflicts, value.decisions, deletedMembers);
	return {
		token,
		conflicts,
		summary: {
			members: plan.members.length,
			records: plan.records.length,
			teamPlans: plan.teamPlans.length,
			excludedNicknames: plan.excludedNicknames,
			relinkedRecords: plan.relinkedRecords,
			deletedMembers: plan.deletedMembers,
			unregisteredRecords: plan.unregisteredRecords,
		},
	};
}

export async function importBackup(database: D1Database, value: unknown): Promise<void> {
	if (!isObject(value) || typeof value.token !== "string") {
		throw new BackupError(400, "백업 확인 결과가 필요합니다.");
	}
	const backup = parseBackup(value.backup);
	const snapshot = await readSnapshot(database);
	if ((await snapshotToken(snapshot)) !== value.token) {
		throw new BackupError(
			409,
			"다른 기기에서 데이터가 변경되었습니다. 백업 파일을 다시 확인해 주세요.",
		);
	}
	const existing = backupFromSnapshot(snapshot);
	const deletedMembers = deletedMembersFromSnapshot(snapshot);
	const plan = makeImportPlan(
		backup,
		existing,
		findConflicts(backup, existing, deletedMembers),
		value.decisions,
		deletedMembers,
	);
	const statements = [
		database
			.prepare(
				"INSERT INTO backup_import_guard (unchanged) SELECT CASE WHEN members = ? AND records = ? AND teamPlans = ? AND deletedMembers = ? THEN 1 ELSE 0 END FROM (" +
					snapshotQuery +
					")",
			)
			.bind(snapshot.members, snapshot.records, snapshot.teamPlans, snapshot.deletedMembers),
		database
			.prepare(
				"INSERT INTO deleted_members (name_key, name, nicknames_json) SELECT json_extract(value, '$.nameKey'), json_extract(value, '$.name'), json_extract(value, '$.nicknames') FROM json_each(?) WHERE true ON CONFLICT(name_key) DO UPDATE SET name = excluded.name, nicknames_json = excluded.nicknames_json",
			)
			.bind(JSON.stringify(plan.deletedMembers)),
		database
			.prepare(
				"DELETE FROM members WHERE name IN (SELECT json_extract(value, '$.name') FROM json_each(?))",
			)
			.bind(JSON.stringify(plan.deletedMembers)),
		database
			.prepare(
				"DELETE FROM deleted_members WHERE name_key IN (SELECT json_extract(value, '$.nameKey') FROM json_each(?))",
			)
			.bind(JSON.stringify(plan.members.map((member) => ({ nameKey: normalize(member.name) })))),
		database
			.prepare(
				"INSERT INTO members (name, nicknames_json, region, gender, handicap, status) SELECT json_extract(value, '$.name'), json_extract(value, '$.nicknames'), json_extract(value, '$.region'), json_extract(value, '$.gender'), json_extract(value, '$.handicap'), json_extract(value, '$.status') FROM json_each(?) WHERE true ON CONFLICT(name) DO UPDATE SET nicknames_json = excluded.nicknames_json, region = excluded.region, gender = excluded.gender, handicap = excluded.handicap, status = excluded.status",
			)
			.bind(JSON.stringify(plan.members)),
		database
			.prepare(
				"UPDATE round_records SET name = json_extract(changes.value, '$.name') FROM json_each(?) AS changes WHERE round_records.id = json_extract(changes.value, '$.id')",
			)
			.bind(JSON.stringify(plan.relinkedRecords)),
		database
			.prepare(
				"INSERT INTO round_records (id, mode, date, name, course, score) SELECT json_extract(value, '$.id'), json_extract(value, '$.mode'), json_extract(value, '$.date'), json_extract(value, '$.name'), json_extract(value, '$.course'), json_extract(value, '$.score') FROM json_each(?) WHERE true ON CONFLICT(id) DO UPDATE SET mode = excluded.mode, date = excluded.date, name = excluded.name, course = excluded.course, score = excluded.score",
			)
			.bind(JSON.stringify(plan.records)),
		database
			.prepare(
				"INSERT INTO team_plans (id, game_date, mode, balance_handicap, balance_gender, handicap_balance, gender_balance, teams_json, revision, created_at, updated_at) SELECT json_extract(value, '$.id'), json_extract(value, '$.date'), json_extract(value, '$.mode'), json_extract(value, '$.balanceHandicap'), json_extract(value, '$.balanceGender'), json_extract(value, '$.handicapBalance'), json_extract(value, '$.genderBalance'), json_extract(value, '$.teams'), json_extract(value, '$.revision'), json_extract(value, '$.createdAt'), json_extract(value, '$.updatedAt') FROM json_each(?) WHERE true ON CONFLICT(id) DO UPDATE SET game_date = excluded.game_date, mode = excluded.mode, balance_handicap = excluded.balance_handicap, balance_gender = excluded.balance_gender, handicap_balance = excluded.handicap_balance, gender_balance = excluded.gender_balance, teams_json = excluded.teams_json, revision = excluded.revision, created_at = excluded.created_at, updated_at = excluded.updated_at",
			)
			.bind(JSON.stringify(plan.teamPlans)),
		database.prepare("DELETE FROM backup_import_guard"),
	];
	try {
		await database.batch(statements);
	} catch (error) {
		if (error instanceof Error && error.message.includes("backup_snapshot_unchanged")) {
			throw new BackupError(
				409,
				"다른 기기에서 데이터가 변경되었습니다. 백업 파일을 다시 확인해 주세요.",
			);
		}
		throw error;
	}
}
