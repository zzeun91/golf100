import {
	createMember,
	createTeamPlan,
	deleteRecord,
	deleteTeamPlan,
	migrateLocalData,
	readRetiredMembers,
	readState,
	readTeamPlans,
	ReservedMemberError,
	saveMember,
	saveRecord,
	setMemberRetired,
	updateTeamPlan,
} from "./database";
import type {
	ClubMember,
	HandicapMode,
	MemberGender,
	RoundRecord,
	TeamPlanInput,
} from "./database";
import { parseTeamGroups } from "./team-builder";
import { BackupError, exportBackup, importBackup, previewBackup } from "./backup";

class ApiError extends Error {
	constructor(
		readonly status: number,
		message: string,
	) {
		super(message);
	}
}

type MigrationRequest = {
	mode: HandicapMode;
	records: Array<RoundRecord>;
	members: Array<ClubMember>;
	deletedRecordIds: Array<string>;
};

type SaveRecordRequest = {
	mode: HandicapMode;
	record: RoundRecord;
};

type MemberRetirementRequest = {
	name: string;
	retired: boolean;
};

type ParsedMember = {
	member: ClubMember;
	genderProvided: boolean;
	handicapProvided: boolean;
};

function jsonResponse(body: unknown, status = 200): Response {
	return new Response(JSON.stringify(body), {
		status,
		headers: {
			"Content-Type": "application/json; charset=utf-8",
			"Cache-Control": "no-store",
		},
	});
}

function isObject(value: unknown): value is object {
	return typeof value === "object" && value !== null && !Array.isArray(value);
}

function propertyDescriptor(value: object, key: string): PropertyDescriptor | undefined {
	return Object.getOwnPropertyDescriptor(value, key);
}

function parseMode(value: unknown): HandicapMode {
	if (value !== "screen" && value !== "field") {
		throw new ApiError(400, "mode는 screen 또는 field여야 합니다.");
	}
	return value;
}

function isDateKey(value: unknown): value is string {
	if (typeof value !== "string" || !/^\d{4}-\d{2}-\d{2}$/.test(value)) {
		return false;
	}
	const date = new Date(value + "T00:00:00.000Z");
	return Number.isFinite(date.getTime()) && date.toISOString().slice(0, 10) === value;
}

function parseRecord(value: unknown): RoundRecord {
	if (!isObject(value)) {
		throw new ApiError(400, "라운드 기록 형식이 올바르지 않습니다.");
	}
	const id: unknown = propertyDescriptor(value, "id")?.value;
	const date: unknown = propertyDescriptor(value, "date")?.value;
	const name: unknown = propertyDescriptor(value, "name")?.value;
	const score: unknown = propertyDescriptor(value, "score")?.value;
	const course: unknown = propertyDescriptor(value, "course")?.value;
	if (
		typeof id !== "string" ||
		id.length === 0 ||
		id.length > 100 ||
		!isDateKey(date) ||
		typeof name !== "string" ||
		name.trim().length === 0 ||
		name.length > 30 ||
		typeof score !== "number" ||
		!Number.isInteger(score) ||
		score < 40 ||
		score > 180 ||
		(course !== undefined && typeof course !== "string") ||
		(typeof course === "string" && course.length > 60)
	) {
		throw new ApiError(400, "라운드 기록 값이 유효하지 않습니다.");
	}
	return {
		id,
		date,
		name: name.trim(),
		course: typeof course === "string" ? course : "",
		score,
	};
}

function isValidNickname(value: unknown): value is string {
	return typeof value === "string" && value.trim().length > 0 && value.length <= 30;
}

function isMemberGender(value: unknown): value is MemberGender {
	return value === "male" || value === "female" || value === "unknown";
}

function parseMemberPayload(value: unknown): ParsedMember {
	if (!isObject(value)) {
		throw new ApiError(400, "회원 정보 형식이 올바르지 않습니다.");
	}
	const name: unknown = propertyDescriptor(value, "name")?.value;
	const rawNicknames: unknown = propertyDescriptor(value, "nicknames")?.value;
	const region: unknown = propertyDescriptor(value, "region")?.value;
	const gender: unknown = propertyDescriptor(value, "gender")?.value;
	const handicap: unknown = propertyDescriptor(value, "handicap")?.value;
	if (
		typeof name !== "string" ||
		name.trim().length === 0 ||
		name.length > 30 ||
		!Array.isArray(rawNicknames) ||
		rawNicknames.length > 50 ||
		!rawNicknames.every(isValidNickname) ||
		(region !== undefined && typeof region !== "string") ||
		(typeof region === "string" && region.length > 50) ||
		(gender !== undefined && !isMemberGender(gender)) ||
		(handicap !== undefined &&
			handicap !== null &&
			(typeof handicap !== "number" || !Number.isFinite(handicap)))
	) {
		throw new ApiError(400, "회원 정보 값이 유효하지 않습니다.");
	}
	const nicknames: Array<string> = [];
	for (const nickname of rawNicknames) {
		if (!isValidNickname(nickname)) {
			throw new ApiError(400, "닉네임 값이 유효하지 않습니다.");
		}
		nicknames.push(nickname);
	}
	return {
		member: {
			name: name.trim(),
			nicknames,
			region: typeof region === "string" ? region.trim() : "",
			gender: isMemberGender(gender) ? gender : "unknown",
			handicap: typeof handicap === "number" ? handicap : null,
		},
		genderProvided: gender !== undefined,
		handicapProvided: handicap !== undefined,
	};
}

function parseMember(value: unknown): ClubMember {
	return parseMemberPayload(value).member;
}

function parseMigrationRequest(value: unknown): MigrationRequest {
	if (!isObject(value)) {
		throw new ApiError(400, "이전 요청 형식이 올바르지 않습니다.");
	}
	const rawRecords: unknown = propertyDescriptor(value, "records")?.value;
	const rawMembers: unknown = propertyDescriptor(value, "members")?.value;
	const rawDeletedIds: unknown = propertyDescriptor(value, "deletedRecordIds")?.value;
	if (
		!Array.isArray(rawRecords) ||
		!Array.isArray(rawMembers) ||
		(rawDeletedIds !== undefined && !Array.isArray(rawDeletedIds))
	) {
		throw new ApiError(400, "이전할 기록과 회원 목록이 필요합니다.");
	}
	if (
		rawRecords.length > 5000 ||
		rawMembers.length > 500 ||
		(Array.isArray(rawDeletedIds) && rawDeletedIds.length > 5000)
	) {
		throw new ApiError(413, "이전할 데이터가 너무 많습니다.");
	}
	const deletedRecordIds: Array<string> = [];
	for (const id of Array.isArray(rawDeletedIds) ? rawDeletedIds : []) {
		if (typeof id !== "string" || id.length === 0 || id.length > 100) {
			throw new ApiError(400, "삭제된 기록 ID가 유효하지 않습니다.");
		}
		deletedRecordIds.push(id);
	}
	return {
		mode: parseMode(propertyDescriptor(value, "mode")?.value),
		records: rawRecords.map(parseRecord),
		members: rawMembers.map(parseMember),
		deletedRecordIds,
	};
}

function parseSaveRecordRequest(value: unknown): SaveRecordRequest {
	if (!isObject(value)) {
		throw new ApiError(400, "라운드 기록이 필요합니다.");
	}
	return {
		mode: parseMode(propertyDescriptor(value, "mode")?.value),
		record: parseRecord(propertyDescriptor(value, "record")?.value),
	};
}

function parseMemberRetirementRequest(value: unknown): MemberRetirementRequest {
	if (!isObject(value)) {
		throw new ApiError(400, "회원 탈퇴 상태 변경 요청이 필요합니다.");
	}
	const name: unknown = propertyDescriptor(value, "name")?.value;
	const retired: unknown = propertyDescriptor(value, "retired")?.value;
	if (
		typeof name !== "string" ||
		name.trim().length === 0 ||
		name.length > 30 ||
		typeof retired !== "boolean"
	) {
		throw new ApiError(400, "회원 탈퇴 상태 값이 유효하지 않습니다.");
	}
	return { name: name.trim(), retired };
}

function parseTeamPlan(value: unknown): TeamPlanInput {
	if (!isObject(value)) {
		throw new ApiError(400, "팀 편성 정보 형식이 올바르지 않습니다.");
	}
	const date: unknown = propertyDescriptor(value, "date")?.value;
	const balanceHandicap: unknown = propertyDescriptor(value, "balanceHandicap")?.value;
	const balanceGender: unknown = propertyDescriptor(value, "balanceGender")?.value;
	const handicapBalance: unknown =
		propertyDescriptor(value, "handicapBalance")?.value ?? (balanceHandicap ? "sum" : "none");
	const genderBalance: unknown =
		propertyDescriptor(value, "genderBalance")?.value ?? (balanceGender ? "balanced" : "none");
	const teams = parseTeamGroups(propertyDescriptor(value, "teams")?.value);
	if (
		!isDateKey(date) ||
		typeof balanceHandicap !== "boolean" ||
		typeof balanceGender !== "boolean" ||
		(handicapBalance !== "sum" && handicapBalance !== "average" && handicapBalance !== "none") ||
		(genderBalance !== "balanced" && genderBalance !== "grouped" && genderBalance !== "none") ||
		balanceHandicap !== (handicapBalance !== "none") ||
		balanceGender !== (genderBalance !== "none") ||
		!teams
	) {
		throw new ApiError(400, "팀 편성 정보 값이 유효하지 않습니다.");
	}
	return {
		date,
		mode: parseMode(propertyDescriptor(value, "mode")?.value),
		balanceHandicap,
		balanceGender,
		handicapBalance,
		genderBalance,
		teams,
	};
}

function parseTeamPlanIdentity(value: unknown): { id: string; revision: number } {
	if (!isObject(value)) {
		throw new ApiError(400, "팀 편성 정보 형식이 올바르지 않습니다.");
	}
	const id: unknown = propertyDescriptor(value, "id")?.value;
	const revision: unknown = propertyDescriptor(value, "revision")?.value;
	if (
		typeof id !== "string" ||
		!id ||
		id.length > 100 ||
		typeof revision !== "number" ||
		!Number.isSafeInteger(revision) ||
		revision < 1
	) {
		throw new ApiError(400, "팀 편성 ID 또는 수정 버전이 올바르지 않습니다.");
	}
	return { id, revision };
}

function parseTeamPlanUpdate(value: unknown): {
	id: string;
	revision: number;
	plan: TeamPlanInput;
} {
	return { ...parseTeamPlanIdentity(value), plan: parseTeamPlan(value) };
}

async function readJson<T>(request: Request, parse: (value: unknown) => T): Promise<T> {
	let value: unknown;
	try {
		value = await request.json();
	} catch {
		throw new ApiError(400, "요청 본문이 올바른 JSON이 아닙니다.");
	}
	return parse(value);
}

function methodNotAllowed(): Response {
	return jsonResponse({ error: "지원하지 않는 요청 방식입니다." }, 405);
}

export async function handleApiRequest(request: Request, database: D1Database): Promise<Response> {
	const url = new URL(request.url);
	try {
		if (url.pathname === "/api/backup") {
			if (request.method !== "GET") {
				return methodNotAllowed();
			}
			return jsonResponse(await exportBackup(database));
		}
		if (url.pathname === "/api/backup/preview" || url.pathname === "/api/backup/import") {
			if (request.method !== "POST") {
				return methodNotAllowed();
			}
			const body = await readJson(request, (value) => value);
			if (url.pathname === "/api/backup/preview") {
				return jsonResponse(await previewBackup(database, body));
			}
			await importBackup(database, body);
			return jsonResponse({ ok: true });
		}
		if (url.pathname === "/api/data") {
			if (request.method !== "GET") {
				return methodNotAllowed();
			}
			const mode = parseMode(url.searchParams.get("mode"));
			return jsonResponse(await readState(database, mode));
		}

		if (url.pathname === "/api/migrate") {
			if (request.method !== "POST") {
				return methodNotAllowed();
			}
			const migration = await readJson(request, parseMigrationRequest);
			await migrateLocalData(
				database,
				migration.mode,
				migration.records,
				migration.members,
				migration.deletedRecordIds,
			);
			return jsonResponse({ ok: true });
		}

		if (url.pathname === "/api/records") {
			if (request.method === "PUT") {
				const body = await readJson(request, parseSaveRecordRequest);
				if (!(await saveRecord(database, body.mode, body.record))) {
					throw new ApiError(409, "탈퇴 회원에게 새 라운드 기록을 추가할 수 없습니다.");
				}
				return jsonResponse({ ok: true });
			}
			if (request.method === "DELETE") {
				const mode = parseMode(url.searchParams.get("mode"));
				const id = url.searchParams.get("id");
				if (!id || id.length > 100) {
					throw new ApiError(400, "삭제할 기록 ID가 필요합니다.");
				}
				await deleteRecord(database, mode, id);
				return jsonResponse({ ok: true });
			}
			return methodNotAllowed();
		}

		if (url.pathname === "/api/members/retired") {
			if (request.method !== "GET") {
				return methodNotAllowed();
			}
			return jsonResponse(await readRetiredMembers(database));
		}

		if (url.pathname === "/api/members/retirement") {
			if (request.method !== "PATCH") {
				return methodNotAllowed();
			}
			const retirement = await readJson(request, parseMemberRetirementRequest);
			if (!(await setMemberRetired(database, retirement.name, retirement.retired))) {
				throw new ApiError(404, "회원을 찾을 수 없습니다.");
			}
			return jsonResponse({ ok: true });
		}

		if (url.pathname === "/api/members") {
			if (request.method === "POST") {
				const member = await readJson(request, parseMember);
				if (!(await createMember(database, member))) {
					throw new ApiError(409, "이미 사용 중인 회원 이름 또는 닉네임입니다.");
				}
				return jsonResponse({ ok: true }, 201);
			}
			if (request.method !== "PUT") {
				return methodNotAllowed();
			}
			const payload = await readJson(request, parseMemberPayload);
			if (
				!(await saveMember(
					database,
					payload.member,
					payload.genderProvided,
					payload.handicapProvided,
				))
			) {
				throw new ApiError(
					409,
					"삭제된 회원입니다. 다시 추가하려면 신규 회원 등록을 이용해 주세요.",
				);
			}
			return jsonResponse({ ok: true });
		}

		if (url.pathname === "/api/team-plans") {
			if (request.method === "GET") {
				return jsonResponse(await readTeamPlans(database));
			}
			if (request.method === "POST") {
				const plan = await readJson(request, parseTeamPlan);
				return jsonResponse(await createTeamPlan(database, plan), 201);
			}
			if (request.method === "PUT") {
				const { id, revision, plan } = await readJson(request, parseTeamPlanUpdate);
				const result = await updateTeamPlan(database, id, revision, plan);
				if (result === "missing") {
					throw new ApiError(404, "저장된 팀 편성을 찾을 수 없습니다.");
				}
				if (result === "conflict") {
					throw new ApiError(
						409,
						"다른 기기에서 팀 편성이 수정되었습니다. 다시 불러와 확인해 주세요.",
					);
				}
				return jsonResponse({ id, revision: revision + 1 });
			}
			if (request.method === "DELETE") {
				const { id, revision } = await readJson(request, parseTeamPlanIdentity);
				const result = await deleteTeamPlan(database, id, revision);
				if (result === "missing") {
					throw new ApiError(404, "저장된 팀 편성을 찾을 수 없습니다.");
				}
				if (result === "conflict") {
					throw new ApiError(
						409,
						"다른 기기에서 팀 편성이 수정되었습니다. 다시 불러와 확인해 주세요.",
					);
				}
				return jsonResponse({ ok: true });
			}
			return methodNotAllowed();
		}

		return jsonResponse({ error: "요청 경로를 찾을 수 없습니다." }, 404);
	} catch (error) {
		if (error instanceof ReservedMemberError) {
			return jsonResponse({ error: error.message }, 409);
		}
		if (error instanceof ApiError || error instanceof BackupError) {
			return jsonResponse({ error: error.message }, error.status);
		}
		console.error("D1 API request failed", error);
		return jsonResponse({ error: "공유 기록 저장소 요청에 실패했습니다." }, 500);
	}
}
