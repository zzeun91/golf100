import { env, exports } from "cloudflare:workers";
import { beforeEach, expect, it } from "vite-plus/test";
import { createXlsxWorkbook } from "../src/xlsx";

type ApiState = {
	records: Array<unknown>;
	members: Array<unknown>;
};

function parseApiState(value: unknown): ApiState {
	if (
		typeof value !== "object" ||
		value === null ||
		!("records" in value) ||
		!("members" in value)
	) {
		throw new Error("Invalid API response");
	}
	if (!Array.isArray(value.records) || !Array.isArray(value.members)) {
		throw new Error("Invalid API response");
	}
	return { records: value.records, members: value.members };
}

async function readApiState(response: Response): Promise<ApiState> {
	return parseApiState(await response.json());
}

beforeEach(async () => {
	await env.DB.prepare(
		"CREATE TABLE IF NOT EXISTS round_records (id TEXT PRIMARY KEY NOT NULL, mode TEXT NOT NULL CHECK (mode IN ('screen', 'field')), date TEXT NOT NULL, name TEXT NOT NULL, course TEXT NOT NULL DEFAULT '', score INTEGER NOT NULL CHECK (score BETWEEN 40 AND 180))",
	).run();
	await env.DB.prepare(
		"CREATE INDEX IF NOT EXISTS round_records_mode_date_name ON round_records (mode, date, name)",
	).run();
	await env.DB.prepare(
		"CREATE TABLE IF NOT EXISTS members (name TEXT PRIMARY KEY NOT NULL, nicknames_json TEXT NOT NULL DEFAULT '[]' CHECK (json_valid(nicknames_json)), region TEXT NOT NULL DEFAULT '', gender TEXT NOT NULL DEFAULT 'unknown' CHECK (gender IN ('male', 'female', 'unknown')), status TEXT NOT NULL DEFAULT 'active' CHECK (status IN ('active', 'retired')))",
	).run();
	await env.DB.prepare(
		"CREATE TABLE IF NOT EXISTS app_metadata (key TEXT PRIMARY KEY NOT NULL, value TEXT NOT NULL)",
	).run();
	await env.DB.prepare("DELETE FROM round_records").run();
	await env.DB.prepare("DELETE FROM members").run();
	await env.DB.prepare("DELETE FROM app_metadata").run();
});

it("serves the Korean screen-golf score tracker", async () => {
	const response = await exports.default.fetch("https://example.com/");
	expect(response.status).toBe(200);
	expect(response.headers.get("Content-Type")).toBe("text/html; charset=utf-8");
	const html = await response.text();
	expect(html).toContain('<html lang="ko">');
	expect(html).toContain("<title>내일은 깨백 | 회원 핸디</title>");
	expect(html).toContain('<time datetime="2026-12-29">최종 수정일: 2026. 12. 29.</time>');
	expect(html).toContain("<span>© 2026 내일은 깨백 은종진</span>");
	expect(html).toContain('<span id="brand-name">내일은 깨백</span>');
	expect(html).toContain('IS_TEAM_VIEW = pageParams.get("view") === "teams"');
	expect(html).toContain('pageParams.get("view") === "register"');
	expect(html).toContain('<h1 id="page-heading">나의 핸디는</h1>');
	expect(html).toContain('id="export-button"');
	expect(html).toContain("전체 기록 엑셀 다운로드");
	expect(html).toContain("클라우드에 저장 · 기기 간 공유");
	expect(html).toContain("synchronizeWithDatabase");
	expect(html).toContain('{ name: "스크린 핸디", rows: screenRows }');
	expect(html).toContain('{ name: "필드 핸디", rows: fieldRows }');
	expect(html).toContain('downloadLink.download = "내일은깨백_전체기록_"');
	expect(html).toContain('readExportRecords("screen")');
	expect(html).toContain('readExportRecords("field")');
	expect(html).toContain('"/api/records"');
	expect(html).toContain('"/api/members"');
	expect(html).toContain("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
	expect(html).toContain(
		'<p class="heading-sub" id="page-subtitle">회원별 평균타수와 라운드 기록을 확인해요</p>',
	);
	expect(html).toContain('<section class="member-page" id="member-page" aria-label="회원 핸디">');
	expect(html).toContain("<h4>회원 정보</h4>");
	expect(html).toContain('<form class="member-info-form" id="member-info-form" hidden>');
	expect(html).not.toContain("<h4>거주 지역</h4>");
	expect(html).toContain('id="member-region" maxlength="50" placeholder="예: 서울 송파구"');
	expect(html).toContain('id="member-gender"');
	expect(html).toContain('href="?view=teams" data-page-link="teams">팀 편성</a>');
	expect(html).not.toContain('data-page-link="register"');
	expect(html).toContain('id="team-page" hidden');
	expect(html).toContain('id="team-handicap-mode"');
	expect(html).toContain('id="team-attendee-search" type="search"');
	expect(html).toContain(
		'const searchText = normalizeName([member.name].concat(member.nicknames).join(" "));',
	);
	expect(html).toContain('id="balance-handicap" type="checkbox" checked');
	expect(html).toContain('id="balance-gender" type="checkbox" checked');
	expect(html).toContain('id="member-register-details"');
	expect(html).toContain('id="member-register-form"');
	expect(html).toContain('id="retired-member-details"');
	expect(html).toContain('id="retire-member-button"');
	expect(html).toContain('id="retired-member-list"');
	expect(html.indexOf('id="member-register-details"')).toBeGreaterThan(
		html.indexOf('<div class="member-management-grid">'),
	);
	expect(html).toContain("const createBalancedTeams =");
	expect(html).toContain("회원을 검색해 선택하면 닉네임을 확인하고 수정할 수 있습니다.");
	expect(html).toContain('<div class="member-filter-bar" aria-label="회원 목록 조건">');
	expect(html).toContain('<div class="member-period" aria-label="기간 설정">');
	expect(html).not.toContain('id="minimum-attendance"');
	expect(html).toContain('id="member-info-search" type="search"');
	expect(html).not.toContain('id="member-search"');
	expect(html.indexOf('<div class="member-filter-bar"')).toBeLessThan(
		html.indexOf('<div class="member-management-grid">'),
	);
	expect(html).not.toContain('id="managed-member-name"');
	expect(html).not.toContain("닉네임 추가");
	expect(html).toContain('data-nickname-index="');
	expect(html).toContain('typeof member.region !== "string"');
	expect(html).toContain('<div id="round-page" hidden>');
	expect(html).toContain(
		'href="?view=members" data-page-link="members" aria-current="page">회원 정보</a>',
	);
	expect(html).toContain(
		'href="?view=rounds&amp;mode=screen" data-page-link="screen">스크린 핸디</a>',
	);
	expect(html).toContain('href="?view=rounds&amp;mode=field" data-page-link="field">필드 핸디</a>');
	expect(html).toContain("const IS_MEMBER_VIEW =");
	expect(html).toContain("라운드 기록 추가");
	expect(html).not.toContain('id="add-button"');
	expect(html).toContain('id="date-add-button"');
	expect(html).toContain("오버파");
	expect(html).toContain("formatOverPar");
	expect(html).not.toContain("회원 관리</button>");
	expect(html).toContain("회원 핸디");
	expect(html).toContain("회원 목록");
	expect(html).toContain("평균타수 낮은 순 회원 목록");
	expect(html).toContain('formatTotalScore(item.average) + "타"');
	expect(html).toContain('"오버파 " + formatOverPar(item.average)');
	expect(html).toContain('data-member-period="all">전체 기간</button>');
	expect(html).toContain('data-member-period="month">최근 1개월</button>');
	expect(html).toContain('data-member-period="year" aria-pressed="true">최근 1년</button>');
	expect(html).toContain('let activeMemberPeriod = "year"');
	expect(html).toContain('id="member-period-start" type="date"');
	expect(html).toContain('id="member-period-end" type="date"');
	expect(html).toContain("item.rank = currentRank");
	expect(html).toContain('class="member-rank');
	expect(html).toContain(
		'rankLabel = item.rank === null ? "기록 없음" : "평균타수 " + item.rank + "위"',
	);
	expect(html).toContain("라운드 기록");
	expect(html).toContain("data-edit-round");
	expect(html).toContain("평균 타수");
	expect(html).toContain('const IS_FIELD_MODE = pageParams.get("mode") === "field"');
	expect(html).toContain('IS_FIELD_MODE ? "field-handicap-scores-v1" : "roundlog-scores-v1"');
	expect(html).toContain(
		'IS_FIELD_MODE ? "field-handicap-initial-data-version" : "roundlog-initial-data-version"',
	);
	expect(html).toContain("const INITIAL_RECORDS = IS_FIELD_MODE ? [] :");
	expect(html).toContain('const MEMBERS_STORAGE_KEY = "roundlog-members-v1"');
	expect(html).toContain('"name":"김상호","nicknames":["캐빈샘"]');
	expect(html).toContain('"name":"김상호","score":79,"course":"마이다스밸리청평"');
	expect(html).toContain("g-handicap-2026-12-28-v1");
});

it("stores shared screen and field records and member details in D1", async () => {
	const initialResponse = await exports.default.fetch(
		new Request("https://example.com/api/data?mode=screen"),
	);
	expect(initialResponse.status).toBe(200);
	const initialState = await readApiState(initialResponse);
	expect(initialState.records).toHaveLength(260);
	expect(initialState.members).toHaveLength(44);

	const record = {
		id: "test-shared-round",
		date: "2026-12-27",
		name: "테스트 회원",
		course: "테스트 골프장",
		score: 81,
	};
	const saveResponse = await exports.default.fetch(
		new Request("https://example.com/api/records", {
			method: "PUT",
			headers: { "Content-Type": "application/json" },
			body: JSON.stringify({ mode: "screen", record }),
		}),
	);
	expect(saveResponse.status).toBe(200);

	const memberResponse = await exports.default.fetch(
		new Request("https://example.com/api/members", {
			method: "PUT",
			headers: { "Content-Type": "application/json" },
			body: JSON.stringify({
				name: "테스트 회원",
				nicknames: ["테스트 별명"],
				region: "서울",
				gender: "female",
			}),
		}),
	);
	expect(memberResponse.status).toBe(200);

	const screenResponse = await exports.default.fetch(
		new Request("https://example.com/api/data?mode=screen"),
	);
	const screenState = await readApiState(screenResponse);
	expect(screenState.records).toContainEqual(record);
	expect(screenState.members).toContainEqual({
		name: "테스트 회원",
		nicknames: ["테스트 별명"],
		region: "서울",
		gender: "female",
	});

	const fieldResponse = await exports.default.fetch(
		new Request("https://example.com/api/data?mode=field"),
	);
	const fieldState = await readApiState(fieldResponse);
	expect(fieldState.records).toHaveLength(0);
	expect(fieldState.members).toContainEqual({
		name: "테스트 회원",
		nicknames: ["테스트 별명"],
		region: "서울",
		gender: "female",
	});

	const legacyMemberUpdate = await exports.default.fetch(
		new Request("https://example.com/api/members", {
			method: "PUT",
			headers: { "Content-Type": "application/json" },
			body: JSON.stringify({
				name: "테스트 회원",
				nicknames: ["테스트 별명"],
				region: "부산",
			}),
		}),
	);
	expect(legacyMemberUpdate.status).toBe(200);
	const updatedState = await readApiState(
		await exports.default.fetch(new Request("https://example.com/api/data?mode=screen")),
	);
	expect(updatedState.members).toContainEqual({
		name: "테스트 회원",
		nicknames: ["테스트 별명"],
		region: "부산",
		gender: "female",
	});

	const registrationResponse = await exports.default.fetch(
		new Request("https://example.com/api/members", {
			method: "POST",
			headers: { "Content-Type": "application/json" },
			body: JSON.stringify({
				name: "신규 회원",
				nicknames: [],
				region: "",
				gender: "unknown",
			}),
		}),
	);
	expect(registrationResponse.status).toBe(201);
	const duplicateResponse = await exports.default.fetch(
		new Request("https://example.com/api/members", {
			method: "POST",
			headers: { "Content-Type": "application/json" },
			body: JSON.stringify({
				name: "신규 회원",
				nicknames: [],
				region: "",
				gender: "unknown",
			}),
		}),
	);
	expect(duplicateResponse.status).toBe(409);

	const retirementResponse = await exports.default.fetch(
		new Request("https://example.com/api/members/retirement", {
			method: "PATCH",
			headers: { "Content-Type": "application/json" },
			body: JSON.stringify({ name: "테스트 회원", retired: true }),
		}),
	);
	expect(retirementResponse.status).toBe(200);

	const retiredState = await readApiState(
		await exports.default.fetch(new Request("https://example.com/api/data?mode=screen")),
	);
	expect(retiredState.members).not.toContainEqual(expect.objectContaining({ name: "테스트 회원" }));
	expect(retiredState.records).toContainEqual(record);
	const retiredMembersResponse = await exports.default.fetch(
		new Request("https://example.com/api/members/retired"),
	);
	expect(retiredMembersResponse.status).toBe(200);
	expect(await retiredMembersResponse.json()).toContainEqual({
		name: "테스트 회원",
		nicknames: ["테스트 별명"],
		region: "부산",
		gender: "female",
	});

	const blockedRetiredRecord = await exports.default.fetch(
		new Request("https://example.com/api/records", {
			method: "PUT",
			headers: { "Content-Type": "application/json" },
			body: JSON.stringify({
				mode: "screen",
				record: { ...record, id: "retired-member-new-round" },
			}),
		}),
	);
	expect(blockedRetiredRecord.status).toBe(409);

	const retainedHistoryEdit = await exports.default.fetch(
		new Request("https://example.com/api/records", {
			method: "PUT",
			headers: { "Content-Type": "application/json" },
			body: JSON.stringify({
				mode: "screen",
				record: { ...record, score: 80 },
			}),
		}),
	);
	expect(retainedHistoryEdit.status).toBe(200);

	const restoreResponse = await exports.default.fetch(
		new Request("https://example.com/api/members/retirement", {
			method: "PATCH",
			headers: { "Content-Type": "application/json" },
			body: JSON.stringify({ name: "테스트 회원", retired: false }),
		}),
	);
	expect(restoreResponse.status).toBe(200);
	const restoredState = await readApiState(
		await exports.default.fetch(new Request("https://example.com/api/data?mode=screen")),
	);
	expect(restoredState.members).toContainEqual({
		name: "테스트 회원",
		nicknames: ["테스트 별명"],
		region: "부산",
		gender: "female",
	});
	const noRetiredMembersResponse = await exports.default.fetch(
		new Request("https://example.com/api/members/retired"),
	);
	expect(await noRetiredMembersResponse.json()).toEqual([]);

	const deleteResponse = await exports.default.fetch(
		new Request("https://example.com/api/records?mode=screen&id=test-shared-round", {
			method: "DELETE",
		}),
	);
	expect(deleteResponse.status).toBe(200);
});

it("imports pre-existing browser records without duplicating them", async () => {
	const localRecord = {
		id: "legacy-screen-round",
		date: "2026-12-27",
		name: "이전 회원",
		course: "이전 골프장",
		score: 84,
	};
	const migrationRequest = () =>
		exports.default.fetch(
			new Request("https://example.com/api/migrate", {
				method: "POST",
				headers: { "Content-Type": "application/json" },
				body: JSON.stringify({
					mode: "screen",
					records: [localRecord],
					members: [{ name: "이전 회원", nicknames: ["이전 닉네임"], region: "서울" }],
					deletedRecordIds: [],
				}),
			}),
		);

	expect((await migrationRequest()).status).toBe(200);
	expect((await migrationRequest()).status).toBe(200);

	const stateResponse = await exports.default.fetch(
		new Request("https://example.com/api/data?mode=screen"),
	);
	const state = await readApiState(stateResponse);
	expect(state.records).toContainEqual(localRecord);
	expect(state.records).toHaveLength(261);
	expect(state.members).toContainEqual({
		name: "이전 회원",
		nicknames: ["이전 닉네임"],
		region: "서울",
		gender: "unknown",
	});
});

it("does not overwrite a newer D1 edit with a stale browser migration", async () => {
	const initialResponse = await exports.default.fetch(
		new Request("https://example.com/api/data?mode=screen"),
	);
	expect(initialResponse.status).toBe(200);

	const editedRecord = {
		id: "xlsx-2026-01-15-4-D",
		date: "2026-01-15",
		name: "김상호",
		course: "마이다스밸리청평",
		score: 85,
	};
	await exports.default.fetch(
		new Request("https://example.com/api/migrate", {
			method: "POST",
			headers: { "Content-Type": "application/json" },
			body: JSON.stringify({
				mode: "screen",
				records: [editedRecord],
				members: [],
				deletedRecordIds: [],
			}),
		}),
	);
	await exports.default.fetch(
		new Request("https://example.com/api/records", {
			method: "PUT",
			headers: { "Content-Type": "application/json" },
			body: JSON.stringify({
				mode: "screen",
				record: { ...editedRecord, score: 90 },
			}),
		}),
	);
	await exports.default.fetch(
		new Request("https://example.com/api/migrate", {
			method: "POST",
			headers: { "Content-Type": "application/json" },
			body: JSON.stringify({
				mode: "screen",
				records: [editedRecord],
				members: [],
				deletedRecordIds: [],
			}),
		}),
	);

	const stateResponse = await exports.default.fetch(
		new Request("https://example.com/api/data?mode=screen"),
	);
	const state = await readApiState(stateResponse);
	expect(state.records).toContainEqual({ ...editedRecord, score: 90 });
});

it("creates a valid XLSX package with separate screen and field worksheets", () => {
	const workbook = createXlsxWorkbook([
		{
			name: "스크린 핸디",
			rows: [
				["라운드 날짜", "회원명", "총타수"],
				["2026-06-08", "김&홍", 74],
			],
		},
		{
			name: "필드 핸디",
			rows: [["라운드 날짜", "회원명", "총타수"]],
		},
	]);
	const view = new DataView(workbook.buffer, workbook.byteOffset, workbook.byteLength);
	expect(view.getUint32(0, true)).toBe(0x04_03_4b_50);
	expect(view.getUint32(workbook.length - 22, true)).toBe(0x06_05_4b_50);

	const entries = new Map<string, string>();
	let offset = 0;
	while (view.getUint32(offset, true) === 0x04_03_4b_50) {
		const method = view.getUint16(offset + 8, true);
		const compressedSize = view.getUint32(offset + 18, true);
		const nameLength = view.getUint16(offset + 26, true);
		const extraLength = view.getUint16(offset + 28, true);
		const nameStart = offset + 30;
		const dataStart = nameStart + nameLength + extraLength;
		const name = new TextDecoder().decode(workbook.subarray(nameStart, nameStart + nameLength));
		expect(method).toBe(0);
		entries.set(
			name,
			new TextDecoder().decode(workbook.subarray(dataStart, dataStart + compressedSize)),
		);
		offset = dataStart + compressedSize;
	}

	expect(entries.get("xl/workbook.xml")).toContain('name="스크린 핸디"');
	expect(entries.get("xl/workbook.xml")).toContain('name="필드 핸디"');
	expect(entries.get("xl/worksheets/sheet1.xml")).toContain("김&amp;홍");
	expect(entries.get("xl/worksheets/sheet1.xml")).toContain("<v>74</v>");
	expect(entries.get("xl/worksheets/sheet2.xml")).toContain("라운드 날짜");
	expect(entries.get("[Content_Types].xml")).toContain("xl/worksheets/sheet2.xml");
});
