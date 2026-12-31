import { env, exports } from "cloudflare:workers";
import { beforeEach, expect, it } from "vite-plus/test";
import type { Backup } from "../src/backup";
import { createBackupWorkbook, createXlsxWorkbook } from "../src/xlsx";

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

function updateMemberHandicap(handicap: unknown): Promise<Response> {
	return exports.default.fetch(
		new Request("https://example.com/api/members", {
			method: "PUT",
			headers: { "Content-Type": "application/json" },
			body: JSON.stringify({ name: "핸디 회원", nicknames: [], handicap }),
		}),
	);
}

function teamPlanRequest(method: string, body: unknown): Request {
	return new Request("https://example.com/api/team-plans", {
		method,
		headers: { "Content-Type": "application/json" },
		body: JSON.stringify(body),
	});
}

function backupRequest(path: string, body: unknown): Request {
	return new Request("https://example.com/api/backup/" + path, {
		method: "POST",
		body: JSON.stringify(body),
	});
}

function workbookEntries(workbook: Uint8Array): Map<string, string> {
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
	return entries;
}

beforeEach(async () => {
	await env.DB.prepare(
		"CREATE TABLE IF NOT EXISTS round_records (id TEXT PRIMARY KEY NOT NULL, mode TEXT NOT NULL CHECK (mode IN ('screen', 'field')), date TEXT NOT NULL, name TEXT NOT NULL, course TEXT NOT NULL DEFAULT '', score INTEGER NOT NULL CHECK (score BETWEEN 40 AND 180))",
	).run();
	await env.DB.prepare(
		"CREATE INDEX IF NOT EXISTS round_records_mode_date_name ON round_records (mode, date, name)",
	).run();
	await env.DB.prepare(
		"CREATE TABLE IF NOT EXISTS members (name TEXT PRIMARY KEY NOT NULL, nicknames_json TEXT NOT NULL DEFAULT '[]' CHECK (json_valid(nicknames_json)), region TEXT NOT NULL DEFAULT '', gender TEXT NOT NULL DEFAULT 'unknown' CHECK (gender IN ('male', 'female', 'unknown')), status TEXT NOT NULL DEFAULT 'active' CHECK (status IN ('active', 'retired')), handicap REAL)",
	).run();
	await env.DB.prepare(
		"CREATE TABLE IF NOT EXISTS app_metadata (key TEXT PRIMARY KEY NOT NULL, value TEXT NOT NULL)",
	).run();
	await env.DB.prepare(
		"CREATE TABLE IF NOT EXISTS team_plans (id TEXT PRIMARY KEY NOT NULL, game_date TEXT NOT NULL, mode TEXT NOT NULL, balance_handicap INTEGER NOT NULL, balance_gender INTEGER NOT NULL, handicap_balance TEXT NOT NULL DEFAULT 'sum', gender_balance TEXT NOT NULL DEFAULT 'balanced', teams_json TEXT NOT NULL, revision INTEGER NOT NULL DEFAULT 1, created_at TEXT NOT NULL, updated_at TEXT NOT NULL)",
	).run();
	await env.DB.prepare(
		"CREATE TABLE IF NOT EXISTS backup_import_guard (unchanged INTEGER NOT NULL CONSTRAINT backup_snapshot_unchanged CHECK (unchanged = 1))",
	).run();
	await env.DB.prepare(
		"CREATE TABLE IF NOT EXISTS deleted_members (name_key TEXT PRIMARY KEY NOT NULL, name TEXT NOT NULL, nicknames_json TEXT NOT NULL DEFAULT '[]' CHECK (json_valid(nicknames_json)))",
	).run();
	await env.DB.prepare("DELETE FROM round_records").run();
	await env.DB.prepare("DELETE FROM members").run();
	await env.DB.prepare("DELETE FROM app_metadata").run();
	await env.DB.prepare("DELETE FROM team_plans").run();
	await env.DB.prepare("DELETE FROM backup_import_guard").run();
	await env.DB.prepare("DELETE FROM deleted_members").run();
});

it("backs up shared data and imports selected conflict resolutions atomically", async () => {
	await exports.default.fetch(
		new Request("https://example.com/api/members", {
			method: "POST",
			body: JSON.stringify({
				name: "백업 회원",
				nicknames: ["옛별명"],
				gender: "male",
				handicap: 4,
			}),
		}),
	);
	await exports.default.fetch(
		new Request("https://example.com/api/members", {
			method: "POST",
			body: JSON.stringify({ name: "기존 회원", nicknames: ["공통별명"] }),
		}),
	);
	const record = {
		id: "backup-record",
		date: "2026-12-30",
		name: "백업 회원",
		course: "",
		score: 90,
	};
	const recordAdd = { ...record, id: "backup-add", name: "옛별명" };
	for (const item of [record, recordAdd]) {
		await exports.default.fetch(
			new Request("https://example.com/api/records", {
				method: "PUT",
				body: JSON.stringify({ mode: "screen", record: item }),
			}),
		);
	}
	const teamResponse = await exports.default.fetch(
		teamPlanRequest("POST", {
			date: "2026-12-30",
			mode: "screen",
			balanceHandicap: true,
			balanceGender: true,
			handicapBalance: "average",
			genderBalance: "grouped",
			teams: [[{ name: "백업 회원", gender: "male", handicap: 4 }]],
		}),
	);
	const team: { id: string } = await teamResponse.json();
	const exported = await exports.default.fetch("https://example.com/api/backup");
	expect(exported.status).toBe(200);
	const backup: Backup = await exported.json();
	expect(backup.members).toContainEqual(
		expect.objectContaining({ name: "백업 회원", handicap: 4, status: "active" }),
	);
	expect(backup.records).toContainEqual({ ...record, mode: "screen" });
	expect(backup.teamPlans).toContainEqual(expect.objectContaining({ id: team.id }));
	backup.members = [
		{
			name: "백업 회원",
			nicknames: ["공통별명", "새별명"],
			region: "서울",
			gender: "female",
			handicap: 0,
			status: "retired",
		},
	];
	backup.records = [
		{ ...record, name: "공통별명", score: 80, mode: "field" },
		{ ...recordAdd, score: 81, mode: "screen" },
		{ ...record, id: "backup-new", name: "공통별명", mode: "screen" },
	];
	backup.teamPlans = backup.teamPlans
		.filter((plan) => plan.id === team.id)
		.map((plan) => ({ ...plan, date: "2026-12-29" }));
	const previewResponse = await exports.default.fetch(backupRequest("preview", { backup }));
	expect(previewResponse.status).toBe(200);
	const preview: { token: string; conflicts: Array<{ key: string }> } =
		await previewResponse.json();
	expect(preview.conflicts.map((item) => item.key)).toEqual(
		expect.arrayContaining(["member:0", "record:0", "record:1", "teamPlan:0"]),
	);
	expect(
		(
			await exports.default.fetch(
				backupRequest("import", { backup, token: preview.token, decisions: {} }),
			)
		).status,
	).toBe(400);
	const decisions = {
		...Object.fromEntries(preview.conflicts.map((item) => [item.key, "skip"])),
		"member:0": "overwrite",
		"record:0": "overwrite",
		"record:1": "add",
		"teamPlan:0": "add",
	};
	const confirmation = await exports.default.fetch(
		backupRequest("preview", { backup, token: preview.token, decisions }),
	);
	expect(confirmation.status).toBe(200);
	const summary: {
		summary: { excludedNicknames: Array<unknown>; relinkedRecords: Array<unknown> };
	} = await confirmation.json();
	expect(summary.summary.excludedNicknames).toContainEqual(
		expect.objectContaining({
			member: "백업 회원",
			nickname: "공통별명",
			reason: "기존 회원의 이름·닉네임과 중복",
		}),
	);
	expect(summary.summary.relinkedRecords).toContainEqual({
		id: "backup-add",
		from: "옛별명",
		name: "백업 회원",
	});
	expect(
		(
			await exports.default.fetch(
				backupRequest("import", { backup, token: preview.token, decisions }),
			)
		).status,
	).toBe(200);
	const result = await exports.default.fetch("https://example.com/api/backup");
	const after: typeof backup = await result.json();
	expect(after.members).toContainEqual({ ...backup.members[0], nicknames: ["새별명"] });
	expect(after.records).toContainEqual({ ...backup.records[0], name: "백업 회원" });
	expect(after.records).toContainEqual({ ...backup.records[2], name: "백업 회원" });
	expect(
		after.records.filter((item) => item.name === "백업 회원" && item.score === 81),
	).toHaveLength(1);
	expect(after.records).toContainEqual({ ...recordAdd, name: "백업 회원", mode: "screen" });
	expect(after.teamPlans).toHaveLength(2);
	expect(after.teamPlans).toEqual(
		expect.arrayContaining([
			expect.objectContaining({
				date: "2026-12-29",
				handicapBalance: "average",
				genderBalance: "grouped",
			}),
		]),
	);
	expect(
		(
			await exports.default.fetch(
				backupRequest("import", { backup, token: preview.token, decisions }),
			)
		).status,
	).toBe(409);
	const teamBackup = { ...backup, members: [], records: [] };
	const teamPreviewResponse = await exports.default.fetch(
		backupRequest("preview", { backup: teamBackup }),
	);
	const teamPreview: { token: string; conflicts: Array<{ key: string }> } =
		await teamPreviewResponse.json();
	expect(
		(
			await exports.default.fetch(
				backupRequest("import", {
					backup: teamBackup,
					token: teamPreview.token,
					decisions: {
						...Object.fromEntries(teamPreview.conflicts.map((item) => [item.key, "skip"])),
						"teamPlan:0": "overwrite",
					},
				}),
			)
		).status,
	).toBe(200);
	const teamPlans: Array<unknown> = await (
		await exports.default.fetch("https://example.com/api/team-plans")
	).json();
	expect(teamPlans).toContainEqual(expect.objectContaining({ id: team.id, revision: 2 }));
	expect(
		(await exports.default.fetch(teamPlanRequest("PUT", { ...backup.teamPlans[0], revision: 1 })))
			.status,
	).toBe(409);
});

it("compares members, preserves history on deletion, and prevents stale member resurrection", async () => {
	for (const member of [
		{ name: "삭제 대상", nicknames: ["삭제 별명"] },
		{ name: "유지 대상", nicknames: [] },
		{ name: "변경 대상", nicknames: ["기존 별명"] },
		{ name: "동일 회원", nicknames: ["첫 별명", "둘째 별명"] },
	]) {
		const response = await exports.default.fetch(
			new Request("https://example.com/api/members", {
				method: "POST",
				body: JSON.stringify(member),
			}),
		);
		expect(response.status).toBe(201);
	}
	const record = {
		id: "preserved-record",
		date: "2026-12-30",
		name: "삭제 별명",
		course: "",
		score: 88,
	};
	expect(
		(
			await exports.default.fetch(
				new Request("https://example.com/api/records", {
					method: "PUT",
					body: JSON.stringify({ mode: "screen", record }),
				}),
			)
		).status,
	).toBe(200);
	const teamResponse = await exports.default.fetch(
		teamPlanRequest("POST", {
			date: "2026-12-30",
			mode: "screen",
			balanceHandicap: false,
			balanceGender: false,
			teams: [[{ name: "삭제 대상", gender: "unknown", handicap: null }]],
		}),
	);
	expect(teamResponse.status).toBe(201);
	const original: Backup = await (
		await exports.default.fetch("https://example.com/api/backup")
	).json();
	const identicalPreview: { conflicts: Array<unknown> } = await (
		await exports.default.fetch(backupRequest("preview", { backup: original }))
	).json();
	expect(identicalPreview.conflicts).toEqual([]);
	const reordered: Backup = {
		...original,
		members: original.members.map((member) =>
			member.name === "동일 회원"
				? { ...member, nicknames: [...member.nicknames].reverse() }
				: member,
		),
	};
	const reorderedPreview: { token: string; conflicts: Array<unknown> } = await (
		await exports.default.fetch(backupRequest("preview", { backup: reordered }))
	).json();
	expect(reorderedPreview.conflicts).toEqual([]);
	const noChanges: { summary: { members: number; records: number; teamPlans: number } } = await (
		await exports.default.fetch(
			backupRequest("preview", { backup: reordered, token: reorderedPreview.token, decisions: {} }),
		)
	).json();
	expect(noChanges.summary).toMatchObject({ members: 0, records: 0, teamPlans: 0 });
	expect(
		(
			await exports.default.fetch(
				backupRequest("import", {
					backup: reordered,
					token: reorderedPreview.token,
					decisions: {},
				}),
			)
		).status,
	).toBe(200);
	const noChangesAfter: Backup = await (
		await exports.default.fetch("https://example.com/api/backup")
	).json();
	expect(noChangesAfter.members).toEqual(original.members);
	expect(noChangesAfter.records).toEqual(original.records);
	expect(noChangesAfter.teamPlans).toEqual(original.teamPlans);

	const backup: Backup = {
		...original,
		members: original.members
			.filter((member) => member.name !== "삭제 대상" && member.name !== "유지 대상")
			.map((member) =>
				member.name === "변경 대상"
					? { ...member, nicknames: ["삭제 별명"], region: "서울" }
					: member,
			),
		records: [
			...original.records,
			{
				id: "incoming-record",
				date: "2026-12-31",
				name: "신규 별명",
				course: "",
				score: 81,
				mode: "field",
			},
		],
	};
	backup.members.push({
		name: "신규 회원",
		nicknames: ["신규 별명"],
		region: "",
		gender: "unknown",
		handicap: 5,
		status: "active",
	});
	type MemberConflict = {
		key: string;
		type: string;
		existing: { name: string } | null;
		incoming: { name: string } | null;
		choices: Array<string>;
	};
	const previewResponse = await exports.default.fetch(backupRequest("preview", { backup }));
	expect(previewResponse.status).toBe(200);
	const preview: { token: string; conflicts: Array<MemberConflict> } = await previewResponse.json();
	expect(preview.conflicts).toHaveLength(4);
	const deleted = preview.conflicts.find((item) => item.existing?.name === "삭제 대상");
	const kept = preview.conflicts.find((item) => item.existing?.name === "유지 대상");
	const changed = preview.conflicts.find((item) => item.incoming?.name === "변경 대상");
	const added = preview.conflicts.find((item) => item.incoming?.name === "신규 회원");
	expect(deleted).toMatchObject({ incoming: null, choices: ["skip", "delete"] });
	expect(kept).toMatchObject({ incoming: null });
	expect(changed).toMatchObject({ choices: ["skip", "overwrite"] });
	expect(added).toMatchObject({ existing: null, choices: ["skip", "add"] });
	if (!deleted || !kept || !changed || !added) {
		throw new Error("Missing member conflicts");
	}
	const decisions = {
		[deleted.key]: "delete",
		[kept.key]: "skip",
		[changed.key]: "overwrite",
		[added.key]: "skip",
	};
	expect(
		(
			await exports.default.fetch(
				backupRequest("import", {
					backup,
					token: preview.token,
					decisions: { ...decisions, [added.key]: "delete" },
				}),
			)
		).status,
	).toBe(400);
	expect(
		(
			await exports.default.fetch(
				backupRequest("import", { backup, token: preview.token, decisions: {} }),
			)
		).status,
	).toBe(400);
	const reviewResponse = await exports.default.fetch(
		backupRequest("preview", { backup, token: preview.token, decisions }),
	);
	expect(reviewResponse.status).toBe(200);
	const review: {
		summary: {
			deletedMembers: Array<{ name: string }>;
			unregisteredRecords: Array<{ name: string }>;
			excludedNicknames: Array<{ nickname: string }>;
			relinkedRecords: Array<{ id: string; name: string }>;
		};
	} = await reviewResponse.json();
	expect(review.summary.deletedMembers).toEqual([expect.objectContaining({ name: "삭제 대상" })]);
	expect(review.summary.relinkedRecords).toContainEqual(
		expect.objectContaining({ id: record.id, name: "삭제 대상" }),
	);
	expect(review.summary.unregisteredRecords).toEqual([
		expect.objectContaining({ name: "신규 회원" }),
	]);
	expect(review.summary.excludedNicknames).toEqual([
		expect.objectContaining({ nickname: "삭제 별명" }),
	]);
	expect(
		(
			await exports.default.fetch(
				backupRequest("import", { backup, token: preview.token, decisions }),
			)
		).status,
	).toBe(200);
	let after: Backup = await (await exports.default.fetch("https://example.com/api/backup")).json();
	expect(after.members.map((member) => member.name)).not.toContain("삭제 대상");
	expect(after.members.map((member) => member.name)).toContain("유지 대상");
	expect(after.members.map((member) => member.name)).not.toContain("신규 회원");
	expect(after.members.find((member) => member.name === "변경 대상")).toMatchObject({
		region: "서울",
		nicknames: [],
	});
	expect(after.records).toContainEqual({ ...record, name: "삭제 대상", mode: "screen" });
	expect(after.records).toContainEqual({ ...backup.records.at(-1), name: "신규 회원" });
	expect(after.teamPlans).toEqual(original.teamPlans);

	expect(
		(
			await exports.default.fetch(
				new Request("https://example.com/api/migrate", {
					method: "POST",
					body: JSON.stringify({
						mode: "screen",
						records: [],
						members: [{ name: "삭제 대상", nicknames: ["삭제 별명"] }],
						deletedRecordIds: [],
					}),
				}),
			)
		).status,
	).toBe(200);
	expect(
		(
			await exports.default.fetch(
				new Request("https://example.com/api/members", {
					method: "PUT",
					body: JSON.stringify({ name: "삭제 대상", nicknames: [] }),
				}),
			)
		).status,
	).toBe(409);
	expect(
		(
			await exports.default.fetch(
				new Request("https://example.com/api/members", {
					method: "POST",
					body: JSON.stringify({ name: "다른 회원", nicknames: ["삭제 별명"] }),
				}),
			)
		).status,
	).toBe(409);
	expect(
		(
			await exports.default.fetch(
				new Request("https://example.com/api/members", {
					method: "PUT",
					body: JSON.stringify({ name: "변경 대상", nicknames: ["삭제 대상"] }),
				}),
			)
		).status,
	).toBe(409);
	after = await (await exports.default.fetch("https://example.com/api/backup")).json();
	expect(after.members.map((member) => member.name)).not.toContain("삭제 대상");

	const secondPreview: { token: string; conflicts: Array<MemberConflict> } = await (
		await exports.default.fetch(backupRequest("preview", { backup }))
	).json();
	const secondAdded = secondPreview.conflicts.find((item) => item.incoming?.name === "신규 회원");
	if (!secondAdded) {
		throw new Error("Missing new member conflict");
	}
	const secondDecisions = Object.fromEntries(
		secondPreview.conflicts.map((item) => [
			item.key,
			item.key === secondAdded.key
				? "add"
				: item.incoming?.name === "변경 대상"
					? "overwrite"
					: "skip",
		]),
	);
	const secondReview: { summary: { excludedNicknames: Array<{ nickname: string }> } } = await (
		await exports.default.fetch(
			backupRequest("preview", { backup, token: secondPreview.token, decisions: secondDecisions }),
		)
	).json();
	expect(secondReview.summary.excludedNicknames).toEqual([
		expect.objectContaining({ nickname: "삭제 별명" }),
	]);
	expect(
		(
			await exports.default.fetch(
				backupRequest("import", { backup, token: secondPreview.token, decisions: secondDecisions }),
			)
		).status,
	).toBe(200);
	after = await (await exports.default.fetch("https://example.com/api/backup")).json();
	expect(after.members).toContainEqual(expect.objectContaining({ name: "신규 회원", handicap: 5 }));
	expect(
		(
			await exports.default.fetch(
				new Request("https://example.com/api/members", {
					method: "POST",
					body: JSON.stringify({ name: "삭제 대상", nicknames: [] }),
				}),
			)
		).status,
	).toBe(201);
	after = await (await exports.default.fetch("https://example.com/api/backup")).json();
	expect(after.records).toContainEqual({ ...record, name: "삭제 대상", mode: "screen" });
});

it("keeps deleted initial members deleted on reseeding and preserves history when restored from backup", async () => {
	let original: Backup = await (
		await exports.default.fetch("https://example.com/api/backup")
	).json();
	const member = original.members.find((item) => item.nicknames.length > 0);
	if (!member) {
		throw new Error("Missing initial member with a nickname");
	}
	const record = {
		id: "seed-restore-record",
		date: "2026-12-30",
		name: member.nicknames[0],
		course: "",
		score: 85,
	};
	expect(
		(
			await exports.default.fetch(
				new Request("https://example.com/api/records", {
					method: "PUT",
					body: JSON.stringify({ mode: "screen", record }),
				}),
			)
		).status,
	).toBe(200);
	original = await (await exports.default.fetch("https://example.com/api/backup")).json();
	const withoutMember = {
		...original,
		members: original.members.filter((item) => item.name !== member.name),
	};
	type Preview = { token: string; conflicts: Array<{ key: string }> };
	const deletion: Preview = await (
		await exports.default.fetch(backupRequest("preview", { backup: withoutMember }))
	).json();
	expect(deletion.conflicts).toHaveLength(1);
	expect(
		(
			await exports.default.fetch(
				backupRequest("import", {
					backup: withoutMember,
					token: deletion.token,
					decisions: { [deletion.conflicts[0].key]: "delete" },
				}),
			)
		).status,
	).toBe(200);
	await env.DB.prepare("DELETE FROM app_metadata").run();
	const afterReseed: Backup = await (
		await exports.default.fetch("https://example.com/api/backup")
	).json();
	expect(afterReseed.members.map((item) => item.name)).not.toContain(member.name);
	expect(afterReseed.records).toContainEqual({ ...record, name: member.name, mode: "screen" });

	const restore = {
		...original,
		members: original.members.map((item) =>
			item.name === member.name ? { ...item, nicknames: [] } : item,
		),
	};
	const restorePreview: Preview = await (
		await exports.default.fetch(backupRequest("preview", { backup: restore }))
	).json();
	const restoreMember = restorePreview.conflicts.find((item) => item.key.startsWith("member:"));
	if (!restoreMember) {
		throw new Error("Missing deleted member in restore preview");
	}
	const decisions = Object.fromEntries(
		restorePreview.conflicts.map((item) => [
			item.key,
			item.key === restoreMember.key ? "add" : "skip",
		]),
	);
	const review: { summary: { relinkedRecords: Array<{ id: string; name: string }> } } = await (
		await exports.default.fetch(
			backupRequest("preview", { backup: restore, token: restorePreview.token, decisions }),
		)
	).json();
	expect(review.summary.relinkedRecords).not.toContainEqual(
		expect.objectContaining({ id: record.id, name: member.name }),
	);
	expect(
		(
			await exports.default.fetch(
				backupRequest("import", { backup: restore, token: restorePreview.token, decisions }),
			)
		).status,
	).toBe(200);
	const restored: Backup = await (
		await exports.default.fetch("https://example.com/api/backup")
	).json();
	expect(restored.records).toContainEqual({ ...record, name: member.name, mode: "screen" });
	expect(restored.members).toContainEqual(
		expect.objectContaining({ name: member.name, nicknames: [] }),
	);
});

it("saves multiple dated team plans, updates moves and rejects stale edits", async () => {
	const memberA = { name: "회원 A", gender: "male", handicap: 12.5 };
	const memberB = { name: "회원 B", gender: "female", handicap: null };
	const plan = {
		date: "2026-12-31",
		mode: "screen",
		balanceHandicap: true,
		balanceGender: true,
		handicapBalance: "average",
		genderBalance: "grouped",
		teams: [[memberA], [memberB]],
	};
	const first = await exports.default.fetch(teamPlanRequest("POST", plan));
	expect(first.status).toBe(201);
	const saved: { id: string; revision: number } = await first.json();
	const second = await exports.default.fetch(teamPlanRequest("POST", plan));
	expect(second.status).toBe(201);
	const other: { id: string } = await second.json();
	expect(other.id).not.toBe(saved.id);
	const moved = {
		...plan,
		id: saved.id,
		revision: saved.revision,
		date: "2027-01-01",
		handicapBalance: "average",
		genderBalance: "grouped",
		teams: [[], [memberA, memberB]],
	};
	expect((await exports.default.fetch(teamPlanRequest("PUT", moved))).status).toBe(200);
	expect((await exports.default.fetch(teamPlanRequest("PUT", moved))).status).toBe(409);
	expect(
		(await exports.default.fetch(teamPlanRequest("PUT", { ...moved, id: "missing" }))).status,
	).toBe(404);
	const list = await exports.default.fetch("https://example.com/api/team-plans");
	const plans: Array<unknown> = await list.json();
	expect(plans).toHaveLength(2);
	expect(plans).toContainEqual(
		expect.objectContaining({
			id: saved.id,
			revision: 2,
			date: "2027-01-01",
			teams: [[], [memberA, memberB]],
		}),
	);
	expect(plans).toContainEqual(
		expect.objectContaining({ id: other.id, date: "2026-12-31", teams: plan.teams }),
	);
	expect(
		(await exports.default.fetch(teamPlanRequest("POST", { ...plan, date: "2026-02-30" }))).status,
	).toBe(400);
	expect(
		(
			await exports.default.fetch(
				teamPlanRequest("POST", { ...plan, teams: [[memberA], [memberA]] }),
			)
		).status,
	).toBe(400);
	expect(
		(await exports.default.fetch(teamPlanRequest("POST", { ...plan, teams: [[], []] }))).status,
	).toBe(400);
	expect(
		(await exports.default.fetch(teamPlanRequest("POST", { ...plan, genderBalance: "invalid" })))
			.status,
	).toBe(400);
});

it("deletes only the selected saved team plan and rejects stale or invalid revisions", async () => {
	const plan = {
		date: "2026-12-31",
		mode: "screen",
		balanceHandicap: false,
		balanceGender: false,
		teams: [[{ name: "회원 A", gender: "male", handicap: 4 }]],
	};
	const first: { id: string; revision: number } = await (
		await exports.default.fetch(teamPlanRequest("POST", plan))
	).json();
	const second: { id: string } = await (
		await exports.default.fetch(teamPlanRequest("POST", plan))
	).json();
	expect((await exports.default.fetch(teamPlanRequest("PUT", { ...plan, ...first }))).status).toBe(
		200,
	);
	const before: Backup = await (
		await exports.default.fetch("https://example.com/api/backup")
	).json();

	expect((await exports.default.fetch(teamPlanRequest("DELETE", { id: first.id }))).status).toBe(
		400,
	);
	expect(
		(await exports.default.fetch(teamPlanRequest("DELETE", { id: first.id, revision: 1.5 })))
			.status,
	).toBe(400);
	expect(
		(await exports.default.fetch(teamPlanRequest("DELETE", { id: first.id, revision: 1 }))).status,
	).toBe(409);
	expect(
		(await exports.default.fetch(teamPlanRequest("DELETE", { id: "missing", revision: 1 }))).status,
	).toBe(404);
	expect(
		(await exports.default.fetch(teamPlanRequest("DELETE", { id: first.id, revision: 2 }))).status,
	).toBe(200);
	expect(
		(await exports.default.fetch(teamPlanRequest("DELETE", { id: first.id, revision: 2 }))).status,
	).toBe(404);

	const after: Backup = await (
		await exports.default.fetch("https://example.com/api/backup")
	).json();
	expect(after.members).toEqual(before.members);
	expect(after.records).toEqual(before.records);
	expect(after.teamPlans).toEqual(before.teamPlans.filter((item) => item.id === second.id));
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
	expect(html).not.toContain('id="export-button"');
	expect(html).toContain("데이터 백업 및 가져오기");
	expect(html).toContain('id="download-backup-xlsx"');
	expect(html).toContain("클라우드에 저장 · 기기 간 공유");
	expect(html).toContain("synchronizeWithDatabase");
	expect(html).toContain('link.download = "내일은깨백_백업_"');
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
	expect(html).toContain('id="member-handicap" type="number"');
	expect(html).toContain('id="new-member-handicap" type="number"');
	expect(html).toContain('href="?view=teams" data-page-link="teams">팀 편성</a>');
	expect(html).not.toContain('data-page-link="register"');
	expect(html).toContain('id="team-page" hidden');
	expect(html).toContain('id="team-handicap-mode"');
	expect(html).toContain('id="team-attendee-search" type="search"');
	expect(html).toContain(
		'const searchText = normalizeName([member.name].concat(member.nicknames).join(" "));',
	);
	expect(html).toContain('id="balance-handicap"');
	expect(html).toContain('id="balance-gender"');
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
				handicap: 12.5,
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
		handicap: 12.5,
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
		handicap: 12.5,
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
		handicap: 12.5,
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
				handicap: 0,
			}),
		}),
	);
	expect(registrationResponse.status).toBe(201);
	const registeredState = await readApiState(
		await exports.default.fetch(new Request("https://example.com/api/data?mode=screen")),
	);
	expect(registeredState.members).toContainEqual({
		name: "신규 회원",
		nicknames: [],
		region: "",
		gender: "unknown",
		handicap: 0,
	});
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
		handicap: 12.5,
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
		handicap: 12.5,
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
		handicap: null,
	});
});

it("validates and clears a member's self-reported handicap", async () => {
	expect((await updateMemberHandicap(-2.5)).status).toBe(200);
	expect((await updateMemberHandicap("12")).status).toBe(400);
	let state = await readApiState(
		await exports.default.fetch("https://example.com/api/data?mode=screen"),
	);
	expect(state.members).toContainEqual({
		name: "핸디 회원",
		nicknames: [],
		region: "",
		gender: "unknown",
		handicap: -2.5,
	});
	expect((await updateMemberHandicap(null)).status).toBe(200);
	state = await readApiState(
		await exports.default.fetch("https://example.com/api/data?mode=screen"),
	);
	expect(state.members).toContainEqual({
		name: "핸디 회원",
		nicknames: [],
		region: "",
		gender: "unknown",
		handicap: null,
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
	const entries = workbookEntries(workbook);

	expect(entries.get("xl/workbook.xml")).toContain('name="스크린 핸디"');
	expect(entries.get("xl/workbook.xml")).toContain('name="필드 핸디"');
	expect(entries.get("xl/worksheets/sheet1.xml")).toContain("김&amp;홍");
	expect(entries.get("xl/worksheets/sheet1.xml")).toContain("<v>74</v>");
	expect(entries.get("xl/worksheets/sheet2.xml")).toContain("라운드 날짜");
	expect(entries.get("[Content_Types].xml")).toContain("xl/worksheets/sheet2.xml");
});

it("exports every backup category and empty teams to separate Excel sheets", () => {
	const backup: Backup = {
		version: 1,
		exportedAt: "2026-01-01T00:00:00.000Z",
		members: [
			{
				name: "퇴직 회원",
				nicknames: ["별명"],
				region: "서울",
				gender: "female",
				handicap: 0,
				status: "retired",
			},
		],
		records: [
			{
				id: "screen-id",
				mode: "screen",
				date: "2026-01-01",
				name: "별명",
				course: "스크린장",
				score: 80,
			},
			{
				id: "field-id",
				mode: "field",
				date: "2026-01-02",
				name: "퇴직 회원",
				course: "필드장",
				score: 90,
			},
		],
		teamPlans: [
			{
				id: "team-id",
				date: "2026-01-03",
				mode: "screen",
				balanceHandicap: true,
				balanceGender: false,
				handicapBalance: "sum",
				genderBalance: "none",
				revision: 3,
				createdAt: "2026-01-01T00:00:00.000Z",
				updatedAt: "2026-01-02T00:00:00.000Z",
				teams: [[{ name: "퇴직 회원", gender: "female", handicap: 0 }], []],
			},
		],
	};
	const entries = workbookEntries(createBackupWorkbook(backup));
	for (const name of ["회원", "스크린 기록", "필드 기록", "팀 편성", "팀 구성"]) {
		expect(entries.get("xl/workbook.xml")).toContain('name="' + name + '"');
	}
	expect(entries.get("xl/worksheets/sheet1.xml")).toContain("탈퇴");
	expect(entries.get("xl/worksheets/sheet1.xml")).toContain("<v>0</v>");
	expect(entries.get("xl/worksheets/sheet2.xml")).toContain("screen-id");
	expect(entries.get("xl/worksheets/sheet2.xml")).toContain("퇴직 회원");
	expect(entries.get("xl/worksheets/sheet2.xml")).toContain("별명");
	expect(entries.get("xl/worksheets/sheet3.xml")).toContain("field-id");
	expect(entries.get("xl/worksheets/sheet4.xml")).toContain("team-id");
	expect(entries.get("xl/worksheets/sheet4.xml")).toContain("2026-01-03");
	expect(entries.get("xl/worksheets/sheet5.xml")).toContain("퇴직 회원");
	expect(entries.get("xl/worksheets/sheet5.xml")).toContain('<c r="B3"><v>2</v></c>');
});
