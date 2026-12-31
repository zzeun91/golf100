import type { Backup } from "./backup";

type WorkbookSheet = {
	name: string;
	rows: Array<Array<string | number>>;
};

export function createXlsxWorkbook(sheets: Array<WorkbookSheet>): Uint8Array {
	const xmlEntities: Record<string, string> = {
		"&": "&amp;",
		"<": "&lt;",
		">": "&gt;",
		'"': "&quot;",
		"'": "&apos;",
	};
	const columnBase = 26;
	const crcPolynomial = 0xed_b8_83_20;

	const escapeXml = (value: string): string => {
		const xmlSafeValue = Array.from(value)
			.filter((character) => {
				const code = character.charCodeAt(0);
				return code === 9 || code === 10 || code === 13 || code > 31;
			})
			.join("");
		return xmlSafeValue.replaceAll(/[&<>"']/g, (character) => xmlEntities[character] || character);
	};

	const spreadsheetColumn = (index: number): string => {
		let column = "";
		while (index > 0) {
			const remainder = (index - 1) % columnBase;
			column = String.fromCharCode(65 + remainder) + column;
			index = Math.floor((index - 1) / columnBase);
		}

		return column;
	};

	const worksheetXml = (rows: Array<Array<string | number>>): string => {
		const rowXml = rows
			.map((row, rowIndex) => {
				const cells = row
					.map((value, columnIndex) => {
						const reference = spreadsheetColumn(columnIndex + 1) + (rowIndex + 1);
						if (typeof value === "number" && Number.isFinite(value)) {
							return '<c r="' + reference + '"><v>' + value + "</v></c>";
						}
						return (
							'<c r="' +
							reference +
							'" t="inlineStr"><is><t xml:space="preserve">' +
							escapeXml(String(value ?? "")) +
							"</t></is></c>"
						);
					})
					.join("");
				return '<row r="' + (rowIndex + 1) + '">' + cells + "</row>";
			})
			.join("");
		return (
			'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
			'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' +
			rowXml +
			"</sheetData></worksheet>"
		);
	};

	const crc32 = (bytes: Uint8Array): number => {
		let crc = 0xff_ff_ff_ff;
		for (let index = 0; index < bytes.length; index++) {
			crc ^= bytes[index];
			for (let bit = 0; bit < 8; bit++) {
				crc = (crc >>> 1) ^ (crc & 1 ? crcPolynomial : 0);
			}
		}
		return (crc ^ 0xff_ff_ff_ff) >>> 0;
	};

	const encoder = new TextEncoder();
	const localParts: Array<Uint8Array> = [];
	const centralParts: Array<Uint8Array> = [];
	const worksheetPaths = sheets.map(
		(_sheet, index) => "xl/worksheets/sheet" + (index + 1) + ".xml",
	);
	const contentTypeOverrides = [
		'<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
	]
		.concat(
			worksheetPaths.map(
				(path) =>
					'<Override PartName="/' +
					path +
					'" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>',
			),
		)
		.join("");
	const workbookSheets = sheets
		.map(
			(sheet, index) =>
				'<sheet name="' +
				escapeXml(sheet.name) +
				'" sheetId="' +
				(index + 1) +
				'" r:id="rId' +
				(index + 1) +
				'"/>',
		)
		.join("");
	const workbookRelationships = worksheetPaths
		.map(
			(_path, index) =>
				'<Relationship Id="rId' +
				(index + 1) +
				'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' +
				(index + 1) +
				'.xml"/>',
		)
		.join("");
	const files = [
		{
			name: "[Content_Types].xml",
			content:
				'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
				'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
				'<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
				'<Default Extension="xml" ContentType="application/xml"/>' +
				contentTypeOverrides +
				"</Types>",
		},
		{
			name: "_rels/.rels",
			content:
				'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
				'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
				'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
				"</Relationships>",
		},
		{
			name: "xl/workbook.xml",
			content:
				'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
				'<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
				"<sheets>" +
				workbookSheets +
				"</sheets></workbook>",
		},
		{
			name: "xl/_rels/workbook.xml.rels",
			content:
				'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
				'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
				workbookRelationships +
				"</Relationships>",
		},
	].concat(
		sheets.map((sheet, index) => ({
			name: worksheetPaths[index],
			content: worksheetXml(sheet.rows),
		})),
	);

	let localOffset = 0;
	files.forEach((file) => {
		const name = encoder.encode(file.name);
		const data = encoder.encode(file.content);
		const checksum = crc32(data);
		const localHeader = new Uint8Array(30 + name.length);
		const localView = new DataView(localHeader.buffer);
		localView.setUint32(0, 0x04_03_4b_50, true);
		localView.setUint16(4, 20, true);
		localView.setUint16(6, 2048, true);
		localView.setUint16(8, 0, true);
		localView.setUint16(10, 0, true);
		localView.setUint16(12, 0x21, true);
		localView.setUint32(14, checksum, true);
		localView.setUint32(18, data.length, true);
		localView.setUint32(22, data.length, true);
		localView.setUint16(26, name.length, true);
		localView.setUint16(28, 0, true);
		localHeader.set(name, 30);
		localParts.push(localHeader, data);

		const centralHeader = new Uint8Array(46 + name.length);
		const centralView = new DataView(centralHeader.buffer);
		centralView.setUint32(0, 0x02_01_4b_50, true);
		centralView.setUint16(4, 20, true);
		centralView.setUint16(6, 20, true);
		centralView.setUint16(8, 2048, true);
		centralView.setUint16(10, 0, true);
		centralView.setUint16(12, 0, true);
		centralView.setUint16(14, 0x21, true);
		centralView.setUint32(16, checksum, true);
		centralView.setUint32(20, data.length, true);
		centralView.setUint32(24, data.length, true);
		centralView.setUint16(28, name.length, true);
		centralView.setUint16(30, 0, true);
		centralView.setUint16(32, 0, true);
		centralView.setUint16(34, 0, true);
		centralView.setUint16(36, 0, true);
		centralView.setUint32(38, 0, true);
		centralView.setUint32(42, localOffset, true);
		centralHeader.set(name, 46);
		centralParts.push(centralHeader);
		localOffset += localHeader.length + data.length;
	});

	const centralSize = centralParts.reduce((sum, part) => sum + part.length, 0);
	const end = new Uint8Array(22);
	const endView = new DataView(end.buffer);
	endView.setUint32(0, 0x06_05_4b_50, true);
	endView.setUint16(4, 0, true);
	endView.setUint16(6, 0, true);
	endView.setUint16(8, files.length, true);
	endView.setUint16(10, files.length, true);
	endView.setUint32(12, centralSize, true);
	endView.setUint32(16, localOffset, true);
	endView.setUint16(20, 0, true);
	const chunks = localParts.concat(centralParts, [end]);
	const totalSize = chunks.reduce((sum, chunk) => sum + chunk.length, 0);
	const result = new Uint8Array(totalSize);
	let offset = 0;
	chunks.forEach((chunk) => {
		result.set(chunk, offset);
		offset += chunk.length;
	});
	return result;
}

export function createBackupWorkbook(backup: Backup): Uint8Array {
	const memberByName = new Map<string, Backup["members"][number] | null>();
	for (const member of backup.members) {
		for (const name of [member.name, ...member.nicknames]) {
			const key = name.trim().toLocaleLowerCase("ko");
			const previous = memberByName.get(key);
			memberByName.set(
				key,
				previous === undefined || previous?.name === member.name ? member : null,
			);
		}
	}
	const genderLabels = { male: "남성", female: "여성", unknown: "미지정" };
	const memberRows: WorkbookSheet["rows"] = [
		["이름", "닉네임", "지역", "성별", "입력 핸디", "회원 상태"],
		...backup.members.map((member) => [
			member.name,
			JSON.stringify(member.nicknames),
			member.region,
			genderLabels[member.gender],
			member.handicap === null ? "" : member.handicap,
			member.status === "retired" ? "탈퇴" : "활동",
		]),
	];
	const recordRows = (mode: "screen" | "field"): WorkbookSheet["rows"] => [
		["기록 ID", "날짜", "기록 이름", "회원명", "닉네임", "골프장", "총타수", "오버파"],
		...backup.records
			.filter((record) => record.mode === mode)
			.map((record) => {
				const member = memberByName.get(record.name.trim().toLocaleLowerCase("ko"));
				return [
					record.id,
					record.date,
					record.name,
					member ? member.name : "",
					member ? member.nicknames.join(", ") : "",
					record.course,
					record.score,
					record.score - 72,
				];
			}),
	];
	const planRows: WorkbookSheet["rows"] = [
		[
			"편성 ID",
			"경기 날짜",
			"기준",
			"핸디 균형",
			"성별 균형",
			"팀 수",
			"수정 버전",
			"생성 시각",
			"수정 시각",
		],
		...backup.teamPlans.map((plan) => [
			plan.id,
			plan.date,
			plan.mode === "screen" ? "스크린" : "필드",
			{ sum: "합계", average: "평균", none: "고려 안 함" }[plan.handicapBalance],
			{ balanced: "골고루", grouped: "같은 성별끼리", none: "고려 안 함" }[plan.genderBalance],
			plan.teams.length,
			plan.revision,
			plan.createdAt,
			plan.updatedAt,
		]),
	];
	const participantRows: WorkbookSheet["rows"] = [
		["편성 ID", "팀 번호", "회원명", "성별", "핸디"],
		...backup.teamPlans.flatMap((plan) =>
			plan.teams.flatMap((team, index) =>
				team.length
					? team.map((member) => [
							plan.id,
							index + 1,
							member.name,
							genderLabels[member.gender],
							member.handicap === null ? "" : member.handicap,
						])
					: [[plan.id, index + 1, "", "", ""]],
			),
		),
	];
	return createXlsxWorkbook([
		{ name: "회원", rows: memberRows },
		{ name: "스크린 기록", rows: recordRows("screen") },
		{ name: "필드 기록", rows: recordRows("field") },
		{ name: "팀 편성", rows: planRows },
		{ name: "팀 구성", rows: participantRows },
	]);
}
