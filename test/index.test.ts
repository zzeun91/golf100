import { exports } from "cloudflare:workers";
import { expect, it } from "vite-plus/test";

it("serves the Korean screen-golf score tracker", async () => {
	const response = await exports.default.fetch("https://example.com/");
	expect(response.status).toBe(200);
	expect(response.headers.get("Content-Type")).toBe("text/html; charset=utf-8");
	const html = await response.text();
	expect(html).toContain('<html lang="ko">');
	expect(html).toContain("<title>내일은 깨백 | 스크린 핸디</title>");
	expect(html).toContain('<span id="brand-name">내일은 깨백</span>');
	expect(html).toContain('document.title = "내일은 깨백 | " + modeName + " 핸디"');
	expect(html).toContain('<h1 id="page-heading">우리의 라운드를 기록해요</h1>');
	expect(html).toContain(
		'<p class="heading-sub" id="page-subtitle">날짜별로 모아보는 회원들의 스크린 핸디 기록</p>',
	);
	expect(html).toContain("라운드 기록 추가");
	expect(html).not.toContain('id="add-button"');
	expect(html).toContain('id="date-add-button"');
	expect(html).toContain("오버파");
	expect(html).toContain("formatOverPar");
	expect(html).toContain("회원 관리");
	expect(html).toContain("회원 목록");
	expect(html).toContain("평균타수 낮은 순 회원 목록");
	expect(html).toContain("item.rank = currentRank");
	expect(html).toContain('class="member-rank');
	expect(html).toContain(
		'rankLabel = item.rank === null ? "기록 없음" : "평균타수 " + item.rank + "위"',
	);
	expect(html).toContain("라운드 기록");
	expect(html).toContain("data-edit-round");
	expect(html).toContain("평균 오버파");
	expect(html).toContain('href="?mode=screen" data-mode-link="screen"');
	expect(html).toContain('href="?mode=field" data-mode-link="field"');
	expect(html).toContain('new URLSearchParams(window.location.search).get("mode") === "field"');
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
