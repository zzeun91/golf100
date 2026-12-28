import { initialRecords } from "./initial-records";
import { initialMembers } from "./initial-members";
import { createXlsxWorkbook } from "./xlsx";

const initialRecordsJson = JSON.stringify(initialRecords).replaceAll("<", String.raw`\u003c`);
const initialMembersJson = JSON.stringify(initialMembers).replaceAll("<", String.raw`\u003c`);
const createXlsxWorkbookSource = createXlsxWorkbook.toString();

export const page = String.raw`<!doctype html>
<html lang="ko">
<head>
	<meta charset="UTF-8">
	<meta name="viewport" content="width=device-width, initial-scale=1">
	<meta name="theme-color" content="#f5f6f2">
	<title>내일은 깨백 | 회원 핸디</title>
	<link rel="preconnect" href="https://fonts.googleapis.com">
	<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
	<link href="https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700&family=Noto+Sans+KR:wght@400;500;600;700;800&display=swap" rel="stylesheet">
	<style>
		:root {
			color-scheme: light;
			--ink: #19241d;
			--muted: #818980;
			--green: #315d42;
			--green-dark: #244633;
			--green-light: #e9efe9;
			--paper: #fff;
			--line: #ecefe9;
			--canvas: #f5f6f2;
			font-family: "DM Sans", "Noto Sans KR", sans-serif;
			font-synthesis: none;
		}
		* { box-sizing: border-box; }
		body { margin: 0; min-width: 320px; background: var(--canvas); color: var(--ink); }
		button, input { font: inherit; }
		button { color: inherit; }
		.sr-only { position: absolute; width: 1px; height: 1px; padding: 0; margin: -1px; overflow: hidden; clip: rect(0, 0, 0, 0); white-space: nowrap; border: 0; }
		.shell { width: min(1440px, 100%); min-height: 100vh; margin: 0 auto; padding: 0 50px; }
		header { height: 84px; display: flex; align-items: center; justify-content: space-between; border-bottom: 1px solid #e8ebe5; }
		.brand { display: flex; align-items: center; gap: 11px; font-size: 17px; font-weight: 800; letter-spacing: -.7px; }
		.brand-mark { display: grid; width: 35px; height: 35px; place-items: center; border-radius: 11px; background: var(--green); color: white; }
		.brand-mark svg { width: 21px; height: 21px; }
		.header-right { display: flex; align-items: center; gap: 22px; color: var(--muted); font-size: 12px; }
		.save-status { display: flex; align-items: center; gap: 7px; }
		.save-dot { width: 7px; height: 7px; border-radius: 50%; background: #70a47c; }
		main[aria-busy="true"] { pointer-events: none; opacity: .65; }
		.avatar { display: grid; width: 35px; height: 35px; place-items: center; border-radius: 50%; background: #e8e6db; color: #756d54; font-size: 13px; font-weight: 700; }
		main { padding: 38px 0 28px; }
		.eyebrow { margin: 0 0 9px; color: var(--green); font-size: 11px; font-weight: 700; letter-spacing: 1.25px; }
		.heading { display: flex; align-items: end; justify-content: space-between; gap: 20px; margin-bottom: 30px; }
		.heading-actions { display: flex; align-self: flex-start; align-items: center; gap: 8px; }
		h1 { margin: 0; font-size: clamp(25px, 3vw, 34px); font-weight: 700; letter-spacing: -1.5px; }
		.heading-sub { margin: 8px 0 0; color: var(--muted); font-size: 13px; }
		.mode-tabs { display: inline-flex; gap: 4px; margin: -12px 0 23px; padding: 4px; border-radius: 10px; background: #e9ece7; }
		.mode-tab { min-width: 96px; padding: 8px 14px; border-radius: 7px; color: #788177; font-size: 11px; font-weight: 600; text-align: center; text-decoration: none; }
		.mode-tab.active { background: white; color: var(--green-dark); box-shadow: 0 1px 4px #20302012; }
		.site-footer { display: flex; justify-content: space-between; gap: 12px; padding: 14px 0 20px; border-top: 1px solid #e8ebe5; color: var(--muted); font-size: 11px; }
		.primary-button { display: inline-flex; align-items: center; justify-content: center; gap: 9px; min-height: 44px; padding: 0 17px; border: 0; border-radius: 9px; background: var(--green); color: white; font-size: 13px; font-weight: 600; cursor: pointer; transition: background .15s, transform .15s; }
		.primary-button:hover { background: var(--green-dark); transform: translateY(-1px); }
		.primary-button svg { width: 16px; height: 16px; }
		.layout { display: grid; grid-template-columns: 295px minmax(0, 1fr); align-items: start; gap: 22px; }
		.card { overflow: hidden; border: 1px solid var(--line); border-radius: 13px; background: var(--paper); }
		.calendar-card { padding: 21px 20px 17px; }
		.card-heading { margin: 0; font-size: 14px; font-weight: 700; letter-spacing: -.35px; }
		.month-nav { display: flex; align-items: center; justify-content: space-between; margin: 18px 0 14px; }
		.month-label { font-size: 14px; font-weight: 700; }
		.month-actions { display: flex; align-items: center; gap: 5px; }
		.icon-button { display: grid; width: 29px; height: 29px; place-items: center; border: 0; border-radius: 7px; background: transparent; color: #69736b; cursor: pointer; }
		.icon-button:hover { background: var(--canvas); }
		.icon-button svg { width: 15px; height: 15px; }
		.today-button { height: 28px; padding: 0 9px; border: 1px solid var(--line); border-radius: 6px; background: white; color: #69736b; font-size: 11px; cursor: pointer; }
		.weekdays, .calendar-grid { display: grid; grid-template-columns: repeat(7, minmax(0, 1fr)); text-align: center; }
		.weekdays { margin-bottom: 8px; }
		.weekdays span { padding: 5px 0; color: #a0a69e; font-size: 10px; font-weight: 600; }
		.weekdays span:first-child { color: #c77a70; }
		.calendar-day { position: relative; display: grid; height: 37px; place-items: center; border: 0; border-radius: 50%; background: transparent; font-size: 11px; cursor: pointer; }
		.calendar-day:hover { background: #f1f3ef; }
		.calendar-day.outside { color: #c4c9c1; }
		.calendar-day.today:not(.selected) { color: var(--green); font-weight: 700; }
		.calendar-day.selected { background: var(--green); color: white; font-weight: 700; }
		.calendar-day.has-scores::after { position: absolute; bottom: 3px; left: calc(50% - 2px); width: 4px; height: 4px; border-radius: 50%; background: #78a57e; content: ""; }
		.calendar-day.selected.has-scores::after { background: #e6f3e5; }
		.calendar-legend { display: flex; align-items: center; gap: 7px; margin: 15px 0 0; padding-top: 14px; border-top: 1px solid var(--line); color: var(--muted); font-size: 10px; }
		.legend-dot { width: 5px; height: 5px; border-radius: 50%; background: #78a57e; }
		.tip-card { margin-top: 15px; padding: 17px; border: 1px solid #e7ebe4; border-radius: 12px; background: #eef2eb; }
		.tip-title { display: flex; align-items: center; gap: 7px; margin: 0 0 7px; color: var(--green); font-size: 12px; font-weight: 700; }
		.tip-title span { font-size: 15px; }
		.tip-card p { margin: 0; color: #68736a; font-size: 11px; line-height: 1.7; }
		.right-column { min-width: 0; }
		.date-card { display: flex; align-items: center; justify-content: space-between; gap: 16px; margin-bottom: 13px; padding: 18px 21px; }
		.date-title { display: flex; align-items: baseline; gap: 10px; min-width: 0; }
		.date-title h2 { overflow: hidden; margin: 0; font-size: 17px; font-weight: 700; letter-spacing: -.55px; text-overflow: ellipsis; white-space: nowrap; }
		.date-title span { flex: none; color: var(--muted); font-size: 11px; }
		.stats { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 12px; margin-bottom: 13px; }
		.stat-card { min-height: 92px; padding: 16px 18px; }
		.stat-label { margin: 0 0 7px; color: var(--muted); font-size: 11px; }
		.stat-value { margin: 0; font-size: 24px; font-weight: 700; letter-spacing: -.9px; }
		.stat-value small { margin-left: 3px; color: #91988f; font-size: 11px; font-weight: 500; letter-spacing: 0; }
		.stat-card.best { background: var(--green); }
		.stat-card.best .stat-label { color: #d4e1d5; }
		.stat-card.best .stat-value { color: white; }
		.list-card { min-height: 310px; }
		.list-head { display: flex; align-items: center; justify-content: space-between; gap: 15px; padding: 18px 21px; }
		.list-title { display: flex; align-items: baseline; gap: 8px; }
		.list-title h2 { margin: 0; font-size: 14px; font-weight: 700; }
		.list-title span { color: #969e96; font-size: 11px; }
		.search-box { position: relative; }
		.search-box svg { position: absolute; top: 50%; left: 11px; width: 14px; height: 14px; color: #92998f; transform: translateY(-50%); pointer-events: none; }
		.search-box input { width: 174px; height: 34px; padding: 0 11px 0 32px; border: 1px solid var(--line); border-radius: 7px; outline: 0; background: white; font-size: 11px; }
		.search-box input:focus { border-color: #a8bba9; }
		.table-wrap { overflow-x: auto; }
		table { width: 100%; border-collapse: collapse; text-align: left; }
		thead { background: #f8f9f6; }
		th { padding: 11px 20px; color: #8b938a; font-size: 10px; font-weight: 500; white-space: nowrap; }
		td { padding: 13px 20px; border-top: 1px solid #f0f1ee; font-size: 12px; white-space: nowrap; }
		th:first-child, td:first-child { padding-left: 21px; }
		.rank { width: 31px; color: #8c958c; font-size: 11px; font-weight: 600; }
		.rank.top { color: #a27c2e; }
		.member-cell { display: flex; align-items: center; gap: 10px; }
		.member-info { display: grid; gap: 2px; }
		.member-full-name { font-weight: 600; }
		.member-nicknames { max-width: 200px; overflow: hidden; color: #92998f; font-size: 10px; font-weight: 400; text-overflow: ellipsis; }
		.member-avatar { display: grid; width: 30px; height: 30px; flex: none; place-items: center; border-radius: 50%; background: #edf0ea; color: #59715b; font-size: 11px; font-weight: 600; }
		.member-avatar.alt-1 { background: #f1ece8; color: #927260; }
		.member-avatar.alt-2 { background: #ececf2; color: #666782; }
		.member-avatar.alt-3 { background: #f2eee2; color: #897c52; }
		.course-cell { max-width: 200px; overflow: hidden; color: #758075; text-overflow: ellipsis; }
		.score { font-size: 15px; font-weight: 700; }
		.score.under, .stat-over-par.under { color: #4c8b59; }
		.score.over, .stat-over-par.over { color: #ba8169; }
		.score.even, .stat-over-par.even { color: var(--green); }
		.score-note { display: inline-block; margin-left: 7px; color: #98a097; font-size: 10px; }
		.stat-over-par { font: inherit; }
		.action-cell { display: flex; justify-content: flex-end; gap: 3px; }
		.action-button { display: grid; width: 28px; height: 28px; place-items: center; border: 0; border-radius: 6px; background: transparent; color: #9aa198; cursor: pointer; }
		.action-button:hover { background: #f1f3ef; color: var(--green); }
		.action-button.delete:hover { background: #fcf0ee; color: #b75445; }
		.action-button svg { width: 14px; height: 14px; }
		.empty-state { padding: 43px 20px 48px; text-align: center; }
		.empty-icon { display: grid; width: 43px; height: 43px; margin: 0 auto 12px; place-items: center; border-radius: 50%; background: var(--green-light); color: var(--green); }
		.empty-icon svg { width: 20px; height: 20px; }
		.empty-state strong { display: block; margin-bottom: 5px; font-size: 13px; }
		.empty-state p { margin: 0 0 15px; color: var(--muted); font-size: 11px; }
		.empty-state .primary-button { min-height: 36px; font-size: 11px; }
		.notice { position: fixed; z-index: 4; right: 24px; bottom: 24px; max-width: min(380px, calc(100vw - 32px)); padding: 12px 16px; border-radius: 8px; background: #273b2d; color: white; font-size: 12px; box-shadow: 0 8px 28px #0002; }
		.notice[hidden] { display: none; }
		.notice.error { background: #943f35; }
		dialog { width: min(430px, calc(100% - 32px)); padding: 0; border: 1px solid var(--line); border-radius: 15px; box-shadow: 0 20px 70px #15251824; }
		dialog::backdrop { background: #1b2822a6; }
		.dialog-head { display: flex; align-items: center; justify-content: space-between; padding: 20px 22px; border-bottom: 1px solid var(--line); }
		.dialog-head h2 { margin: 0; font-size: 16px; }
		.dialog-body { display: grid; gap: 16px; padding: 21px 22px; }
		.field label { display: block; margin-bottom: 7px; color: #59645b; font-size: 11px; font-weight: 600; }
		.field input { width: 100%; height: 42px; padding: 0 12px; border: 1px solid #e2e7df; border-radius: 7px; outline: 0; font-size: 13px; }
		.field input:focus { border-color: #87a68a; box-shadow: 0 0 0 3px #315d4212; }
		.dialog-footer { display: flex; justify-content: flex-end; gap: 8px; padding: 0 22px 21px; }
		.secondary-button { min-height: 40px; padding: 0 15px; border: 1px solid var(--line); border-radius: 8px; background: white; font-size: 12px; cursor: pointer; }
		.heading-actions .secondary-button { min-height: 44px; }
		.heading-actions .export-button { min-height: 32px; padding: 0 9px; font-size: 10px; }
		.export-button { display: inline-flex; align-items: center; gap: 6px; }
		.export-button svg { width: 13px; height: 13px; }
		.member-page-heading { display: flex; align-items: baseline; justify-content: space-between; gap: 12px; margin: 0 0 12px; }
		.member-page-heading h2 { margin: 0; font-size: 16px; }
		.member-page-heading p { margin: 0; color: var(--muted); font-size: 11px; }
		.member-filter-bar { display: grid; grid-template-columns: minmax(0, 1fr) minmax(190px, 250px); gap: 12px; margin-bottom: 12px; }
		.member-management-grid { display: grid; grid-template-columns: 270px minmax(0, 1fr); height: min(680px, calc(100vh - 420px)); min-height: 360px; border: 1px solid var(--line); border-radius: 12px; overflow: hidden; background: white; }
		.member-list-panel { display: flex; min-width: 0; flex-direction: column; gap: 13px; overflow: hidden; padding: 18px; border-right: 1px solid var(--line); background: #fbfcfa; }
		.member-list-heading { display: flex; align-items: baseline; justify-content: space-between; margin: 0; font-size: 13px; }
		.member-list-heading span { color: var(--muted); font-size: 10px; font-weight: 400; }
		.member-list { display: grid; align-content: start; gap: 4px; overflow-y: auto; margin: 0 -6px; padding: 0 6px; }
		.member-list-item { display: flex; align-items: center; justify-content: space-between; gap: 9px; min-width: 0; padding: 10px 9px; border: 0; border-radius: 8px; background: transparent; text-align: left; cursor: pointer; }
		.member-list-item:hover { background: #f1f4ef; }
		.member-list-item.selected { background: var(--green-light); color: var(--green-dark); }
		.member-list-info { display: grid; min-width: 0; gap: 3px; }
		.member-list-info strong { overflow: hidden; font-size: 11px; text-overflow: ellipsis; white-space: nowrap; }
		.member-list-info small { overflow: hidden; color: #899289; font-size: 9px; text-overflow: ellipsis; white-space: nowrap; }
		.member-rank { margin-right: 5px; padding: 2px 4px; border-radius: 4px; background: var(--green-light); color: var(--green-dark); font-size: 9px; font-variant-numeric: tabular-nums; }
		.member-rank.unranked { background: #eef0ed; color: #899289; }
		.member-list-meta { display: grid; flex: none; gap: 2px; text-align: right; }
		.member-list-meta strong { font-size: 11px; }
		.member-list-meta small { color: #8b938a; font-size: 9px; white-space: nowrap; }
		.member-detail-panel { min-width: 0; overflow-y: auto; padding: 22px; }
		.member-period { display: grid; gap: 10px; padding: 13px; border: 1px solid var(--line); border-radius: 9px; background: #fbfcfa; }
		.member-period-heading { display: flex; align-items: baseline; justify-content: space-between; gap: 8px; }
		.member-period-heading h3 { margin: 0; font-size: 12px; }
		.member-attendance-filter { display: grid; align-content: start; gap: 10px; padding: 13px; border: 1px solid var(--line); border-radius: 9px; background: #fbfcfa; }
		.member-attendance-filter label { font-size: 12px; font-weight: 600; }
		.member-attendance-control { display: grid; grid-template-columns: minmax(0, 1fr) auto; align-items: center; gap: 8px; }
		.member-attendance-control input { width: 100%; height: 36px; padding: 0 9px; border: 1px solid var(--line); border-radius: 7px; outline: 0; font-size: 12px; }
		.member-attendance-control input:focus { border-color: #87a68a; box-shadow: 0 0 0 3px #315d4212; }
		.member-attendance-control span, .member-attendance-message { color: var(--muted); font-size: 10px; }
		.member-attendance-message { margin: 0; }
		.member-attendance-message.error { color: #943f35; }
		.member-period-presets { display: flex; flex-wrap: wrap; gap: 6px; }
		.member-period-button { min-height: 32px; padding: 0 10px; border: 1px solid var(--line); border-radius: 7px; background: white; color: #566258; font-size: 10px; cursor: pointer; }
		.member-period-button[aria-pressed="true"] { border-color: #87a68a; background: var(--green-light); color: var(--green-dark); font-weight: 700; }
		.member-period-dates { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 8px; }
		.member-period-dates .field label { margin-bottom: 5px; font-size: 10px; }
		.member-period-dates .field input { height: 36px; padding: 0 8px; font-size: 11px; }
		.member-period-summary { margin: 0; color: var(--muted); font-size: 10px; }
		.member-period-summary.error { color: #943f35; }
		.member-info-search { display: block; margin-bottom: 10px; }
		.member-info-search input { width: 100%; height: 38px; }
		.member-info-search-results { display: grid; max-height: 150px; gap: 4px; overflow-y: auto; margin-bottom: 14px; }
		.member-info-search-result { display: flex; width: 100%; align-items: center; justify-content: space-between; gap: 10px; padding: 8px 10px; border: 1px solid var(--line); border-radius: 7px; background: white; text-align: left; cursor: pointer; }
		.member-info-search-result:hover, .member-info-search-result[aria-pressed="true"] { background: var(--green-light); }
		.member-info-search-result strong { font-size: 11px; }
		.member-info-search-result small, .member-search-hint { color: var(--muted); font-size: 10px; }
		.member-search-hint { padding: 4px 2px; }
		.member-profile { display: flex; align-items: baseline; justify-content: space-between; gap: 12px; margin-bottom: 17px; }
		.member-profile h3 { margin: 0; font-size: 19px; letter-spacing: -.5px; }
		.member-profile p { margin: 0; color: var(--muted); font-size: 11px; }
		.member-stat-grid { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 9px; margin-bottom: 20px; }
		.member-stat { min-width: 0; padding: 13px 12px; border: 1px solid var(--line); border-radius: 9px; background: #fbfcfa; }
		.member-stat p { margin: 0 0 8px; color: var(--muted); font-size: 10px; }
		.member-stat strong { display: block; overflow: hidden; font-size: 19px; text-overflow: ellipsis; white-space: nowrap; }
		.member-stat small { display: block; margin-top: 4px; color: #92998f; font-size: 10px; }
		.member-section { margin-top: 18px; padding-top: 16px; border-top: 1px solid var(--line); }
		.member-section h4 { margin: 0 0 11px; font-size: 12px; }
		.region-form { display: grid; grid-template-columns: minmax(0, 1fr) auto; align-items: end; gap: 8px; }
		.region-form[hidden] { display: none; }
		.member-info-edit-grid { display: grid; grid-template-columns: minmax(0, 1fr) minmax(220px, .8fr); align-items: start; gap: 18px; }
		.member-nickname-section { padding: 0; }
		.member-nickname-section p { margin: 0 0 9px; color: var(--muted); font-size: 10px; }
		.nickname-list { display: grid; gap: 8px; }
		.nickname-edit-form { display: grid; grid-template-columns: minmax(0, 1fr) auto; align-items: end; gap: 8px; }
		.nickname-edit-form .field label { margin-bottom: 5px; font-size: 10px; }
		.nickname-edit-form .field input { height: 38px; padding: 0 9px; font-size: 11px; }
		.nickname-edit-form .secondary-button { min-height: 38px; padding: 0 11px; font-size: 10px; }
		.nickname-empty { color: #9aa198; font-size: 11px; }
		.history-list { display: grid; }
		.history-row { display: grid; grid-template-columns: 105px minmax(0, 1fr) 95px 30px; align-items: center; gap: 9px; padding: 10px 2px; border-top: 1px solid #f0f1ee; font-size: 11px; }
		.history-course { overflow: hidden; color: #758075; text-overflow: ellipsis; white-space: nowrap; }
		.history-score { text-align: right; white-space: nowrap; }
		.history-score small { margin-left: 5px; color: #98a097; font-size: 10px; }
		.member-empty { padding: 38px 16px; color: var(--muted); font-size: 12px; text-align: center; }
		@media (max-width: 900px) {
			.shell { padding-right: 25px; padding-left: 25px; }
			.layout { grid-template-columns: 255px minmax(0, 1fr); gap: 15px; }
			.calendar-card { padding-right: 15px; padding-left: 15px; }
			th, td { padding-right: 13px; padding-left: 13px; }
			.stat-card { padding-right: 12px; padding-left: 12px; }
		}
		@media (max-width: 680px) {
			.shell { padding-right: 16px; padding-left: 16px; }
			header { height: 66px; }
			.header-right { gap: 12px; }
			.header-right .save-status span:last-child { display: none; }
			main { padding-top: 27px; }
			.heading { align-items: start; flex-wrap: wrap; margin-bottom: 21px; }
			.heading-sub { max-width: 260px; line-height: 1.6; }
			.heading-actions { width: 100%; justify-content: flex-end; }
			.heading-actions .primary-button { min-height: 40px; padding: 0 12px; font-size: 11px; }
			.mode-tabs { margin: -3px 0 17px; }
			.site-footer { flex-direction: column; gap: 6px; }
			.member-page-heading { align-items: start; flex-direction: column; gap: 5px; }
			.member-filter-bar { grid-template-columns: 1fr; }
			.member-management-grid { grid-template-columns: 1fr; height: auto; min-height: 0; }
			.member-list-panel { max-height: 185px; padding: 12px 15px; border-right: 0; border-bottom: 1px solid var(--line); }
			.member-list { grid-template-columns: repeat(2, minmax(0, 1fr)); }
			.member-list-item { padding: 7px; }
			.member-detail-panel { overflow-y: visible; padding: 15px; }
			.member-stat-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); }
			.member-info-edit-grid { grid-template-columns: 1fr; }
			.region-form { grid-template-columns: 1fr; }
			.history-row { grid-template-columns: 92px minmax(0, 1fr) 75px 28px; gap: 6px; font-size: 10px; }
			.layout { grid-template-columns: 1fr; }
			.calendar-card { padding: 17px 18px 13px; }
			.calendar-day { height: 34px; }
			.tip-card { display: none; }
			.date-card { align-items: start; padding: 16px; }
			.date-title { display: block; }
			.date-title h2 { font-size: 15px; }
			.date-title span { display: block; margin-top: 4px; }
			.date-card > .primary-button { min-height: 36px; padding: 0 11px; font-size: 11px; }
			.stats { gap: 8px; }
			.stat-card { min-height: 78px; padding: 12px 10px; }
			.stat-label { font-size: 10px; }
			.stat-value { font-size: 20px; }
			.list-head { align-items: start; padding: 16px; }
			.search-box input { width: 135px; }
			th { padding: 10px 12px; }
			td { padding: 11px 12px; }
		}
		@media (prefers-reduced-motion: reduce) { *, *::before, *::after { scroll-behavior: auto !important; transition-duration: .01ms !important; } }
	</style>
</head>
<body>
	<div class="shell">
		<header>
			<div class="brand">
				<div class="brand-mark" aria-hidden="true"><svg viewBox="0 0 24 24" fill="none"><path d="M6 20V4m0 1c4-2 7 2 12 0v9c-5 2-8-2-12 0" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/><circle cx="6" cy="20" r="1" fill="currentColor"/></svg></div>
				<span id="brand-name">내일은 깨백</span>
			</div>
			<div class="header-right">
				<div class="save-status"><span class="save-dot"></span><span>클라우드에 저장 · 기기 간 공유</span></div>
				<div class="avatar" aria-label="골프 모임">골</div>
			</div>
		</header>
		<main>
			<div class="heading">
				<div>
					<p class="eyebrow" id="mode-eyebrow">MEMBER HANDICAP · CLUB RANKING</p>
					<h1 id="page-heading">나의 핸디는</h1>
					<p class="heading-sub" id="page-subtitle">회원별 평균타수와 라운드 기록을 확인해요</p>
				</div>
				<div class="heading-actions">
					<button class="secondary-button export-button" id="export-button" type="button"><svg viewBox="0 0 20 20" fill="none" aria-hidden="true"><path d="M10 3v9m0 0 3.5-3.5M10 12 6.5 8.5M4 13v3h12v-3" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/></svg>전체 기록 엑셀 다운로드</button>
				</div>
			</div>
			<nav class="mode-tabs" aria-label="페이지 선택">
				<a class="mode-tab active" href="?view=members" data-page-link="members" aria-current="page">회원 핸디</a>
				<a class="mode-tab" href="?view=rounds&amp;mode=screen" data-page-link="screen">스크린 핸디</a>
				<a class="mode-tab" href="?view=rounds&amp;mode=field" data-page-link="field">필드 핸디</a>
			</nav>
			<section class="member-page" id="member-page" aria-label="회원 핸디">
				<div class="member-page-heading"><h2>회원 핸디</h2><p>평균타수 순위와 회원별 라운드 기록을 확인하세요.</p></div>
				<div class="member-filter-bar" aria-label="회원 목록 조건">
					<div class="member-period" aria-label="기간 설정">
						<div class="member-period-heading"><h3>기간 설정</h3><p class="member-period-summary" id="member-period-summary" aria-live="polite"></p></div>
						<div class="member-period-presets" role="group" aria-label="기간 빠른 선택">
							<button class="member-period-button" type="button" data-member-period="all" aria-pressed="true">전체 기간</button>
							<button class="member-period-button" type="button" data-member-period="month">최근 1개월</button>
							<button class="member-period-button" type="button" data-member-period="quarter">최근 3개월</button>
							<button class="member-period-button" type="button" data-member-period="year">최근 1년</button>
						</div>
						<div class="member-period-dates">
							<div class="field"><label for="member-period-start">시작일</label><input id="member-period-start" type="date" aria-label="기간 시작일"></div>
							<div class="field"><label for="member-period-end">종료일</label><input id="member-period-end" type="date" aria-label="기간 종료일"></div>
						</div>
					</div>
					<div class="member-attendance-filter">
						<label for="minimum-attendance">최소 참석 횟수</label>
						<div class="member-attendance-control"><input id="minimum-attendance" type="number" min="0" step="1" value="0" aria-describedby="member-attendance-message"><span>회 이상</span></div>
						<p class="member-attendance-message" id="member-attendance-message" aria-live="polite">0이면 참석 횟수 제한이 없습니다.</p>
					</div>
				</div>
				<div class="member-management-grid">
					<aside class="member-list-panel">
						<h3 class="member-list-heading">평균타수 낮은 순 회원 목록 <span id="member-list-count"></span></h3>
						<div class="member-list" id="member-list"></div>
					</aside>
					<section class="member-detail-panel">
						<label class="search-box member-info-search"><svg viewBox="0 0 20 20" fill="none" aria-hidden="true"><circle cx="8.8" cy="8.8" r="5.6" stroke="currentColor" stroke-width="1.5"/><path d="m13 13 3.5 3.5" stroke="currentColor" stroke-width="1.5" stroke-linecap="round"/></svg><input id="member-info-search" type="search" placeholder="회원 이름 또는 닉네임 검색" aria-label="회원 정보 검색"></label>
						<div class="member-info-search-results" id="member-info-search-results" aria-live="polite"></div>
						<div id="member-profile"></div>
						<div class="member-stat-grid" id="member-stats"></div>
						<section class="member-section">
							<h4>회원 정보</h4>
							<div class="member-info-edit-grid">
								<div class="member-nickname-section">
									<p id="nickname-section-title">회원을 검색해 선택하면 닉네임을 확인하고 수정할 수 있습니다.</p>
									<div class="nickname-list" id="nickname-list"></div>
								</div>
								<form class="region-form" id="region-form" hidden>
									<div class="field"><label for="member-region">거주 지역</label><input id="member-region" maxlength="50" placeholder="예: 서울 송파구"></div>
									<button class="secondary-button" type="submit">지역 저장</button>
								</form>
							</div>
						</section>
						<section class="member-section">
							<h4>라운드 기록</h4>
							<div class="history-list" id="member-history"></div>
						</section>
					</section>
				</div>
			</section>
			<div id="round-page" hidden>
			<div class="layout">
				<aside>
					<section class="card calendar-card" aria-label="날짜 선택">
						<h2 class="card-heading">라운드 날짜</h2>
						<div class="month-nav">
							<strong class="month-label" id="month-label"></strong>
							<div class="month-actions">
								<button class="icon-button" id="previous-month" type="button" aria-label="이전 달"><svg viewBox="0 0 20 20" fill="none"><path d="m12 4-6 6 6 6" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/></svg></button>
								<button class="icon-button" id="next-month" type="button" aria-label="다음 달"><svg viewBox="0 0 20 20" fill="none"><path d="m8 4 6 6-6 6" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/></svg></button>
								<button class="today-button" id="today-button" type="button">오늘</button>
							</div>
						</div>
						<div class="weekdays" aria-hidden="true"><span>일</span><span>월</span><span>화</span><span>수</span><span>목</span><span>금</span><span>토</span></div>
						<div class="calendar-grid" id="calendar-grid"></div>
						<div class="calendar-legend"><span class="legend-dot"></span>라운드 기록이 있는 날</div>
					</section>
					<section class="tip-card">
						<h2 class="tip-title"><span aria-hidden="true">✦</span> 오늘의 기록 팁</h2>
						<p>라운드가 끝나면 점수를 기록해 보세요. 날짜별 기록과 회원 순위를 한눈에 확인할 수 있어요.</p>
					</section>
				</aside>
				<div class="right-column">
					<section class="card date-card">
						<div class="date-title"><h2 id="selected-date-title"></h2><span id="selected-date-subtitle"></span></div>
						<button class="primary-button" id="date-add-button" type="button"><svg viewBox="0 0 20 20" fill="none" aria-hidden="true"><path d="M10 4v12M4 10h12" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/></svg>기록 추가</button>
					</section>
					<section class="stats" aria-label="선택한 날짜 통계">
						<div class="card stat-card"><p class="stat-label">참여 회원</p><p class="stat-value" id="member-count">0<small>명</small></p></div>
						<div class="card stat-card"><p class="stat-label">평균 오버파</p><p class="stat-value" id="average-score">—<small>총타수</small></p></div>
						<div class="card stat-card best"><p class="stat-label">베스트 오버파</p><p class="stat-value" id="best-score">—<small>총타수</small></p></div>
					</section>
					<section class="card list-card">
						<div class="list-head">
							<div class="list-title"><h2>라운드 기록</h2><span id="round-count">0개의 기록</span></div>
							<label class="search-box"><svg viewBox="0 0 20 20" fill="none" aria-hidden="true"><circle cx="8.8" cy="8.8" r="5.6" stroke="currentColor" stroke-width="1.5"/><path d="m13 13 3.5 3.5" stroke="currentColor" stroke-width="1.5" stroke-linecap="round"/></svg><input id="search-input" type="search" placeholder="회원 이름 검색" aria-label="회원 이름 검색"></label>
						</div>
						<div id="records-content"></div>
					</section>
				</div>
			</div>
			</div>
		</main>
		<footer class="site-footer">
			<time datetime="2026-12-28">최종 수정일: 2026. 12. 28.</time>
			<span>© 2026 내일은 깨백 은종진</span>
		</footer>
	</div>
	<div class="notice" id="notice" role="status" aria-live="polite" hidden></div>
	<dialog id="score-dialog" aria-labelledby="dialog-title">
		<form id="score-form">
			<div class="dialog-head"><h2 id="dialog-title">라운드 기록 추가</h2><button class="icon-button" id="close-dialog" type="button" aria-label="닫기"><svg viewBox="0 0 20 20" fill="none"><path d="m5 5 10 10M15 5 5 15" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"/></svg></button></div>
			<div class="dialog-body">
				<div class="field"><label for="member-name">회원 이름 또는 닉네임</label><input id="member-name" name="name" list="member-options" maxlength="30" autocomplete="name" placeholder="이름이나 닉네임을 입력해 주세요" required></div>
				<div class="field"><label for="member-date">라운드 날짜</label><input id="member-date" name="date" type="date" required></div>
				<div class="field"><label for="member-course">골프장 (선택)</label><input id="member-course" name="course" maxlength="60" placeholder="골프장 이름을 입력해 주세요"></div>
				<div class="field"><label for="member-score" id="member-score-label">스크린 타수</label><input id="member-score" name="score" type="number" min="40" max="180" inputmode="numeric" placeholder="예: 85" required></div>
			</div>
			<div class="dialog-footer"><button class="secondary-button" id="cancel-dialog" type="button">취소</button><button class="primary-button" id="submit-button" type="submit">기록 저장</button></div>
		</form>
	</dialog>
	<datalist id="member-options"></datalist>
	<script>
		(function () {
			"use strict";
			const createXlsxWorkbook = ${createXlsxWorkbookSource};
		const pageParams = new URLSearchParams(window.location.search);
		const IS_MEMBER_VIEW = pageParams.get("view") === "members" || (!pageParams.has("view") && !pageParams.has("mode"));
		const IS_FIELD_MODE = pageParams.get("mode") === "field";
		const HANDICAP_MODE = IS_FIELD_MODE ? "field" : "screen";
			const STORAGE_KEY = IS_FIELD_MODE ? "field-handicap-scores-v1" : "roundlog-scores-v1";
			const D1_MIGRATION_KEY = "golf100-d1-migration-v1-" + HANDICAP_MODE;
			const INITIAL_DATA_KEY = IS_FIELD_MODE ? "field-handicap-initial-data-version" : "roundlog-initial-data-version";
			const INITIAL_DATA_VERSION = IS_FIELD_MODE ? "field-handicap-empty-v1" : "g-handicap-2026-12-28-v1";
			const MEMBERS_STORAGE_KEY = "roundlog-members-v1";
			const INITIAL_MEMBERS_KEY = "roundlog-initial-members-version";
			const INITIAL_MEMBERS_VERSION = "g-handicap-members-2026-12-28-v1";
			const INITIAL_RECORDS = IS_FIELD_MODE ? [] : ${initialRecordsJson};
			const INITIAL_MEMBERS = ${initialMembersJson};
			const modeName = IS_FIELD_MODE ? "필드" : "스크린";
			document.title = "내일은 깨백 | " + (IS_MEMBER_VIEW ? "회원 핸디" : modeName + " 핸디");
			document.getElementById("mode-eyebrow").textContent = IS_MEMBER_VIEW
				? "MEMBER HANDICAP · CLUB RANKING"
				: (IS_FIELD_MODE ? "FIELD" : "SCREEN") + " HANDICAP · CLUB RECORD";
			document.getElementById("page-heading").textContent = "나의 핸디는";
			document.getElementById("page-subtitle").textContent = IS_MEMBER_VIEW
				? "회원별 평균타수와 라운드 기록을 확인해요"
				: "날짜별로 모아보는 회원들의 " + modeName + " 핸디 기록";
			document.getElementById("member-score-label").textContent = modeName + " 타수";
			document.getElementById("member-page").hidden = !IS_MEMBER_VIEW;
			document.getElementById("round-page").hidden = IS_MEMBER_VIEW;
			document.querySelectorAll("[data-page-link]").forEach(function (link) {
				const active = link.dataset.pageLink === (IS_MEMBER_VIEW ? "members" : IS_FIELD_MODE ? "field" : "screen");
				link.classList.toggle("active", active);
				if (active) link.setAttribute("aria-current", "page");
				else link.removeAttribute("aria-current");
			});
			const koreanDate = new Intl.DateTimeFormat("ko-KR", { year: "numeric", month: "long", day: "numeric", weekday: "long" });
			const today = new Date();
			const todayKey = dateKey(today);
			let selectedDate = todayKey;
			let visibleMonth = new Date(today.getFullYear(), today.getMonth(), 1);
			let editingId = null;
			let noticeTimer;
			let databaseConnected = false;
			let refreshingDatabase = false;

			function dateKey(date) {
				return date.getFullYear() + "-" + String(date.getMonth() + 1).padStart(2, "0") + "-" + String(date.getDate()).padStart(2, "0");
			}

			function getDate(key) {
				const parts = key.split("-").map(Number);
				return new Date(parts[0], parts[1] - 1, parts[2]);
			}

			function formatOverPar(score) {
				const difference = Math.round((score - 72) * 10) / 10;
				if (difference === 0) return "E";
				const value = Number.isInteger(difference) ? String(Math.abs(difference)) : Math.abs(difference).toFixed(1);
				return difference > 0 ? "+" + value : "-" + value;
			}

			function formatTotalScore(score) {
				const rounded = Math.round(score * 10) / 10;
				return Number.isInteger(rounded) ? String(rounded) : rounded.toFixed(1);
			}

			function overParClass(score) {
				const difference = score - 72;
				return difference < 0 ? "under" : difference > 0 ? "over" : "even";
			}

			function escapeHtml(value) {
				return String(value).replace(/[&<>"']/g, function (character) {
					return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[character];
				});
			}

			function normalizeName(value) {
				return value.trim().toLocaleLowerCase("ko");
			}

			function uniqueNicknames(nicknames) {
				const seen = new Set();
				return nicknames.filter(function (nickname) {
					const key = normalizeName(nickname);
					if (!key || seen.has(key)) return false;
					seen.add(key);
					return true;
				});
			}

			function memberForNameOrNickname(value) {
				const key = normalizeName(value);
				return members.find(function (member) {
					return normalizeName(member.name) === key || member.nicknames.some(function (nickname) { return normalizeName(nickname) === key; });
				});
			}

			function canonicalMemberName(value) {
				const member = memberForNameOrNickname(value);
				return member ? member.name : value.trim();
			}

			function renderMemberOptions() {
				document.getElementById("member-options").innerHTML = members
					.map(function (member) { return '<option value="' + escapeHtml(member.name) + '"></option>'; })
					.join("");
			}

			function renderNicknames() {
				const member = members.find(function (item) { return normalizeName(item.name) === normalizeName(selectedMemberName); });
				const title = document.getElementById("nickname-section-title");
				const list = document.getElementById("nickname-list");
				if (!member) {
					title.textContent = "회원을 검색해 선택하면 닉네임을 확인하고 수정할 수 있습니다.";
					list.innerHTML = "";
					return;
				}
				title.textContent = member.name + "님의 닉네임";
				if (member.nicknames.length === 0) {
					list.innerHTML = '<span class="nickname-empty">등록된 닉네임이 없습니다.</span>';
					return;
				}
				list.innerHTML = member.nicknames.map(function (nickname, index) {
					return '<form class="nickname-edit-form" data-nickname-index="' + index + '"><div class="field"><label for="nickname-edit-' + index + '">닉네임 ' + (index + 1) + '</label><input id="nickname-edit-' + index + '" name="nickname" maxlength="30" value="' + escapeHtml(nickname) + '" required></div><button class="secondary-button" type="submit">저장</button></form>';
				}).join("");
			}

			function loadRecords() {
				try {
					const stored = localStorage.getItem(STORAGE_KEY);
					const parsed = stored === null ? [] : JSON.parse(stored);
					if (!Array.isArray(parsed) || parsed.some(function (record) {
						return !record || typeof record.id !== "string" || typeof record.date !== "string" || typeof record.name !== "string" || !Number.isInteger(record.score) || (record.course !== undefined && typeof record.course !== "string");
					})) {
						throw new Error("저장된 기록의 형식이 올바르지 않습니다.");
					}
					if (localStorage.getItem(INITIAL_DATA_KEY) !== INITIAL_DATA_VERSION) {
						const existingIds = new Set(parsed.map(function (record) { return record.id; }));
						const merged = INITIAL_RECORDS.filter(function (record) { return !existingIds.has(record.id); }).concat(parsed);
						localStorage.setItem(STORAGE_KEY, JSON.stringify(merged));
						localStorage.setItem(INITIAL_DATA_KEY, INITIAL_DATA_VERSION);
						return merged;
					}
					return parsed;
				} catch (error) {
					showNotice("기록을 불러오지 못했습니다. 브라우저 저장 공간을 확인해 주세요.", true);
					return [];
				}
			}

			function loadMembers() {
				try {
					const stored = localStorage.getItem(MEMBERS_STORAGE_KEY);
					const parsed = stored === null ? [] : JSON.parse(stored);
					if (!Array.isArray(parsed) || parsed.some(function (member) {
						return !member || typeof member.name !== "string" || !Array.isArray(member.nicknames) || member.nicknames.some(function (nickname) { return typeof nickname !== "string"; }) || (member.region !== undefined && typeof member.region !== "string");
					})) {
						throw new Error("저장된 회원 정보의 형식이 올바르지 않습니다.");
					}
					const normalized = parsed.map(function (member) {
						return { name: member.name, nicknames: member.nicknames, region: typeof member.region === "string" ? member.region : "" };
					});
					if (localStorage.getItem(INITIAL_MEMBERS_KEY) !== INITIAL_MEMBERS_VERSION) {
						const existingByName = new Map(normalized.map(function (member) { return [normalizeName(member.name), member]; }));
						const initialNames = new Set(INITIAL_MEMBERS.map(function (member) { return normalizeName(member.name); }));
						const merged = INITIAL_MEMBERS.map(function (member) {
							const existing = existingByName.get(normalizeName(member.name));
							return {
								name: member.name,
								nicknames: uniqueNicknames(member.nicknames.concat(existing ? existing.nicknames : [])),
								region: existing ? existing.region : "",
							};
						});
						merged.push(...normalized.filter(function (member) { return !initialNames.has(normalizeName(member.name)); }));
						localStorage.setItem(MEMBERS_STORAGE_KEY, JSON.stringify(merged));
						localStorage.setItem(INITIAL_MEMBERS_KEY, INITIAL_MEMBERS_VERSION);
						return merged;
					}
					if (parsed.some(function (member) { return typeof member.region !== "string"; })) {
						localStorage.setItem(MEMBERS_STORAGE_KEY, JSON.stringify(normalized));
					}
					return normalized;
				} catch (error) {
					showNotice("회원 정보를 불러오지 못했습니다. 브라우저 저장 공간을 확인해 주세요.", true);
					return [];
				}
			}

			async function requestJson(url, options) {
				const response = await fetch(url, options);
				let body;
				try {
					body = await response.json();
				} catch {
					throw new Error("공유 기록 서버의 응답을 읽지 못했습니다.");
				}
				if (!response.ok) {
					const message = body && typeof body.error === "string" ? body.error : "서버 요청에 실패했습니다.";
					throw new Error(message);
				}
				return body;
			}

			function cacheLocalState() {
				try {
					localStorage.setItem(STORAGE_KEY, JSON.stringify(records));
					localStorage.setItem(MEMBERS_STORAGE_KEY, JSON.stringify(members));
					localStorage.setItem(INITIAL_DATA_KEY, INITIAL_DATA_VERSION);
					localStorage.setItem(INITIAL_MEMBERS_KEY, INITIAL_MEMBERS_VERSION);
				} catch (error) {
					console.warn("공유 기록 로컬 캐시를 갱신하지 못했습니다.", error);
				}
			}

			let records = loadRecords();
			let members = loadMembers();
			let selectedMemberName = "";
			let memberPeriodStart = "";
			let memberPeriodEnd = "";
			let activeMemberPeriod = "all";
			let minimumAttendance = 0;
			if (records.length && !records.some(function (record) { return record.date === todayKey; })) {
				selectedDate = records.reduce(function (latest, record) { return record.date > latest ? record.date : latest; }, records[0].date);
				const latestDate = getDate(selectedDate);
				visibleMonth = new Date(latestDate.getFullYear(), latestDate.getMonth(), 1);
			}

			function recordsForMember(memberName) {
				const key = normalizeName(memberName);
				return records.filter(function (record) {
					return normalizeName(canonicalMemberName(record.name)) === key;
				});
			}

			function recordsForMemberInPeriod(memberName) {
				if (memberPeriodStart && memberPeriodEnd && memberPeriodStart > memberPeriodEnd) return [];
				return recordsForMember(memberName).filter(function (record) {
					return (!memberPeriodStart || record.date >= memberPeriodStart) &&
						(!memberPeriodEnd || record.date <= memberPeriodEnd);
				});
			}

			function subtractCalendarMonths(date, months) {
				const targetMonth = new Date(date.getFullYear(), date.getMonth() - months, 1);
				const lastDay = new Date(targetMonth.getFullYear(), targetMonth.getMonth() + 1, 0).getDate();
				return new Date(targetMonth.getFullYear(), targetMonth.getMonth(), Math.min(date.getDate(), lastDay));
			}

			function renderMemberPeriod() {
				const invalidRange = memberPeriodStart && memberPeriodEnd && memberPeriodStart > memberPeriodEnd;
				const summary = document.getElementById("member-period-summary");
				summary.textContent = invalidRange
					? "시작일은 종료일보다 늦을 수 없습니다."
					: memberPeriodStart && memberPeriodEnd
						? memberPeriodStart + " ~ " + memberPeriodEnd
						: memberPeriodStart
							? memberPeriodStart + " 이후"
							: memberPeriodEnd
								? memberPeriodEnd + "까지"
								: "전체 기간의 기록을 집계합니다.";
				summary.classList.toggle("error", Boolean(invalidRange));
				document.querySelectorAll("[data-member-period]").forEach(function (button) {
					button.setAttribute("aria-pressed", String(button.dataset.memberPeriod === activeMemberPeriod));
				});
			}

			function selectMemberPeriod(period) {
				memberPeriodStart = "";
				memberPeriodEnd = "";
				if (period !== "all") {
					const months = period === "month" ? 1 : period === "quarter" ? 3 : 12;
					memberPeriodStart = dateKey(subtractCalendarMonths(today, months));
					memberPeriodEnd = todayKey;
				}
				activeMemberPeriod = period;
				document.getElementById("member-period-start").value = memberPeriodStart;
				document.getElementById("member-period-end").value = memberPeriodEnd;
				renderMemberPeriod();
				renderMemberList();
				renderMemberDetails();
			}

			function updateMemberPeriodFromDates() {
				memberPeriodStart = document.getElementById("member-period-start").value;
				memberPeriodEnd = document.getElementById("member-period-end").value;
				activeMemberPeriod = "custom";
				renderMemberPeriod();
				renderMemberList();
				renderMemberDetails();
			}

			function updateMinimumAttendance() {
				const input = document.getElementById("minimum-attendance");
				const message = document.getElementById("member-attendance-message");
				const value = Number(input.value);
				if (!input.value || !Number.isSafeInteger(value) || value < 0) {
					input.setAttribute("aria-invalid", "true");
					message.classList.add("error");
					message.textContent = "0 이상의 정수를 입력해 주세요.";
					return;
				}
				minimumAttendance = value;
				input.removeAttribute("aria-invalid");
				message.classList.remove("error");
				message.textContent = value === 0
					? "0이면 참석 횟수 제한이 없습니다."
					: minimumAttendance + "회 이상 참석한 회원만 표시합니다.";
				renderMemberList();
			}

			function rankedMembersByAverage() {
				const rankedMembers = members.map(function (member) {
					const memberRecords = recordsForMemberInPeriod(member.name);
					const average = memberRecords.length
						? memberRecords.reduce(function (sum, record) { return sum + record.score; }, 0) / memberRecords.length
						: null;
					return { member: member, rounds: memberRecords.length, average: average, rank: null };
				}).filter(function (item) {
					return item.rounds >= minimumAttendance;
				}).sort(function (left, right) {
					if (left.average === null && right.average !== null) return 1;
					if (left.average !== null && right.average === null) return -1;
					return (left.average || 0) - (right.average || 0) || left.member.name.localeCompare(right.member.name, "ko");
				});
				let currentRank = 0;
				let previousAverage = null;
				rankedMembers.forEach(function (item, index) {
					if (item.average === null) return;
					if (item.average !== previousAverage) currentRank = index + 1;
					item.rank = currentRank;
					previousAverage = item.average;
				});
				return rankedMembers;
			}

			function renderMemberSearchResults() {
				const search = normalizeName(document.getElementById("member-info-search").value);
				const results = document.getElementById("member-info-search-results");
				if (!search) {
					results.innerHTML = '<div class="member-search-hint">회원 이름이나 닉네임을 입력해 검색하세요.</div>';
					return;
				}
				const matches = members.filter(function (member) {
					return [member.name].concat(member.nicknames).some(function (value) { return normalizeName(value).includes(search); });
				});
				results.innerHTML = matches.length
					? matches.map(function (member) {
						const nicknames = member.nicknames.length ? member.nicknames.join(" · ") : "닉네임 없음";
						const selected = normalizeName(member.name) === normalizeName(selectedMemberName);
						return '<button class="member-info-search-result" type="button" data-search-member="' + escapeHtml(member.name) + '" aria-pressed="' + selected + '"><strong>' + escapeHtml(member.name) + '</strong><small>' + escapeHtml(nicknames) + "</small></button>";
					}).join("")
					: '<div class="member-empty">검색 결과가 없습니다.</div>';
			}

			function renderMemberList() {
				const rankedMembers = rankedMembersByAverage();
				document.getElementById("member-list-count").textContent = rankedMembers.length + "명";
				document.getElementById("member-list").innerHTML = rankedMembers.length
					? rankedMembers.map(function (item) {
						const member = item.member;
						const nicknameText = member.nicknames.length ? member.nicknames.join(" · ") : "닉네임 없음";
						const selected = normalizeName(member.name) === normalizeName(selectedMemberName);
						const average = item.average === null ? "—" : formatOverPar(item.average);
						const averageClass = item.average === null ? "" : overParClass(item.average);
						const detail = item.average === null ? "기록 없음" : formatTotalScore(item.average) + "타 · " + item.rounds + "회";
						const rankText = item.rank === null ? "—" : item.rank + "위";
						const rankClass = item.rank === null ? " unranked" : "";
						const rankLabel = item.rank === null ? "기록 없음" : "평균타수 " + item.rank + "위";
						return '<button class="member-list-item' + (selected ? " selected" : "") + '" type="button" data-select-member="' + escapeHtml(member.name) + '" aria-pressed="' + selected + '"><span class="member-list-info"><strong><span class="member-rank' + rankClass + '" aria-label="' + rankLabel + '">' + rankText + "</span>" + escapeHtml(member.name) + "</strong><small>" + escapeHtml(nicknameText) + '</small></span><span class="member-list-meta"><strong class="stat-over-par ' + averageClass + '">' + average + "</strong><small>" + detail + "</small></span></button>";
					}).join("")
					: '<div class="member-empty">조건에 맞는 회원이 없습니다.</div>';
			}

			function renderMemberDetails() {
				const member = members.find(function (item) { return normalizeName(item.name) === normalizeName(selectedMemberName); });
				const profile = document.getElementById("member-profile");
				const stats = document.getElementById("member-stats");
				const history = document.getElementById("member-history");
				const regionForm = document.getElementById("region-form");
				if (!member) {
					profile.innerHTML = '<div class="member-empty">회원 목록에서 선택하거나 오른쪽 검색창에서 회원을 검색해 주세요.</div>';
					stats.innerHTML = "";
					document.getElementById("member-region").value = "";
					regionForm.hidden = true;
					history.innerHTML = '<div class="member-empty">회원별 라운드 기록이 여기에 표시됩니다.</div>';
					return;
				}
				regionForm.hidden = false;
				document.getElementById("member-region").value = member.region || "";
				const memberRecords = recordsForMemberInPeriod(member.name);
				const total = memberRecords.reduce(function (sum, record) { return sum + record.score; }, 0);
				const average = memberRecords.length ? total / memberRecords.length : null;
				const best = memberRecords.length ? Math.min.apply(null, memberRecords.map(function (record) { return record.score; })) : null;
				const highest = memberRecords.length ? Math.max.apply(null, memberRecords.map(function (record) { return record.score; })) : null;
				profile.innerHTML = '<div class="member-profile"><h3>' + escapeHtml(member.name) + '</h3><p>' + escapeHtml(member.region || "지역 미등록") + " · " + member.nicknames.length + "개 닉네임 · " + memberRecords.length + "회 라운드</p></div>";
				stats.innerHTML = '<div class="member-stat"><p>라운드 수</p><strong>' + memberRecords.length + '회</strong><small>선택 기간 기록</small></div>'
					+ '<div class="member-stat"><p>평균 오버파</p><strong class="stat-over-par ' + (average === null ? "" : overParClass(average)) + '">' + (average === null ? "—" : formatOverPar(average)) + '</strong><small>' + (average === null ? "총타수 없음" : "PAR · " + formatTotalScore(average) + "타") + "</small></div>"
					+ '<div class="member-stat"><p>베스트 오버파</p><strong class="stat-over-par ' + (best === null ? "" : overParClass(best)) + '">' + (best === null ? "—" : formatOverPar(best)) + '</strong><small>' + (best === null ? "기록 없음" : formatTotalScore(best) + "타") + "</small></div>"
					+ '<div class="member-stat"><p>최고 오버파</p><strong class="stat-over-par ' + (highest === null ? "" : overParClass(highest)) + '">' + (highest === null ? "—" : formatOverPar(highest)) + '</strong><small>' + (highest === null ? "기록 없음" : formatTotalScore(highest) + "타") + "</small></div>";
				const memberHistory = memberRecords.slice().sort(function (left, right) { return right.date.localeCompare(left.date) || left.score - right.score; });
				history.innerHTML = memberHistory.length
					? memberHistory.map(function (record) {
						return '<div class="history-row"><span>' + record.date + '</span><span class="history-course">' + escapeHtml(record.course || "—") + '</span><span class="history-score"><strong class="score ' + overParClass(record.score) + '">' + formatOverPar(record.score) + '</strong><small>' + record.score + "타</small></span><button class='action-button' type='button' data-edit-round='" + escapeHtml(record.id) + "' aria-label='" + record.date + " 라운드 기록 수정'><svg viewBox='0 0 20 20' fill='none' aria-hidden='true'><path d='m12.5 5 2.5 2.5M4 16l3.5-.8L15.7 7a1.8 1.8 0 0 0-2.5-2.5L5 12.8 4 16Z' stroke='currentColor' stroke-width='1.4' stroke-linecap='round' stroke-linejoin='round'/></svg></button></div>";
					}).join("")
					: '<div class="member-empty">아직 라운드 기록이 없습니다.</div>';
			}

			async function saveRecord(record) {
				try {
					await requestJson("/api/records", {
						method: "PUT",
						headers: { "Content-Type": "application/json" },
						body: JSON.stringify({ mode: HANDICAP_MODE, record: record }),
					});
					return true;
				} catch (error) {
					showNotice("클라우드에 기록을 저장하지 못했습니다. " + error.message, true);
					return false;
				}
			}

			async function removeRecordFromDatabase(id) {
				try {
					await requestJson("/api/records?mode=" + HANDICAP_MODE + "&id=" + encodeURIComponent(id), {
						method: "DELETE",
					});
					return true;
				} catch (error) {
					showNotice("클라우드에서 기록을 삭제하지 못했습니다. " + error.message, true);
					return false;
				}
			}

			async function saveMember(member) {
				try {
					await requestJson("/api/members", {
						method: "PUT",
						headers: { "Content-Type": "application/json" },
						body: JSON.stringify(member),
					});
					cacheLocalState();
					return true;
				} catch (error) {
					showNotice("클라우드에 회원 정보를 저장하지 못했습니다. " + error.message, true);
					return false;
				}
			}

			function validateRemoteState(state) {
				if (
					!state ||
					!Array.isArray(state.records) ||
					!Array.isArray(state.members) ||
					state.records.some(function (record) {
						return !record || typeof record.id !== "string" || typeof record.date !== "string" || typeof record.name !== "string" || typeof record.course !== "string" || !Number.isInteger(record.score);
					}) ||
					state.members.some(function (member) {
						return !member || typeof member.name !== "string" || !Array.isArray(member.nicknames) || member.nicknames.some(function (nickname) { return typeof nickname !== "string"; }) || typeof member.region !== "string";
					})
				) {
					throw new Error("서버의 공유 기록 형식이 올바르지 않습니다.");
				}
				return state;
			}

			function applyRemoteState(state, selectLatestDate) {
				records = state.records;
				members = state.members;
				cacheLocalState();
				if (selectedMemberName && !members.some(function (member) { return normalizeName(member.name) === normalizeName(selectedMemberName); })) {
					selectedMemberName = "";
				}
				if (selectLatestDate && records.length) {
					selectedDate = records.some(function (record) { return record.date === todayKey; })
						? todayKey
						: records.reduce(function (latest, record) { return record.date > latest ? record.date : latest; }, records[0].date);
					const latestDate = getDate(selectedDate);
					visibleMonth = new Date(latestDate.getFullYear(), latestDate.getMonth(), 1);
				}
				renderMemberOptions();
				renderNicknames();
				renderMemberList();
				renderMemberSearchResults();
				renderMemberDetails();
				render();
			}

			async function synchronizeWithDatabase() {
				const main = document.querySelector("main");
				main.setAttribute("aria-busy", "true");
				try {
					await requestJson("/api/data?mode=" + HANDICAP_MODE);
					if (localStorage.getItem(D1_MIGRATION_KEY) !== "complete") {
						const localRecordIds = new Set(records.map(function (record) { return record.id; }));
						const deletedRecordIds = HANDICAP_MODE === "screen" && localStorage.getItem(INITIAL_DATA_KEY) === INITIAL_DATA_VERSION
							? INITIAL_RECORDS.filter(function (record) { return !localRecordIds.has(record.id); }).map(function (record) { return record.id; })
							: [];
						await requestJson("/api/migrate", {
							method: "POST",
							headers: { "Content-Type": "application/json" },
							body: JSON.stringify({
								mode: HANDICAP_MODE,
								records: records,
								members: members,
								deletedRecordIds: deletedRecordIds,
							}),
						});
						try {
							localStorage.setItem(D1_MIGRATION_KEY, "complete");
						} catch (error) {
							console.warn("로컬 이전 완료 표시를 저장하지 못했습니다.", error);
						}
					}

					const state = validateRemoteState(await requestJson("/api/data?mode=" + HANDICAP_MODE));
					applyRemoteState(state, true);
					databaseConnected = true;
					main.removeAttribute("aria-busy");
				} catch (error) {
					showNotice("공유 기록을 불러오지 못했습니다. " + error.message, true);
				}
			}

			async function refreshSharedState() {
				if (!databaseConnected || refreshingDatabase) return;
				refreshingDatabase = true;
				try {
					const state = validateRemoteState(await requestJson("/api/data?mode=" + HANDICAP_MODE));
					const latestKnownDate = records.reduce(function (latest, record) {
						return record.date > latest ? record.date : latest;
					}, "");
					const wasViewingLatestDate = Boolean(latestKnownDate) && selectedDate === latestKnownDate;
					const previousState = JSON.stringify([records, members]);
					applyRemoteState(state, wasViewingLatestDate);
					if (JSON.stringify([records, members]) !== previousState) {
						showNotice("다른 기기에서 공유 기록이 업데이트됐어요.");
					}
				} catch (error) {
					showNotice("공유 기록을 새로고침하지 못했습니다. " + error.message, true);
				} finally {
					refreshingDatabase = false;
				}
			}

			function showNotice(message, isError) {
				const notice = document.getElementById("notice");
				notice.textContent = message;
				notice.classList.toggle("error", Boolean(isError));
				notice.hidden = false;
				window.clearTimeout(noticeTimer);
				noticeTimer = window.setTimeout(function () { notice.hidden = true; }, 3500);
			}

			function renderCalendar() {
				const year = visibleMonth.getFullYear();
				const month = visibleMonth.getMonth();
				document.getElementById("month-label").textContent = year + "년 " + (month + 1) + "월";
				const firstDay = new Date(year, month, 1);
				const start = new Date(year, month, 1 - firstDay.getDay());
				const recordDates = new Set(records.map(function (record) { return record.date; }));
				let days = "";
				for (let i = 0; i < 42; i++) {
					const day = new Date(start.getFullYear(), start.getMonth(), start.getDate() + i);
					const key = dateKey(day);
					const classes = ["calendar-day"];
					if (day.getMonth() !== month) classes.push("outside");
					if (key === todayKey) classes.push("today");
					if (key === selectedDate) classes.push("selected");
					if (recordDates.has(key)) classes.push("has-scores");
					days += '<button type="button" class="' + classes.join(" ") + '" data-date="' + key + '" aria-label="' + koreanDate.format(day) + (recordDates.has(key) ? ", 기록 있음" : "") + '" aria-pressed="' + (key === selectedDate) + '">' + day.getDate() + "</button>";
				}
				document.getElementById("calendar-grid").innerHTML = days;
			}

			function renderRecords() {
				const dayRecords = records.filter(function (record) { return record.date === selectedDate; })
					.sort(function (left, right) { return left.score - right.score || left.name.localeCompare(right.name, "ko"); });
				const filtered = dayRecords.filter(function (record) {
					const query = normalizeName(document.getElementById("search-input").value);
					const member = memberForNameOrNickname(record.name);
					const searchableNames = [record.name].concat(member ? [member.name].concat(member.nicknames) : []);
					return searchableNames.some(function (name) { return normalizeName(name).includes(query); });
				});
				const scores = dayRecords.map(function (record) { return record.score; });
				const average = scores.length ? Math.round(scores.reduce(function (sum, score) { return sum + score; }, 0) / scores.length) : null;
				const best = scores.length ? Math.min.apply(null, scores) : null;
				const selected = getDate(selectedDate);
				document.getElementById("selected-date-title").textContent = koreanDate.format(selected);
				document.getElementById("selected-date-subtitle").textContent = selectedDate === todayKey ? "오늘의 기록" : "라운드 기록";
				const memberCount = new Set(dayRecords.map(function (record) {
					return record.name.trim().toLocaleLowerCase("ko");
				})).size;
				document.getElementById("member-count").innerHTML = memberCount + "<small>명</small>";
				document.getElementById("average-score").innerHTML = average === null
					? "—<small>총타수</small>"
					: '<span class="stat-over-par ' + overParClass(average) + '">' + formatOverPar(average) + "</span><small>PAR · " + average + "타</small>";
				document.getElementById("best-score").innerHTML = best === null
					? "—<small>총타수</small>"
					: '<span class="stat-over-par ' + overParClass(best) + '">' + formatOverPar(best) + "</span><small>PAR · " + best + "타</small>";
				document.getElementById("round-count").textContent = dayRecords.length + "개의 기록";

				const content = document.getElementById("records-content");
				if (filtered.length === 0) {
					const searching = document.getElementById("search-input").value.trim().length > 0;
					content.innerHTML = '<div class="empty-state"><div class="empty-icon"><svg viewBox="0 0 24 24" fill="none" aria-hidden="true"><path d="M7 20V5m0 1c4-2 7 2 11 0v9c-4 2-7-2-11 0" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/></svg></div><strong>' + (searching ? "검색 결과가 없어요" : "아직 기록이 없어요") + '</strong><p>' + (searching ? "다른 이름으로 검색해 보세요." : "첫 라운드 점수를 기록해 보세요.") + '</p>' + (searching ? "" : '<button class="primary-button" type="button" data-action="add"><svg viewBox="0 0 20 20" fill="none" aria-hidden="true"><path d="M10 4v12M4 10h12" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/></svg>점수 기록하기</button>') + "</div>";
					return;
				}

				const rows = filtered.map(function (record, index) {
					const overPar = formatOverPar(record.score);
					const noteClass = overParClass(record.score);
					const initials = Array.from(record.name.trim())[0] || "?";
					const rankClass = index < 3 ? "rank top" : "rank";
					const member = memberForNameOrNickname(record.name);
					const nicknameText = member ? member.nicknames.join(" · ") : "";
					const nicknameMarkup = nicknameText ? "<small class='member-nicknames'>" + escapeHtml(nicknameText) + "</small>" : "";
					return "<tr><td><span class='" + rankClass + "'>" + String(index + 1).padStart(2, "0") + "</span></td><td><div class='member-cell'><span class='member-avatar alt-" + (index % 4) + "'>" + escapeHtml(initials) + "</span><span class='member-info'><span class='member-full-name'>" + escapeHtml(record.name) + "</span>" + nicknameMarkup + "</span></div></td><td class='course-cell'>" + escapeHtml(record.course || "—") + "</td><td><span class='score " + noteClass + "'>" + overPar + "</span><span class='score-note'>" + record.score + "타</span></td><td><div class='action-cell'><button class='action-button' type='button' data-action='edit' data-id='" + escapeHtml(record.id) + "' aria-label='" + escapeHtml(record.name) + " 기록 수정'><svg viewBox='0 0 20 20' fill='none' aria-hidden='true'><path d='m12.5 5 2.5 2.5M4 16l3.5-.8L15.7 7a1.8 1.8 0 0 0-2.5-2.5L5 12.8 4 16Z' stroke='currentColor' stroke-width='1.4' stroke-linecap='round' stroke-linejoin='round'/></svg></button><button class='action-button delete' type='button' data-action='delete' data-id='" + escapeHtml(record.id) + "' aria-label='" + escapeHtml(record.name) + " 기록 삭제'><svg viewBox='0 0 20 20' fill='none' aria-hidden='true'><path d='M4.5 6h11m-9.5 0 .7 9h5.6l.7-9M8 6V4.5h4V6m-3 2v4m2-4v4' stroke='currentColor' stroke-width='1.4' stroke-linecap='round' stroke-linejoin='round'/></svg></button></div></td></tr>";
				}).join("");
				content.innerHTML = "<div class='table-wrap'><table><thead><tr><th scope='col'>순위</th><th scope='col'>회원</th><th scope='col'>골프장</th><th scope='col'>오버파</th><th scope='col'><span class='sr-only'>기록 관리</span></th></tr></thead><tbody>" + rows + "</tbody></table></div>";
			}

			function render() {
				renderCalendar();
				renderRecords();
			}

			function openDialog(record) {
				editingId = record ? record.id : null;
				document.getElementById("dialog-title").textContent = record ? "라운드 기록 수정" : "라운드 기록 추가";
				document.getElementById("submit-button").textContent = record ? "수정 내용 저장" : "기록 저장";
				document.getElementById("member-name").value = record ? record.name : "";
				document.getElementById("member-date").value = record ? record.date : selectedDate;
				document.getElementById("member-course").value = record ? record.course || "" : "";
				document.getElementById("member-score").value = record ? String(record.score) : "";
				document.getElementById("score-dialog").showModal();
				document.getElementById("member-name").focus();
			}

			async function readExportRecords(mode) {
				const state = await requestJson("/api/data?mode=" + mode);
				if (!state || !Array.isArray(state.records)) {
					throw new Error("서버에서 기록 목록을 확인할 수 없습니다.");
				}
				return state.records;
			}

			async function exportAllRecords() {
				try {
					const headers = ["라운드 날짜", "회원명", "닉네임", "골프장", "총타수", "오버파"];
					function exportRows(sourceRecords) {
						const rows = sourceRecords.slice().sort(function (left, right) {
							return left.date.localeCompare(right.date) || left.name.localeCompare(right.name, "ko");
						}).map(function (record) {
							const member = memberForNameOrNickname(record.name);
							return [
								record.date,
								member ? member.name : record.name,
								member ? member.nicknames.join(", ") : "",
								record.course || "",
								record.score,
								formatOverPar(record.score),
							];
						});
						return [headers].concat(rows);
					}
					const [screenRecords, fieldRecords] = await Promise.all([
						readExportRecords("screen"),
						readExportRecords("field"),
					]);
					const screenRows = exportRows(screenRecords);
					const fieldRows = exportRows(fieldRecords);
					const workbook = createXlsxWorkbook([
						{ name: "스크린 핸디", rows: screenRows },
						{ name: "필드 핸디", rows: fieldRows },
					]);
					const blob = new Blob([workbook], {
						type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
					});
					const downloadLink = document.createElement("a");
					const url = URL.createObjectURL(blob);
					downloadLink.href = url;
					downloadLink.download = "내일은깨백_전체기록_" + dateKey(new Date()) + ".xlsx";
					document.body.appendChild(downloadLink);
					downloadLink.click();
					downloadLink.remove();
					window.setTimeout(function () { URL.revokeObjectURL(url); }, 1000);
					showNotice("스크린·필드 전체 기록을 엑셀 파일로 내려받았어요.");
				} catch (error) {
					showNotice("엑셀 내보내기에 실패했습니다. " + error.message, true);
				}
			}

			document.getElementById("export-button").addEventListener("click", exportAllRecords);
			document.getElementById("previous-month").addEventListener("click", function () {
				visibleMonth = new Date(visibleMonth.getFullYear(), visibleMonth.getMonth() - 1, 1);
				renderCalendar();
			});
			document.getElementById("next-month").addEventListener("click", function () {
				visibleMonth = new Date(visibleMonth.getFullYear(), visibleMonth.getMonth() + 1, 1);
				renderCalendar();
			});
			document.getElementById("today-button").addEventListener("click", function () {
				selectedDate = todayKey;
				visibleMonth = new Date(today.getFullYear(), today.getMonth(), 1);
				render();
			});
			document.getElementById("calendar-grid").addEventListener("click", function (event) {
				const button = event.target.closest("[data-date]");
				if (!button) return;
				selectedDate = button.dataset.date;
				const date = getDate(selectedDate);
				visibleMonth = new Date(date.getFullYear(), date.getMonth(), 1);
				render();
			});
			document.getElementById("date-add-button").addEventListener("click", function () { openDialog(null); });
			document.getElementById("close-dialog").addEventListener("click", function () { document.getElementById("score-dialog").close(); });
			document.getElementById("cancel-dialog").addEventListener("click", function () { document.getElementById("score-dialog").close(); });
			document.getElementById("minimum-attendance").addEventListener("input", updateMinimumAttendance);
			document.getElementById("member-info-search").addEventListener("input", function () {
				selectedMemberName = "";
				renderMemberSearchResults();
				renderNicknames();
				renderMemberList();
				renderMemberDetails();
			});
			document.getElementById("member-info-search-results").addEventListener("click", function (event) {
				const button = event.target.closest("[data-search-member]");
				if (!button) return;
				selectedMemberName = button.dataset.searchMember;
				document.getElementById("member-info-search").value = "";
				renderMemberSearchResults();
				renderNicknames();
				renderMemberList();
				renderMemberDetails();
			});
			document.querySelectorAll("[data-member-period]").forEach(function (button) {
				button.addEventListener("click", function () { selectMemberPeriod(button.dataset.memberPeriod); });
			});
			document.getElementById("member-period-start").addEventListener("input", updateMemberPeriodFromDates);
			document.getElementById("member-period-end").addEventListener("input", updateMemberPeriodFromDates);
			document.getElementById("member-list").addEventListener("click", function (event) {
				const button = event.target.closest("[data-select-member]");
				if (!button) return;
				selectedMemberName = button.dataset.selectMember;
				document.getElementById("member-info-search").value = "";
				renderMemberSearchResults();
				renderNicknames();
				renderMemberList();
				renderMemberDetails();
			});
			document.getElementById("member-history").addEventListener("click", function (event) {
				const button = event.target.closest("[data-edit-round]");
				if (!button) return;
				const record = records.find(function (item) { return item.id === button.dataset.editRound; });
				if (record) openDialog(record);
			});
			document.getElementById("region-form").addEventListener("submit", async function (event) {
				event.preventDefault();
				const member = members.find(function (item) { return normalizeName(item.name) === normalizeName(selectedMemberName); });
				if (!member) {
					showNotice("지역을 저장할 회원을 먼저 선택해 주세요.", true);
					return;
				}
				const region = document.getElementById("member-region").value.trim();
				const previousMembers = members;
				members = members.map(function (item) {
					return item === member ? { name: item.name, nicknames: item.nicknames, region: region } : item;
				});
				const updatedMember = members.find(function (item) { return normalizeName(item.name) === normalizeName(member.name); });
				if (!await saveMember(updatedMember)) {
					members = previousMembers;
					return;
				}
				renderMemberDetails();
				showNotice("거주 지역을 저장했어요.");
			});
			document.getElementById("nickname-list").addEventListener("submit", async function (event) {
				const form = event.target.closest("[data-nickname-index]");
				if (!form) return;
				event.preventDefault();
				const member = members.find(function (item) { return normalizeName(item.name) === normalizeName(selectedMemberName); });
				if (!member) return;
				const nicknameIndex = Number(form.dataset.nicknameIndex);
				const nicknameInput = form.querySelector('input[name="nickname"]');
				const nickname = nicknameInput.value.trim();
				if (!Number.isInteger(nicknameIndex) || nicknameIndex < 0 || nicknameIndex >= member.nicknames.length) {
					showNotice("수정할 닉네임을 찾을 수 없습니다.", true);
					return;
				}
				if (!nickname) {
					showNotice("닉네임을 입력해 주세요.", true);
					return;
				}
				if (normalizeName(member.name) === normalizeName(nickname)) {
					showNotice("회원 이름과 다른 닉네임을 입력해 주세요.", true);
					return;
				}
				if (member.nicknames.some(function (item, index) { return index !== nicknameIndex && normalizeName(item) === normalizeName(nickname); })) {
					showNotice("이미 등록된 닉네임입니다.", true);
					return;
				}
				const nicknameOwner = memberForNameOrNickname(nickname);
				if (nicknameOwner && nicknameOwner !== member) {
					showNotice("다른 회원이 사용 중인 이름 또는 닉네임입니다.", true);
					return;
				}
				if (nickname === member.nicknames[nicknameIndex]) return;
				const previousMembers = members;
				members = members.map(function (item) {
					return item === member
						? { name: item.name, nicknames: item.nicknames.map(function (value, index) { return index === nicknameIndex ? nickname : value; }), region: item.region }
						: item;
				});
				const updatedMember = members.find(function (item) { return normalizeName(item.name) === normalizeName(member.name); });
				if (!await saveMember(updatedMember)) {
					members = previousMembers;
					return;
				}
				renderNicknames();
				renderMemberList();
				renderMemberSearchResults();
				renderMemberDetails();
				renderRecords();
				showNotice("닉네임을 수정했어요.");
			});
			document.getElementById("search-input").addEventListener("input", renderRecords);
			document.getElementById("score-form").addEventListener("submit", async function (event) {
				event.preventDefault();
				const name = canonicalMemberName(document.getElementById("member-name").value);
				const date = document.getElementById("member-date").value;
				const course = document.getElementById("member-course").value.trim();
				const score = Number(document.getElementById("member-score").value);
				if (!name || !date || !Number.isInteger(score) || score < 40 || score > 180) {
					showNotice("회원 이름, 라운드 날짜와 40~180 사이의 점수를 입력해 주세요.", true);
					return;
				}
				const isEditing = Boolean(editingId);
				let record;
				if (isEditing) {
					const existingRecord = records.find(function (item) { return item.id === editingId; });
					if (!existingRecord) {
						showNotice("수정할 기록을 찾을 수 없습니다.", true);
						document.getElementById("score-dialog").close();
						return;
					}
					record = { id: existingRecord.id, date: date, name: name, course: course, score: score };
				} else {
					record = { id: crypto.randomUUID(), date: date, name: name, course: course, score: score };
				}
				const submitButton = document.getElementById("submit-button");
				submitButton.disabled = true;
				const saved = await saveRecord(record);
				submitButton.disabled = false;
				if (!saved) return;
				records = isEditing
					? records.map(function (item) { return item.id === record.id ? record : item; })
					: records.concat(record);
				cacheLocalState();
				showNotice(isEditing ? "기록을 수정했어요." : "새 기록을 저장했어요.");
				selectedDate = date;
				const updatedDate = getDate(selectedDate);
				visibleMonth = new Date(updatedDate.getFullYear(), updatedDate.getMonth(), 1);
				document.getElementById("score-dialog").close();
				render();
				if (IS_MEMBER_VIEW) {
					renderMemberList();
					renderMemberDetails();
				}
			});
			document.getElementById("records-content").addEventListener("click", async function (event) {
				const button = event.target.closest("[data-action]");
				if (!button) return;
				if (button.dataset.action === "add") {
					openDialog(null);
					return;
				}
				const record = records.find(function (item) { return item.id === button.dataset.id; });
				if (!record) return;
				if (button.dataset.action === "edit") {
					openDialog(record);
				} else if (button.dataset.action === "delete" && window.confirm(record.name + "님의 " + record.score + "타 기록을 삭제할까요?")) {
					if (!await removeRecordFromDatabase(record.id)) return;
					records = records.filter(function (item) { return item.id !== record.id; });
					cacheLocalState();
					showNotice("기록을 삭제했어요.");
					render();
					if (IS_MEMBER_VIEW) {
						renderMemberList();
						renderMemberDetails();
					}
				}
			});

			renderMemberOptions();
			renderNicknames();
			renderMemberPeriod();
			renderMemberList();
			renderMemberSearchResults();
			renderMemberDetails();
			render();
			document.addEventListener("visibilitychange", function () {
				if (document.visibilityState === "visible") void refreshSharedState();
			});
			window.addEventListener("focus", function () { void refreshSharedState(); });
			void synchronizeWithDatabase();
		})();
	</script>
</body>
</html>`;
