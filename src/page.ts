import { initialRecords } from "./initial-records";
import { initialMembers } from "./initial-members";
import { createBalancedTeams, parseTeamGroups, teamHandicap } from "./team-builder";
import { createBackupWorkbook, createXlsxWorkbook } from "./xlsx";

const initialRecordsJson = JSON.stringify(initialRecords).replaceAll("<", String.raw`\u003c`);
const initialMembersJson = JSON.stringify(initialMembers).replaceAll("<", String.raw`\u003c`);
const createBalancedTeamsSource = createBalancedTeams.toString();
const teamHandicapSource = teamHandicap.toString();
const parseTeamGroupsSource = parseTeamGroups.toString();
const createXlsxWorkbookSource = createXlsxWorkbook.toString();
const createBackupWorkbookSource = createBackupWorkbook.toString();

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
		.stat-value .score { font-size: inherit; }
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
		#backup-dialog { width: min(760px, calc(100% - 32px)); max-height: calc(100% - 32px); }
		.backup-body { max-height: calc(100vh - 180px); overflow-y: auto; }
		.backup-help, .backup-status { margin: 0; color: var(--muted); font-size: 11px; line-height: 1.6; }
		.backup-status.error { color: #943f35; }
		.backup-actions { display: flex; flex-wrap: wrap; gap: 8px; }
		.backup-actions[hidden] { display: none; }
		.backup-file input { height: auto; padding: 10px; }
		.backup-conflicts { display: grid; max-height: 320px; gap: 8px; overflow-y: auto; }
		.backup-conflict { padding: 10px; border: 1px solid var(--line); border-radius: 8px; font-size: 11px; }
		.backup-conflict summary { cursor: pointer; font-weight: 600; }
		.backup-compare { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 8px; margin: 8px 0; }
		.backup-compare pre { max-height: 180px; overflow: auto; margin: 4px 0; padding: 8px; background: #f5f6f2; font-size: 10px; white-space: pre-wrap; overflow-wrap: anywhere; }
		.backup-member-compare { width: 100%; margin: 8px 0; border-collapse: collapse; table-layout: fixed; }
		.backup-member-compare th, .backup-member-compare td { padding: 6px; border: 1px solid var(--line); text-align: left; overflow-wrap: anywhere; }
		.backup-member-compare th:first-child { width: 20%; }
		.backup-member-compare .changed { background: #fff1d8; }
		.backup-conflict select { width: 100%; min-height: 36px; border: 1px solid var(--line); border-radius: 7px; background: white; font: inherit; }
		.backup-summary { padding: 10px; border-radius: 8px; background: var(--green-light); font-size: 11px; line-height: 1.6; }
		.backup-summary ul { margin: 6px 0 0; padding-left: 20px; }
		.export-button { display: inline-flex; align-items: center; gap: 6px; }
		.export-button svg { width: 13px; height: 13px; }
		.member-page-heading { display: flex; align-items: baseline; justify-content: space-between; gap: 12px; margin: 0 0 12px; }
		.member-page-heading h2 { margin: 0; font-size: 16px; }
		.member-page-heading p { margin: 0; color: var(--muted); font-size: 11px; }
		.member-filter-bar { display: grid; grid-template-columns: minmax(0, 1fr); gap: 12px; margin-bottom: 12px; }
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
		.member-list-meta .score { font-size: 15px; }
		.member-list-meta small { color: #8b938a; font-size: 9px; white-space: nowrap; }
		.member-detail-panel { min-width: 0; overflow-y: auto; padding: 22px; }
		.member-period { display: grid; gap: 10px; padding: 13px; border: 1px solid var(--line); border-radius: 9px; background: #fbfcfa; }
		.member-period-heading { display: flex; align-items: baseline; justify-content: space-between; gap: 8px; }
		.member-period-heading h3 { margin: 0; font-size: 12px; }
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
		.member-info-form { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); align-items: end; gap: 8px; }
		.member-info-form[hidden], .team-page[hidden] { display: none; }
		.member-info-form select, .team-options select { width: 100%; height: 42px; padding: 0 9px; border: 1px solid #e2e7df; border-radius: 7px; background: white; font: inherit; font-size: 11px; }
		.member-info-form .secondary-button { min-height: 42px; }
		.member-info-edit-grid { display: grid; grid-template-columns: minmax(0, 1fr) minmax(220px, .8fr); align-items: start; gap: 18px; }
		.member-nickname-section { padding: 0; }
		.member-nickname-section p { margin: 0 0 9px; color: var(--muted); font-size: 10px; }
		.nickname-list { display: grid; gap: 8px; }
		.nickname-edit-form { display: grid; grid-template-columns: minmax(0, 1fr) auto; align-items: end; gap: 8px; }
		.nickname-edit-form .field label { margin-bottom: 7px; font-size: 11px; }
		.nickname-edit-form .field input { height: 42px; padding: 0 9px; font-size: 11px; }
		.nickname-edit-form .secondary-button { min-height: 42px; padding: 0 11px; font-size: 10px; }
		.nickname-empty { color: #9aa198; font-size: 11px; }
		.history-list { display: grid; }
		.history-row { display: grid; grid-template-columns: 105px minmax(0, 1fr) 95px 30px; align-items: center; gap: 9px; padding: 10px 2px; border-top: 1px solid #f0f1ee; font-size: 11px; }
		.history-course { overflow: hidden; color: #758075; text-overflow: ellipsis; white-space: nowrap; }
		.history-score { text-align: right; white-space: nowrap; }
		.history-score small { margin-left: 5px; color: #98a097; font-size: 10px; }
		.member-empty { padding: 38px 16px; color: var(--muted); font-size: 12px; text-align: center; }
		.team-page { display: grid; gap: 14px; }
		.team-setup-grid { display: grid; grid-template-columns: 260px minmax(0, 1fr); align-items: start; gap: 12px; }
		.team-options, .team-attendees { padding: 18px; }
		.team-saved { display: flex; flex-wrap: wrap; align-items: end; gap: 10px; padding: 18px; }
		.team-saved .field { flex: 1 1 240px; }
		.team-saved select, .team-card-member select { width: 100%; min-height: 36px; padding: 0 8px; border: 1px solid var(--line); border-radius: 7px; background: white; font: inherit; font-size: 11px; }
		.team-result-actions { display: flex; flex-wrap: wrap; align-items: center; gap: 10px; }
		.team-result-status { color: var(--muted); font-size: 11px; }
		.team-options { display: grid; align-content: start; gap: 12px; }
		.team-options h3, .team-panel-heading h3 { margin: 0; font-size: 13px; }
		.team-check { display: flex; align-items: center; gap: 8px; font-size: 11px; cursor: pointer; }
		.team-check input, .team-attendee input { accent-color: var(--green); }
		.team-help { margin: 0; color: var(--muted); font-size: 10px; line-height: 1.6; }
		.team-panel-heading { display: flex; align-items: center; justify-content: space-between; gap: 10px; margin-bottom: 12px; }
		.team-panel-heading > div { display: flex; gap: 9px; }
		.text-button { padding: 0; border: 0; background: transparent; color: var(--green); font-size: 10px; cursor: pointer; }
		.team-attendee-search { display: block; margin-bottom: 9px; }
		.team-attendee-search input { width: 100%; height: 36px; }
		.team-attendee-list { display: grid; grid-template-columns: repeat(auto-fill, minmax(150px, 1fr)); gap: 6px; max-height: 390px; overflow-y: auto; }
		.team-attendee { display: flex; min-width: 0; align-items: center; gap: 7px; padding: 8px; border: 1px solid var(--line); border-radius: 7px; font-size: 11px; cursor: pointer; }
		.team-attendee-empty { margin: 12px 0; color: var(--muted); font-size: 11px; text-align: center; }
		.team-attendee[hidden], .team-attendee-empty[hidden] { display: none; }
		.team-attendee > span { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
		.team-attendee small { margin-left: auto; color: var(--muted); font-size: 9px; }
		.team-results { display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 10px; }
		.team-card { padding: 15px; border: 1px solid var(--line); border-radius: 10px; background: white; }
		.team-card h3 { margin: 0 0 5px; font-size: 13px; }
		.team-card-summary { margin: 0 0 11px; color: var(--muted); font-size: 10px; }
		.team-card-members { display: grid; gap: 7px; }
		.team-card-member { display: grid; grid-template-columns: minmax(0, 1fr) auto; align-items: center; gap: 8px; font-size: 11px; }
		.team-card-member small { color: var(--muted); font-size: 9px; white-space: nowrap; }
		.team-card-member select { grid-column: 1 / -1; }
		.member-management-card { max-width: 720px; margin-bottom: 12px; }
		.member-management-card > summary { display: flex; align-items: baseline; gap: 10px; padding: 14px 18px; cursor: pointer; list-style: none; }
		.member-management-card > summary::-webkit-details-marker { display: none; }
		.member-management-card > summary strong { font-size: 12px; }
		.member-management-card > summary small { color: var(--muted); font-size: 10px; }
		.member-management-card > summary::after { margin-left: auto; color: var(--green); content: "+"; font-size: 17px; line-height: 1; }
		.member-management-card[open] > summary { border-bottom: 1px solid var(--line); }
		.member-management-card[open] > summary::after { content: "-"; }
		.member-management-card form { padding: 17px 18px; }
		.member-register-fields { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 13px; margin-bottom: 18px; }
		.member-register-fields select { width: 100%; height: 42px; padding: 0 10px; border: 1px solid #e2e7df; border-radius: 7px; background: white; font: inherit; font-size: 12px; }
		.member-info-actions { display: flex; justify-content: flex-end; margin-top: 10px; }
		.danger-button { min-height: 36px; padding: 0 12px; border: 1px solid #ead7d3; border-radius: 7px; background: white; color: #a64d40; font: inherit; font-size: 10px; cursor: pointer; }
		.danger-button:hover { background: #fcf0ee; }
		.retired-member-list { display: grid; gap: 8px; padding: 14px 18px; }
		.retired-member-row { display: flex; align-items: center; justify-content: space-between; gap: 12px; }
		.retired-member-info { display: grid; min-width: 0; gap: 3px; }
		.retired-member-info strong { font-size: 11px; }
		.retired-member-info small, .retired-member-empty { color: var(--muted); font-size: 10px; }
		.retired-member-empty { margin: 0; }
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
			.member-info-form { grid-template-columns: 1fr; }
			.history-row { grid-template-columns: 92px minmax(0, 1fr) 75px 28px; gap: 6px; font-size: 10px; }
			.mode-tabs { max-width: 100%; overflow-x: auto; }
			.team-setup-grid { grid-template-columns: 1fr; }
			.backup-compare { grid-template-columns: 1fr; }
			.member-register-fields { grid-template-columns: 1fr; }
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
					<button class="secondary-button export-button" id="open-backup" type="button">데이터 백업 및 가져오기</button>
				</div>
			</div>
			<nav class="mode-tabs" aria-label="페이지 선택">
				<a class="mode-tab active" href="?view=members" data-page-link="members" aria-current="page">회원 정보</a>
				<a class="mode-tab" href="?view=rounds&amp;mode=screen" data-page-link="screen">스크린 핸디</a>
				<a class="mode-tab" href="?view=rounds&amp;mode=field" data-page-link="field">필드 핸디</a>
				<a class="mode-tab" href="?view=teams" data-page-link="teams">팀 편성</a>
			</nav>
			<section class="member-page" id="member-page" aria-label="회원 핸디">
				<div class="member-page-heading"><h2>회원 핸디</h2><p>평균타수 순위와 회원별 라운드 기록을 확인하세요.</p></div>
				<div class="member-filter-bar" aria-label="회원 목록 조건">
					<div class="member-period" aria-label="기간 설정">
						<div class="member-period-heading"><h3>기간 설정</h3><p class="member-period-summary" id="member-period-summary" aria-live="polite"></p></div>
						<div class="member-period-presets" role="group" aria-label="기간 빠른 선택">
							<button class="member-period-button" type="button" data-member-period="all">전체 기간</button>
							<button class="member-period-button" type="button" data-member-period="month">최근 1개월</button>
							<button class="member-period-button" type="button" data-member-period="quarter">최근 3개월</button>
							<button class="member-period-button" type="button" data-member-period="year" aria-pressed="true">최근 1년</button>
						</div>
						<div class="member-period-dates">
							<div class="field"><label for="member-period-start">시작일</label><input id="member-period-start" type="date" aria-label="기간 시작일"></div>
							<div class="field"><label for="member-period-end">종료일</label><input id="member-period-end" type="date" aria-label="기간 종료일"></div>
						</div>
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
								<form class="member-info-form" id="member-info-form" hidden>
									<div class="field"><label for="member-gender">성별</label><select id="member-gender"><option value="unknown">미지정</option><option value="male">남성</option><option value="female">여성</option></select></div>
									<div class="field"><label for="member-region">거주 지역</label><input id="member-region" maxlength="50" placeholder="예: 서울 송파구"></div>
									<div class="field"><label for="member-handicap">직접 입력한 핸디 (파 대비)</label><input id="member-handicap" type="number" step="any" placeholder="예: 18"></div>
									<button class="secondary-button" type="submit">정보 저장</button>
								</form>
							</div>
							<div class="member-info-actions"><button class="danger-button" id="retire-member-button" type="button" hidden>탈퇴 처리</button></div>
						</section>
						<section class="member-section">
							<h4>라운드 기록</h4>
							<div class="history-list" id="member-history"></div>
						</section>
					</section>
				</div>
				<details class="card member-management-card" id="retired-member-details">
					<summary><strong>탈퇴 회원 관리</strong><small>기존 기록을 보존하고 언제든 복귀시킬 수 있습니다.</small></summary>
					<div class="retired-member-list" id="retired-member-list" aria-live="polite"><p class="retired-member-empty">메뉴를 펼쳐 탈퇴 회원을 확인하세요.</p></div>
				</details>
				<details class="card member-management-card" id="member-register-details">
					<summary><strong>신규 회원 등록</strong><small>회원 핸디와 팀 편성 목록에 추가합니다.</small></summary>
					<form id="member-register-form">
						<div class="member-register-fields">
							<div class="field"><label for="new-member-name">회원 이름</label><input id="new-member-name" maxlength="30" required></div>
							<div class="field"><label for="new-member-nickname">닉네임 (선택)</label><input id="new-member-nickname" maxlength="30"></div>
							<div class="field"><label for="new-member-region">거주 지역 (선택)</label><input id="new-member-region" maxlength="50" placeholder="예: 서울 송파구"></div>
							<div class="field"><label for="new-member-gender">성별</label><select id="new-member-gender"><option value="unknown">미지정</option><option value="male">남성</option><option value="female">여성</option></select></div>
							<div class="field"><label for="new-member-handicap">핸디 (선택, 파 대비)</label><input id="new-member-handicap" type="number" step="any" placeholder="예: 18"></div>
						</div>
						<button class="primary-button" type="submit">회원 등록</button>
					</form>
				</details>
			</section>
			<section class="team-page" id="team-page" hidden aria-label="팀 편성">
				<div class="member-page-heading"><h2>참석자 팀 편성</h2><p>최근 1년 평균 핸디를 기준으로 조건에 맞춰 팀을 나눕니다.</p></div>
				<section class="card team-saved" aria-label="저장된 팀 편성">
					<div class="field"><label for="saved-team-plans">저장된 팀 편성 불러오기</label><select id="saved-team-plans"><option value="">새 팀 편성</option></select></div>
					<button class="secondary-button" id="load-team-plan" type="button">불러오기</button>
					<button class="secondary-button" id="delete-team-plan" type="button" disabled>선택한 편성 삭제</button>
					<button class="secondary-button" id="refresh-team-plans" type="button">목록 새로고침</button>
					<button class="secondary-button" id="new-team-plan" type="button">새 편성</button>
				</section>
				<div class="team-setup-grid">
					<section class="card team-options" aria-label="팀 편성 조건">
						<h3>팀 조건</h3>
						<div class="field"><label for="team-game-date">경기 날짜</label><input id="team-game-date" type="date" required></div>
						<div class="field"><label for="team-handicap-mode">핸디 기준</label><select id="team-handicap-mode"><option value="screen">스크린</option><option value="field">필드</option></select></div>
						<div class="field"><label for="team-count">팀 수</label><input id="team-count" type="number" min="1" step="1" value="2"></div>
						<div class="field"><label for="balance-handicap">핸디 편성 방식</label><select id="balance-handicap"><option value="sum">팀 핸디 합계를 비슷하게</option><option value="average">팀 평균 핸디를 비슷하게</option><option value="none">핸디 고려 안 함</option></select></div>
						<div class="field"><label for="balance-gender">성별 편성 방식</label><select id="balance-gender"><option value="balanced">남녀 비율을 골고루</option><option value="grouped">같은 성별끼리</option><option value="none">성별 고려 안 함</option></select></div>
						<p class="team-help">선택한 기준의 최근 1년 기록이 없으면 회원이 직접 입력한 핸디를 사용합니다. 핸디가 없는 참석자도 팀에 포함됩니다.</p>
					</section>
					<section class="card team-attendees" aria-label="참석자 선택">
						<div class="team-panel-heading"><h3>참석자 명단 <small id="team-attendee-count">0명 선택</small></h3><div><button class="text-button" id="select-all-attendees" type="button">전체 선택</button><button class="text-button" id="clear-attendees" type="button">선택 해제</button></div></div>
						<label class="search-box team-attendee-search"><svg viewBox="0 0 20 20" fill="none" aria-hidden="true"><circle cx="8.8" cy="8.8" r="5.6" stroke="currentColor" stroke-width="1.5"/><path d="m13 13 3.5 3.5" stroke="currentColor" stroke-width="1.5" stroke-linecap="round"/></svg><input id="team-attendee-search" type="search" placeholder="이름 또는 닉네임 검색" aria-label="참석자 이름 또는 닉네임 검색"></label>
						<div class="team-attendee-list" id="team-attendee-list"></div>
						<p class="team-attendee-empty" id="team-attendee-empty" hidden>검색 결과가 없습니다.</p>
					</section>
				</div>
				<button class="primary-button" id="generate-teams" type="button">팀 편성하기</button>
				<div class="team-result-actions">
					<button class="secondary-button" id="save-team-plan" type="button" disabled>팀 편성 저장</button>
					<span class="team-result-status" id="team-result-status" aria-live="polite">팀 편성 결과를 만든 후 저장할 수 있습니다.</span>
				</div>
				<div class="team-results" id="team-results" aria-live="polite"></div>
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
						<div class="card stat-card"><p class="stat-label">평균 타수</p><p class="stat-value" id="average-score">—<small>총타수</small></p></div>
						<div class="card stat-card best"><p class="stat-label">베스트 타수</p><p class="stat-value" id="best-score">—<small>총타수</small></p></div>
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
			<time datetime="2026-12-29">최종 수정일: 2026. 12. 29.</time>
			<span>© 2026 내일은 깨백 은종진</span>
		</footer>
	</div>
	<div class="notice" id="notice" role="status" aria-live="polite" hidden></div>
	<dialog id="backup-dialog" aria-labelledby="backup-title">
		<div class="dialog-head"><h2 id="backup-title">데이터 백업 및 가져오기</h2><button class="icon-button" id="close-backup" type="button" aria-label="백업 창 닫기">×</button></div>
		<div class="dialog-body backup-body">
			<p class="backup-help">회원 정보와 핸디, 탈퇴 회원, 스크린·필드 기록, 저장된 팀 편성을 내려받습니다. JSON 파일만 다시 가져올 수 있으며 엑셀은 확인용입니다. 개인 정보가 포함되므로 안전하게 보관하세요.</p>
			<div class="backup-actions"><button class="secondary-button" id="download-backup" type="button">JSON 백업 다운로드</button><button class="secondary-button" id="download-backup-xlsx" type="button">엑셀 다운로드</button></div>
			<div class="field backup-file"><label for="backup-file">JSON 백업 파일 가져오기</label><input id="backup-file" type="file" accept=".json,application/json"></div>
			<div><button class="secondary-button" id="recheck-backup" type="button" disabled>충돌 다시 확인</button></div>
			<p class="backup-help">동일한 회원은 표시하지 않습니다. 다른 회원 정보와 한쪽에만 있는 회원을 비교하고 처리 방법을 선택하세요. 회원을 삭제해도 기존 기록과 팀 편성은 보존됩니다.</p>
			<p class="backup-status" id="backup-status" aria-live="polite">불러올 백업 파일을 선택해 주세요.</p>
			<div class="backup-actions" id="backup-bulk-actions" hidden><button class="secondary-button" id="backup-skip-all" type="button">모두 유지·건너뛰기</button><button class="secondary-button" id="backup-overwrite-all" type="button">가능한 항목 덮어쓰기</button></div>
			<div class="backup-conflicts" id="backup-conflicts"></div>
			<div class="backup-summary" id="backup-summary" hidden></div>
			<div class="backup-actions"><button class="secondary-button" id="review-backup" type="button" disabled>선택 내용 확인</button><button class="primary-button" id="import-backup" type="button" disabled>가져오기 확정</button></div>
		</div>
	</dialog>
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
			const createBalancedTeams = ${createBalancedTeamsSource};
			const teamHandicap = ${teamHandicapSource};
			const parseTeamGroups = ${parseTeamGroupsSource};
			const createXlsxWorkbook = ${createXlsxWorkbookSource};
			const createBackupWorkbook = ${createBackupWorkbookSource};
		const pageParams = new URLSearchParams(window.location.search);
		const IS_MEMBER_VIEW =
			pageParams.get("view") === "members" ||
			pageParams.get("view") === "register" ||
			(!pageParams.has("view") && !pageParams.has("mode"));
		const IS_TEAM_VIEW = pageParams.get("view") === "teams";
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
			const selectedPage = IS_MEMBER_VIEW
				? "members"
				: IS_TEAM_VIEW
					? "teams"
					: IS_FIELD_MODE
						? "field"
						: "screen";
			document.title =
				"내일은 깨백 | " +
				(IS_MEMBER_VIEW
					? "회원 핸디"
					: IS_TEAM_VIEW
						? "팀 편성"
						: modeName + " 핸디");
			document.getElementById("mode-eyebrow").textContent = IS_MEMBER_VIEW
				? "MEMBER HANDICAP · CLUB RANKING"
				: IS_TEAM_VIEW
					? "TEAM MAKER · BALANCED GROUPS"
					: (IS_FIELD_MODE ? "FIELD" : "SCREEN") + " HANDICAP · CLUB RECORD";
			document.getElementById("page-heading").textContent = IS_TEAM_VIEW
				? "참석자 팀 편성"
				: "나의 핸디는";
			document.getElementById("page-subtitle").textContent =
				IS_MEMBER_VIEW || IS_TEAM_VIEW
					? IS_MEMBER_VIEW
						? "회원별 평균타수와 라운드 기록을 확인해요"
						: "참석자 명단과 핸디 조건에 맞춰 팀을 나눠요"
					: "날짜별로 모아보는 회원들의 " + modeName + " 핸디 기록";
			document.getElementById("member-score-label").textContent = modeName + " 타수";
			document.getElementById("member-page").hidden = !IS_MEMBER_VIEW;
			document.getElementById("team-page").hidden = !IS_TEAM_VIEW;
			document.getElementById("round-page").hidden = IS_MEMBER_VIEW || IS_TEAM_VIEW;
			document.querySelectorAll("[data-page-link]").forEach(function (link) {
				const active = link.dataset.pageLink === selectedPage;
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

			function isMemberGender(value) {
				return value === "male" || value === "female" || value === "unknown";
			}

			function memberGenderLabel(gender) {
				return gender === "male" ? "남성" : gender === "female" ? "여성" : "미지정";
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
					title.hidden = false;
					title.textContent = "회원을 검색해 선택하면 닉네임을 확인하고 수정할 수 있습니다.";
					list.innerHTML = "";
					return;
				}
				title.hidden = true;
				if (member.nicknames.length === 0) {
					list.innerHTML = '<span class="nickname-empty">등록된 닉네임이 없습니다.</span>';
					return;
				}
				list.innerHTML = member.nicknames.map(function (nickname, index) {
					return '<form class="nickname-edit-form" data-nickname-index="' + index + '"><div class="field"><label for="nickname-edit-' + index + '">닉네임 ' + (index + 1) + '</label><input id="nickname-edit-' + index + '" name="nickname" maxlength="30" value="' + escapeHtml(nickname) + '" required></div><button class="secondary-button" type="submit">저장</button></form>';
				}).join("");
			}

			function renderTeamAttendees() {
				const list = document.getElementById("team-attendee-list");
				const selected = new Set(
					Array.from(list.querySelectorAll("input:checked")).map(function (input) {
						return input.value;
					}),
				);
				list.innerHTML = members.map(function (member) {
					const checked = selected.has(member.name) ? " checked" : "";
					const searchText = normalizeName([member.name].concat(member.nicknames).join(" "));
					return '<label class="team-attendee" data-search="' + escapeHtml(searchText) + '"><input type="checkbox" name="team-attendee" value="' + escapeHtml(member.name) + '"' + checked + '><span>' + escapeHtml(member.name) + "</span><small>" + memberGenderLabel(member.gender) + "</small></label>";
				}).join("");
				filterTeamAttendees();
				updateTeamAttendeeCount();
			}

			function filterTeamAttendees() {
				const query = normalizeName(document.getElementById("team-attendee-search").value);
				const attendees = document.querySelectorAll("#team-attendee-list .team-attendee");
				let visibleCount = 0;
				attendees.forEach(function (attendee) {
					const matches = !query || attendee.dataset.search.includes(query);
					attendee.hidden = !matches;
					if (matches) visibleCount += 1;
				});
				document.getElementById("team-attendee-empty").hidden = visibleCount > 0;
			}

			function updateTeamAttendeeCount() {
				const count = document.querySelectorAll('#team-attendee-list input[name="team-attendee"]:checked').length;
				document.getElementById("team-attendee-count").textContent = count + "명 선택";
			}

			function formatHandicapValue(value) {
				const rounded = Math.round(value * 10) / 10;
				if (rounded === 0) return "E";
				return (rounded > 0 ? "+" : "-") + formatTotalScore(Math.abs(rounded));
			}

			let savedTeamPlans = [];
			let currentTeamPlan = null;
			let teamPlanDirty = false;
			let teamPlanBusy = false;

			function setTeamPlanBusy(busy) {
				teamPlanBusy = busy;
				["generate-teams", "saved-team-plans", "load-team-plan", "refresh-team-plans", "new-team-plan", "select-all-attendees", "clear-attendees", "team-attendee-search"].forEach(function (id) {
					document.getElementById(id).disabled = busy;
				});
				document.getElementById("save-team-plan").disabled = busy || !currentTeamPlan;
				document.getElementById("delete-team-plan").disabled = busy || !document.getElementById("saved-team-plans").value;
				document.querySelectorAll("#team-results select, .team-options input, .team-options select, #team-attendee-list input").forEach(function (input) { input.disabled = busy; });
			}

			function renderSavedTeamPlans(selectedId) {
				const select = document.getElementById("saved-team-plans");
				select.innerHTML = '<option value="">저장된 편성을 선택하세요</option>' + savedTeamPlans.map(function (plan) {
					const names = plan.teams.flat().slice(0, 3).map(function (member) { return member.name; }).join(", ");
					const label = plan.date + " · " + names + " · " + plan.teams.length + "팀 · " + plan.id.slice(-6);
					return '<option value="' + escapeHtml(plan.id) + '">' + escapeHtml(label) + "</option>";
				}).join("");
				select.value = selectedId || "";
				document.getElementById("delete-team-plan").disabled = teamPlanBusy || !select.value;
			}

			function isValidTeamPlan(plan) {
				return plan && typeof plan.id === "string" && plan.id.length > 0 &&
					typeof plan.date === "string" && /^\d{4}-\d{2}-\d{2}$/.test(plan.date) &&
					(plan.mode === "screen" || plan.mode === "field") &&
					typeof plan.balanceHandicap === "boolean" && typeof plan.balanceGender === "boolean" &&
					["sum", "average", "none"].includes(plan.handicapBalance) &&
					["balanced", "grouped", "none"].includes(plan.genderBalance) &&
					Number.isSafeInteger(plan.revision) && plan.revision > 0 &&
					typeof plan.createdAt === "string" && typeof plan.updatedAt === "string" &&
					parseTeamGroups(plan.teams) !== null;
			}

			async function refreshTeamPlans() {
				const selectedId = document.getElementById("saved-team-plans").value;
				setTeamPlanBusy(true);
				try {
					const plans = await requestJson("/api/team-plans");
					if (!Array.isArray(plans) || plans.some(function (plan) { return !isValidTeamPlan(plan); })) {
						throw new Error("서버의 팀 편성 목록 형식이 올바르지 않습니다.");
					}
					savedTeamPlans = plans;
					renderSavedTeamPlans(selectedId);
				} catch (error) {
					showNotice("저장된 팀 편성 목록을 불러오지 못했습니다. " + error.message, true);
				} finally {
					setTeamPlanBusy(false);
				}
			}

			function canDiscardTeamPlan() {
				return !teamPlanDirty || window.confirm("저장하지 않은 팀 편성 변경 사항이 있습니다. 계속할까요?");
			}

			function renderTeamResults() {
				const results = document.getElementById("team-results");
				const status = document.getElementById("team-result-status");
				document.getElementById("save-team-plan").disabled = teamPlanBusy || !currentTeamPlan;
				if (!currentTeamPlan) {
					results.innerHTML = "";
					status.textContent = "팀 편성 결과를 만든 후 저장할 수 있습니다.";
					return;
				}
				status.textContent = (currentTeamPlan.id ? "저장된 편성" : "새 편성") +
					(teamPlanDirty ? " · 저장하지 않은 변경 사항" : " · 저장됨");
				results.innerHTML = currentTeamPlan.teams.map(function (team, index) {
					const knownHandicaps = team.filter(function (member) { return member.handicap !== null; });
					const totalHandicap = knownHandicaps.reduce(function (sum, member) { return sum + member.handicap; }, 0);
					const maleCount = team.filter(function (member) { return member.gender === "male"; }).length;
					const femaleCount = team.filter(function (member) { return member.gender === "female"; }).length;
					const unknownGenderCount = team.length - maleCount - femaleCount;
					const handicapSummary = knownHandicaps.length
						? "합계 핸디 " + formatHandicapValue(totalHandicap) + " · 평균 핸디 " + formatHandicapValue(totalHandicap / knownHandicaps.length) + " · " + knownHandicaps.length + "/" + team.length + "명 기록"
						: "핸디 기록 없음";
					const genderSummary = "남 " + maleCount + " · 여 " + femaleCount + " · 미지정 " + unknownGenderCount;
					const memberRows = team.map(function (member, memberIndex) {
						const options = currentTeamPlan.teams.map(function (_, targetIndex) {
							return '<option value="' + targetIndex + '"' + (index === targetIndex ? " selected" : "") + ">" + (targetIndex + 1) + "팀</option>";
						}).join("");
						return '<div class="team-card-member"><strong>' + escapeHtml(member.name) + '</strong><small>' + memberGenderLabel(member.gender) + " · " + (member.handicap === null ? "핸디 미등록" : formatHandicapValue(member.handicap)) + '</small><select aria-label="' + escapeHtml(member.name) + ' 팀 이동" data-team-index="' + index + '" data-member-index="' + memberIndex + '"' + (teamPlanBusy ? " disabled" : "") + ">" + options + "</select></div>";
					}).join("");
					return '<section class="team-card"><h3>' + (index + 1) + "팀</h3><p class=\"team-card-summary\">" + handicapSummary + "<br>" + genderSummary + "</p><div class=\"team-card-members\">" + memberRows + "</div></section>";
				}).join("");
			}

			function loadTeamPlan() {
				const id = document.getElementById("saved-team-plans").value;
				const plan = savedTeamPlans.find(function (item) { return item.id === id; });
				if (!plan) {
					showNotice("불러올 팀 편성을 선택해 주세요.", true);
					return;
				}
				if (!canDiscardTeamPlan()) return;
				currentTeamPlan = { ...plan, teams: plan.teams.map(function (team) { return team.map(function (member) { return { ...member }; }); }) };
				teamPlanDirty = false;
				document.getElementById("team-game-date").value = plan.date;
				document.getElementById("team-handicap-mode").value = plan.mode;
				document.getElementById("team-count").value = plan.teams.length;
				document.getElementById("balance-handicap").value = plan.handicapBalance;
				document.getElementById("balance-gender").value = plan.genderBalance;
				const names = new Set(plan.teams.flat().map(function (member) { return normalizeName(member.name); }));
				document.querySelectorAll('#team-attendee-list input[name="team-attendee"]').forEach(function (input) {
					input.checked = names.has(normalizeName(input.value));
				});
				updateTeamAttendeeCount();
				renderTeamResults();
			}

			function newTeamPlan() {
				if (!canDiscardTeamPlan()) return;
				resetTeamPlan();
			}

			function resetTeamPlan() {
				currentTeamPlan = null;
				teamPlanDirty = false;
				document.getElementById("team-game-date").value = todayKey;
				document.getElementById("saved-team-plans").value = "";
				document.getElementById("delete-team-plan").disabled = true;
				document.querySelectorAll('#team-attendee-list input[name="team-attendee"]').forEach(function (input) { input.checked = false; });
				updateTeamAttendeeCount();
				renderTeamResults();
			}

			async function deleteTeamPlan() {
				if (teamPlanBusy) return;
				const id = document.getElementById("saved-team-plans").value;
				const plan = savedTeamPlans.find(function (item) { return item.id === id; });
				if (!plan) {
					showNotice("삭제할 팀 편성을 선택해 주세요.", true);
					return;
				}
				const deletingCurrent = currentTeamPlan && currentTeamPlan.id === plan.id;
				const names = plan.teams.flat().slice(0, 3).map(function (member) { return member.name; }).join(", ");
				const warning = deletingCurrent && teamPlanDirty ? "\n저장하지 않은 변경 사항도 사라집니다." : "";
				if (!window.confirm(plan.date + " · " + names + " · " + plan.teams.length + "팀 · " + plan.id.slice(-6) +
					"\n선택한 편성을 삭제할까요? 회원과 라운드 기록은 유지됩니다." + warning)) return;
				const revision = deletingCurrent ? currentTeamPlan.revision : plan.revision;
				setTeamPlanBusy(true);
				try {
					const response = await requestJson("/api/team-plans", {
						method: "DELETE",
						headers: { "Content-Type": "application/json" },
						body: JSON.stringify({ id: plan.id, revision: revision }),
					});
					if (!response || response.ok !== true) throw new Error("서버의 삭제 응답이 올바르지 않습니다.");
					savedTeamPlans = savedTeamPlans.filter(function (item) { return item.id !== plan.id; });
					if (deletingCurrent) resetTeamPlan();
					renderSavedTeamPlans("");
					showNotice("선택한 팀 편성을 삭제했어요.");
				} catch (error) {
					showNotice("팀 편성 삭제 여부를 확인하지 못했습니다. 목록을 새로고침해 주세요. " + error.message, true);
				} finally {
					setTeamPlanBusy(false);
				}
			}

			async function saveTeamPlan() {
				if (!currentTeamPlan || teamPlanBusy) return;
				const dateInput = document.getElementById("team-game-date");
				if (!dateInput.value || !dateInput.checkValidity()) {
					showNotice("경기 날짜를 입력해 주세요.", true);
					return;
				}
				const payload = {
					date: dateInput.value,
					mode: currentTeamPlan.mode,
					balanceHandicap: currentTeamPlan.balanceHandicap,
					balanceGender: currentTeamPlan.balanceGender,
					handicapBalance: currentTeamPlan.handicapBalance,
					genderBalance: currentTeamPlan.genderBalance,
					teams: currentTeamPlan.teams,
				};
				const previous = currentTeamPlan;
				setTeamPlanBusy(true);
				try {
					const response = await requestJson("/api/team-plans", {
						method: previous.id ? "PUT" : "POST",
						headers: { "Content-Type": "application/json" },
						body: JSON.stringify(previous.id ? { ...payload, id: previous.id, revision: previous.revision } : payload),
					});
					if (previous.id) {
						if (!response || response.id !== previous.id || response.revision !== previous.revision + 1) {
							throw new Error("서버의 저장 응답이 올바르지 않습니다. 목록을 새로고침해 확인해 주세요.");
						}
						currentTeamPlan = { ...previous, ...payload, revision: response.revision, updatedAt: new Date().toISOString() };
					} else {
						if (!isValidTeamPlan(response)) {
							throw new Error("서버의 저장 응답이 올바르지 않습니다. 목록을 새로고침해 확인해 주세요.");
						}
						currentTeamPlan = response;
					}
					teamPlanDirty = false;
					savedTeamPlans = savedTeamPlans.filter(function (plan) { return plan.id !== currentTeamPlan.id; }).concat(currentTeamPlan);
					savedTeamPlans.sort(function (left, right) { return right.date.localeCompare(left.date) || right.createdAt.localeCompare(left.createdAt); });
					renderSavedTeamPlans(currentTeamPlan.id);
					renderTeamResults();
					showNotice("팀 편성을 저장했어요.");
				} catch (error) {
					showNotice("팀 편성을 저장하지 못했습니다. " + error.message, true);
				} finally {
					setTeamPlanBusy(false);
				}
			}

			async function generateTeams() {
				const selectedNames = Array.from(
					document.querySelectorAll('#team-attendee-list input[name="team-attendee"]:checked'),
				).map(function (input) { return input.value; });
				const teamCount = Number(document.getElementById("team-count").value);
				if (selectedNames.length === 0) {
					showNotice("팀에 편성할 참석자를 선택해 주세요.", true);
					return;
				}
				if (!Number.isInteger(teamCount) || teamCount < 1 || teamCount > selectedNames.length) {
					showNotice("팀 수는 1부터 참석자 수 사이의 정수로 입력해 주세요.", true);
					return;
				}
				if (currentTeamPlan && teamPlanDirty && !window.confirm("저장하지 않은 팀 편성 결과를 다시 만들까요?")) return;

				const handicapBalance = document.getElementById("balance-handicap").value;
				const genderBalance = document.getElementById("balance-gender").value;
				const mode = document.getElementById("team-handicap-mode").value;
				setTeamPlanBusy(true);
				try {
					const state = validateRemoteState(await requestJson("/api/data?mode=" + mode));
					members = state.members;
					cacheLocalState();
					renderTeamAttendees();
					setTeamPlanBusy(true);
					const selectedSet = new Set(selectedNames.map(normalizeName));
					const attendees = members.filter(function (member) {
						return selectedSet.has(normalizeName(member.name));
					});
					if (attendees.length !== selectedNames.length) {
						throw new Error("선택한 참석자 명단이 최신 회원 정보와 일치하지 않습니다. 다시 선택해 주세요.");
					}
					const startDate = dateKey(subtractCalendarMonths(today, 12));
					const participants = attendees.map(function (member) {
						const aliases = new Set([member.name].concat(member.nicknames).map(normalizeName));
						const scores = state.records.filter(function (record) {
							return record.date >= startDate &&
								record.date <= todayKey &&
								aliases.has(normalizeName(record.name));
						}).map(function (record) { return record.score; });
						return {
							name: member.name,
							gender: isMemberGender(member.gender) ? member.gender : "unknown",
							handicap: teamHandicap(scores, member.handicap),
						};
					});
					const teams = createBalancedTeams(participants, teamCount, handicapBalance, genderBalance);
					currentTeamPlan = {
						id: currentTeamPlan ? currentTeamPlan.id : null,
						revision: currentTeamPlan ? currentTeamPlan.revision : null,
						createdAt: currentTeamPlan ? currentTeamPlan.createdAt : null,
						mode: mode,
						balanceHandicap: handicapBalance !== "none",
						balanceGender: genderBalance !== "none",
						handicapBalance: handicapBalance,
						genderBalance: genderBalance,
						teams: teams,
					};
					teamPlanDirty = true;
					renderTeamResults();
				} catch (error) {
					showNotice("팀 편성에 실패했습니다. " + error.message, true);
				} finally {
					setTeamPlanBusy(false);
				}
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
						return !member || typeof member.name !== "string" || !Array.isArray(member.nicknames) || member.nicknames.some(function (nickname) { return typeof nickname !== "string"; }) || (member.region !== undefined && typeof member.region !== "string") || (member.gender !== undefined && !isMemberGender(member.gender)) || (member.handicap !== undefined && member.handicap !== null && (typeof member.handicap !== "number" || !Number.isFinite(member.handicap)));
					})) {
						throw new Error("저장된 회원 정보의 형식이 올바르지 않습니다.");
					}
					const normalized = parsed.map(function (member) {
						return { name: member.name, nicknames: member.nicknames, region: typeof member.region === "string" ? member.region : "", gender: isMemberGender(member.gender) ? member.gender : "unknown", handicap: member.handicap == null ? null : member.handicap };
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
								gender: existing ? existing.gender : "unknown",
								handicap: existing ? existing.handicap : null,
							};
						});
						merged.push(...normalized.filter(function (member) { return !initialNames.has(normalizeName(member.name)); }));
						localStorage.setItem(MEMBERS_STORAGE_KEY, JSON.stringify(merged));
						localStorage.setItem(INITIAL_MEMBERS_KEY, INITIAL_MEMBERS_VERSION);
						return merged;
					}
					if (parsed.some(function (member) { return typeof member.region !== "string" || !isMemberGender(member.gender); })) {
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
			let retiredMembers = [];
			let selectedMemberName = "";
			let memberPeriodStart = dateKey(subtractCalendarMonths(today, 12));
			let memberPeriodEnd = todayKey;
			let activeMemberPeriod = "year";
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
				document.getElementById("member-period-start").value = memberPeriodStart;
				document.getElementById("member-period-end").value = memberPeriodEnd;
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

			function rankedMembersByAverage() {
				const rankedMembers = members.map(function (member) {
					const memberRecords = recordsForMemberInPeriod(member.name);
					const average = memberRecords.length
						? memberRecords.reduce(function (sum, record) { return sum + record.score; }, 0) / memberRecords.length
						: null;
					return { member: member, rounds: memberRecords.length, average: average, rank: null };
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
						const average = item.average === null ? "—" : formatTotalScore(item.average) + "타";
						const averageClass = item.average === null ? "" : overParClass(item.average);
						const detail = item.average === null ? "기록 없음" : "오버파 " + formatOverPar(item.average) + " · " + item.rounds + "회";
						const rankText = item.rank === null ? "—" : item.rank + "위";
						const rankClass = item.rank === null ? " unranked" : "";
						const rankLabel = item.rank === null ? "기록 없음" : "평균타수 " + item.rank + "위";
						return '<button class="member-list-item' + (selected ? " selected" : "") + '" type="button" data-select-member="' + escapeHtml(member.name) + '" aria-pressed="' + selected + '"><span class="member-list-info"><strong><span class="member-rank' + rankClass + '" aria-label="' + rankLabel + '">' + rankText + "</span>" + escapeHtml(member.name) + "</strong><small>" + escapeHtml(nicknameText) + '</small></span><span class="member-list-meta"><strong class="score ' + averageClass + '">' + average + "</strong><small>" + detail + "</small></span></button>";
					}).join("")
					: '<div class="member-empty">조건에 맞는 회원이 없습니다.</div>';
			}

			function renderMemberDetails() {
				const member = members.find(function (item) { return normalizeName(item.name) === normalizeName(selectedMemberName); });
				const profile = document.getElementById("member-profile");
				const stats = document.getElementById("member-stats");
				const history = document.getElementById("member-history");
				const memberInfoForm = document.getElementById("member-info-form");
				const retireButton = document.getElementById("retire-member-button");
				if (!member) {
					profile.innerHTML = '<div class="member-empty">회원 목록에서 선택하거나 오른쪽 검색창에서 회원을 검색해 주세요.</div>';
					stats.innerHTML = "";
					document.getElementById("member-region").value = "";
					document.getElementById("member-gender").value = "unknown";
					document.getElementById("member-handicap").value = "";
					memberInfoForm.hidden = true;
					retireButton.hidden = true;
					history.innerHTML = '<div class="member-empty">회원별 라운드 기록이 여기에 표시됩니다.</div>';
					return;
				}
				memberInfoForm.hidden = false;
				retireButton.hidden = false;
				document.getElementById("member-region").value = member.region || "";
				document.getElementById("member-handicap").value = member.handicap === null ? "" : String(member.handicap);
				document.getElementById("member-gender").value = isMemberGender(member.gender)
					? member.gender
					: "unknown";
				const memberRecords = recordsForMemberInPeriod(member.name);
				const total = memberRecords.reduce(function (sum, record) { return sum + record.score; }, 0);
				const average = memberRecords.length ? total / memberRecords.length : null;
				const best = memberRecords.length ? Math.min.apply(null, memberRecords.map(function (record) { return record.score; })) : null;
				const highest = memberRecords.length ? Math.max.apply(null, memberRecords.map(function (record) { return record.score; })) : null;
				profile.innerHTML = '<div class="member-profile"><h3>' + escapeHtml(member.name) + '</h3><p>' + escapeHtml(member.region || "지역 미등록") + " · " + memberGenderLabel(member.gender) + " · " + member.nicknames.length + "개 닉네임 · " + memberRecords.length + "회 라운드</p></div>";
				stats.innerHTML = '<div class="member-stat"><p>라운드 수</p><strong>' + memberRecords.length + '회</strong><small>선택 기간 기록</small></div>'
					+ '<div class="member-stat"><p>평균 타수</p><strong class="score ' + (average === null ? "" : overParClass(average)) + '">' + (average === null ? "—" : formatTotalScore(average) + "타") + '</strong><small>' + (average === null ? "기록 없음" : "오버파 " + formatOverPar(average)) + "</small></div>"
					+ '<div class="member-stat"><p>베스트 타수</p><strong class="score ' + (best === null ? "" : overParClass(best)) + '">' + (best === null ? "—" : formatTotalScore(best) + "타") + '</strong><small>' + (best === null ? "기록 없음" : "오버파 " + formatOverPar(best)) + "</small></div>"
					+ '<div class="member-stat"><p>최고 타수</p><strong class="score ' + (highest === null ? "" : overParClass(highest)) + '">' + (highest === null ? "—" : formatTotalScore(highest) + "타") + '</strong><small>' + (highest === null ? "기록 없음" : "오버파 " + formatOverPar(highest)) + "</small></div>";
				const memberHistory = memberRecords.slice().sort(function (left, right) { return right.date.localeCompare(left.date) || left.score - right.score; });
				history.innerHTML = memberHistory.length
					? memberHistory.map(function (record) {
						return '<div class="history-row"><span>' + record.date + '</span><span class="history-course">' + escapeHtml(record.course || "—") + '</span><span class="history-score"><strong class="score ' + overParClass(record.score) + '">' + formatTotalScore(record.score) + "타</strong><small>" + formatOverPar(record.score) + " 오버파</small></span><button class='action-button' type='button' data-edit-round='" + escapeHtml(record.id) + "' aria-label='" + record.date + " 라운드 기록 수정'><svg viewBox='0 0 20 20' fill='none' aria-hidden='true'><path d='m12.5 5 2.5 2.5M4 16l3.5-.8L15.7 7a1.8 1.8 0 0 0-2.5-2.5L5 12.8 4 16Z' stroke='currentColor' stroke-width='1.4' stroke-linecap='round' stroke-linejoin='round'/></svg></button></div>";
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

			function renderRetiredMembers() {
				const list = document.getElementById("retired-member-list");
				if (retiredMembers.length === 0) {
					list.innerHTML = '<p class="retired-member-empty">탈퇴 처리된 회원이 없습니다.</p>';
					return;
				}
				list.innerHTML = retiredMembers.map(function (member) {
					const nicknames = member.nicknames.length ? member.nicknames.join(" · ") : "닉네임 없음";
					const profile = [nicknames, member.region || "지역 미등록", memberGenderLabel(member.gender)].join(" · ");
					return '<div class="retired-member-row"><span class="retired-member-info"><strong>' + escapeHtml(member.name) + '</strong><small>' + escapeHtml(profile) + '</small></span><button class="secondary-button" type="button" data-restore-member="' + escapeHtml(member.name) + '">회원 복귀</button></div>';
				}).join("");
			}

			async function loadRetiredMembers() {
				const list = document.getElementById("retired-member-list");
				list.innerHTML = '<p class="retired-member-empty">탈퇴 회원을 불러오는 중...</p>';
				try {
					const result = await requestJson("/api/members/retired");
					if (!Array.isArray(result) || result.some(function (member) { return !isValidClubMember(member); })) {
						throw new Error("서버의 탈퇴 회원 목록 형식이 올바르지 않습니다.");
					}
					retiredMembers = result;
					renderRetiredMembers();
				} catch (error) {
					list.innerHTML = '<p class="retired-member-empty">탈퇴 회원 목록을 불러오지 못했습니다.</p>';
					showNotice("탈퇴 회원 목록을 불러오지 못했습니다. " + error.message, true);
				}
			}

			async function retireMember() {
				const member = members.find(function (item) { return normalizeName(item.name) === normalizeName(selectedMemberName); });
				if (!member) {
					showNotice("탈퇴 처리할 회원을 먼저 선택해 주세요.", true);
					return;
				}
				if (!window.confirm(member.name + " 회원을 탈퇴 처리할까요? 기존 라운드 기록은 보존됩니다.")) return;
				try {
					await requestJson("/api/members/retirement", {
						method: "PATCH",
						headers: { "Content-Type": "application/json" },
						body: JSON.stringify({ name: member.name, retired: true }),
					});
				} catch (error) {
					showNotice("회원 탈퇴 처리에 실패했습니다. " + error.message, true);
					return;
				}
				members = members.filter(function (item) { return item !== member; });
				retiredMembers = retiredMembers.filter(function (item) {
					return normalizeName(item.name) !== normalizeName(member.name);
				}).concat(member);
				selectedMemberName = "";
				renderMemberOptions();
				renderNicknames();
				renderMemberSearchResults();
				renderMemberList();
				renderMemberDetails();
				renderTeamAttendees();
				renderRecords();
				renderRetiredMembers();
				showNotice("회원이 탈퇴 회원 목록으로 이동했습니다.");
			}

			async function restoreRetiredMember(event) {
				const button = event.target.closest("[data-restore-member]");
				if (!button) return;
				const member = retiredMembers.find(function (item) {
					return normalizeName(item.name) === normalizeName(button.dataset.restoreMember);
				});
				if (!member) {
					showNotice("복귀할 회원을 찾을 수 없습니다.", true);
					return;
				}
				try {
					await requestJson("/api/members/retirement", {
						method: "PATCH",
						headers: { "Content-Type": "application/json" },
						body: JSON.stringify({ name: member.name, retired: false }),
					});
				} catch (error) {
					showNotice("회원 복귀에 실패했습니다. " + error.message, true);
					return;
				}
				retiredMembers = retiredMembers.filter(function (item) { return item !== member; });
				members.push(member);
				renderRetiredMembers();
				renderMemberOptions();
				renderNicknames();
				renderMemberSearchResults();
				renderMemberList();
				renderMemberDetails();
				renderTeamAttendees();
				renderRecords();
				showNotice("회원이 복귀했습니다.");
			}

			async function registerMember(event) {
				event.preventDefault();
				const name = document.getElementById("new-member-name").value.trim();
				const nickname = document.getElementById("new-member-nickname").value.trim();
				const region = document.getElementById("new-member-region").value.trim();
				const gender = document.getElementById("new-member-gender").value;
				const handicapInput = document.getElementById("new-member-handicap");
				const handicap = handicapInput.value === "" ? null : handicapInput.valueAsNumber;
				if (!name || !isMemberGender(gender)) {
					showNotice("회원 이름과 올바른 성별 정보를 입력해 주세요.", true);
					return;
				}
				if (handicap !== null && !Number.isFinite(handicap)) {
					showNotice("올바른 핸디를 입력해 주세요.", true);
					return;
				}
				if (memberForNameOrNickname(name)) {
					showNotice("이미 등록된 회원 이름 또는 닉네임입니다.", true);
					return;
				}
				if (
					nickname &&
					(normalizeName(nickname) === normalizeName(name) || memberForNameOrNickname(nickname))
				) {
					showNotice("이미 사용 중인 닉네임입니다.", true);
					return;
				}
				const member = {
					name: name,
					nicknames: nickname ? [nickname] : [],
					region: region,
					gender: gender,
					handicap: handicap,
				};
				try {
					await requestJson("/api/members", {
						method: "POST",
						headers: { "Content-Type": "application/json" },
						body: JSON.stringify(member),
					});
				} catch (error) {
					showNotice("회원 등록에 실패했습니다. " + error.message, true);
					return;
				}
				members.push(member);
				cacheLocalState();
				renderMemberOptions();
				renderNicknames();
				renderMemberSearchResults();
				renderMemberList();
				renderTeamAttendees();
				document.getElementById("member-register-form").reset();
				document.getElementById("member-register-details").open = false;
				showNotice("신규 회원을 등록했어요.");
			}

			function isValidClubMember(member) {
				return member !== null &&
					typeof member === "object" &&
					!Array.isArray(member) &&
					typeof member.name === "string" &&
					Array.isArray(member.nicknames) &&
					member.nicknames.every(function (nickname) { return typeof nickname === "string"; }) &&
					typeof member.region === "string" &&
					isMemberGender(member.gender) &&
					(member.handicap === null || (typeof member.handicap === "number" && Number.isFinite(member.handicap)));
			}

			function validateRemoteState(state) {
				if (
					!state ||
					!Array.isArray(state.records) ||
					!Array.isArray(state.members) ||
					state.records.some(function (record) {
						return !record || typeof record.id !== "string" || typeof record.date !== "string" || typeof record.name !== "string" || typeof record.course !== "string" || !Number.isInteger(record.score);
					}) ||
					state.members.some(function (member) { return !isValidClubMember(member); })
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
				renderTeamAttendees();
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
					: '<span class="score ' + overParClass(average) + '">' + formatTotalScore(average) + "타</span><small>오버파 " + formatOverPar(average) + "</small>";
				document.getElementById("best-score").innerHTML = best === null
					? "—<small>총타수</small>"
					: '<span class="score ' + overParClass(best) + '">' + formatTotalScore(best) + "타</span><small>오버파 " + formatOverPar(best) + "</small>";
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
					return "<tr><td><span class='" + rankClass + "'>" + String(index + 1).padStart(2, "0") + "</span></td><td><div class='member-cell'><span class='member-avatar alt-" + (index % 4) + "'>" + escapeHtml(initials) + "</span><span class='member-info'><span class='member-full-name'>" + escapeHtml(record.name) + "</span>" + nicknameMarkup + "</span></div></td><td class='course-cell'>" + escapeHtml(record.course || "—") + "</td><td><span class='score " + noteClass + "'>" + formatTotalScore(record.score) + "타</span><span class='score-note'>" + overPar + " 오버파</span></td><td><div class='action-cell'><button class='action-button' type='button' data-action='edit' data-id='" + escapeHtml(record.id) + "' aria-label='" + escapeHtml(record.name) + " 기록 수정'><svg viewBox='0 0 20 20' fill='none' aria-hidden='true'><path d='m12.5 5 2.5 2.5M4 16l3.5-.8L15.7 7a1.8 1.8 0 0 0-2.5-2.5L5 12.8 4 16Z' stroke='currentColor' stroke-width='1.4' stroke-linecap='round' stroke-linejoin='round'/></svg></button><button class='action-button delete' type='button' data-action='delete' data-id='" + escapeHtml(record.id) + "' aria-label='" + escapeHtml(record.name) + " 기록 삭제'><svg viewBox='0 0 20 20' fill='none' aria-hidden='true'><path d='M4.5 6h11m-9.5 0 .7 9h5.6l.7-9M8 6V4.5h4V6m-3 2v4m2-4v4' stroke='currentColor' stroke-width='1.4' stroke-linecap='round' stroke-linejoin='round'/></svg></button></div></td></tr>";
				}).join("");
				content.innerHTML = "<div class='table-wrap'><table><thead><tr><th scope='col'>순위</th><th scope='col'>회원</th><th scope='col'>골프장</th><th scope='col'>타수</th><th scope='col'><span class='sr-only'>기록 관리</span></th></tr></thead><tbody>" + rows + "</tbody></table></div>";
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

			let backupCandidate = null;
			let backupToken = "";
			let backupReviewed = false;
			let backupBusy = false;

			function backupStatus(message, isError) {
				const status = document.getElementById("backup-status");
				status.textContent = message;
				status.classList.toggle("error", Boolean(isError));
			}

			function setBackupBusy(busy) {
				backupBusy = busy;
				["download-backup", "download-backup-xlsx", "close-backup", "backup-file", "backup-skip-all", "backup-overwrite-all"].forEach(function (id) {
					document.getElementById(id).disabled = busy;
				});
				document.getElementById("recheck-backup").disabled = busy || !backupCandidate;
				document.getElementById("review-backup").disabled = busy || !backupCandidate || !backupToken;
				document.getElementById("import-backup").disabled = busy || !backupReviewed;
				document.querySelectorAll("#backup-conflicts select").forEach(function (select) { select.disabled = busy; });
			}

			function invalidateBackupReview() {
				backupReviewed = false;
				document.getElementById("backup-summary").hidden = true;
				document.getElementById("import-backup").disabled = true;
			}

			function formatBackupDetails(type, item) {
				if (type === "member") {
					return "이름: " + item.name + "\n닉네임: " + (item.nicknames.join(", ") || "없음") +
						"\n지역: " + (item.region || "없음") + "\n성별: " + memberGenderLabel(item.gender) +
						"\n입력 핸디: " + (item.handicap === null ? "없음" : item.handicap) +
						"\n회원 상태: " + (item.status === "retired" ? "탈퇴" : "활동");
				}
				if (type === "record") {
					return "기록 ID: " + item.id + "\n기준: " + (item.mode === "screen" ? "스크린" : "필드") +
						"\n날짜: " + item.date + "\n회원: " + item.name + "\n골프장: " + (item.course || "없음") +
						"\n타수: " + item.score;
				}
				return "편성 ID: " + item.id + "\n경기 날짜: " + item.date +
					"\n기준: " + (item.mode === "screen" ? "스크린" : "필드") +
					"\n핸디 균형: " + ({ sum: "합계", average: "평균", none: "고려 안 함" }[item.handicapBalance || (item.balanceHandicap ? "sum" : "none")]) +
					"\n성별 균형: " + ({ balanced: "골고루", grouped: "같은 성별끼리", none: "고려 안 함" }[item.genderBalance || (item.balanceGender ? "balanced" : "none")]) +
					"\n수정 버전: " + item.revision + "\n생성: " + item.createdAt + "\n수정: " + item.updatedAt +
					"\n" + item.teams.map(function (team, index) {
						return (index + 1) + "팀: " + (team.length ? team.map(function (member) {
							return member.name + " (" + memberGenderLabel(member.gender) + ", 핸디 " + (member.handicap === null ? "없음" : member.handicap) + ")";
						}).join(", ") : "없음");
					}).join("\n");
			}

			function renderBackupConflicts(conflicts) {
				const labels = { member: "회원", record: "라운드 기록", teamPlan: "팀 편성" };
				document.getElementById("backup-conflicts").innerHTML = conflicts.map(function (conflict, index) {
					const item = conflict.incoming || conflict.existing;
					const title = conflict.type === "member" ? item.name : conflict.type === "record"
						? item.date + " · " + item.name + " · " + item.score + "타"
						: item.date + " · " + item.teams.length + "팀";
					const choiceLabels = {
						skip: conflict.existing ? "현재 데이터 유지" : "백업 회원 추가하지 않기",
						overwrite: "백업 내용으로 덮어쓰기",
						add: conflict.type === "member" ? "백업 회원 추가" : "별도 항목으로 추가",
						delete: "현재 회원 삭제 (기록·팀 편성 보존)",
					};
					const options = conflict.choices.map(function (choice) {
						return '<option value="' + escapeHtml(choice) + '">' + escapeHtml(choiceLabels[choice]) + "</option>";
					}).join("");
					let comparison;
					let condition = "";
					if (conflict.type === "member") {
						condition = !conflict.existing ? " · 백업에만 존재" : !conflict.incoming ? " · 현재에만 존재" : " · 정보 다름";
						const fields = [
							["이름", "name"], ["닉네임", "nicknames"], ["지역", "region"],
							["성별", "gender"], ["입력 핸디", "handicap"], ["회원 상태", "status"],
						];
						function display(member, key) {
							if (!member) return "없음";
							if (key === "nicknames") return member.nicknames.join(", ") || "없음";
							if (key === "gender") return memberGenderLabel(member.gender);
							if (key === "handicap") return member.handicap === null ? "없음" : String(member.handicap);
							if (key === "status") return member.status === "retired" ? "탈퇴" : "활동";
							return member[key] || "없음";
						}
						comparison = '<table class="backup-member-compare"><thead><tr><th>항목</th><th>현재 데이터</th><th>백업 데이터</th></tr></thead><tbody>' +
							fields.map(function (field) {
								const key = field[1];
								let different = !conflict.existing || !conflict.incoming;
								if (!different) {
									const left = conflict.existing[key];
									const right = conflict.incoming[key];
									different = key === "nicknames" ? JSON.stringify(left.slice().sort()) !== JSON.stringify(right.slice().sort()) :
										key === "name" ? left.trim().toLocaleLowerCase("ko") !== right.trim().toLocaleLowerCase("ko") : left !== right;
								}
								return '<tr' + (different ? ' class="changed"' : "") + '><th scope="row">' + escapeHtml(field[0]) + "</th><td>" + escapeHtml(display(conflict.existing, key)) + "</td><td>" + escapeHtml(display(conflict.incoming, key)) + "</td></tr>";
							}).join("") + "</tbody></table>";
					} else {
						comparison = '<div class="backup-compare"><div><strong>현재 데이터</strong><pre>' + escapeHtml(formatBackupDetails(conflict.type, conflict.existing)) + '</pre></div><div><strong>백업 데이터</strong><pre>' + escapeHtml(formatBackupDetails(conflict.type, conflict.incoming)) + "</pre></div></div>";
					}
					return '<div class="backup-conflict"><details' + (conflict.type === "member" ? " open" : "") + '><summary>' + escapeHtml(labels[conflict.type] + " " + (index + 1) + " · " + title + condition) + "</summary>" + comparison + '</details><label for="backup-choice-' + index + '">처리 방법</label><select id="backup-choice-' + index + '" data-conflict="' + escapeHtml(conflict.key) + '"><option value="">선택해 주세요</option>' + options + "</select></div>";
				}).join("");
				document.getElementById("backup-bulk-actions").hidden = conflicts.length === 0;
			}

			async function downloadBackup(format) {
				setBackupBusy(true);
				try {
					const backup = await requestJson("/api/backup");
					if (!backup || backup.version !== 1 || !Array.isArray(backup.members) || !Array.isArray(backup.records) || !Array.isArray(backup.teamPlans)) {
						throw new Error("서버의 백업 데이터 형식이 올바르지 않습니다.");
					}
					const blob = format === "xlsx"
						? new Blob([createBackupWorkbook(backup)], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" })
						: new Blob([JSON.stringify(backup, null, 2)], { type: "application/json" });
					const url = URL.createObjectURL(blob);
					const link = document.createElement("a");
					link.href = url;
					link.download = "내일은깨백_백업_" + dateKey(new Date()) + "." + format;
					document.body.appendChild(link);
					link.click();
					link.remove();
					window.setTimeout(function () { URL.revokeObjectURL(url); }, 1000);
					backupStatus(format === "xlsx" ? "엑셀 확인용 파일을 다운로드했습니다. 복원하려면 JSON 백업이 필요합니다." : "JSON 백업 파일을 다운로드했습니다.");
				} catch (error) {
					backupStatus("백업 파일을 만들지 못했습니다. " + error.message, true);
				} finally {
					setBackupBusy(false);
				}
			}

			async function checkBackup() {
				if (!backupCandidate) return;
				backupToken = "";
				invalidateBackupReview();
				document.getElementById("backup-conflicts").innerHTML = "";
				document.getElementById("backup-bulk-actions").hidden = true;
				setBackupBusy(true);
				backupStatus("백업 파일과 기존 데이터를 비교하고 있습니다.");
				try {
					const result = await requestJson("/api/backup/preview", {
						method: "POST",
						headers: { "Content-Type": "application/json" },
						body: JSON.stringify({ backup: backupCandidate }),
					});
					if (!result || typeof result.token !== "string" || !Array.isArray(result.conflicts) || result.conflicts.some(function (conflict) {
						return !conflict || typeof conflict.key !== "string" ||
							!["member", "record", "teamPlan"].includes(conflict.type) ||
							(!conflict.incoming && !conflict.existing) ||
							(conflict.type !== "member" && (!conflict.incoming || !conflict.existing)) || !Array.isArray(conflict.choices) ||
							conflict.choices.some(function (choice) { return !["skip", "overwrite", "add", "delete"].includes(choice); });
					})) throw new Error("서버의 충돌 확인 결과가 올바르지 않습니다.");
					backupToken = result.token;
					renderBackupConflicts(result.conflicts);
					backupStatus(result.conflicts.length ? "충돌 " + result.conflicts.length + "건을 확인하고 각 처리 방법을 선택해 주세요." : "충돌이 없습니다. 선택 내용을 확인해 주세요.");
				} catch (error) {
					backupStatus("백업 파일을 확인하지 못했습니다. " + error.message, true);
				} finally {
					setBackupBusy(false);
				}
			}

			async function readBackupFile(event) {
				const file = event.target.files[0];
				backupCandidate = null;
				backupToken = "";
				invalidateBackupReview();
				document.getElementById("backup-conflicts").innerHTML = "";
				document.getElementById("backup-bulk-actions").hidden = true;
				if (!file) {
					backupStatus("불러올 백업 파일을 선택해 주세요.");
					setBackupBusy(false);
					return;
				}
				event.target.value = "";
				setBackupBusy(true);
				try {
					const parsed = JSON.parse(await file.text());
					if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) {
						throw new Error("백업 파일의 형식이 올바르지 않습니다.");
					}
					backupCandidate = parsed;
				} catch (error) {
					backupStatus("백업 파일을 읽지 못했습니다. " + error.message, true);
					setBackupBusy(false);
					return;
				}
				await checkBackup();
			}

			function selectedBackupDecisions() {
				const decisions = Object.create(null);
				const selects = document.querySelectorAll("#backup-conflicts select[data-conflict]");
				for (const select of selects) {
					if (!select.value) throw new Error("모든 충돌 항목의 처리 방법을 선택해 주세요.");
					decisions[select.dataset.conflict] = select.value;
				}
				return decisions;
			}

			async function reviewBackup() {
				let decisions;
				try {
					decisions = selectedBackupDecisions();
				} catch (error) {
					backupStatus(error.message, true);
					return;
				}
				invalidateBackupReview();
				setBackupBusy(true);
				try {
					const result = await requestJson("/api/backup/preview", {
						method: "POST",
						headers: { "Content-Type": "application/json" },
						body: JSON.stringify({ backup: backupCandidate, token: backupToken, decisions: decisions }),
					});
					const summary = result && result.summary;
					if (!summary || !Number.isInteger(summary.members) || !Number.isInteger(summary.records) || !Number.isInteger(summary.teamPlans) || !Array.isArray(summary.excludedNicknames) || !Array.isArray(summary.relinkedRecords) || !Array.isArray(summary.deletedMembers) || !Array.isArray(summary.unregisteredRecords)) {
						throw new Error("서버의 가져오기 확인 결과가 올바르지 않습니다.");
					}
					const excluded = summary.excludedNicknames.map(function (item) {
						return "<li>" + escapeHtml(item.member + " · " + item.nickname + " (" + item.reason + ")") + "</li>";
					}).join("");
					const relinked = summary.relinkedRecords.map(function (item) {
						return "<li>" + escapeHtml(item.id + " · " + item.from + " → " + item.name) + "</li>";
					}).join("");
					const deleted = summary.deletedMembers.map(function (item) {
						return "<li>" + escapeHtml(item.name) + "</li>";
					}).join("");
					const unregistered = summary.unregisteredRecords.map(function (item) {
						return "<li>" + escapeHtml(item.date + " · " + item.name + " · " + item.score + "타 (" + (item.mode === "screen" ? "스크린" : "필드") + ")") + "</li>";
					}).join("");
					const summaryElement = document.getElementById("backup-summary");
					summaryElement.innerHTML = "<strong>적용 예정: 회원 " + summary.members + "명 · 라운드 기록 " + summary.records + "건 · 팀 편성 " + summary.teamPlans + "건</strong>" +
						(excluded ? "<p>중복되어 제외할 닉네임:</p><ul>" + excluded + "</ul>" : "<p>제외할 닉네임이 없습니다.</p>") +
						(relinked ? "<p>회원 삭제 또는 닉네임 변경 후에도 기록을 보존하도록 기존 기록의 이름을 연결합니다:</p><ul>" + relinked + "</ul>" : "") +
						(deleted ? "<p>삭제할 회원 (기존 라운드 기록과 팀 편성은 보존):</p><ul>" + deleted + "</ul>" : "") +
						(unregistered ? "<p>회원을 추가하지 않아 회원 정보 없이 가져올 기록:</p><ul>" + unregistered + "</ul>" : "");
					summaryElement.hidden = false;
					backupReviewed = true;
					backupStatus("적용 내용과 제외할 닉네임을 확인한 뒤 가져오기를 확정해 주세요.");
				} catch (error) {
					backupStatus("선택 내용을 확인하지 못했습니다. " + error.message + " 충돌을 다시 확인해 주세요.", true);
				} finally {
					setBackupBusy(false);
				}
			}

			async function importBackupFile() {
				if (!backupCandidate || !backupToken || !backupReviewed) return;
				const decisions = selectedBackupDecisions();
				setBackupBusy(true);
				backupStatus("백업 데이터를 가져오고 있습니다.");
				try {
					await requestJson("/api/backup/import", {
						method: "POST",
						headers: { "Content-Type": "application/json" },
						body: JSON.stringify({ backup: backupCandidate, token: backupToken, decisions: decisions }),
					});
				} catch (error) {
					invalidateBackupReview();
					backupStatus("가져오기를 완료했는지 확인하지 못했습니다. " + error.message + " 충돌을 다시 확인해 주세요.", true);
					setBackupBusy(false);
					return;
				}
				backupCandidate = null;
				backupToken = "";
				invalidateBackupReview();
				document.getElementById("backup-conflicts").innerHTML = "";
				document.getElementById("backup-bulk-actions").hidden = true;
				backupStatus("불러올 백업 파일을 선택해 주세요.");
				setBackupBusy(false);
				document.getElementById("backup-dialog").close();
				try {
					const state = validateRemoteState(await requestJson("/api/data?mode=" + HANDICAP_MODE));
					applyRemoteState(state, false);
					if (document.getElementById("retired-member-details").open) await loadRetiredMembers();
					if (IS_TEAM_VIEW) await refreshTeamPlans();
					showNotice("백업 데이터를 가져왔어요.");
				} catch (error) {
					showNotice("백업은 가져왔지만 화면을 새로고침하지 못했습니다. 페이지를 다시 열어 주세요. " + error.message, true);
				}
			}

			document.getElementById("open-backup").addEventListener("click", function () { document.getElementById("backup-dialog").showModal(); });
			document.getElementById("close-backup").addEventListener("click", function () { if (!backupBusy) document.getElementById("backup-dialog").close(); });
			document.getElementById("backup-dialog").addEventListener("cancel", function (event) { if (backupBusy) event.preventDefault(); });
			document.getElementById("download-backup").addEventListener("click", function () { downloadBackup("json"); });
			document.getElementById("download-backup-xlsx").addEventListener("click", function () { downloadBackup("xlsx"); });
			document.getElementById("backup-file").addEventListener("change", readBackupFile);
			document.getElementById("recheck-backup").addEventListener("click", checkBackup);
			document.getElementById("backup-conflicts").addEventListener("change", function () {
				if (backupReviewed) backupStatus("선택이 변경되었습니다. 선택 내용을 다시 확인해 주세요.");
				invalidateBackupReview();
			});
			["skip", "overwrite"].forEach(function (choice) {
				document.getElementById("backup-" + choice + "-all").addEventListener("click", function () {
					document.querySelectorAll("#backup-conflicts select[data-conflict]").forEach(function (select) {
						if (Array.from(select.options).some(function (option) { return option.value === choice; })) select.value = choice;
						else if (choice === "overwrite") select.value = "skip";
					});
					if (backupReviewed) backupStatus("선택이 변경되었습니다. 선택 내용을 다시 확인해 주세요.");
					invalidateBackupReview();
				});
			});
			document.getElementById("review-backup").addEventListener("click", reviewBackup);
			document.getElementById("import-backup").addEventListener("click", importBackupFile);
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
			document.getElementById("team-attendee-list").addEventListener("change", updateTeamAttendeeCount);
			document.getElementById("team-attendee-search").addEventListener("input", filterTeamAttendees);
			document.getElementById("retire-member-button").addEventListener("click", retireMember);
			document.getElementById("retired-member-details").addEventListener("toggle", function (event) {
				if (event.currentTarget.open) void loadRetiredMembers();
			});
			document.getElementById("retired-member-list").addEventListener("click", function (event) {
				void restoreRetiredMember(event);
			});
			document.getElementById("select-all-attendees").addEventListener("click", function () {
				document.querySelectorAll('#team-attendee-list input[name="team-attendee"]').forEach(function (input) {
					input.checked = true;
				});
				updateTeamAttendeeCount();
			});
			document.getElementById("clear-attendees").addEventListener("click", function () {
				document.querySelectorAll('#team-attendee-list input[name="team-attendee"]').forEach(function (input) {
					input.checked = false;
				});
				updateTeamAttendeeCount();
			});
			document.getElementById("generate-teams").addEventListener("click", generateTeams);
			document.getElementById("load-team-plan").addEventListener("click", loadTeamPlan);
			document.getElementById("saved-team-plans").addEventListener("change", function (event) {
				document.getElementById("delete-team-plan").disabled = teamPlanBusy || !event.target.value;
			});
			document.getElementById("delete-team-plan").addEventListener("click", deleteTeamPlan);
			document.getElementById("refresh-team-plans").addEventListener("click", refreshTeamPlans);
			document.getElementById("new-team-plan").addEventListener("click", newTeamPlan);
			document.getElementById("save-team-plan").addEventListener("click", saveTeamPlan);
			document.getElementById("team-game-date").value = todayKey;
			document.getElementById("team-game-date").addEventListener("input", function () {
				if (currentTeamPlan) {
					teamPlanDirty = true;
					renderTeamResults();
				}
			});
			document.getElementById("team-results").addEventListener("change", function (event) {
				const select = event.target.closest("select[data-team-index]");
				if (!select || !currentTeamPlan || teamPlanBusy) return;
				const from = Number(select.dataset.teamIndex);
				const memberIndex = Number(select.dataset.memberIndex);
				const to = Number(select.value);
				if (!Number.isInteger(from) || !Number.isInteger(memberIndex) || !Number.isInteger(to) ||
					!currentTeamPlan.teams[from] || !currentTeamPlan.teams[to] ||
					!currentTeamPlan.teams[from][memberIndex] || from === to) return;
				const member = currentTeamPlan.teams[from].splice(memberIndex, 1)[0];
				currentTeamPlan.teams[to].push(member);
				teamPlanDirty = true;
				renderTeamResults();
			});
			window.addEventListener("beforeunload", function (event) {
				if (!teamPlanDirty) return;
				event.preventDefault();
				event.returnValue = "";
			});
			document.getElementById("member-register-form").addEventListener("submit", registerMember);
			document.getElementById("member-info-form").addEventListener("submit", async function (event) {
				event.preventDefault();
				const member = members.find(function (item) { return normalizeName(item.name) === normalizeName(selectedMemberName); });
				if (!member) {
					showNotice("정보를 저장할 회원을 먼저 선택해 주세요.", true);
					return;
				}
				const region = document.getElementById("member-region").value.trim();
				const gender = document.getElementById("member-gender").value;
				const handicapInput = document.getElementById("member-handicap");
				const handicap = handicapInput.value === "" ? null : handicapInput.valueAsNumber;
				if (!isMemberGender(gender)) {
					showNotice("성별 선택이 올바르지 않습니다.", true);
					return;
				}
				if (handicap !== null && !Number.isFinite(handicap)) {
					showNotice("올바른 핸디를 입력해 주세요.", true);
					return;
				}
				const previousMembers = members;
				members = members.map(function (item) {
					return item === member
						? { name: item.name, nicknames: item.nicknames, region: region, gender: gender, handicap: handicap }
						: item;
				});
				const updatedMember = members.find(function (item) { return normalizeName(item.name) === normalizeName(member.name); });
				if (!await saveMember(updatedMember)) {
					members = previousMembers;
					renderMemberDetails();
					return;
				}
				renderMemberDetails();
				renderTeamAttendees();
				showNotice("회원 정보를 저장했어요.");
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
						? { name: item.name, nicknames: item.nicknames.map(function (value, index) { return index === nicknameIndex ? nickname : value; }), region: item.region, gender: item.gender, handicap: item.handicap }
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
			renderTeamAttendees();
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
			if (IS_TEAM_VIEW) void refreshTeamPlans();
		})();
	</script>
</body>
</html>`;
