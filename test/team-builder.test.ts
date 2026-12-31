import { expect, it } from "vite-plus/test";
import { createBalancedTeams, teamHandicap } from "../src/team-builder";

it("prefers recorded averages and otherwise uses the member's handicap", () => {
	expect(teamHandicap([80, 84], 25)).toBe(10);
	expect(teamHandicap([72], 25)).toBe(0);
	expect(teamHandicap([], 0)).toBe(0);
	expect(teamHandicap([], -2.5)).toBe(-2.5);
	expect(teamHandicap([], null)).toBeNull();
});

it("keeps attendee counts, handicap sums, and gender counts balanced", () => {
	const teams = createBalancedTeams(
		[
			{ name: "A", gender: "male", handicap: 10 },
			{ name: "B", gender: "male", handicap: 9 },
			{ name: "C", gender: "female", handicap: 1 },
			{ name: "D", gender: "female", handicap: 0 },
		],
		2,
		true,
		true,
	);

	expect(teams.map((team) => team.length)).toEqual([2, 2]);
	expect(teams.map((team) => team.filter((member) => member.gender === "male").length)).toEqual([
		1, 1,
	]);
	const totals = teams.map((team) => team.reduce((sum, member) => sum + (member.handicap ?? 0), 0));
	expect(Math.abs(totals[0] - totals[1])).toBeLessThanOrEqual(2);
	expect(
		teams
			.flat()
			.map((member) => member.name)
			.sort(),
	).toEqual(["A", "B", "C", "D"]);
});

it("retains attendees without handicap data and supports uneven team sizes", () => {
	const teams = createBalancedTeams(
		[
			{ name: "A", gender: "unknown", handicap: null },
			{ name: "B", gender: "unknown", handicap: 2 },
			{ name: "C", gender: "female", handicap: 4 },
		],
		2,
		true,
		true,
	);

	expect(teams.map((team) => team.length).sort((left, right) => left - right)).toEqual([1, 2]);
	expect(teams.flat().some((member) => member.name === "A")).toBe(true);
});

it("balances handicap when every attendee gender is unknown", () => {
	const teams = createBalancedTeams(
		[
			{ name: "A", gender: "unknown", handicap: 12 },
			{ name: "B", gender: "unknown", handicap: 10 },
			{ name: "C", gender: "unknown", handicap: 8 },
			{ name: "D", gender: "unknown", handicap: 6 },
			{ name: "E", gender: "unknown", handicap: 4 },
			{ name: "F", gender: "unknown", handicap: 2 },
		],
		2,
		true,
		true,
	);

	const totals = teams.map((team) => team.reduce((sum, member) => sum + (member.handicap ?? 0), 0));
	expect(Math.abs(totals[0] - totals[1])).toBeLessThanOrEqual(2);
});

it("rejects a team count larger than the attendee list", () => {
	expect(() =>
		createBalancedTeams([{ name: "A", gender: "unknown", handicap: null }], 2, true, true),
	).toThrow();
});
