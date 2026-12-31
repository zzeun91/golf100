export type TeamGender = "male" | "female" | "unknown";
export type HandicapBalance = "sum" | "average" | "none";
export type GenderBalance = "balanced" | "grouped" | "none";

export type TeamParticipant = {
	name: string;
	gender: TeamGender;
	handicap: number | null;
};

export function parseTeamGroups(value: unknown): Array<Array<TeamParticipant>> | null {
	if (!Array.isArray(value) || value.length === 0 || value.length > 500) {
		return null;
	}
	const inputTeams: Array<unknown> = value;
	const names = new Set<string>();
	const teams: Array<Array<TeamParticipant>> = [];
	for (const team of inputTeams) {
		if (!Array.isArray(team)) {
			return null;
		}
		const inputParticipants: Array<unknown> = team;
		const participants: Array<TeamParticipant> = [];
		for (const participant of inputParticipants) {
			if (
				!participant ||
				typeof participant !== "object" ||
				!("name" in participant) ||
				typeof participant.name !== "string" ||
				!participant.name.trim() ||
				participant.name.length > 30 ||
				!("gender" in participant) ||
				(participant.gender !== "male" &&
					participant.gender !== "female" &&
					participant.gender !== "unknown") ||
				!("handicap" in participant) ||
				(participant.handicap !== null &&
					(typeof participant.handicap !== "number" || !Number.isFinite(participant.handicap)))
			) {
				return null;
			}
			const name = participant.name.trim();
			const key = name.toLocaleLowerCase("ko");
			if (names.has(key)) {
				return null;
			}
			names.add(key);
			if (names.size > 500) {
				return null;
			}
			participants.push({ name, gender: participant.gender, handicap: participant.handicap });
		}
		teams.push(participants);
	}
	return names.size ? teams : null;
}

export function teamHandicap(scores: Array<number>, memberHandicap: number | null): number | null {
	return scores.length
		? scores.reduce((sum, score) => sum + score, 0) / scores.length - 72
		: memberHandicap;
}

export function createBalancedTeams(
	participants: Array<TeamParticipant>,
	teamCount: number,
	handicapBalance: HandicapBalance,
	genderBalance: GenderBalance,
): Array<Array<TeamParticipant>> {
	if (
		!Number.isInteger(teamCount) ||
		teamCount < 1 ||
		teamCount > participants.length ||
		!["sum", "average", "none"].includes(handicapBalance) ||
		!["balanced", "grouped", "none"].includes(genderBalance) ||
		participants.some(
			(participant) =>
				(!Number.isFinite(participant.handicap) && participant.handicap !== null) ||
				(participant.gender !== "male" &&
					participant.gender !== "female" &&
					participant.gender !== "unknown"),
		)
	) {
		throw new Error("팀 수 또는 참가자 핸디 정보가 올바르지 않습니다.");
	}

	const teams = Array.from({ length: teamCount }, () => [] as Array<TeamParticipant>);
	const baseSize = Math.floor(participants.length / teamCount);
	const remainder = participants.length % teamCount;
	const capacities = teams.map((_, index) => baseSize + Number(index < remainder));
	const knownHandicaps = participants.reduce<Array<number>>((handicaps, participant) => {
		if (participant.handicap !== null) {
			handicaps.push(participant.handicap);
		}
		return handicaps;
	}, []);
	const totalHandicap = knownHandicaps.reduce((sum, handicap) => sum + handicap, 0);
	const targetHandicap = totalHandicap / teamCount;
	const averageHandicap = knownHandicaps.length ? totalHandicap / knownHandicaps.length : 0;
	const handicapScale = Math.max(
		1,
		Math.sqrt(
			knownHandicaps.reduce((sum, handicap) => sum + (handicap - averageHandicap) ** 2, 0) /
				Math.max(1, knownHandicaps.length),
		) * Math.sqrt(Math.max(1, participants.length / teamCount)),
	);
	const genders: Array<TeamGender> = ["male", "female"];
	const genderTargets = new Map(
		genders.map((gender) => [
			gender,
			participants.filter((participant) => participant.gender === gender).length / teamCount,
		]),
	);
	const genderCounts = new Map(
		genders.map((gender) => [
			gender,
			participants.filter((participant) => participant.gender === gender).length,
		]),
	);

	const orderedParticipants = participants.slice().sort((left, right) => {
		if (genderBalance === "grouped" && left.gender !== right.gender) {
			return (
				["male", "female", "unknown"].indexOf(left.gender) -
				["male", "female", "unknown"].indexOf(right.gender)
			);
		}
		if (genderBalance === "balanced" && left.gender !== "unknown" && right.gender !== "unknown") {
			const leftCount = genderCounts.get(left.gender) ?? 0;
			const rightCount = genderCounts.get(right.gender) ?? 0;
			if (leftCount !== rightCount) {
				return leftCount - rightCount;
			}
		}
		if (handicapBalance !== "none") {
			const leftHandicap = left.handicap ?? Number.NEGATIVE_INFINITY;
			const rightHandicap = right.handicap ?? Number.NEGATIVE_INFINITY;
			if (leftHandicap !== rightHandicap) {
				return rightHandicap - leftHandicap;
			}
		}
		return left.name.localeCompare(right.name, "ko");
	});

	for (const participant of orderedParticipants) {
		let bestTeam = -1;
		let bestCost = Number.POSITIVE_INFINITY;
		for (let index = 0; index < teamCount; index++) {
			if (teams[index].length >= capacities[index]) {
				continue;
			}

			let cost = 0;
			if (handicapBalance !== "none" && participant.handicap !== null) {
				const current = teams[index].reduce((sum, member) => sum + (member.handicap ?? 0), 0);
				const next = current + participant.handicap;
				const target =
					handicapBalance === "average" ? averageHandicap * capacities[index] : targetHandicap;
				cost += ((next - target) / handicapScale) ** 2 - ((current - target) / handicapScale) ** 2;
			}
			if (genderBalance === "balanced" && participant.gender !== "unknown") {
				const target = genderTargets.get(participant.gender) ?? 0;
				const current = teams[index].filter(
					(member) => member.gender === participant.gender,
				).length;
				cost += (current + 1 - target) ** 2 - (current - target) ** 2;
			}
			if (genderBalance === "grouped" && participant.gender !== "unknown") {
				cost +=
					teams[index].filter(
						(member) => member.gender !== "unknown" && member.gender !== participant.gender,
					).length * 1000;
			}
			cost += teams[index].length / Math.max(1, participants.length);
			if (cost < bestCost) {
				bestCost = cost;
				bestTeam = index;
			}
		}
		if (bestTeam < 0) {
			throw new Error("참가자를 팀에 배정할 수 없습니다.");
		}
		teams[bestTeam].push(participant);
	}

	// Improve complete teams by swapping attendees while preserving team sizes.
	function teamCosts(team: Array<TeamParticipant>): [number, number, number | null] {
		const male = team.filter((member) => member.gender === "male").length;
		const female = team.filter((member) => member.gender === "female").length;
		const genderCost =
			genderBalance === "grouped"
				? male * female
				: genderBalance === "balanced"
					? (male - (genderTargets.get("male") ?? 0)) ** 2 +
						(female - (genderTargets.get("female") ?? 0)) ** 2
					: 0;
		const known = team.filter((member) => member.handicap !== null);
		const total = known.reduce((sum, member) => sum + (member.handicap ?? 0), 0);
		const handicapCost =
			handicapBalance === "none" || !known.length
				? 0
				: handicapBalance === "average"
					? ((total / known.length - averageHandicap) / handicapScale) ** 2
					: ((total - targetHandicap) / handicapScale) ** 2;
		return [genderCost, handicapCost, known.length ? total / known.length / handicapScale : null];
	}
	const initialAverages = teams.map((team) => teamCosts(team)[2]).filter((value) => value !== null);
	let averageCount = initialAverages.length;
	let averageSum = initialAverages.reduce((sum, value) => sum + value, 0);
	let averageSquares = initialAverages.reduce((sum, value) => sum + value * value, 0);
	for (let pass = 0; pass < 10; pass++) {
		let improved = false;
		for (let left = 0; left < teams.length; left++) {
			for (let right = left + 1; right < teams.length; right++) {
				for (let a = 0; a < teams[left].length; a++) {
					for (let b = 0; b < teams[right].length; b++) {
						const beforeLeft = teamCosts(teams[left]);
						const beforeRight = teamCosts(teams[right]);
						[teams[left][a], teams[right][b]] = [teams[right][b], teams[left][a]];
						const afterLeft = teamCosts(teams[left]);
						const afterRight = teamCosts(teams[right]);
						const genderDelta = afterLeft[0] + afterRight[0] - beforeLeft[0] - beforeRight[0];
						const beforeAverages = [beforeLeft[2], beforeRight[2]].filter(
							(value) => value !== null,
						);
						const afterAverages = [afterLeft[2], afterRight[2]].filter((value) => value !== null);
						const nextCount = averageCount - beforeAverages.length + afterAverages.length;
						const nextSum =
							averageSum -
							beforeAverages.reduce((sum, value) => sum + value, 0) +
							afterAverages.reduce((sum, value) => sum + value, 0);
						const nextSquares =
							averageSquares -
							beforeAverages.reduce((sum, value) => sum + value * value, 0) +
							afterAverages.reduce((sum, value) => sum + value * value, 0);
						const handicapDelta =
							handicapBalance === "average"
								? nextSquares -
									(nextCount ? nextSum ** 2 / nextCount : 0) -
									(averageSquares - (averageCount ? averageSum ** 2 / averageCount : 0))
								: afterLeft[1] + afterRight[1] - beforeLeft[1] - beforeRight[1];
						const coverageDelta = handicapBalance === "average" ? nextCount - averageCount : 0;
						if (
							genderDelta < -1e-9 ||
							(Math.abs(genderDelta) < 1e-9 &&
								(coverageDelta > 0 || (coverageDelta === 0 && handicapDelta < -1e-9)))
						) {
							improved = true;
							averageCount = nextCount;
							averageSum = nextSum;
							averageSquares = nextSquares;
						} else {
							[teams[left][a], teams[right][b]] = [teams[right][b], teams[left][a]];
						}
					}
				}
			}
		}
		if (!improved) {
			break;
		}
	}
	return teams;
}
