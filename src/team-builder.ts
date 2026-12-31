export type TeamGender = "male" | "female" | "unknown";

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
	balanceHandicap: boolean,
	balanceGender: boolean,
): Array<Array<TeamParticipant>> {
	if (
		!Number.isInteger(teamCount) ||
		teamCount < 1 ||
		teamCount > participants.length ||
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
		if (balanceGender && left.gender !== "unknown" && right.gender !== "unknown") {
			const leftCount = genderCounts.get(left.gender) ?? 0;
			const rightCount = genderCounts.get(right.gender) ?? 0;
			if (leftCount !== rightCount) {
				return leftCount - rightCount;
			}
		}
		if (balanceHandicap) {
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
			if (balanceHandicap && participant.handicap !== null) {
				const current = teams[index].reduce((sum, member) => sum + (member.handicap ?? 0), 0);
				const next = current + participant.handicap;
				cost +=
					((next - targetHandicap) / handicapScale) ** 2 -
					((current - targetHandicap) / handicapScale) ** 2;
			}
			if (balanceGender && participant.gender !== "unknown") {
				const target = genderTargets.get(participant.gender) ?? 0;
				const current = teams[index].filter(
					(member) => member.gender === participant.gender,
				).length;
				cost += (current + 1 - target) ** 2 - (current - target) ** 2;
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

	return teams;
}
