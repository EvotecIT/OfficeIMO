"""Reproduce the exact unconsumed low-distance run count at a solid boundary."""
from solid_cases import A, C, CONTINUE, archive, member, MAIN, normal, pack, pair_walk
from wire_witnesses import literals, state, table


STORE = "B-STORE.STO"


def build():
    history = pair_walk(32)
    preceding_events = [(normal(37, 5), 37, 5), (normal(53, 5, "arm"), 53, 5)]
    for index in range(6):
        distance = 69 + index * 16
        preceding_events.append((normal(distance, 5, "implicit"), distance, 5))
    packed, first = state(history, preceding_events)
    previous = member(A, first, pack(table() + packed + MAIN[256] + "00"))
    for middle in (False, True):
        entries = [previous]
        members = {A: first}
        if middle:
            data = b"The Store record consumes no low-distance reuse.\0"
            entries.append(member(STORE, data, flags=CONTINUE))
            members[STORE] = data
        for count in (8, 9, 10, 15):
            events = []
            for index in range(count):
                distance = 165 + index * 16
                events.append((normal(distance, 5, "implicit"), distance, 5))
            events.append((normal(82, 5), 82, 5))
            tape, group = state(first, events)
            suffix = group[len(first):]
            body = tape[len(literals(first)):]
            last = member(C, suffix, pack(body + MAIN[256] + "01"), flags=CONTINUE)
            name = f"{'store' if middle else 'direct'}-remaining-{count}"
            yield name, archive(*entries, last), {**members, C: suffix}
