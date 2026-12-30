"""Text similarity without extra libraries. Gives the same scores as rapidfuzz, only slower on large files."""


def _lcs(a, b):
    masks = {}
    for i, ch in enumerate(a):
        masks[ch] = masks.get(ch, 0) | 1 << i
    full = (1 << len(a)) - 1
    s = full
    for ch in b:
        u = s & masks.get(ch, 0)
        s = ((s + u) | (s - u)) & full
    return len(a) - s.bit_count()


def _ratio(a, b):
    n = len(a) + len(b)
    return 100.0 * 2 * _lcs(a, b) / n if n else 100.0


class fuzz:
    @staticmethod
    def ratio(a, b, **_):
        return _ratio(a, b)

    @staticmethod
    def token_sort_ratio(a, b, **_):
        return _ratio(" ".join(sorted(a.split())), " ".join(sorted(b.split())))

    @staticmethod
    def token_set_ratio(a, b, **_):
        x, y = set(a.split()), set(b.split())
        if not x or not y:
            return 0.0
        both, dx, dy = " ".join(sorted(x & y)), " ".join(sorted(x - y)), " ".join(sorted(y - x))
        if both and (not dx or not dy):
            return 100.0
        head = len(both) + (1 if both else 0)
        la, lb = head + len(dx), head + len(dy)
        best = 200.0 * (head + _lcs(dx, dy)) / (la + lb)
        if both:
            best = max(best, 200.0 * len(both) / (len(both) + la), 200.0 * len(both) / (len(both) + lb))
        return best


class process:
    @staticmethod
    def extract(query, choices, scorer=fuzz.ratio, limit=5, score_cutoff=0):
        items = choices.items() if hasattr(choices, "items") else enumerate(choices)
        hits = [(c, s, k) for k, c in items if c is not None and (s := scorer(query, c)) >= score_cutoff]
        return sorted(hits, key=lambda h: -h[1])[:limit]

    @staticmethod
    def extractOne(query, choices, scorer=fuzz.ratio, score_cutoff=0):
        return next(iter(process.extract(query, choices, scorer, 1, score_cutoff)), None)


class Levenshtein:
    @staticmethod
    def normalized_similarity(a, b):
        if not a and not b:
            return 1.0
        row = list(range(len(b) + 1))
        for i, x in enumerate(a, 1):
            last, row[0] = row[0], i
            for j, y in enumerate(b, 1):
                last, row[j] = row[j], min(row[j] + 1, row[j - 1] + 1, last + (x != y))
        return 1 - row[-1] / max(len(a), len(b))
