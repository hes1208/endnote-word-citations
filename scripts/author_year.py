"""Parse author–year citations and match against a single group snapshot."""
from __future__ import annotations

import re
import unicodedata

from enw_common import YEAR, temp_citation
from word_package import Field, editable_runs, pieces, protected_paragraphs, safe_span, story_paragraphs, visible

PARENS = re.compile(r"[()（）]")
SPLIT = re.compile(r"\s+(?:and|&)\s+|\s*&\s*|\s*(?:和|与|與|及|、)\s*", re.I)
ETAL = re.compile(r"(?:\s+et\s+al\.?|\s*等)\s*$", re.I)
NAME = re.compile(r"[^\W\d_]", re.UNICODE)
LATIN = r"[^\W\d_]+(?:[-’'][^\W\d_]+)*"
GENERIC = re.compile(
    rf"(?<![A-Za-z])(?P<name>(?:(?:van|von|de|der|del|da|di|den|la)\s+)*{LATIN}"
    rf"(?:\s+(?:and|&)\s+{LATIN}|\s+et\s+al\.?|\s*等)?)\s*$", re.I,
)
YEAR_HINT = re.compile(r"(?<!\d)(?:18|19|20|21)\d{2}[a-z]?(?!\d)", re.I)
PREFIX = re.compile(r"^\s*(?:e\.g\.|i\.e\.|see\b|cf\.|例如|参见|參見|另见)", re.I)
PAGE = re.compile(r"(?:^|[,，:：]\s*)(?:pp?\.|pages?\b|第\s*\d|页|頁)", re.I)


def norm(text):
    return " ".join(unicodedata.normalize("NFKC", text).casefold().replace("’", "'").split())


def doi(text):
    return re.sub(r"^(?:https?://(?:dx\.)?doi\.org/|doi:\s*)", "", norm(text))


def names(raw):
    text = raw.strip()
    # EndNote uses a trailing comma for a literal author or organization.
    if text.endswith(","):
        return {norm(text[:-1])}
    if "," in text:
        family, given = text.split(",", 1)
        return {norm(family), norm(given + " " + family)}
    return {norm(text)}


def author_index(rows, aliases):
    index = set(aliases)
    for r in rows:
        index.add(norm(r["author"]))
        for a in r.get("authors", []):
            index.update(names(a))
    return sorted(index - {""}, key=lambda s: (-len(s), s))


def narrative_pattern(author_terms):
    if not author_terms:
        return None
    terms = "|".join(re.escape(term).replace(r"\ ", r"\s+") for term in author_terms)
    unit = rf"(?:{terms})"
    connector = r"(?:\s+(?:and)\s+|\s*&\s*|\s*(?:和|与|與|及|、)\s*)"
    return re.compile(rf"(?<![A-Za-z0-9_])(?P<name>{unit}(?:{connector}{unit})*"
                      rf"(?:\s+et\s+al\.?|\s*等)?)\s*$", re.I)


def mentions(text, author="", narrative=False):
    text = unicodedata.normalize("NFKC", text)
    if PREFIX.search(text) or PAGE.search(text) or "\\" in text:
        return None
    output = []
    for piece in re.split(r"\s*;\s*", text):
        parts = [part.strip() for part in piece.split(",")]
        if not narrative:
            if len(parts) < 2:
                return None
            author = parts.pop(0)
        if not author or not NAME.search(author) or re.search(r"[\d{}#@/:]", author):
            return None
        if not parts or not all(YEAR.fullmatch(year) for year in parts):
            return None
        output.extend({"author": author, "year": year.lower()} for year in parts)
    return output


def find_positions(text, pattern):
    previous_end = 0
    depth = 0
    begin = 0
    nested = False
    for paren in PARENS.finditer(text):
        if paren[0] in "(（":
            if not depth:
                begin, nested = paren.start(), False
            else:
                nested = True
            depth += 1
            continue
        if not depth:
            continue
        depth -= 1
        if depth:
            continue
        end = paren.end()
        content = text[begin + 1:end - 1].strip()
        if not YEAR_HINT.search(content):
            previous_end = end
            continue
        if nested or "\n" in content or "\r" in content:
            yield begin, end, "parenthetical", None
            previous_end = end
            continue
        parsed = mentions(content)
        start, kind = begin, "parenthetical"
        if YEAR.fullmatch(content) or re.fullmatch(r"(?:\d{4}[a-z]?\s*[,，]\s*)+\d{4}[a-z]?", content, re.I):
            before = text[previous_end:start]
            # NFKC can alter offsets; only use the normalized string when lengths agree.
            normalized = unicodedata.normalize("NFKC", before).replace("’", "'")
            known = pattern.search(normalized) if pattern and len(normalized) == len(before) else None
            if known is not None:
                left = normalized[:known.start("name")]
                last = left[-1:] or " "
                if ("LATIN" in unicodedata.name(last, "") or
                        re.search(r"(?:\b(?:and|van|von|de|der|del|da|di|den|la|ter|ten|du|le)\s+"
                                  r"|[&和与與及、]\s*|[-’'])$", left, re.I)):
                    known = None
            # Unknown narrative authors cannot be guessed from adjacent Chinese prose.
            fallback = GENERIC.search(before)
            if fallback and (not re.search(r"[A-Z]", fallback["name"]) or not fallback["name"].isascii()):
                fallback = None
            author_match = known or fallback
            if not author_match:
                if re.search(r"[\u3400-\u9fff]\s*$", before):
                    yield start, end, "unknown_narrative", []
                previous_end = end
                continue
            start = previous_end + author_match.start("name")
            parsed = mentions(content, text[start:begin].strip(), narrative=True)
            kind = "narrative" if known else "unknown_narrative"
        elif not parsed and not (PREFIX.search(content) or PAGE.search(content)
                                 or re.search(r"[,，]\s*\d{4}", content)):
            previous_end = end
            continue
        previous_end = end
        yield start, end, kind, parsed


def scan(root, author_terms):
    output = []
    inherited = protected_paragraphs(root)
    pattern = narrative_pattern(author_terms)
    for number, par in enumerate(story_paragraphs(root)):
        text = visible(par)
        seen_fields = [item for item in pieces(par) if isinstance(item, Field) and item.kind == "EN.CITE"]
        for idx, field in enumerate(seen_fields, 1):
            output.append({"id": f"p{number + 1}-existing{idx}", "paragraph": number,
                           "original": field.display, "status": "ALREADY_CITED"})
        for start, end, kind, parsed in find_positions(text, pattern):
            original = text[start:end]
            # In mixed paragraphs only report protected candidates, without duplicating a field result.
            if any(f.display and original in f.display for f in seen_fields):
                continue
            unsupported = (number in inherited or editable_runs(par) is None or not safe_span(par, start, end)
                           or parsed is None or (kind == "narrative" and len(parsed) != 1))
            output.append({"id": f"p{number + 1}:{start}-{end}", "paragraph": number,
                           "start": start, "end": end, "kind": kind, "original": original,
                           "before": text[max(0, start - 35):start], "after": text[end:end + 35],
                           "mentions": parsed or [], "status": "UNSUPPORTED" if unsupported else "CANDIDATE"})
    return output


def author_match(text, row, aliases):
    shortened = bool(ETAL.search(text))
    text = ETAL.sub("", text)
    exact = norm(text)
    forms = [names(a) for a in row.get("authors", [])]
    if not forms:
        return False
    forms[0].add(norm(row["author"]))
    def matches(candidate, options):
        return candidate in options or aliases.get(candidate, "") in options
    if shortened:
        return len(forms) >= 2 and matches(exact, forms[0])
    if len(forms) == 1 and matches(exact, forms[0]):
        return True
    explicit = [norm(a) for a in SPLIT.split(text)]
    return (len(explicit) > 1 and len(explicit) == len(forms)
            and all(matches(x, opts) for x, opts in zip(explicit, forms)))


def diagnostic(status, candidates, method=None):
    return {"status": status, "candidates": candidates, "method": method}


def match_mention(mention, rows, aliases, evidence):
    author, year = mention["author"], mention["year"]
    by_year = [r for r in rows if r["year"].casefold() in (year, year[:4])]
    exact = [r for r in by_year if author_match(author, r, aliases)]
    # Missing author lists or inconsistent years can conceal an otherwise valid record.
    unknown = [r for r in rows if (not r.get("authors") and r in by_year) or not YEAR.fullmatch(r["year"])]
    if evidence:
        key = "doi" if evidence.get("doi") else "title"
        normalize = doi if key == "doi" else norm
        value = normalize(evidence.get(key, ""))
        def agrees(r):
            return bool(value) and normalize(r.get(key, "")) == value
        exact = [r for r in exact if agrees(r)]
        unknown = [r for r in unknown if not r.get(key) or agrees(r)]
    candidates = exact + unknown
    if len(year) > 4 and not evidence:
        return diagnostic("AMBIGUOUS" if len(exact) > 1 else "LOW_CONFIDENCE", candidates)
    if len(exact) > 1:
        return diagnostic("AMBIGUOUS", candidates)
    if unknown:
        return diagnostic("LOW_CONFIDENCE", candidates)
    if not exact:
        return diagnostic("NOT_FOUND", [])
    return diagnostic("MATCHED", exact, key if evidence else "author_year")


def resolve(positions, rows, aliases, evidence):
    for pos in positions:
        if pos["status"] != "CANDIDATE":
            continue
        if pos["kind"] == "unknown_narrative":
            pos["status"] = "LOW_CONFIDENCE"
            continue
        supplied = evidence.get(pos["id"], {})
        decisions = [match_mention(m, rows, aliases, supplied.get(str(i), {}))
                     for i, m in enumerate(pos["mentions"], 1)]
        pos["decisions"] = decisions
        for state in ("AMBIGUOUS", "LOW_CONFIDENCE", "NOT_FOUND"):
            if any(d["status"] == state for d in decisions):
                pos["status"] = state
                break
        else:
            records = [d["candidates"][0] for d in decisions]
            try:
                pos["temporary"] = temp_citation(records, narrative=pos["kind"] == "narrative")
            except ValueError as exc:
                pos.update(status="UNSUPPORTED", reason=str(exc))
            else:
                pos.update(status="MATCHED", records=records)
    return positions
