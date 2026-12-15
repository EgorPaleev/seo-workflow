"""Measure visible article text and whole-word terms from an explicit form list."""

import argparse
import hashlib
import json
import re
from collections import Counter
from pathlib import Path


WORD = re.compile(r"[^\W_]+(?:[-‐‑][^\W_]+)*")


def words(text):
    return WORD.findall(text.casefold().replace("ё", "е"))


def measure(text, terms):
    if not isinstance(terms, list):
        raise ValueError("terms must be a list")
    lines = [words(line) for line in text.splitlines()]
    phrase_counts = {}
    results = []
    for item in terms:
        if not isinstance(item, dict):
            raise ValueError("each term must be an object")
        term = item.get("term")
        forms = item.get("forms", [])
        if not isinstance(term, str) or not words(term):
            raise ValueError("each term must contain a word")
        if not isinstance(forms, list) or not all(isinstance(form, str) and words(form) for form in forms):
            raise ValueError(f"{term}: forms must be a list of non-empty word sequences")

        variants = {tuple(words(form)) for form in [term, *forms]}
        for size in {len(variant) for variant in variants} - phrase_counts.keys():
            phrase_counts[size] = Counter(
                tuple(line[start:start + size])
                for line in lines
                for start in range(len(line) - size + 1)
            )
        count = sum(phrase_counts[len(variant)][variant] for variant in variants)
        results.append({"term": term, "count": count})

    return {
        "characters_without_whitespace": sum(not char.isspace() for char in text),
        "words": sum(map(len, lines)),
        "text_sha256": hashlib.sha256(text.encode("utf-8")).hexdigest(),
        "terms": results,
    }


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("text", type=Path)
    parser.add_argument("terms", type=Path)
    args = parser.parse_args()
    try:
        text = args.text.read_text(encoding="utf-8")
        terms = json.loads(args.terms.read_text(encoding="utf-8"))
        result = measure(text, terms)
    except (OSError, ValueError) as error:
        parser.exit(1, f"{error}\n")
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
