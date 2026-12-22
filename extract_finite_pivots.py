#!/usr/bin/env python3
"""Grew-based finite-pivot extraction for UD CoNLL-U (v1.0.0).

Grew finds VerbForm=Fin VERB/AUX candidates from JSON request patterns.
Python follows dependency heads (including multi-level conj), extracts
arguments and KWIC, and writes FULL_DATA, SUMMARY and DATA_DICTIONARY.
The output is one .xlsx workbook per run, with one row per pivot.
The corpus column preserves the stem of each source filename.
Select --lang fr, oc or ga to apply the corresponding output profile.
"""
from __future__ import annotations

import argparse
import json
import re
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from xlsx_writer import save_workbook

EXCEL_MAX_DATA_ROWS = 1_048_575  # One row is reserved for the header.


@dataclass(frozen=True)
class Word:
    id: int
    form: str
    lemma: str
    upos: str
    head: int
    deprel: str
    feats: dict[str, str]
    misc: dict[str, str]

    def feat(self, name: str) -> str:
        return self.feats.get(name, "")

    def has_annotation(self, name: str, value: str) -> bool:
        """Check both FEATS and MISC for an exact annotation value."""
        return self.feats.get(name) == value or self.misc.get(name) == value


@dataclass(frozen=True)
class Multiword:
    start: int
    end: int
    form: str
    misc: dict[str, str]


@dataclass
class Sentence:
    sent_id: str
    words: list[Word]
    multiwords: list[Multiword] = field(default_factory=list)
    by_id: dict[int, Word] = field(init=False)
    dependents: dict[int, list[Word]] = field(init=False)

    def __post_init__(self) -> None:
        self.words.sort(key=lambda w: w.id)
        self.by_id = {word.id: word for word in self.words}
        if len(self.by_id) != len(self.words):
            raise ValueError(f"Duplicate word IDs in sentence {self.sent_id}")
        self.dependents = defaultdict(list)
        for word in self.words:
            self.dependents[word.head].append(word)

    def children(self, head_id: int, relations: list[str]) -> list[Word]:
        allowed = set(relations)
        return [w for w in self.dependents.get(head_id, []) if w.deprel in allowed]


# All detailed columns are kept in FULL_DATA.
FIELD_HELP = {
    "corpus": "Source CoNLL-U filename without extension",
    "sent_id": "Sentence identifier from # sent_id",
    "pivot_id": "ID of the finite word used as pivot",
    "grew_patterns": "IDs of Grew requests that matched this pivot token",
    "clause_head_id": "UD syntactic head used to find arguments",
    "clause_head_form": "Form of the UD syntactic head",
    "clause_head_upos": "UPOS of the UD syntactic head",
    "clause_type": "Full head DEPREL, inherited through conj when applicable",
    "pivot_function": "DEPREL of pivot (VERB), or of its governor (AUX)",
    "AUX_function": "Own DEPREL of the pivot when it is AUX",
    "conj_depth": "Number of consecutive conj edges to reach the clause type",
    "conj_head": "DEPREL of the governor when pivot_function=conj",
    "conj_conj_head": "DEPREL of the next higher governor when also conj",
    "left_context": "Text before the pivot (KWIC, whole sentence)",
    "pivot": "Actual finite token form (KWIC keyword)",
    "right_context": "Text after the pivot (KWIC, whole sentence)",
    "pivot_upos": "VERB or AUX",
    "pivot_lemma": "Lemma of the pivot, possibly '_' if unavailable",
    "pivot_VerbForm": "VerbForm feature of pivot (Fin)",
    "pivot_Person": "Person feature of pivot",
    "pivot_Number": "Number feature of pivot",
    "pivot_Mood": "Mood feature of pivot",
    "pivot_Tense": "Tense feature of pivot",
    "pivot_rel": "Yes for PronType=Rel on a child or grandchild of the finite token",
    "pivot_Reported": "Yes if the finite Pivot itself is annotated with Reported=Yes",
    "pivot_Lang_la": "Yes if the finite Pivot itself is annotated with Lang=la",
    "subj": "Yes when a direct nsubj/nsubj:pass is found",
    "subj_relcl": "Yes if a direct subject has an acl:relcl child",
    "subj_count": "Number of directly attached subjects",
    "subj_ids": "UD IDs of all direct subjects",
    "subj_form": "FORM of the direct subject(s)",
    "subj_lemma": "LEMMA of the direct subject(s)",
    "subj_upos": "UPOS of the direct subject(s)",
    "subj_deprel": "Dependency relation of the direct subject(s)",
    "subj_position": "Position of direct subjects relative to finite pivot",
    "subj_PronType": "PronType feature(s) of subject(s)",
    "subj_Number": "Number feature(s) of subject(s)",
    "subj_Person": "Person feature(s) of subject(s)",
    "subj_Gender": "Gender feature(s) of subject(s)",
    "subj_det": "Yes if at least one subject has a det child",
    "subj_det_form": "FORM of all directly attached subject determiners",
    "subj_det_PronType": "PronType of the subject determiners",
    "obj": "Yes when a direct obj is found",
    "obj_count": "Number of directly attached objects",
    "obj_ids": "UD IDs of all direct objects",
    "obj_form": "FORM of the direct object(s)",
    "obj_lemma": "LEMMA of the direct object(s)",
    "obj_upos": "UPOS of the direct object(s)",
    "obj_deprel": "Dependency relation of the direct object(s)",
    "obj_position": "Position of direct objects relative to finite pivot",
    "obj_PronType": "PronType feature(s) of object(s)",
    "obj_Number": "Number feature(s) of object(s)",
    "obj_Person": "Person feature(s) of object(s)",
    "obj_Gender": "Gender feature(s) of object(s)",
    "obj_det": "Yes if at least one object has a det child",
    "obj_det_form": "FORM of all directly attached object determiners",
    "obj_det_PronType": "PronType of the object determiners",
    "expl": "Yes if a dependent with a configured expl relation is found",
    "expl_form": "FORM of dependent(s) with a configured expl relation",
    "expl_position": "Position of expl-dependent(s) relative to pivot",
    "expl_il_form": "FORM of expletive dependents with LEMMA=il",
    "expl_il_position": "Position of expletive il relative to the finite Pivot",
    "subject_type": "UD-based PRON/NOMINAL/OTHER/NO_DIRECT_SUBJECT/MULTIPLE",
    "shared_subj_candidate": "Yes when a conjunct without a direct subject has a subject-bearing conjunct ancestor",
    "pivot_mark": "Yes if the syntactic head has mark child(ren)",
    "pivot_mark_form": "FORM of all mark dependents",
    "pivot_cc": "Yes if the syntactic head has cc child(ren)",
    "pivot_cc_form": "FORM of all coordinating conjunctions",
    "pivot_discourse_enunc": "Yes if the syntactic head has discourse:enunc child(ren)",
    "review_flags": "Conservative quality-control warnings, separated by |",
}

# Keep the KWIC columns together near the beginning of FULL_DATA.
COLUMN_ORDER = [
    "corpus", "sent_id", "pivot_id", "left_context", "pivot", "right_context",
    "clause_type", "pivot_function", "AUX_function", "conj_depth", "grew_patterns",
] + [k for k in FIELD_HELP if k not in {
    "corpus", "sent_id", "pivot_id", "left_context", "pivot", "right_context",
    "clause_type", "pivot_function", "AUX_function", "conj_depth", "grew_patterns",
}]


def attrs(value: str) -> dict[str, str]:
    """Parse FEATS/MISC attributes from a CoNLL-U field."""
    if not value or value == "_":
        return {}
    return dict(part.split("=", 1) for part in value.split("|") if "=" in part)


def read_conllu(path: Path):
    """Yield sentences, ignoring multiword range rows and empty nodes as words."""
    comments: dict[str, str] = {}
    words: list[Word] = []
    multiwords: list[Multiword] = []
    sentence_number = 0
    seen_ids: set[str] = set()

    def make_sentence():
        nonlocal comments, words, multiwords, sentence_number
        if not words:
            comments, words, multiwords = {}, [], []
            return None
        sentence_number += 1
        sid = comments.get("sent_id", f"{path.stem}#{sentence_number}")
        if sid in seen_ids:
            raise ValueError(f"Duplicate sent_id {sid!r} in {path}")
        seen_ids.add(sid)
        sentence = Sentence(sid, words, multiwords)
        comments, words, multiwords = {}, [], []
        return sentence

    with path.open(encoding="utf-8-sig") as handle:
        for line_number, raw in enumerate(handle, 1):
            line = raw.rstrip("\r\n")
            if not line:
                sentence = make_sentence()
                if sentence is not None:
                    yield sentence
                continue
            if line.startswith("#"):
                if "=" in line:
                    key, value = line[1:].split("=", 1)
                    comments[key.strip()] = value.strip()
                continue
            parts = line.split("\t")
            if len(parts) != 10:
                raise ValueError(f"{path}:{line_number}: expected 10 tab-separated columns")
            raw_id = parts[0]
            if "-" in raw_id:
                start, end = map(int, raw_id.split("-", 1))
                multiwords.append(Multiword(start, end, parts[1], attrs(parts[9])))
            elif "." not in raw_id:
                words.append(Word(
                    id=int(raw_id), form=parts[1], lemma=parts[2], upos=parts[3],
                    head=int(parts[6]), deprel=parts[7],
                    feats=attrs(parts[5]), misc=attrs(parts[9]),
                ))
        sentence = make_sentence()
        if sentence is not None:
            yield sentence


def read_config(path: Path) -> dict[str, Any]:
    """Load the Grew queries and the UD extraction rules from JSON."""
    cfg = json.loads(path.read_text(encoding="utf-8"))
    required = ["grew_config", "grew_patterns", "finite_upos", "finite_feature",
                "relative_clause_relation", "coordination_relation", "follow_coordination",
                "relative_pron_type", "subject_relations", "object_relations",
                "expletive_relations", "determiner_relations", "mark_relations",
                "cc_relations", "discourse_relations", "multi_value_separator",
                "language_profiles"]
    missing = [name for name in required if name not in cfg]
    if missing:
        raise ValueError("Missing JSON keys: " + ", ".join(missing))
    if not cfg["grew_patterns"]:
        raise ValueError("grew_patterns must contain at least one Grew request")
    names = [entry["id"] for entry in cfg["grew_patterns"]]
    if len(names) != len(set(names)):
        raise ValueError("Grew pattern IDs must be unique")
    for entry in cfg["grew_patterns"]:
        for key in ("id", "pivot_node", "request_pattern"):
            if not entry.get(key):
                raise ValueError(f"Missing {key} in a Grew pattern")
    for language in ("fr", "oc", "ga"):
        output_columns(cfg, language)
    return cfg


def output_columns(cfg: dict[str, Any], language: str) -> list[str]:
    """Select exported fields; language never changes candidate extraction."""
    profiles = cfg["language_profiles"]
    if language not in profiles:
        raise ValueError(f"Unknown language profile: {language}")
    excluded = profiles[language].get("exclude_fields", [])
    if not isinstance(excluded, list) or not all(isinstance(name, str) for name in excluded):
        raise ValueError(f"exclude_fields for {language} must be a list of field names")
    unknown = set(excluded) - set(COLUMN_ORDER)
    if unknown:
        raise ValueError(f"Unknown fields in {language} profile: {', '.join(sorted(unknown))}")
    # Keep identification, KWIC and summary dimensions in every profile.
    required = {"corpus", "sent_id", "pivot_id", "left_context", "pivot", "right_context",
                "clause_type", "pivot_upos", "subject_type", "subj_position",
                "pivot_function", "subj_relcl", "pivot_rel"}
    if required.intersection(excluded):
        raise ValueError(f"Cannot exclude core fields in {language} profile: "
                         + ", ".join(sorted(required.intersection(excluded))))
    return [name for name in COLUMN_ORDER if name not in excluded]


def search_grew(path: Path, cfg: dict[str, Any]) -> dict[str, dict[int, set[str]]]:
    """Use real Grew queries to find finite pivot IDs (never infer matches)."""
    try:
        import grewpy
    except (ImportError, FileNotFoundError) as exc:
        raise RuntimeError(
            "Missing grewpy or grewpy_backend. Install grewpy and the Grew backend: "
            "https://grew.fr/usage/python/"
        ) from exc

    grewpy.set_config(cfg["grew_config"])
    corpus = grewpy.Corpus(str(path))
    matches: dict[str, dict[int, set[str]]] = defaultdict(lambda: defaultdict(set))
    for entry in cfg["grew_patterns"]:
        try:
            occurrences = corpus.search(grewpy.Request(entry["request_pattern"]))
        except Exception as exc:
            raise RuntimeError(f"Grew request failed: {entry['id']}: "
                               f"{entry['request_pattern']}") from exc
        for item in occurrences:
            sent_id = str(item["sent_id"])
            raw_id = str(item["matching"]["nodes"][entry["pivot_node"]])
            # Ranges and decimal IDs are not basic UD word tokens.
            if re.fullmatch(r"[0-9]+[.-][0-9]+", raw_id):
                continue
            if not raw_id.isdigit():
                raise ValueError(f"Non-integer token ID from Grew: {sent_id}:{raw_id}")
            matches[sent_id][int(raw_id)].add(entry["id"])
    return matches


def finite(word: Word, cfg: dict[str, Any]) -> bool:
    return (word.upos in cfg["finite_upos"]
            and all(word.feat(k) == v for k, v in cfg["finite_feature"].items()))


def clause_class(sentence: Sentence, head: Word, cfg: dict[str, Any]) -> tuple[str, int, bool]:
    """Describe coordination without filtering any pivot by relation."""
    node = head
    seen: set[int] = set()
    while cfg["follow_coordination"] and node.deprel == cfg["coordination_relation"]:
        parent = sentence.by_id.get(node.head)
        if parent is None or parent.id == node.id or parent.id in seen:
            # Keep the row even if the chain cannot be resolved.
            return node.deprel, len(seen), True
        seen.add(node.id)
        node = parent
    return node.deprel, len(seen), False


def has_relative_dependent(sentence: Sentence, pivot: Word, pron_type: str) -> bool:
    """Search exactly one or two basic edges below the finite token, even for AUX."""
    def relative(word: Word) -> bool:
        return word.id != pivot.id and pron_type in word.feat("PronType").split(",")

    for child in sentence.dependents.get(pivot.id, []):
        if relative(child) or any(relative(w) for w in sentence.dependents.get(child.id, [])):
            return True
    return False


def positioned(words: list[Word], pivot_id: int, separator: str) -> str:
    """Summarize linear positions; preserve all positions when several exist."""
    positions = ["PreV" if w.id < pivot_id else "PostV" if w.id > pivot_id else "AtPivot"
                 for w in words]
    return separator.join(positions)


def joined(words: list[Word], getter, separator: str) -> str:
    values = [str(getter(w)) for w in words]
    if not any(values):
        return ""
    # Use '_' only when a list mixes present and missing feature values.
    return separator.join(value or "_" for value in values)


def kwic(sentence: Sentence, pivot_id: int) -> tuple[str, str, str]:
    """Split a SpaceAfter-aware reconstruction into left / pivot / right.

    Multiword surface forms are preserved unless the pivot is INSIDE that MWT.
    If it is, the component words must be shown separately to locate it.
    """
    mwt_by_start = {m.start: m for m in sentence.multiwords}
    units: list[tuple[str, bool, bool]] = []  # form, no_space_after, pivot
    i = 0
    while i < len(sentence.words):
        word = sentence.words[i]
        multiword = mwt_by_start.get(word.id)
        if multiword and not (multiword.start <= pivot_id <= multiword.end):
            units.append((multiword.form, multiword.misc.get("SpaceAfter") == "No", False))
            while i < len(sentence.words) and sentence.words[i].id <= multiword.end:
                i += 1
        else:
            units.append((word.form, word.misc.get("SpaceAfter") == "No", word.id == pivot_id))
            i += 1

    text = ""
    spans: list[tuple[int, int, bool]] = []
    for index, (form, no_space_after, is_pivot) in enumerate(units):
        start = len(text)
        text += form
        spans.append((start, len(text), is_pivot))
        if index + 1 < len(units) and not no_space_after:
            text += " "
    for start, end, is_pivot in spans:
        if is_pivot:
            return text[:start], text[start:end], text[end:]
    raise ValueError(f"Could not place pivot {pivot_id} in sentence {sentence.sent_id}")


def relative_functions(sentence: Sentence, head: Word) -> tuple[str, str]:
    """Trace at most two ancestors for the conj_head and conj_conj_head fields."""
    if head.deprel != "conj":
        return "", ""
    parent = sentence.by_id.get(head.head)
    if parent is None:
        return "", ""
    grandparent = sentence.by_id.get(parent.head) if parent.deprel == "conj" else None
    return parent.deprel, grandparent.deprel if grandparent else ""


def subject_kind(subjects: list[Word]) -> str:
    """Classify direct subjects only; do not infer semantic referentiality.

    Expletive il is reported separately; subject_type describes nsubj relations only.
    """
    if not subjects:
        return "NO_DIRECT_SUBJECT"
    if len(subjects) > 1:
        return "MULTIPLE"
    upos = subjects[0].upos
    if upos == "PRON":
        return "PRON"
    if upos in {"NOUN", "PROPN"}:
        return "NOMINAL"
    return "OTHER"


def shared_subject_candidate(sentence: Sentence, head: Word, cfg: dict[str, Any]) -> bool:
    """Flag possible sharing among conjuncts; never invent an inherited subject."""
    current = head
    seen: set[int] = set()
    while current.deprel == cfg["coordination_relation"] and current.id not in seen:
        seen.add(current.id)
        parent = sentence.by_id.get(current.head)
        if parent is None:
            break
        if sentence.children(parent.id, cfg["subject_relations"]):
            return True
        current = parent
    return False


def describe_arguments(row: dict[str, Any], prefix: str, words: list[Word],
                       sentence: Sentence, pivot: Word, cfg: dict[str, Any]) -> None:
    """Add subject/object FORM, FEATS and determiner information."""
    sep = cfg["multi_value_separator"]
    dets = sorted([d for w in words for d in sentence.children(w.id, cfg["determiner_relations"])],
                  key=lambda w: w.id)
    row.update({
        prefix: "Yes" if words else "No",
        f"{prefix}_count": len(words),
        f"{prefix}_ids": joined(words, lambda w: w.id, sep),
        f"{prefix}_form": joined(words, lambda w: w.form, sep),
        f"{prefix}_lemma": joined(words, lambda w: w.lemma, sep),
        f"{prefix}_upos": joined(words, lambda w: w.upos, sep),
        f"{prefix}_deprel": joined(words, lambda w: w.deprel, sep),
        f"{prefix}_position": positioned(words, pivot.id, sep),
        f"{prefix}_PronType": joined(words, lambda w: w.feat("PronType"), sep),
        f"{prefix}_Number": joined(words, lambda w: w.feat("Number"), sep),
        f"{prefix}_Person": joined(words, lambda w: w.feat("Person"), sep),
        f"{prefix}_Gender": joined(words, lambda w: w.feat("Gender"), sep),
        f"{prefix}_det": "Yes" if dets else "No",
        f"{prefix}_det_form": joined(dets, lambda w: w.form, sep),
        f"{prefix}_det_PronType": joined(dets, lambda w: w.feat("PronType"), sep),
    })


def extract(sentence: Sentence, corpus: str, cfg: dict[str, Any],
            pivot_matches: dict[int, set[str]]) -> list[dict[str, Any]]:
    """Check Grew coverage against UD word IDs, then emit one row per finite token."""
    expected = {w.id for w in sentence.words if finite(w, cfg)}
    actual = set(pivot_matches)
    if actual != expected:
        raise ValueError(f"{corpus}/{sentence.sent_id}: Grew coverage mismatch. "
                         f"Missing IDs: {sorted(expected - actual)}. "
                         f"Unexpected IDs: {sorted(actual - expected)}. "
                         "Check sent_id, token IDs and finite patterns.")

    candidates = []
    for pivot_id in sorted(pivot_matches):
        pivot = sentence.by_id[pivot_id]
        # All AUX relations use the immediate governor. A root AUX has no word governor.
        head = pivot
        flags: list[str] = []
        if pivot.upos == "AUX" and pivot.head != 0:
            governor = sentence.by_id.get(pivot.head)
            if governor is None or governor.id == pivot.id:
                flags.append("INVALID_AUX_HEAD")
            else:
                head = governor
        candidates.append((pivot, head, flags))

    head_counts = Counter(head.id for _, head, _ in candidates)
    records: list[dict[str, Any]] = []
    for pivot, head, flags in candidates:
        clause_type, conj_depth, broken_chain = clause_class(sentence, head, cfg)
        if broken_chain:
            flags.append("UNRESOLVED_CONJ")
        subjects = sentence.children(head.id, cfg["subject_relations"])
        objects = sentence.children(head.id, cfg["object_relations"])
        # Keep all expl annotations; identify French expletive il separately.
        expletives = sentence.children(head.id, cfg["expletive_relations"])
        expl_il = [word for word in expletives if word.lemma == "il"]
        marks = sentence.children(head.id, cfg["mark_relations"])
        cc = sentence.children(head.id, cfg["cc_relations"])
        discourse = sentence.children(head.id, cfg["discourse_relations"])
        conj_head, conj_conj_head = relative_functions(sentence, head)
        share = not subjects and shared_subject_candidate(sentence, head, cfg)
        left, keyword, right = kwic(sentence, pivot.id)
        sep = cfg["multi_value_separator"]

        subj_relcl = any(sentence.children(subject.id, [cfg["relative_clause_relation"]])
                         for subject in subjects)
        pivot_rel = has_relative_dependent(sentence, pivot, cfg["relative_pron_type"])

        if head_counts[head.id] > 1:
            flags.append("MULTIPLE_FINITE_PIVOTS_ONE_HEAD")
        if len(subjects) > 1:
            flags.append("MULTIPLE_SUBJECTS")
        if len(objects) > 1:
            flags.append("MULTIPLE_OBJECTS")
        if share:
            flags.append("SHARED_SUBJECT_CANDIDATE")

        row: dict[str, Any] = {
            "corpus": corpus,
            "sent_id": sentence.sent_id,
            "pivot_id": pivot.id,
            "grew_patterns": sep.join(sorted(pivot_matches[pivot.id])),
            "clause_head_id": head.id,
            "clause_head_form": head.form,
            "clause_head_upos": head.upos,
            "clause_type": clause_type,
            "pivot_function": head.deprel,
            "subj_relcl": "Yes" if subj_relcl else "No",
            "pivot_rel": "Yes" if pivot_rel else "No",
            "AUX_function": pivot.deprel if pivot.upos == "AUX" else "",
            "conj_depth": conj_depth,
            "conj_head": conj_head,
            "conj_conj_head": conj_conj_head,
            "left_context": left,
            "pivot": keyword,
            "right_context": right,
            "pivot_upos": pivot.upos,
            "pivot_lemma": pivot.lemma,
            "pivot_VerbForm": pivot.feat("VerbForm"),
            "pivot_Person": pivot.feat("Person"),
            "pivot_Number": pivot.feat("Number"),
            "pivot_Mood": pivot.feat("Mood"),
            "pivot_Tense": pivot.feat("Tense"),
            # Read the feature from the finite token, not its syntactic governor.
            "pivot_Reported": "Yes" if pivot.has_annotation("Reported", "Yes") else "No",
            "pivot_Lang_la": "Yes" if pivot.has_annotation("Lang", "la") else "No",
            "expl": "Yes" if expletives else "No",
            "expl_form": joined(expletives, lambda w: w.form, sep),
            "expl_position": positioned(expletives, pivot.id, sep),
            "expl_il_form": joined(expl_il, lambda w: w.form, sep),
            "expl_il_position": positioned(expl_il, pivot.id, sep),
            "subject_type": subject_kind(subjects),
            "shared_subj_candidate": "Yes" if share else "No",
            "pivot_mark": "Yes" if marks else "No",
            "pivot_mark_form": joined(marks, lambda w: w.form, sep),
            "pivot_cc": "Yes" if cc else "No",
            "pivot_cc_form": joined(cc, lambda w: w.form, sep),
            "pivot_discourse_enunc": "Yes" if discourse else "No",
            "review_flags": sep.join(flags),
        }
        describe_arguments(row, "subj", subjects, sentence, pivot, cfg)
        describe_arguments(row, "obj", objects, sentence, pivot, cfg)
        records.append(row)
    if [row["pivot_id"] for row in records] != sorted(expected):
        raise RuntimeError(f"{corpus}/{sentence.sent_id}: incomplete or duplicate output rows")
    return records


def summary_rows(records: list[dict[str, Any]]) -> list[dict[str, Any]]:
    keys = ("clause_type", "pivot_upos", "subject_type", "subj_position")
    counts = Counter(tuple(r[k] for k in keys) for r in records)
    return [dict(zip(keys, key), count=count) for key, count in sorted(counts.items())]


# Explanations of output fields that are not literal UD columns/tags.
DERIVED_FIELDS = {
    "subj_relcl": ("Relative clause attached to a subject", "Yes when at least one direct subject of clause_head_id (nsubj or nsubj:pass by default) has a direct acl:relcl child. No includes rows without a direct subject. Check subj to distinguish these. No subject is inherited from coordination.", "Yes / No"),
    "pivot_rel": ("Relative feature within two edges of the pivot", "Start at pivot_id, including for an AUX. Yes if a child or grandchild in the basic tree has Rel among its PronType values in FEATS. Exclude the pivot, its governor, siblings and deeper descendants. A Yes does not establish that the pivot heads a relative clause.", "Yes / No"),
    "pivot_Reported": ("Presence of Reported=Yes on the finite Pivot", "Read Reported from FEATS or MISC of the Pivot token itself (VERB or AUX), not its governor. Yes if its value is Yes; No otherwise, including an absent feature. The output is a project-specific binary indicator of the corpus annotation, not an independent analysis of reported speech.", "Yes / No"),
    "pivot_Lang_la": ("Presence of Lang=la on the finite Pivot", "Yes if Lang=la is present in FEATS or MISC of the finite VERB/AUX token itself, not its governor. No means the exact annotation was not found; it does not prove that the token is not Latin. This is a project-specific binary indicator.", "Yes / No"),
    "expl_il_form": ("French expletive subject il: surface form", "Find direct dependents of clause_head_id with a configured expl relation (expl, expl:impers, expl:pass by default) and exact LEMMA=il. Return their FORM values in token order, or blank if none. Do not infer the lemma from FORM or include reflexive se. The field is independent of subj and subject_type.", "il / Il / blank"),
    "expl_il_position": ("Position of French expletive il", "For each matching expl_il_form token, compare its integer ID to the finite Pivot ID, not to the governor. Smaller = PreV; larger = PostV. Multiple positions are joined in token order; blank if no matching expletive il.", "PreV / PostV / blank"),
    "corpus": ("Corpus identifier", "The stem of the source .conllu filename.", "One corpus label per input file."),
    "pivot_id": ("Chosen pivot token ID", "Grew binds the pivot node; Python reads its integer CoNLL-U ID. Together with corpus and sent_id, identifies one extracted word.", "e.g. 17"),
    "grew_patterns": ("Grew pattern provenance", "IDs of Grew request(s) that matched this token. A token matched by two patterns still creates only one row.", "finite_verb; finite_aux"),
    "clause_head_id": ("Argument-bearing syntactic head ID", "For VERB use the finite token. For every AUX use its immediate governor. Use the AUX itself for HEAD=0 or an invalid governor.", "e.g. 18"),
    "clause_head_form": ("Syntactic-head form", "The FORM of clause_head_id; may differ from the finite AUX displayed as Pivot.", "a (AUX) / parlé (head)"),
    "clause_head_upos": ("Syntactic-head UPOS", "The UPOS of clause_head_id. A copula may depend on an ADJ or NOUN.", "VERB / ADJ / NOUN"),
    "clause_type": ("Function after resolving coordination", "Starting at clause_head_id, follow consecutive conj edges and keep the first non-conj DEPREL including subtypes. All functions are accepted. An unresolved chain keeps conj.", "root / acl:relcl / parataxis / ..."),
    "pivot_function": ("Function associated with the pivot", "For VERB take its own DEPREL. For any AUX take the immediate governor's DEPREL. Use the AUX's own relation for HEAD=0 or an invalid governor. Keep subtypes and conj before inheritance.", "conj / acl:relcl / xcomp / ..."),
    "AUX_function": ("Auxiliary's own dependency function", "Only filled for AUX pivots. Records the actual DEPREL of the AUX token.", "aux / aux:pass / cop / fixed / ..."),
    "conj_depth": ("Coordination-chain depth", "Number of consecutive conj edges followed from clause_head_id. Zero means no step was taken.", "0 / 1 / 2 / ..."),
    "conj_head": ("Function of conjunct's governor", "If the syntactic head's DEPREL is conj, return the DEPREL of its immediate governor; otherwise blank.", "conj -> ccomp gives ccomp"),
    "conj_conj_head": ("Function one level higher", "If the syntactic head and its governor are both conj, return the DEPREL of the next governor; otherwise blank. For longer chains use conj_depth.", "conj -> conj -> root gives root"),
    "left_context": ("KWIC left context", "All sentence tokens before Pivot, reconstructed with SpaceAfter and multiword-token spelling where possible. Not limited to the clause.", "Le roi "),
    "pivot": ("KWIC keyword", "FORM of the finite token returned by Grew. It is a VERB or AUX with VerbForm=Fin; it is also the pivot for linear-position tests.", "a"),
    "right_context": ("KWIC right context", "All sentence tokens after Pivot. The triple (left_context, pivot, right_context) reconstructs the full sentence approximately.", " parlé."),
    "subj": ("Direct-subject presence", "Yes if clause_head_id has a direct dependent with an allowed subject relation. No is not evidence for null subject or pro-drop.", "Yes / No"),
    "subj_count": ("Number of direct subjects", "Count of matching subject dependents on clause_head_id. Coordinated arguments are not automatically inherited.", "0 / 1 / 2 / ..."),
    "subj_ids": ("Direct-subject IDs", "CoNLL-U IDs of all directly attached subjects, in token order. Multiple entries use the configured separator.", "2 | 5"),
    "subj_position": ("Subject position relative to pivot", "Compare each direct subject token ID with the finite Pivot ID: smaller = PreV, larger = PostV. Blank if no direct subject.", "PreV / PostV"),
    "subj_det": ("Subject determiner presence", "Yes when at least one identified subject token has a direct det dependent. Does not automatically expand to the complete noun phrase.", "Yes / No"),
    "obj": ("Direct-object presence", "Yes if clause_head_id has a direct obj dependent. No does not imply intransitivity if annotation is incomplete.", "Yes / No"),
    "obj_count": ("Number of direct objects", "Count of obj dependents on clause_head_id; not a count of semantic objects.", "0 / 1 / 2 / ..."),
    "obj_ids": ("Direct-object IDs", "Token IDs of all direct objects, ordered by token ID.", "4 | 9"),
    "obj_position": ("Object position relative to pivot", "Compare each direct object token ID with the finite Pivot ID. This is linear order, not a test of syntactic movement.", "PreV / PostV"),
    "obj_det": ("Object determiner presence", "Yes if any directly attached obj has a det dependent; this is not full NP expansion.", "Yes / No"),
    "expl": ("Expletive-relation presence", "Yes if clause_head_id has a dependent whose DEPREL matches the configured expl labels. Depending on the treebank, these may include reflexive clitics. French expletive subjects with lemma il are recorded separately in expl_il_form. Their presence does not affect subject_type or trigger a review flag.", "Yes / No"),
    "expl_position": ("Position of expl dependents", "Order of expl dependent(s) relative to Pivot; blank if no expl. This covers all configured expl dependents, including reflexives. For expletive il alone, use expl_il_position.", "PreV / PostV"),
    "subject_type": ("Structural subject category", "Only direct dependents with configured subject relations (default nsubj/nsubj:pass) count. Zero: NO_DIRECT_SUBJECT, even if expl is present (including expletive il, shown separately); more than one: MULTIPLE; one: PRON if UPOS=PRON, NOMINAL if NOUN/PROPN, otherwise OTHER. No inference of referentiality or pro-drop.", "PRON / NOMINAL / OTHER / MULTIPLE / NO_DIRECT_SUBJECT"),
    "shared_subj_candidate": ("Possible shared subject in coordination", "Yes when this conjunct has no direct subject but some governor along its conj ancestry has one. This is only a diagnostic, not an inherited UD edge.", "Yes / No"),
    "pivot_mark": ("Subordinator-marker presence", "Yes if clause_head_id has a direct mark dependent (not necessarily SCONJ). Multiple markers are allowed.", "Yes / No"),
    "pivot_cc": ("Coordinating-conjunction presence", "Yes if clause_head_id has a direct cc dependent. A conjunction on an ancestor is not included automatically.", "Yes / No"),
    "pivot_discourse_enunc": ("Enunciative discourse dependent", "Yes if clause_head_id has a direct discourse:enunc dependent; this is a UD subtype used in specific annotations.", "Yes / No"),
    "review_flags": ("Quality-control diagnostics", "Pipe-separated diagnostics, not necessarily errors: MULTIPLE_FINITE_PIVOTS_ONE_HEAD (more than one retained finite pivot maps to the same head); MULTIPLE_SUBJECTS (more than one direct subject); MULTIPLE_OBJECTS (more than one direct object); SHARED_SUBJECT_CANDIDATE (no direct subject, but a conj ancestor has one). INVALID_AUX_HEAD (missing or self-referential nonzero governor, using AUX itself). UNRESOLVED_CONJ (missing governor or cycle while following conj).", "Blank or one/multiple codes"),
}


def data_dictionary(columns: list[str]) -> list[dict[str, str]]:
    """Provide full explanations, especially for script-created (non-UD) tags."""
    rows = []
    for name in columns:
        if name in DERIVED_FIELDS:
            meaning, method, values = DERIVED_FIELDS[name]
            kind = "Derived / project-specific (not a UD tag)"
        elif name == "sent_id":
            kind, meaning, method, values = (
                "CoNLL-U metadata", "Original sentence identifier",
                "Read from the '# sent_id = ...' metadata line; stable only within the corpus.", "string")
        elif name.startswith(("subj_", "obj_")):
            role, attribute = name.split("_", 1)
            role_name = "subject" if role == "subj" else "direct object"
            if attribute in {"form", "lemma", "upos", "deprel", "PronType", "Number", "Person", "Gender"}:
                kind = "UD column/FEATS on selected dependent"
                meaning = f"{attribute} of directly attached {role_name}(s)"
                method = (f"Read {attribute} from each token attached to clause_head_id via an allowed "
                          f"{role} relation. Multiple values are joined in token order; '_' is an absent UD annotation.")
                values = "Original UD values; may be blank or '_'."
            elif attribute in {"det_form", "det_PronType"}:
                kind = "UD attribute on selected det dependent"
                meaning = f"{attribute[4:]} of determiner(s) attached to {role_name}(s)"
                method = f"Find direct det children of each selected {role_name}; extract their UD attribute."
                values = "Original FORM / PronType value(s), possibly missing."
            else:
                kind, meaning, method, values = ("Derived / project-specific (not a UD tag)",
                    FIELD_HELP[name], "Computed from the matching dependency node(s), not directly stored as a UD tag.",
                    "See UD token IDs/labels")
        elif name.startswith("pivot_") and name.split("_", 1)[1] in {"upos", "lemma", "VerbForm", "Person", "Number", "Mood", "Tense"}:
            attribute = name.split("_", 1)[1]
            kind = "UD column/FEATS on Grew-selected pivot"
            meaning = f"{attribute} of the finite Pivot token"
            method = f"Read the Pivot token's UD {attribute} value; missing FEATS are left blank and missing LEMMA can be '_'."
            values = "Original UD annotation"
        elif name in {"expl_form", "pivot_mark_form", "pivot_cc_form"}:
            kind = "UD FORM on selected dependent(s)"
            meaning = FIELD_HELP[name]
            method = "Read original FORM values from corresponding UD dependency children. Multiple values are joined."
            values = "Forms as annotated in CoNLL-U"
        else:
            kind = "Derived / project-specific (not a UD tag)"
            meaning = FIELD_HELP[name]
            method = "Computed by the Python extraction logic from UD tokens and dependency relations."
            values = "See extraction protocol in README"
        rows.append({"field": name, "origin": kind, "meaning": meaning,
                     "rule_or_source": method, "values_or_example": values})
    return rows


def export_excel(path: Path, records: list[dict[str, Any]], columns: list[str]) -> None:
    """Save just three sheets; output uses the standard-library XLSX writer."""
    if len(records) > EXCEL_MAX_DATA_ROWS:
        raise ValueError(f"Cannot fit {len(records):,} pivots into one Excel sheet "
                         f"(maximum {EXCEL_MAX_DATA_ROWS:,} data rows). "
                         "Reduce the number of input files per run.")
    summary_columns = ["clause_type", "pivot_upos", "subject_type", "subj_position", "count"]
    dictionary_columns = ["field", "origin", "meaning", "rule_or_source", "values_or_example"]
    save_workbook(path, [
        ("FULL_DATA", columns, records),
        ("SUMMARY", summary_columns, summary_rows(records)),
        ("DATA_DICTIONARY", dictionary_columns, data_dictionary(columns)),
    ])


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", required=True, type=Path,
                        help="One .conllu file or directory (all .conllu files combined into one workbook)")
    parser.add_argument("--lang", "--language", required=True, choices=("fr", "oc", "ga"),
                        help="Corpus language: fr (French), oc (Old Occitan), ga (Gascon; project code)")
    parser.add_argument("--config", type=Path,
                        default=Path(__file__).with_name("pivot_patterns.json"))
    parser.add_argument("--output", type=Path, default=Path("pivot_results"),
                        help="Directory for the combined Excel workbook")
    args = parser.parse_args()

    cfg = read_config(args.config)
    columns = output_columns(cfg, args.lang)
    print(f"Language profile: {args.lang} ({cfg['language_profiles'][args.lang]['name']}); "
          f"{len(columns)} exported fields")
    directory_input = args.input.is_dir()
    paths = sorted(args.input.glob("*.conllu")) if directory_input else [args.input]
    if not paths or any(not p.is_file() for p in paths):
        parser.error("No valid .conllu files found")
    args.output.mkdir(parents=True, exist_ok=True)
    # Process each file independently so repeated sentence IDs across corpora stay distinct.
    all_records: list[dict[str, Any]] = []
    total_sentences = 0
    for path in paths:
        matches = search_grew(path, cfg)
        records: list[dict[str, Any]] = []
        sentence_count = 0
        finite_count = 0
        for sentence in read_conllu(path):
            sentence_count += 1
            finite_count += sum(finite(w, cfg) for w in sentence.words)
            records.extend(extract(sentence, path.stem, cfg, matches.pop(sentence.sent_id, {})))
        if matches:
            raise ValueError("Grew sent_id not found in CoNLL-U: " + ", ".join(sorted(matches)[:5]))
        if len(records) != finite_count:
            raise RuntimeError(f"{path.name}: expected {finite_count} rows, got {len(records)}")
        # Append only after the current corpus passes all coverage checks.
        all_records.extend(records)
        total_sentences += sentence_count
        counts = Counter(r["pivot_function"] for r in records)
        print(f"{path.name}: {sentence_count} sentences, {finite_count} finite tokens, {len(records)} pivots; "
              f"pivot_function={dict(counts)}; {sum(bool(r['review_flags']) for r in records)} flagged")
    # Export once after every input corpus has been checked.
    filename = "all_corpora_pivots.xlsx" if directory_input else f"{paths[0].stem}_pivots.xlsx"
    target = args.output / filename
    export_excel(target, all_records, columns)
    print(f"Total: {len(paths)} corpus file(s), {total_sentences} sentences, "
          f"{len(all_records)} pivots")
    print(f"Saved: {target.resolve()}")


if __name__ == "__main__":
    main()
