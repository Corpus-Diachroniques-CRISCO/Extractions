# Finite Pivot Extraction

**Version 1.0.0**

A Grew-based tool for extracting finite verbal tokens and their morphosyntactic environments from [Universal Dependencies (UD)](https://universaldependencies.org/) treebanks in CoNLL-U format. It is designed to support corpus-based research on constituent order, verbal morphosyntax, subjects and objects, coordination, and relative constructions.

The program searches dependency graphs with [Grewpy](https://grew.fr/usage/python/). Python then extracts annotations, calculates relative positions, checks extraction coverage and produces an Excel workbook suitable for manual inspection and quantitative analysis.

A **pivot** is a syntactic word annotated as `VERB` or `AUX` with `VerbForm=Fin`. Every eligible token receives its own row, regardless of its dependency relation. The default configuration provides output profiles for French, Old Occitan and Gascon.

## Contents

- [Installation](#installation)
- [Repository structure](#repository-structure)
- [Input data](#input-data)
- [Usage](#usage)
- [Output workbook](#output-workbook)
- [Extraction methodology](#extraction-methodology)
- [Column reference](#column-reference)
- [Configuration and adaptation](#configuration-and-adaptation)
- [Validation and testing](#validation-and-testing)
- [Troubleshooting](#troubleshooting)
- [Scope and limitations](#scope-and-limitations)
- [Further documentation](#further-documentation)

## Installation

### Requirements

- Python 3.10 or later.
- Grewpy and its compatible OCaml backend, `grewpy_backend`.
- An operating environment in which the backend can run. Installation on Linux and macOS is documented by Grew. Windows users can use a Linux environment such as WSL.
- UTF-8 encoded CoNLL-U data.

The Excel writer uses Python's standard library. The program does not require Microsoft Excel, pandas or openpyxl to generate workbooks. A spreadsheet application is useful for opening and analysing the resulting files.

### 1. Install the Grew backend

Follow the official [Grew installation guide](https://grew.fr/usage/install/) to install the system prerequisites, opam (the OCaml package manager) and an OCaml switch before installing the backend.

In a shell with an initialized opam installation and an active switch, run the following. If the `grew` repository has already been added, skip the first command.

```bash
opam remote add grew https://opam.grew.fr
opam update
opam install grewpy_backend.0.6.2
eval "$(opam env)"
```

Use the [Grewpy installation guide](https://grew.fr/usage/python/) for platform-specific setup and dependency issues. A compatible backend already installed on your system can be reused.

### 2. Install the Python dependency

Clone or download this repository and open a terminal in its root directory. For example, on Linux or macOS:

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
```

The requirements file pins Grewpy 0.7.2, the Python binding used in the reference tests. The backend is installed separately using opam. Ensure the backend executable is on your current shell's PATH, including when a Python virtual environment is active.

Check the installation:

```bash
python --version
command -v grewpy_backend
python -c "import grewpy; print('Grewpy is ready')"
```

The final command should import Grewpy, start/connect to the backend and print the confirmation message. The reference environment used Python 3.12, Grewpy 0.7.2, grewpy_backend 0.6.2 and grewlib 1.20.0. Other compatible combinations may work.

## Repository structure

```text
finite-pivot-extraction/
├── README.md
├── extract_finite_pivots.py       # Command-line entry point and extraction logic
├── pivot_patterns.json           # Grew requests and configurable extraction rules
├── xlsx_writer.py                # Standard-library Excel exporter
├── requirements.txt              # Python dependency
├── test_extract_finite_pivots.py  # Automated tests
├── .gitignore                    # Excludes local corpora, outputs and caches
└── examples/
    ├── impersonal.conllu          # Small French impersonal example
    └── relative_clauses.conllu    # Small French relative-clause examples
```

The three runtime files (the main script, JSON configuration and Excel writer) should remain together. Keep the other files for documentation, installation and testing. The included examples are constructed for demonstration and contain no research corpus data.

## Input data

Supply either a single annotated `.conllu` file or a directory containing files with the lowercase `.conllu` extension. Directory input includes only files directly inside the selected directory, in filename order. Subdirectories are not searched recursively.

The expected input follows the [CoNLL-U specification](https://universaldependencies.org/format.html).

| Column | Annotation |
|---|---|
| ID | Word or token identifier |
| FORM, LEMMA | Surface form and lemma |
| UPOS, XPOS | Universal and language-specific part of speech |
| FEATS | Morphological feature-value pairs |
| HEAD, DEPREL | Basic syntactic governor and dependency relation |
| DEPS, MISC | Enhanced dependencies and additional information |

Use the ten tab-separated fields, explicit blank lines between sentences, a unique `# sent_id = ...` within each file, UTF-8 encoding, and integer basic HEAD values for ordinary words. Sentence IDs may recur in distinct files. The combination of corpus filename stem, sentence ID and word ID identifies each result.

Finite tokens need both an appropriate UPOS and a `VerbForm=Fin` annotation. A conjugated form whose finite feature is absent will not be selected. The program uses existing annotations and does not perform tokenization, lemmatization or dependency parsing.

Multiword token ranges are used for displaying the surface context where possible. Range rows and decimal-ID empty nodes are excluded from the count of finite words. The extraction of relations uses basic HEAD/DEPREL edges.

Example directory:

```text
Files/
├── corpus_a.conllu
├── corpus_b.conllu
└── corpus_c.conllu
```

All files in this directory should use compatible annotation conventions and the same output language profile.

## Usage

Run all commands from the repository directory, or supply paths to the script and input data.

### Quick start with the supplied examples

```bash
python extract_finite_pivots.py --input examples/ --lang fr
```

The program creates `pivot_results/all_corpora_pivots.xlsx`. The two example files contain three sentences and a total of five finite pivots. The workbook contains all five rows and the `corpus` column distinguishes the two source files.

### Process one corpus

```bash
python extract_finite_pivots.py --input Files/corpus_a.conllu --lang oc
```

This produces `pivot_results/corpus_a_pivots.xlsx`.

### Combine several corpora in one workbook

```bash
python extract_finite_pivots.py --input Files/ --lang oc --output results_oc/
```

This produces a single `results_oc/all_corpora_pivots.xlsx` file containing the results for every eligible input file. Individual CoNLL-U files are processed independently, so it is unnecessary to concatenate them before extraction. No separate workbook or CSV is generated for each corpus.

### Language profiles

Select the profile explicitly.

| Option | Intended language | Default FULL_DATA columns | Dedicated French expletive *il* columns |
|---|---|---:|---|
| `--lang fr` | French | 70 | Included |
| `--lang oc` | Old Occitan | 68 | Omitted |
| `--lang ga` | Gascon | 68 | Omitted |

The identifier `ga` is a project-specific code for Gascon. It should not be interpreted as the ISO language code for Gascon.

The selected profile controls the exported column set through the JSON configuration. All profiles use the same extraction criteria. This option performs no automatic language detection and does not rewrite or filter tokens according to their `Lang` annotations. For separate analyses across languages, run the script once per language and use separate output directories.

### Command-line arguments

| Argument | Required? | Description |
|---|---|---|
| `--input PATH` | Yes | Path to one CoNLL-U file or a directory of CoNLL-U files |
| `--lang {fr,oc,ga}` | Yes | Select the language profile. Aliased as `--language`. |
| `--config PATH` | No | Path to a compatible JSON configuration. Defaults to `pivot_patterns.json` beside the script. |
| `--output DIR` | No | Output **directory**. Defaults to `pivot_results` relative to the current working directory. |
| `-h`, `--help` | No | Show the command-line help and exit. |

For a custom configuration:

```bash
python extract_finite_pivots.py --input Files/ --lang fr --config custom_patterns.json --output results_fr/
```

For paths containing spaces, enclose the path in quotation marks.

An existing workbook with the generated filename will be replaced after the extraction coverage checks succeed. Close the workbook in Excel before rerunning the program. Other files in the output directory remain untouched. Use different output directories when preserving earlier results.

## Output workbook

The script writes exactly one XLSX workbook per run, containing the following worksheets.

| Worksheet | Contents and use |
|---|---|
| **FULL_DATA** | One row per eligible finite token. Includes source identifiers, full-sentence KWIC, dependency functions, morphological features, subjects, objects, linear positions and diagnostic flags. Filter by `corpus` to isolate a source file. |
| **SUMMARY** | Counts grouped by `clause_type`, `pivot_upos`, `subject_type` and `subj_position` across all included corpora. The sum of the `count` column equals the number of FULL_DATA data rows. |
| **DATA_DICTIONARY** | Definitions of all exported fields in column order. Explains the annotation source, derived values and interpretation. |

The header row is frozen and filters are enabled. All the detailed data and quality-control information is available in FULL_DATA. To compute counts by corpus or another grouping, filter FULL_DATA or create an Excel PivotTable with the desired dimensions. SUMMARY always counts the entire run using the four grouping variables above.

### Reading a row

The `left_context`, `pivot` and `right_context` fields form a keyword-in-context (KWIC) view of the entire sentence. The program reconstructs the surface text using word forms, multiword tokens and `SpaceAfter=No` where possible. It displays the component words if the pivot itself occurs inside a multiword token. The result is a convenient reconstruction which may differ from the original `# text` string.

The `corpus` value is the source filename without the extension. Multiple finite pivots within one sentence produce multiple rows with the same `sent_id` and different `pivot_id` values.

## Extraction methodology

### 1. Identify every finite VERB and AUX

Grew searches the corpus using two requests defined in the JSON file:

```grew
pattern { P[upos=VERB, VerbForm=Fin] }
pattern { P[upos=AUX, VerbForm=Fin] }
```

The requests select the finite node `P`. All dependency functions are eligible, including `root`, `ccomp`, `advcl`, `conj`, `acl:relcl`, `csubj`, `xcomp` and others. The script retains complete dependency labels, including subtypes. If multiple requests select the same token, they produce a single row with the matching request IDs recorded in `grew_patterns`. Distinct finite tokens always retain separate rows, even if they share a syntactic governor.

### 2. Determine the syntactic head and dependency function

The finite token is used as the pivot for morphology, KWIC and word order. The node used for finding arguments can differ from the finite token in an auxiliary construction.

| Field | Pivot is VERB | Pivot is AUX |
|---|---|---|
| `clause_head_id` | Pivot ID | Immediate governor's ID, when present and valid |
| `pivot_function` | Pivot's own DEPREL | Immediate governor's DEPREL |
| `AUX_function` | Blank | Auxiliary's own DEPREL |
| Subject, object, determiner and other syntactic dependent fields | Based on pivot | Based on the immediate governor |

A root AUX (HEAD=0) serves as its own head. An AUX with a missing or self-referential nonzero governor also uses itself and receives the diagnostic `INVALID_AUX_HEAD`. The immediate-governor rule applies to every AUX relation. It also covers copular constructions whose syntactic governor is nominal or adjectival.

In the French clause *Le roi a parlé*, the finite pivot is *a* when `a` is AUX with `VerbForm=Fin`, `parlé` is a nonfinite participle and `a` is attached to `parlé` as `aux`. The pivot's function is `root` if `parlé` is the root, while `AUX_function=aux`. The subject is identified through the dependents of `parlé`.

### 3. Describe coordination

The original function associated with the pivot is recorded in `pivot_function`. Under the default configuration, the script follows consecutive `conj` edges upwards from the syntactic head to the first ancestor with a different relation. The resulting label is stored in `clause_type`. For example:

```text
finite conjunct --conj--> coordinated head (acl:relcl)
pivot_function = conj
clause_type    = acl:relcl
conj_depth     = 1
```

Here, the arrow points from the dependent to its governor. Both fields are useful when distinguishing coordination from the inherited clause function. A broken or cyclic `conj` chain preserves `conj` and produces the diagnostic `UNRESOLVED_CONJ`. The program does not exclude the row.

### 4. Extract arguments, features and relative word order

The default subject relations are `nsubj` and `nsubj:pass`. Direct objects use `obj`. These relations are matched exactly on direct dependents of the syntactic head. For each selected argument, direct `det` dependents are collected.

Morphological fields are copied from FEATS of the relevant tokens. The position tags compare the integer word ID of an argument or expletive to the **finite pivot ID**.

| Position | Meaning |
|---|---|
| `PreV` | The dependent precedes the finite pivot. |
| `PostV` | The dependent follows the finite pivot. |
| `AtPivot` | The selected dependent and the pivot have identical IDs. This is an edge case. |
| Blank | No matching dependent was found. |

The classification `subject_type` is operational and annotation-based.

| Value | Rule |
|---|---|
| `PRON` | Exactly one selected subject with UPOS=PRON. |
| `NOMINAL` | Exactly one selected subject with UPOS=NOUN or PROPN. |
| `OTHER` | Exactly one selected subject with another UPOS. |
| `MULTIPLE` | More than one selected direct subject. |
| `NO_DIRECT_SUBJECT` | No matching direct subject. |

For coordination, the script flags possible shared subjects when a conjunct lacks a direct subject and an ancestor along its coordination chain has one. Subject relations are never propagated from ancestors. The default subject inventory excludes `csubj` and `csubj:pass`. Finite verbs in such clauses are nevertheless included as pivots.

### 5. Identify relative constructions

Two independent indicators capture distinct dependency configurations.

| Field | Starting node | Condition for Yes |
|---|---|---|
| `subj_relcl` | Each selected direct subject | At least one subject has a direct child with DEPREL=`acl:relcl`. |
| `pivot_rel` | The finite pivot itself, including AUX | A child or grandchild has `Rel` among its comma-separated `PronType` values in FEATS. |

There is no UPOS restriction on the node that bears `PronType=Rel`. The search ends after two basic downward dependency edges. `subj_relcl=No` includes cases without an identified direct subject. Use `subj=Yes` to restrict the analysis to identified subjects.

Consider the constructed sentence *Le roi qui parle arrive*.

```mermaid
flowchart TD
    A["arrive (VERB, Fin)"] -->|nsubj| B["roi"]
    B -->|acl:relcl| C["parle (VERB, Fin)"]
    C -->|nsubj| D["qui (PronType=Rel)"]
    B -->|det| E["Le"]
```

The diagram arrows point from a governor to its dependent.

| pivot | pivot_function | subj_form | subj_relcl | pivot_rel |
|---|---|---|---|---|
| parle | acl:relcl | qui | No | Yes |
| arrive | root | roi | Yes | No |

The subject of *arrive* has a relative-clause child. The relative pronoun *qui* is three edges below *arrive*, outside the two-edge search for `pivot_rel`.

In a compound form such as *Le roi qui a parlé arrive*:

```mermaid
flowchart TD
    A["arrive (VERB, Fin)"] -->|nsubj| B["roi"]
    B -->|acl:relcl| C["parlé (VERB, Part)"]
    C -->|aux| D["a (AUX, Fin)"]
    C -->|nsubj| E["qui (PronType=Rel)"]
```

The auxiliary *a* is a pivot with `pivot_function=acl:relcl` and `AUX_function=aux`. Its subject field contains *qui* because syntactic arguments are collected from *parlé*. The relative-feature search begins at *a*. Because *qui* is a sibling of *a*, the row has `pivot_rel=No`. Thus this indicator alone cannot identify all relative clauses, especially those with finite auxiliaries. Use `pivot_function` or `clause_type` to identify the relevant dependency labels.

### 6. Extract expletive, marker and corpus-specific annotations

The default expletive relations are `expl`, `expl:impers` and `expl:pass`. These dependents are recorded separately from direct subjects. Treebank `expl` labels may cover more than impersonal expletive pronouns, including reflexive clitics.

In the French profile, the columns `expl_il_form` and `expl_il_position` select the subset of matching dependents whose lemma is exactly `il`. For *Il pleut* with `Il` annotated as `expl:impers`, these columns contain `Il` and `PreV`. The subject category is `NO_DIRECT_SUBJECT` if no matching direct nsubj is present. The general `expl` columns are retained in every profile.

The script also records direct `mark`, `cc` and `discourse:enunc` dependents of the syntactic head. Presence depends on the configured relation, with no additional part-of-speech restriction.

Two optional annotation-based indicators are included in every profile:

- `pivot_Reported` is Yes if `Reported=Yes` is present on the finite token in FEATS or MISC.
- `pivot_Lang_la` is Yes if `Lang=la` is present on the finite token in FEATS or MISC.

These fields do not infer reported speech or determine the language of a word. No indicates that the specified feature-value pair was not found. The features are annotation conventions that may be absent from a given treebank.

## Column reference

The workbook provides a field-by-field data dictionary. The following tables describe the main groups of default columns so users can understand the resulting data before running the program.

### Source, context and syntax

| Field(s) | Meaning |
|---|---|
| `corpus`, `sent_id`, `pivot_id` | Source filename stem, sentence identifier and integer finite-word ID. |
| `left_context`, `pivot`, `right_context` | Full sentence KWIC. The keyword is the finite word's FORM. |
| `grew_patterns` | IDs of the Grew requests matching the pivot. |
| `clause_head_id`, `clause_head_form`, `clause_head_upos` | ID, FORM and UPOS of the syntactic node used for argument extraction. |
| `pivot_function`, `AUX_function` | Function associated with the pivot and the actual dependency of an AUX pivot. |
| `clause_type`, `conj_depth` | Function after following the coordination chain and number of traversed coordination edges. |
| `conj_head`, `conj_conj_head` | Function of the immediate governor of a conj head, plus the next governor's function if the immediate governor is also conj. Otherwise blank, as applicable. |

### Pivot features

| Field(s) | Meaning |
|---|---|
| `pivot_upos`, `pivot_lemma` | UPOS and lemma of the finite token. |
| `pivot_VerbForm`, `pivot_Person`, `pivot_Number`, `pivot_Mood`, `pivot_Tense` | FEATS values of the finite token. |
| `pivot_rel` | Relative feature on a child or grandchild of the finite token. |
| `pivot_Reported`, `pivot_Lang_la` | Exact corpus annotation indicators, read on the finite word. |

### Subjects and direct objects

Replace the prefix `subj` with `obj` for the parallel direct-object fields, except for `subj_relcl` and the subject-specific classification and sharing fields.

| Field(s) | Meaning |
|---|---|
| `subj`, `obj` | Yes/No presence of matching direct dependents. |
| `subj_count`, `obj_count` | Number of matching direct dependents. |
| `subj_ids`, `obj_ids` | Integer token IDs. |
| `subj_form`, `obj_form` | Surface forms. |
| `subj_lemma`, `obj_lemma` | Lemmas. |
| `subj_upos`, `obj_upos` | UPOS tags. |
| `subj_deprel`, `obj_deprel` | Full annotated dependency relations. |
| `subj_position`, `obj_position` | Linear position relative to the finite pivot. |
| `subj_PronType`, `obj_PronType` | Pronoun-type feature value(s). |
| `subj_Number`, `obj_Number` | Number feature value(s). |
| `subj_Person`, `obj_Person` | Person feature value(s). |
| `subj_Gender`, `obj_Gender` | Gender feature value(s). |
| `subj_det`, `obj_det` | Presence of at least one directly attached determiner. |
| `subj_det_form`, `obj_det_form` | Surface forms of matching determiner(s). |
| `subj_det_PronType`, `obj_det_PronType` | PronType values of matching determiner(s). |
| `subj_relcl` | Relative clause directly attached to at least one selected subject. |
| `subject_type` | Structural subject category defined above. |
| `shared_subj_candidate` | Yes when subject sharing is plausible according to the coordination diagnostic. |

### Additional syntactic information and review

| Field(s) | Meaning |
|---|---|
| `expl`, `expl_form`, `expl_position` | Presence, surface forms and linear positions of dependents with configured expletive relations. |
| `expl_il_form`, `expl_il_position` | French-profile subset restricted to LEMMA=il. |
| `pivot_mark`, `pivot_mark_form` | Presence and surface forms of direct `mark` dependents of the syntactic head. |
| `pivot_cc`, `pivot_cc_form` | Presence and surface forms of direct `cc` dependents of the syntactic head. |
| `pivot_discourse_enunc` | Presence of direct `discourse:enunc` dependents of the syntactic head. |
| `review_flags` | Diagnostic codes indicating rows that may benefit from inspection. |

When multiple dependents match, their values are normally joined in word order using the configured separator (by default a space, vertical bar and space). Missing FEATS values remain blank when all are missing and are represented by `_` among a mixture of present and missing values. Original missing lemmas may also be `_`. Determiner fields aggregate matching determiners in token order.

### Review flags

A nonempty `review_flags` cell indicates a condition to consider during analysis. Some flags describe legitimate linguistic constructions. No flag by itself establishes an annotation error.

| Flag | Trigger |
|---|---|
| `MULTIPLE_FINITE_PIVOTS_ONE_HEAD` | Multiple finite tokens share the same syntactic head. |
| `MULTIPLE_SUBJECTS` | More than one matching direct subject. |
| `MULTIPLE_OBJECTS` | More than one matching direct object. |
| `SHARED_SUBJECT_CANDIDATE` | No direct subject, but a coordination ancestor has a matching subject. |
| `INVALID_AUX_HEAD` | Nonzero AUX governor is missing or self-referential. The pivot itself is used. |
| `UNRESOLVED_CONJ` | Missing governor or a cycle prevents complete coordination resolution. |

## Configuration and adaptation

The file `pivot_patterns.json` centralizes the Grew patterns and annotation labels. In most cases it can be used as supplied. To experiment with different settings, make a copy and pass it with `--config`.

| JSON key(s) | Purpose |
|---|---|
| `grew_config` | Configuration passed to Grewpy. The default is `ud`. |
| `grew_patterns` | Grew requests. Each entry has a unique `id`, a `pivot_node` variable (usually P) and a `request_pattern` string. |
| `finite_upos`, `finite_feature` | Expected finite-token definition for independent coverage validation. Defaults to UPOS VERB/AUX and VerbForm=Fin. |
| `coordination_relation`, `follow_coordination` | Relation followed for inherited clause types and whether to traverse it. Default conj and true. |
| `subject_relations`, `object_relations` | Exact relation lists for direct subjects and objects. |
| `determiner_relations`, `expletive_relations` | Exact relation lists for determiners and expletive dependents. |
| `mark_relations`, `cc_relations`, `discourse_relations` | Exact labels used for marker, coordinating conjunction and discourse fields. |
| `relative_clause_relation`, `relative_pron_type` | Labels used for the relative indicators. Default acl:relcl and Rel. |
| `language_profiles` | Output profile names and lists of excluded columns. Required identification, summary and other core fields cannot be excluded. |
| `multi_value_separator` | Delimiter for multiple matching annotations. |

The metadata keys `name`, `description` and pattern descriptions document the configuration. Include the same node name in the Grew request and in its `pivot_node` setting.

Grew matching and the finite-token definition are checked against one another for every sentence. Keep the Grew requests and `finite_upos`/`finite_feature` aligned. A pattern restricted to certain clause functions would conflict with the default requirement to extract all finite tokens and raise a coverage error.

Relation lists are exact matches. Add any relevant treebank-specific subtypes explicitly. For example, the default `object_relations` contains only `obj`. Any additional relation changes the linguistic interpretation of the results. The coordination detail fields `conj_head` and `conj_conj_head` specifically describe literal `conj` relations, even if the configured coordination relation is customized.

For cross-corpus comparisons, record the configuration and language profile used for each run. Keep annotation conventions consistent or document differences before interpreting frequencies.

## Validation and testing

### Coverage checks

The program compares the integer word IDs returned by Grew with the eligible CoNLL-U word IDs in every sentence. It checks sentences with zero search results as well. If a candidate is missing, unexpected or duplicated in the final records, the program stops before writing a new workbook. It also checks each file's total record count.

For the default configuration, the following equality must hold across all input files:

```text
FULL_DATA data rows = number of finite VERB words + number of finite AUX words
```

The terminal reports sentence, finite-token and extracted-pivot counts per corpus, dependency-function frequencies, flagged-row counts and the final total. The combined workbook is exported only after every input corpus passes its checks. The sum of the SUMMARY counts should equal the FULL_DATA row count excluding the header.

For the supplied examples, expect:

| corpus | Sentences | Pivots |
|---|---:|---:|
| impersonal | 1 | 1 |
| relative_clauses | 2 | 4 |
| **Total** | **3** | **5** |

### Automated tests

With the dependencies installed, run:

```bash
python -m unittest -v test_extract_finite_pivots.py
```

The suite contains 22 tests covering Grew request handling, finite-token coverage, auxiliary anchoring, subject and object extraction, coordination, relative constructions, expletive *il*, optional annotations, language profiles, the Excel schema, multi-corpus aggregation with repeated sentence IDs and the row limit. Most tests use controlled fixtures and a mock Grew API. Two integration tests exercise the real backend and are skipped if `grewpy_backend` is absent from PATH.

The release was also checked with the supplied sample files using the real Grew backend.

## Troubleshooting

| Symptom or error | What to check |
|---|---|
| `Missing grewpy or grewpy_backend` | Install the Python dependency in the active environment and the OCaml backend via opam. Run `eval "$(opam env)"` and check PATH. |
| Grew cannot connect or a request fails | Check backend/Python binding compatibility, backend startup, and the Grew request syntax in the JSON file. The backend must be able to run locally. |
| `No valid .conllu files found` | Check the path and extension. For directory input, place the files directly inside the specified directory. |
| Expected ten tab-separated columns or invalid HEAD/ID | Check that exported files conform to the CoNLL-U format and use tabs. Ordinary word rows require integer IDs and HEADs. |
| `Duplicate sent_id` | Give sentences unique IDs within the affected file. IDs may repeat between separate files. |
| Coverage mismatch or unknown Grew sentence ID | Check the reported corpus, sentence and word IDs. Inspect explicit sentence IDs, word IDs, token features and Grew patterns. Correct the data or configuration. |
| `subj_relcl=No` or `pivot_rel=No` in a relative construction | Check the direct subject and dependency depth in the tree. For AUX, the relative indicator starts at the AUX itself. |
| Many blank cells or No values | Check whether the relevant annotations and relations are present. Missing features are common across corpora. |
| Cannot write the Excel file | Check output-directory permissions and close any open workbook with the target name. |
| Too many pivots for Excel | The header leaves space for at most 1,048,575 data rows per worksheet. Process smaller batches if the combined output exceeds that limit. |

## Scope and limitations

- The extractor uses the input treebank's annotations. It does not repair dependencies or infer missing POS and morphological features.
- The one-row-per-pivot unit is the finite word. A sentence or a syntactic head can yield several rows. Counts of pivots therefore do not directly measure the number of sentences or clauses.
- Syntactic extraction is based on basic dependency edges. Enhanced DEPS, empty nodes and implicit arguments do not contribute to direct argument detection.
- The direct-subject categories, relative indicators and position tags are operational definitions. Absence of a direct subject does not establish pro-drop, and absence of an `obj` relation does not establish intransitivity. Relative-clause flags are limited to the specified dependency configurations.
- Subject and object fields refer to annotated head words. They do not reconstruct entire constituent spans or determine surface position of an entire phrase.
- Morphological feature values and relation subtypes vary across treebanks. Read the annotation guidelines for each corpus before comparing results.
- Language profiles change the exported columns. The `Reported`, `Lang` and French expletive indicators depend on the precise annotations in the data.
- The script holds accumulated result rows in memory before writing the workbook. Very large corpora may require batching for memory or spreadsheet capacity.
- Sample sentences are constructed for illustration. Use suitable, lawfully accessible annotated corpora for research and respect their separate usage and distribution conditions.

## Further documentation

- [Universal Dependencies](https://universaldependencies.org/)
- [UD CoNLL-U format specification](https://universaldependencies.org/format.html)
- [UD UPOS tags](https://universaldependencies.org/u/pos/index.html) and [universal features](https://universaldependencies.org/u/feat/index.html)
- [UD dependency relations](https://universaldependencies.org/u/dep/index.html)
- [Grew installation](https://grew.fr/usage/install/)
- [Grewpy installation and Python library](https://grew.fr/usage/python/)
- [Grew request syntax](https://grew.fr/doc/request/)

For an issue or feature request, include the software version, the command used, the language profile, a minimal shareable CoNLL-U example, the observed result and the expected result. The terminal's coverage diagnostics help identify problematic sentence and word IDs.
