"""Regression tests for Grew-based finite-pivot extraction.

Unit tests use a mock Grew API. The final integration test uses a local backend.
To verify real Grew parsing, run the CLI in a configured project environment.
"""
from __future__ import annotations

import shutil
import sys
import tempfile
import types
import unittest
from pathlib import Path
from unittest.mock import patch

import extract_finite_pivots as extractor

CONFIG = Path(__file__).with_name('pivot_patterns.json')

SAMPLE = '''# sent_id = s1
# text = Le roi a parlé.
1\tLe\tle\tDET\t_\t_\t2\tdet\t_\t_
2\troi\troi\tNOUN\t_\tNumber=Sing\t4\tnsubj\t_\t_
3\ta\tavoir\tAUX\t_\tVerbForm=Fin\t4\taux\t_\t_
4\tparlé\tparler\tVERB\t_\tVerbForm=Part\t0\troot\t_\tSpaceAfter=No
5\t.\t.\tPUNCT\t_\t_\t4\tpunct\t_\t_

# sent_id = s2
# text = Je dis qu'il vient et repart.
1\tJe\tje\tPRON\t_\tPronType=Prs\t2\tnsubj\t_\t_
2\tdis\tdire\tVERB\t_\tVerbForm=Fin\t0\troot\t_\t_
3\tqu'\tque\tSCONJ\t_\t_\t5\tmark\t_\tSpaceAfter=No
4\til\til\tPRON\t_\tPronType=Prs\t5\tnsubj\t_\t_
5\tvient\tvenir\tVERB\t_\tVerbForm=Fin\t2\tccomp\t_\t_
6\tet\tet\tCCONJ\t_\t_\t7\tcc\t_\t_
7\trepart\trepartir\tVERB\t_\tVerbForm=Fin\t5\tconj\t_\tSpaceAfter=No
8\t.\t.\tPUNCT\t_\t_\t2\tpunct\t_\t_

# sent_id = s3
1\tparler\tparler\tVERB\t_\tVerbForm=Inf\t0\troot\t_\t_

'''


class FakeCorpus:
    def __init__(self, path):
        self.sentences = list(extractor.read_conllu(Path(path)))

    def search(self, request):
        upos = 'AUX' if 'upos=AUX' in request.pattern else 'VERB'
        return [
            {'sent_id': s.sent_id, 'matching': {'nodes': {'P': str(w.id)}, 'edges': {}}}
            for s in self.sentences for w in s.words
            if w.upos == upos and w.feat('VerbForm') == 'Fin'
        ]


class FakeRequest:
    def __init__(self, pattern):
        self.pattern = pattern


class PivotTests(unittest.TestCase):
    def test_01_json_patterns_are_grew_requests(self):
        cfg = extractor.read_config(CONFIG)
        self.assertEqual(len(cfg['grew_patterns']), 2)
        self.assertTrue(all(p['request_pattern'].startswith('pattern {')
                            for p in cfg['grew_patterns']))

    def test_02_grew_api_and_derived_records(self):
        cfg = extractor.read_config(CONFIG)
        with tempfile.TemporaryDirectory() as temp:
            source = Path(temp) / 'test.conllu'
            source.write_text(SAMPLE, encoding='utf-8')
            fake = types.SimpleNamespace(Corpus=FakeCorpus, Request=FakeRequest, set_config=lambda _: None)
            with patch.dict(sys.modules, {'grewpy': fake}):
                matches = extractor.search_grew(source, cfg)
            self.assertEqual(len(matches['s2']), 3)
            records = [record for sentence in extractor.read_conllu(source)
                       for record in extractor.extract(sentence, source.stem, cfg,
                                                       matches.get(sentence.sent_id, {}))]
            self.assertEqual(len(records), 4)
            self.assertEqual({r['clause_type'] for r in records}, {'root', 'ccomp'})
            aux = next(r for r in records if r['pivot'] == 'a')
            self.assertEqual(aux['AUX_function'], 'aux')
            self.assertEqual(aux['subj_form'], 'roi')
            self.assertEqual(aux['subj_position'], 'PreV')
            conj = next(r for r in records if r['pivot'] == 'repart')
            self.assertEqual(conj['clause_type'], 'ccomp')
            self.assertEqual(conj['conj_depth'], 1)
            self.assertIn('SHARED_SUBJECT_CANDIDATE', conj['review_flags'])

    def test_03_export_only_requested_sheets(self):
        cfg = extractor.read_config(CONFIG)
        with tempfile.TemporaryDirectory() as temp:
            source = Path(temp) / 'test.conllu'
            source.write_text(SAMPLE, encoding='utf-8')
            fake = types.SimpleNamespace(Corpus=FakeCorpus, Request=FakeRequest, set_config=lambda _: None)
            with patch.dict(sys.modules, {'grewpy': fake}):
                matches = extractor.search_grew(source, cfg)
            records = [r for s in extractor.read_conllu(source)
                       for r in extractor.extract(s, 'test', cfg, matches.get(s.sent_id, {}))]
            target = Path(temp) / 'result.xlsx'
            extractor.export_excel(target, records, extractor.output_columns(cfg, 'fr'))
            self.assertTrue(target.is_file())
            from zipfile import ZipFile
            from xml.etree import ElementTree as ET
            with ZipFile(target) as archive:
                wb = ET.fromstring(archive.read('xl/workbook.xml'))
                names = [s.attrib['name'] for s in wb.findall('.//{*}sheet')]
                self.assertEqual(names, ['FULL_DATA', 'SUMMARY', 'DATA_DICTIONARY'])
                data = archive.read('xl/worksheets/sheet3.xml').decode()
                self.assertIn('Derived / project-specific (not a UD tag)', data)
                self.assertNotIn('SUBJECT_AND_EXPLETIVE', data)
                self.assertNotIn('EXPL_ONLY', data)
                self.assertIn('French expletive subjects', data)
                for field in ('expl_il_form', 'expl_il_position', 'pivot_Lang_la'):
                    self.assertIn(field, data)
                    self.assertIn(field, archive.read('xl/worksheets/sheet1.xml').decode())
                self.assertIn('pivot_Reported', data)
                self.assertIn('pivot_Reported', archive.read('xl/worksheets/sheet1.xml').decode())

    def test_04_long_conj_chain_and_nonfinite_exclusion(self):
        cfg = extractor.read_config(CONFIG)
        source = SAMPLE + (
            "# sent_id = chain\n"
            "1\tparle\tparler\tVERB\t_\tVerbForm=Fin\t0\troot\t_\t_\n"
            "2\tet\tet\tCCONJ\t_\t_\t3\tcc\t_\t_\n"
            "3\tvient\tvenir\tVERB\t_\tVerbForm=Fin\t1\tconj\t_\t_\n"
            "4\tpart\tpartir\tVERB\t_\tVerbForm=Fin\t3\tconj\t_\t_\n"
            "5\trevient\trevenir\tVERB\t_\tVerbForm=Fin\t4\tconj\t_\t_\n\n"
        )
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / 'test.conllu'
            path.write_text(source, encoding='utf-8')
            fake = types.SimpleNamespace(Corpus=FakeCorpus, Request=FakeRequest,
                                         set_config=lambda _: None)
            with patch.dict(sys.modules, {'grewpy': fake}):
                matches = extractor.search_grew(path, cfg)
            self.assertNotIn('s3', matches)  # Infinitives are not finite pivots.
            chain = next(s for s in extractor.read_conllu(path) if s.sent_id == 'chain')
            result = extractor.extract(chain, 'test', cfg, matches['chain'])
            last = next(r for r in result if r['pivot'] == 'revient')
            self.assertEqual(last['conj_depth'], 3)
            self.assertEqual(last['clause_type'], 'root')
            self.assertNotIn('full_sentence', extractor.COLUMN_ORDER)

    def test_05_all_dictionary_fields_explained(self):
        rows = extractor.data_dictionary(extractor.COLUMN_ORDER)
        self.assertEqual(len(rows), len(extractor.COLUMN_ORDER))
        self.assertTrue(all(r['meaning'] and r['rule_or_source'] for r in rows))


    def test_06_expl_is_not_a_subject_candidate(self):
        cfg = extractor.read_config(CONFIG)
        for with_subject in (False, True):
            words = [
                extractor.Word(1, 'se', 'se', 'PRON', 3, 'expl', {'Reflex': 'Yes'}, {}),
                extractor.Word(3, 'lave', 'laver', 'VERB', 0, 'root', {'VerbForm': 'Fin'}, {}),
            ]
            if with_subject:
                words.append(extractor.Word(2, 'il', 'il', 'PRON', 3, 'nsubj', {}, {}))
            sentence = extractor.Sentence('reflexive', words)
            row, = extractor.extract(sentence, 'test', cfg, {3: {'finite_verb'}})
            self.assertEqual(row['subject_type'], 'PRON' if with_subject else 'NO_DIRECT_SUBJECT')
            self.assertEqual(row['subj'], 'Yes' if with_subject else 'No')
            self.assertEqual(row['subj_position'], 'PreV' if with_subject else '')
            self.assertEqual(row['expl'], 'Yes')
            self.assertEqual(row['expl_form'], 'se')
            self.assertEqual(row['expl_position'], 'PreV')
            self.assertEqual(row['review_flags'], '')
            self.assertEqual(extractor.summary_rows([row])[0]['subject_type'], row['subject_type'])


    def test_07_reported_feature_on_pivot_only(self):
        cfg = extractor.read_config(CONFIG)
        # A finite lexical verb may have the feature, lack it, or carry another value.
        for features, expected in (({'Reported': 'Yes'}, 'Yes'), ({}, 'No'), ({'Reported': 'No'}, 'No')):
            verb = extractor.Word(1, 'parle', 'parler', 'VERB', 0, 'root',
                                  {'VerbForm': 'Fin', **features}, {})
            row, = extractor.extract(extractor.Sentence('verb', [verb]), 'test', cfg, {1: {'finite_verb'}})
            self.assertEqual(row['pivot_Reported'], expected)
        # The governor's feature must not be inherited by a finite AUX.
        for aux_reported, head_reported, expected in (({}, {'Reported': 'Yes'}, 'No'),
                                                       ({'Reported': 'Yes'}, {}, 'Yes')):
            aux = extractor.Word(1, 'a', 'avoir', 'AUX', 2, 'aux',
                                 {'VerbForm': 'Fin', **aux_reported}, {})
            head = extractor.Word(2, 'parlé', 'parler', 'VERB', 0, 'root',
                                  {'VerbForm': 'Part', **head_reported}, {})
            row, = extractor.extract(extractor.Sentence('aux', [aux, head]), 'test', cfg, {1: {'finite_aux'}})
            self.assertEqual(row['pivot_Reported'], expected)
        self.assertEqual(len(extractor.COLUMN_ORDER), 70)


    def test_08_expletive_il_is_separate_from_reflexive_and_nsubj(self):
        cfg = extractor.read_config(CONFIG)
        W = extractor.Word
        words = [
            W(1, 'Il', 'il', 'PRON', 4, 'expl:impers', {}, {}),
            W(2, 'se', 'se', 'PRON', 4, 'expl', {}, {}),
            W(3, 'est', 'être', 'AUX', 4, 'aux', {'VerbForm': 'Fin'}, {}),
            W(4, 'passé', 'passer', 'VERB', 0, 'root', {'VerbForm': 'Part'}, {}),
            W(5, 'il', '_', 'PRON', 4, 'expl', {}, {}),
            W(6, 'événement', 'événement', 'NOUN', 4, 'nsubj', {}, {}),
        ]
        for with_subject in (False, True):
            sentence = extractor.Sentence('il', words if with_subject else words[:-1])
            row, = extractor.extract(sentence, 'test', cfg, {3: {'finite_aux'}})
            self.assertEqual(row['expl_il_form'], 'Il')
            self.assertEqual(row['expl_il_position'], 'PreV')
            self.assertEqual(row['subject_type'], 'NOMINAL' if with_subject else 'NO_DIRECT_SUBJECT')
            self.assertEqual(row['subj'], 'Yes' if with_subject else 'No')
        # A postverbal expletive and multiple matches retain token order.
        sentence = extractor.Sentence('post', words[:4] + [W(7, 'il', 'il', 'PRON', 4, 'expl', {}, {})])
        row, = extractor.extract(sentence, 'test', cfg, {3: {'finite_aux'}})
        self.assertEqual(row['expl_il_form'], 'Il | il')
        self.assertEqual(row['expl_il_position'], 'PreV | PostV')
        # An ordinary nsubj il or a reflexive se is not an expletive il.
        sentence = extractor.Sentence('not_expl', words[1:4] + [W(7, 'il', 'il', 'PRON', 4, 'nsubj', {}, {})])
        row, = extractor.extract(sentence, 'test', cfg, {3: {'finite_aux'}})
        self.assertEqual(row['expl_il_form'], '')
        self.assertEqual(row['expl_il_position'], '')
        self.assertEqual(row['subject_type'], 'PRON')

    def test_09_lang_and_reported_read_from_feats_or_misc_on_pivot(self):
        cfg = extractor.read_config(CONFIG)
        W = extractor.Word
        cases = [
            ({'Lang': 'la', 'Reported': 'Yes'}, {}, 'Yes', 'Yes'),
            ({}, {'Lang': 'la', 'Reported': 'Yes'}, 'Yes', 'Yes'),
            ({'Lang': 'fr'}, {'Reported': 'No'}, 'No', 'No'),
            ({}, {}, 'No', 'No'),
        ]
        for feats, misc, lang, reported in cases:
            for upos in ('VERB', 'AUX'):
                word = W(1, 'est', 'esse', upos, 2 if upos == 'AUX' else 0,
                         'aux' if upos == 'AUX' else 'root', {'VerbForm': 'Fin', **feats}, misc)
                head = W(2, 'factum', 'facere', 'VERB', 0, 'root', {'VerbForm': 'Part', 'Lang': 'la', 'Reported': 'Yes'}, {})
                sentence = extractor.Sentence('features', [word, head] if upos == 'AUX' else [word])
                row, = extractor.extract(sentence, 'test', cfg, {1: {'finite_aux' if upos == 'AUX' else 'finite_verb'}})
                self.assertEqual(row['pivot_Lang_la'], lang)
                self.assertEqual(row['pivot_Reported'], reported)

    def test_10_language_profiles_and_dictionary(self):
        cfg = extractor.read_config(CONFIG)
        french_only = {'expl_il_form', 'expl_il_position'}
        for lang, count in (('fr', 70), ('oc', 68), ('ga', 68)):
            with self.subTest(lang=lang):
                columns = extractor.output_columns(cfg, lang)
                self.assertEqual(len(columns), count)
                self.assertEqual(french_only.intersection(columns), french_only if lang == 'fr' else set())
                self.assertTrue({'expl', 'expl_form', 'expl_position', 'pivot_Reported', 'pivot_Lang_la'}.issubset(columns))
                self.assertEqual([r['field'] for r in extractor.data_dictionary(columns)], columns)
        with self.assertRaises(ValueError):
            extractor.output_columns(cfg, 'xx')
        cfg['language_profiles']['ga']['exclude_fields'].append('unknown_field')
        with self.assertRaises(ValueError):
            extractor.output_columns(cfg, 'ga')

    def test_11_cli_exports_per_language(self):
        from zipfile import ZipFile
        from xml.etree import ElementTree as ET
        def table(archive, sheet):
            root = ET.fromstring(archive.read(f'xl/worksheets/sheet{sheet}.xml'))
            return [{c.attrib['r']: ''.join(c.itertext()) for c in row.findall('{*}c')}
                    for row in root.findall('.//{*}sheetData/{*}row')]
        cfg = extractor.read_config(CONFIG)
        with tempfile.TemporaryDirectory() as temp:
            source = Path(temp) / 'test.conllu'
            source.write_text(SAMPLE + (
                '# sent_id = impersonal\n'
                '1\tIl\til\tPRON\t_\t_\t2\texpl:impers\t_\t_\n'
                '2\tpleut\tpleuvoir\tVERB\t_\tVerbForm=Fin\t0\troot\t_\tReported=Yes|Lang=la\n\n'
            ), encoding='utf-8')
            fake = types.SimpleNamespace(Corpus=FakeCorpus, Request=FakeRequest, set_config=lambda _: None)
            baseline = None
            for lang in ('fr', 'oc', 'ga'):
                output = Path(temp) / lang
                with patch.dict(sys.modules, {'grewpy': fake}), patch.object(sys, 'argv', [
                    'extract_finite_pivots.py', '--input', str(source), '--lang', lang,
                    '--config', str(CONFIG), '--output', str(output)]):
                    extractor.main()
                self.assertEqual([p.name for p in output.iterdir()], ['test_pivots.xlsx'])
                with ZipFile(output / 'test_pivots.xlsx') as archive:
                    full = table(archive, 1)
                    summary = table(archive, 2)
                    dictionary = table(archive, 3)
                    columns = extractor.output_columns(cfg, lang)
                    self.assertEqual(list(full[0].values()), columns)
                    self.assertEqual([next(iter(row.values())) for row in dictionary[1:]], columns)
                    self.assertEqual(len(full), 6)  # five pivots plus header
                    def field(row, name):
                        prefix = next(key[:-1] for key, value in full[0].items() if value == name)
                        return next((v for k, v in row.items() if k.rstrip('0123456789') == prefix), '')
                    values = [{name: field(row, name) for name in columns} for row in full[1:]]
                    imp = next(row for row in values if row['sent_id'] == 'impersonal')
                    self.assertEqual(imp['pivot_Reported'], 'Yes')
                    self.assertEqual(imp['pivot_Lang_la'], 'Yes')
                    self.assertEqual(imp['subject_type'], 'NO_DIRECT_SUBJECT')
                    if lang == 'fr':
                        self.assertEqual(imp['expl_il_form'], 'Il')
                        self.assertEqual(imp['expl_il_position'], 'PreV')
                        baseline = (values, summary)
                    else:
                        self.assertEqual(values, [{k: r[k] for k in columns} for r in baseline[0]])
                        self.assertEqual(summary, baseline[1])


    def test_12_every_function_and_two_different_relative_tests(self):
        # "Le roi qui parle arrive." The pronoun is three edges below arrive.
        W = extractor.Word
        words = [
            W(1, 'Le', 'le', 'DET', 2, 'det', {}, {}),
            W(2, 'roi', 'roi', 'NOUN', 5, 'nsubj', {}, {}),
            W(3, 'qui', 'qui', 'PRON', 4, 'nsubj', {'PronType':'Rel'}, {}),
            W(4, 'parle', 'parler', 'VERB', 2, 'acl:relcl', {'VerbForm':'Fin'}, {}),
            W(5, 'arrive', 'arriver', 'VERB', 0, 'root', {'VerbForm':'Fin'}, {}),
        ]
        rows = extractor.extract(extractor.Sentence('rel', words), 'test', extractor.read_config(CONFIG),
                                 {4: {'finite_verb', 'overlap'}, 5: {'finite_verb'}})
        self.assertEqual([(r['pivot_function'], r['subj_relcl'], r['pivot_rel']) for r in rows],
                         [('acl:relcl', 'No', 'Yes'), ('root', 'Yes', 'No')])
        self.assertEqual(rows[0]['grew_patterns'], 'finite_verb | overlap')

    def test_13_grandchild_and_subject_depth(self):
        W = extractor.Word
        words = [
            W(1, 'v', '_', 'VERB', 0, 'root', {'VerbForm':'Fin'}, {}),
            W(2, 's', '_', 'NOUN', 1, 'nsubj:pass', {}, {}),
            W(3, 'r', '_', 'DET', 2, 'det', {'PronType':'Int,Rel'}, {}),
            W(4, 'c', '_', 'VERB', 3, 'acl:relcl', {'VerbForm':'Part'}, {}),
        ]
        row, = extractor.extract(extractor.Sentence('depth', words), 'test',
                                 extractor.read_config(CONFIG), {1: {'finite_verb'}})
        self.assertEqual((row['pivot_rel'], row['subj_relcl']), ('Yes', 'No'))

    def test_14_aux_governor_is_not_the_anchor_for_pivot_rel(self):
        W = extractor.Word
        cfg = extractor.read_config(CONFIG)
        for rel in ('aux', 'aux:pass', 'cop', 'fixed', 'conj', 'aux:other'):
            with self.subTest(relation=rel):
                words = [
                    W(1, 's', '_', 'NOUN', 5, 'nsubj:pass', {}, {}),
                    W(2, 'cl', '_', 'VERB', 1, 'acl:relcl', {'VerbForm':'Part'}, {}),
                    W(3, 'r', '_', 'PRON', 5, 'obj', {'PronType':'Rel'}, {}),
                    W(4, 'a', '_', 'AUX', 5, rel, {'VerbForm':'Fin'}, {}),
                    W(5, 'h', '_', 'VERB', 6, 'acl:relcl', {'VerbForm':'Part'}, {}),
                    W(6, 'n', '_', 'NOUN', 0, 'root', {}, {}),
                ]
                row, = extractor.extract(extractor.Sentence('aux', words), 'test', cfg, {4: {'finite_aux'}})
                self.assertEqual((row['pivot_function'], row['AUX_function']), ('acl:relcl', rel))
                self.assertEqual((row['pivot_rel'], row['subj_relcl']), ('No', 'Yes'))
                words.append(W(7, 'x', '_', 'PRON', 4, 'dep', {'PronType':'Rel'}, {}))
                row, = extractor.extract(extractor.Sentence('aux', words), 'test', cfg, {4: {'finite_aux'}})
                self.assertEqual(row['pivot_rel'], 'Yes')

    def test_15_distinct_pivots_one_head_and_unknown_relations(self):
        W = extractor.Word
        cfg = extractor.read_config(CONFIG)
        for rel in ('xcomp', 'csubj', 'parataxis', 'acl', 'dep:custom', 'acl:relcl'):
            words = [
                W(1, 'v', '_', 'VERB', 4, rel, {'VerbForm':'Fin'}, {}),
                W(2, 'a', '_', 'AUX', 1, 'aux', {'VerbForm':'Fin'}, {}),
                W(3, 'c', '_', 'VERB', 1, 'conj', {'VerbForm':'Fin'}, {}),
                W(4, 'n', '_', 'NOUN', 0, 'root', {}, {}),
            ]
            rows = extractor.extract(extractor.Sentence('all', words), 'test', cfg,
                                     {1: {'finite_verb'}, 2: {'finite_aux'}, 3: {'finite_verb'}})
            self.assertEqual([r['pivot_function'] for r in rows], [rel, rel, 'conj'])
            self.assertEqual([r['clause_type'] for r in rows], [rel] * 3)
            self.assertTrue(all(r['subj_relcl'] == 'No' for r in rows))
            self.assertIn('MULTIPLE_FINITE_PIVOTS_ONE_HEAD', rows[1]['review_flags'])
            self.assertEqual(sum(r['count'] for r in extractor.summary_rows(rows)), 3)

    def test_16_missing_or_extra_match_fails_even_for_whole_sentence(self):
        cfg = extractor.read_config(CONFIG)
        word = extractor.Word(1, 'v', '_', 'VERB', 0, 'root', {'VerbForm':'Fin'}, {})
        for matches in ({}, {2: {'finite_verb'}}, {1: {'v'}, 2: {'v'}}):
            with self.assertRaisesRegex(ValueError, 'coverage mismatch'):
                extractor.extract(extractor.Sentence('missing', [word]), 'test', cfg, matches)

    def test_17_aux_root_invalid_heads_and_coordination_cycle(self):
        cfg = extractor.read_config(CONFIG)
        W = extractor.Word
        for parent, rel, flag in [(0, 'root', ''), (8, 'aux', 'INVALID_AUX_HEAD')]:
            word = W(1, 'a', '_', 'AUX', parent, rel, {'VerbForm':'Fin'}, {})
            row, = extractor.extract(extractor.Sentence('a', [word]), 'test', cfg, {1:{'finite_aux'}})
            self.assertEqual((row['pivot_function'], row['review_flags']), (rel, flag))
        words = [W(i, 'v', '_', 'VERB', 3-i, 'conj', {'VerbForm':'Fin'}, {}) for i in [1, 2]]
        rows = extractor.extract(extractor.Sentence('cycle', words), 'test', cfg,
                                 {1: {'finite_verb'}, 2: {'finite_verb'}})
        self.assertEqual([r['review_flags'] for r in rows], ['UNRESOLVED_CONJ']*2)

    def test_18_multiple_subjects_and_object_relative_clause(self):
        W = extractor.Word
        for role, expected in [('obj', 'No'), ('nsubj', 'Yes')]:
            words = [
                W(1, 'v', '_', 'VERB', 0, 'root', {'VerbForm':'Fin'}, {}),
                W(2, 'n', '_', 'NOUN', 1, 'nsubj', {}, {}),
                W(3, 'n', '_', 'NOUN', 1, role, {}, {}),
                W(4, 'c', '_', 'VERB', 3, 'acl:relcl', {'VerbForm':'Part'}, {}),
            ]
            row, = extractor.extract(extractor.Sentence('subj', words), 'test',
                                     extractor.read_config(CONFIG), {1:{'finite_verb'}})
            self.assertEqual(row['subj_relcl'], expected)

    @unittest.skipUnless(shutil.which('grewpy_backend'), 'Grew backend unavailable')
    def test_19_real_grew(self):
        cfg = extractor.read_config(CONFIG)
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / 'test.conllu'
            path.write_text(SAMPLE, encoding='utf-8')
            matches = extractor.search_grew(path, cfg)
            self.assertEqual({sid: sorted(ids) for sid, ids in matches.items()},
                             {'s1': [3], 's2': [2, 5, 7]})


    @unittest.skipUnless(shutil.which('grewpy_backend'), 'Grew backend unavailable')
    def test_20_real_grew_combines_corpora_with_repeated_sent_ids(self):
        from zipfile import ZipFile
        from xml.etree import ElementTree as ET

        def read_sheet(archive, sheet):
            root = ET.fromstring(archive.read(f'xl/worksheets/sheet{sheet}.xml'))
            return [
                {c.attrib['r'].rstrip('0123456789'): ''.join(c.itertext())
                 for c in row.findall('{*}c')}
                for row in root.findall('.//{*}sheetData/{*}row')
            ]

        with tempfile.TemporaryDirectory() as temp:
            folder = Path(temp) / 'Files'
            folder.mkdir()
            # Both files contain the same sentence ID and finite pivot ID.
            (folder / 'a.conllu').write_text(SAMPLE, encoding='utf-8')
            (folder / 'b.conllu').write_text(SAMPLE.split('# sent_id = s2')[0], encoding='utf-8')
            (folder / 'ignored.txt').write_text(SAMPLE, encoding='utf-8')
            output = Path(temp) / 'results'
            with patch.object(sys, 'argv', [
                'extract_finite_pivots.py', '--input', str(folder),
                '--lang', 'oc', '--output', str(output)
            ]):
                extractor.main()
            self.assertEqual([p.name for p in output.iterdir()], ['all_corpora_pivots.xlsx'])
            with ZipFile(output / 'all_corpora_pivots.xlsx') as archive:
                workbook = ET.fromstring(archive.read('xl/workbook.xml'))
                self.assertEqual([s.attrib['name'] for s in workbook.findall('.//{*}sheet')],
                                 ['FULL_DATA', 'SUMMARY', 'DATA_DICTIONARY'])
                full = read_sheet(archive, 1)
                records = [{full[0][key]: value for key, value in row.items()} for row in full[1:]]
                self.assertEqual([r['corpus'] for r in records], ['a'] * 4 + ['b'])
                self.assertEqual(len({(r['corpus'], r['sent_id'], r['pivot_id']) for r in records}), 5)
                self.assertEqual([(r['sent_id'], r['pivot_id']) for r in records if r['sent_id'] == 's1'],
                                 [('s1', '3'), ('s1', '3')])
                summary = read_sheet(archive, 2)
                self.assertEqual(sum(int(row['E']) for row in summary[1:]), 5)
                expected_summary = extractor.summary_rows([
                    {**r, 'subj_position': r.get('subj_position', '')} for r in records
                ])
                self.assertEqual([{name: int(row[k]) if name == 'count' else row.get(k, '')
                                  for k, name in summary[0].items()} for row in summary[1:]], expected_summary)
                self.assertEqual([r['A'] for r in read_sheet(archive, 3)[1:]], list(full[0].values()))

    def test_21_failed_second_corpus_does_not_export_partial_workbook(self):
        with tempfile.TemporaryDirectory() as temp:
            folder = Path(temp) / 'Files'
            folder.mkdir()
            for filename in ('a.conllu', 'b.conllu'):
                (folder / filename).write_text(SAMPLE, encoding='utf-8')
            output = Path(temp) / 'results'
            fake = types.SimpleNamespace(Corpus=FakeCorpus, Request=FakeRequest, set_config=lambda _: None)
            original_search = extractor.search_grew

            def search(path, config):
                return original_search(path, config) if path.stem == 'a' else {}

            with patch.dict(sys.modules, {'grewpy': fake}), patch.object(extractor, 'search_grew', search), patch.object(sys, 'argv', [
                'extract_finite_pivots.py', '--input', str(folder),
                '--lang', 'oc', '--output', str(output)
            ]):
                with self.assertRaisesRegex(ValueError, 'coverage mismatch'):
                    extractor.main()
            self.assertEqual(list(output.glob('*.xlsx')), [])

    def test_22_excel_row_limit(self):
        with tempfile.TemporaryDirectory() as temp:
            target = Path(temp) / 'too_many.xlsx'
            with patch.object(extractor, 'EXCEL_MAX_DATA_ROWS', 1):
                with self.assertRaisesRegex(ValueError, 'Cannot fit'):
                    extractor.export_excel(target, [{}, {}], ['corpus'])
            self.assertFalse(target.exists())

if __name__ == '__main__':
    unittest.main()
