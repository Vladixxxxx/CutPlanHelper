"""Stainless grade recognition must retain separators before sheet dimensions."""
import unittest

from material_rules import material_metadata


class MaterialGradeBoundaryTests(unittest.TestCase):
    def test_321_grade_before_thickness_does_not_become_3211(self):
        for spelling in ('AISI 321', 'AISI321', '321 нерж.'):
            for dimensions in ('1,0х1250х2500', '1.0x1250x2500', '5,0х1250х2500', '0.6 2500x1250'):
                with self.subTest(spelling=spelling, dimensions=dimensions):
                    result = material_metadata('Лист ' + spelling + ' ' + dimensions)
                    self.assertEqual((result['family'], result['grade'], result['label']),
                                     ('n321', '321', '321 нерж.'))

    def test_316_and_316l_grade_before_thickness(self):
        for spelling, grade in (('AISI 316', '316'), ('AISI316', '316'),
                                ('AISI 316 L', '316L'), ('AISI316L', '316L'), ('316L нерж.', '316L')):
            with self.subTest(spelling=spelling):
                result = material_metadata('Лист ' + spelling + ' 1,0х1250х2500')
                self.assertEqual((result['family'], result['grade'], result['label']),
                                 ('n316', grade, '316 нерж.'))

    def test_304_and_304l_keep_empty_grade_annotation(self):
        for spelling, grade in (('AISI 304', '304'), ('AISI304', '304'),
                                ('AISI 304 L', '304L'), ('AISI304L', '304L')):
            with self.subTest(spelling=spelling):
                result = material_metadata('Лист ' + spelling + ' 1,0х1250х2500')
                self.assertEqual((result['family'], result['grade'], result['label']), ('n304', grade, ''))

    def test_unrelated_standard_numbers_do_not_turn_black_or_zinc_into_stainless(self):
        for text, family in (('Лист х/к Ст.08пс ГОСТ 321 1,0х1250х2500', 'fe37'),
                             ('Лист х/к ГОСТ 316 1,0х1250х2500', 'fe37'),
                             ('Лист оцинкованный ГОСТ 321 1,0х1250х2500', 'zn'),
                             ('Лист алюминиевый АМг3М ГОСТ 316 1,0х1250х2500', 'al')):
            with self.subTest(text=text):
                self.assertEqual(material_metadata(text)['family'], family)

    def test_longer_numeric_tokens_are_not_321_or_316_grades(self):
        for text in ('Лист AISI 3210 1,0х1250х2500', 'Лист AISI 1316 1,0х1250х2500'):
            with self.subTest(text=text):
                self.assertNotIn(material_metadata(text)['family'], ('n321', 'n316'))

    def test_russian_titanium_stabilized_grades_match_321(self):
        for grade in ('12Х18Н10Т', '08Х18Н10Т'):
            with self.subTest(grade=grade):
                result = material_metadata('Лист нержавеющий ' + grade + ' 1,0х1250х2500')
                self.assertEqual((result['family'], result['grade']), ('n321', '321'))

    def test_unicode_whitespace_before_dimensions_is_preserved_as_boundary(self):
        result = material_metadata('Лист AISI\t321\u00a01,0х1250х2500')
        self.assertEqual(result['label'], '321 нерж.')

    def test_mirror_china_and_negative_film_composition_stays_consistent(self):
        result = material_metadata('Stainless steel sheet AISI 321 1.0x1250x2500 mirror without film')
        self.assertEqual(result['family'], 'zerk')
        self.assertEqual(result['label'], '321 нерж., зерк, Китай')
        self.assertFalse(result['film_possible'])


if __name__ == '__main__':
    unittest.main()
