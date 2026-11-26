import sys
import tempfile
import unicodedata
import unittest
from pathlib import Path

from docx import Document


BASE = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(BASE / 'script_kontracts'))

from document_search import find_document_pair, is_contract_document, is_protocol_file
from docx_parser.files import find_files


NOTICE = '0873400003926000739'


class DocumentSearchTests(unittest.TestCase):
    def test_revised_contract_names_are_not_protocols(self):
        for qualifier in (
            'с учетом протокола разногласий',
            'с учётом протокола разногласий',
            'С УЧЁТОМ ПРОТОКОЛА РАЗНОГЛАСИЙ',
            'с_учетом_протокола_разногласий',
            'с-учетом-протокола-разногласий',
            'с учетом протокола согласования разногласий',
        ):
            for form in ('NFC', 'NFD'):
                name = unicodedata.normalize(form, f'{NOTICE}-0001_{qualifier}.docx')
                with self.subTest(name=name, form=form):
                    self.assertFalse(is_protocol_file(Path(name)))

    def test_standalone_protocols_remain_protocols(self):
        for name in (
            f'{NOTICE} ППИОП.docx',
            f'{NOTICE} ппиоп.docx',
            f'Протокол подведения итогов ЭЗК_{NOTICE}.docx',
            f'{NOTICE} Протокол разногласий.docx',
            f'{NOTICE} Протокол согласования разногласий.docx',
            f'Протокол подведения итогов_{NOTICE}_с учетом протокола разногласий.docx',
        ):
            with self.subTest(name=name):
                self.assertTrue(is_protocol_file(Path(name)))

    def test_named_pair_and_two_file_entrypoint_agree(self):
        with tempfile.TemporaryDirectory() as directory:
            folder = Path(directory)
            protocol = folder / f'{NOTICE} ППИОП.docx'
            contract = folder / unicodedata.normalize(
                'NFD', f'{NOTICE}-0001_с учетом протокола разногласий.docx'
            )
            protocol.touch()
            contract.touch()

            self.assertEqual(find_document_pair(NOTICE, folder), (protocol, contract))
            self.assertEqual(find_files(str(folder)), (str(protocol), str(contract)))

    def test_content_search_recognizes_revised_contract(self):
        with tempfile.TemporaryDirectory() as directory:
            folder = Path(directory)
            protocol = folder / f'{NOTICE} ППИОП.docx'
            document = Document()
            document.add_paragraph(f'Протокол подведения итогов {NOTICE}')
            document.save(protocol)
            contract = folder / 'Контракт_с учётом протокола разногласий.docx'
            document = Document()
            document.add_paragraph(f'Государственный контракт № {NOTICE}-0001')
            document.save(contract)

            self.assertTrue(is_contract_document(contract))
            self.assertEqual(find_document_pair(NOTICE, folder), (protocol, contract))

    def test_multiple_contract_versions_are_not_chosen_arbitrarily(self):
        with tempfile.TemporaryDirectory() as directory:
            folder = Path(directory)
            for name in (
                f'{NOTICE} ППИОП.docx',
                f'{NOTICE}-0001.docx',
                f'{NOTICE}-0001_с учетом протокола разногласий.docx',
            ):
                (folder / name).touch()

            with self.assertRaisesRegex(ValueError, 'контрактов 2'):
                find_document_pair(NOTICE, folder)

    def test_disagreement_protocol_does_not_replace_contract(self):
        with tempfile.TemporaryDirectory() as directory:
            folder = Path(directory)
            for name in (
                f'{NOTICE} ППИОП.docx',
                f'{NOTICE} Протокол разногласий.docx',
            ):
                (folder / name).touch()

            with self.assertRaisesRegex(ValueError, 'нет контракта, протоколов 2'):
                find_document_pair(NOTICE, folder)


if __name__ == '__main__':
    unittest.main()
