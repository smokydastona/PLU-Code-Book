import unittest

import cheat_sheet


class CheatSheetTests(unittest.TestCase):
    def test_every_plu_is_active_in_working_list(self):
        self.assertEqual(cheat_sheet.validate(), [])

    def test_plus_stay_strings_and_removed_items_are_not_starred(self):
        plus = cheat_sheet.starred_plus()
        self.assertIn("94011", plus)
        self.assertNotIn("4051", plus)
        self.assertNotIn("4705", plus)


if __name__ == "__main__":
    unittest.main()
