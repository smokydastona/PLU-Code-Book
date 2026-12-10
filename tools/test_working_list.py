import csv
import hashlib
import json
import tempfile
import unittest
import xml.etree.ElementTree as ET
from pathlib import Path

from picklist_catalog import read_picklist, write_record_baseline
from working_list import read_working_list, rebuild_working_list


class WorkingListChecks(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        (self.root / "sources/plu").mkdir(parents=True)
        (self.root / "data").mkdir()
        (self.root / "data/picklist_assignments.json").write_text(
            json.dumps(dict(schema_version=1, assignments=[])))
        self.source = self.root / "sources/plu/PickList.xml"
        self.audit = self.root / "audit"
        self.write_source([
            ("00042", "Apple Red Prince", True),
            ("00042", "Kiwi Small", True),
            ("00043", "Pear", True),
        ])
        self.items, self.digest = read_picklist(self.source)
        write_record_baseline(
            self.root / "data/picklist_record_baseline.json", self.items, self.digest)
        self.write_registry([])

    def write_source(self, values):
        root = ET.Element("PickList")
        items = ET.SubElement(root, "Items")
        for plu, name, visible in values:
            item = ET.SubElement(items, "Item", UPC=plu, VendorCode="literal")
            ET.SubElement(item, "Department").text = "001"
            ET.SubElement(item, "IsVisible").text = str(visible)
            ET.SubElement(item, "DeleteThisItem").text = "False"
            language = ET.SubElement(ET.SubElement(item, "Languages"), "Language", LCID="0409")
            ET.SubElement(language, "Description").text = name
            ET.SubElement(item, "SourceValue").text = "Preserve exact source value"
        self.source.write_bytes(ET.tostring(root, encoding="utf-16"))

    def write_registry(self, decisions):
        baseline = [dict(source_id=item["source_id"], plu=item["plu"], name=item["name"],
                         department=item["department"], occurrence=item["occurrence"],
                         visible=item["visible"], deleted=item["deleted"]) for item in self.items]
        (self.root / "data/working_list_decisions.json").write_text(json.dumps(dict(
            schema_version=1, baseline_source_sha256=self.digest,
            baseline=baseline, decisions=decisions)))

    def merge_decision(self, selected=None):
        ids = [item["source_id"] for item in self.items[:2]]
        return dict(
            plu="00042", canonical_name="Red Prince Apples", mode="MERGE" if selected is None else "SELECT",
            source_ids=ids, selected_source_ids=ids if selected is None else [ids[selected]],
            condition="Owner-confirmed product decision")

    def test_merge_preserves_all_original_records_and_links_working_identity(self):
        source_before = self.source.read_bytes()
        self.write_registry([self.merge_decision()])
        rows, originals, summary = rebuild_working_list(self.root, self.audit)
        working, digest = read_working_list(self.root)
        selected = next(row for row in working if row["plu"] == "00042")
        self.assertEqual(selected["name"], "Red Prince Apples")
        self.assertEqual(selected["source_ids"], [item["source_id"] for item in originals[:2]])
        self.assertTrue(selected["identity_changed"])
        self.assertNotIn(selected["source_id"], selected["source_ids"])
        self.assertEqual(digest, self.digest)
        self.assertEqual(summary["source_records"], 3)
        self.assertEqual(summary["working_records"], 2)
        self.assertEqual(self.source.read_bytes(), source_before)
        audit = ET.parse(self.audit / "PICKLIST_SOURCE_RECORDS.xml").getroot()
        source_records = audit.findall("./Records/SourceRecord")
        self.assertEqual(len(source_records), 3)
        names = [row.findtext("./Item/Languages/Language[@LCID='0409']/Description")
                 for row in source_records]
        self.assertEqual(names, ["Apple Red Prince", "Kiwi Small", "Pear"])
        self.assertTrue(all(row.find("./Item/SourceValue").text == "Preserve exact source value"
                            for row in source_records))
        with (self.audit / "WORKING_LIST_RECONCILIATION.csv").open(
                encoding="utf-8-sig", newline="") as file:
            report = list(csv.DictReader(file))
        self.assertEqual({row["disposition"] for row in report[:2]}, {"MERGED_INTO_WORKING_ENTRY"})

    def test_conflicting_association_is_excluded_but_retained_in_full_audit(self):
        self.write_registry([self.merge_decision(selected=0)])
        rows, _, summary = rebuild_working_list(self.root, self.audit)
        code_rows = [row for row in rows if row["plu"] == "00042"]
        self.assertEqual(len(code_rows), 1)
        self.assertEqual(code_rows[0]["name"], "Red Prince Apples")
        self.assertEqual(summary["excluded_conflicting_source_records"], 1)
        with (self.audit / "WORKING_LIST_RECONCILIATION.csv").open(
                encoding="utf-8-sig", newline="") as file:
            report = list(csv.DictReader(file))
        conflict = next(row for row in report if row["original_name"] == "Kiwi Small")
        self.assertEqual(conflict["disposition"], "EXCLUDED_CONFLICTING_ASSOCIATION")
        self.assertFalse(conflict["working_id"])

    def test_unconfirmed_equivalence_is_audited_separately_from_conflicts(self):
        decision = self.merge_decision(selected=1)
        decision["excluded_source_disposition"] = "EXCLUDED_EQUIVALENCE_NOT_CONFIRMED"
        self.write_registry([decision])
        _, _, summary = rebuild_working_list(self.root, self.audit)
        self.assertEqual(summary["excluded_conflicting_source_records"], 0)
        self.assertEqual(summary["excluded_unconfirmed_equivalence_records"], 1)
        with (self.audit / "WORKING_LIST_RECONCILIATION.csv").open(
                encoding="utf-8-sig", newline="") as file:
            report = list(csv.DictReader(file))
        excluded = next(row for row in report if row["original_name"] == "Apple Red Prince")
        self.assertEqual(excluded["disposition"], "EXCLUDED_EQUIVALENCE_NOT_CONFIRMED")
        self.assertFalse(excluded["working_id"])

    def test_changed_source_identity_never_reuses_decision_and_is_flagged(self):
        self.write_registry([self.merge_decision()])
        self.write_source([
            ("00042", "Apple Red Prince", True),
            ("00042", "Kiwi Mini", True),
            ("00043", "Pear", True),
        ])
        rows, _, summary = rebuild_working_list(self.root, self.audit)
        code_rows = [row for row in rows if row["plu"] == "00042"]
        self.assertEqual([row["name"] for row in code_rows], ["Apple Red Prince", "Kiwi Mini"])
        decision = next(row for row in summary["decisions"] if row["decision_id"] == "00042")
        self.assertEqual(decision["status"], "DECISION_SOURCE_MISSING_OR_CHANGED")
        with (self.audit / "WORKING_LIST_RECONCILIATION.csv").open(
                encoding="utf-8-sig", newline="") as file:
            report = list(csv.DictReader(file))
        changed = next(row for row in report if row["original_name"] == "Kiwi Mini")
        self.assertEqual(changed["review_status"], "CHANGED_SOURCE_IDENTITY_REVIEW")

    def test_new_same_code_identity_is_not_silently_added_to_decision(self):
        self.write_registry([self.merge_decision()])
        self.write_source([
            ("00042", "Apple Red Prince", True),
            ("00042", "Kiwi Small", True),
            ("00042", "New Apple", True),
            ("00043", "Pear", True),
        ])
        rows, _, summary = rebuild_working_list(self.root, self.audit)
        code_rows = [row for row in rows if row["plu"] == "00042"]
        self.assertEqual(len(code_rows), 2)
        decision = next(row for row in summary["decisions"] if row["decision_id"] == "00042")
        self.assertEqual(decision["status"], "APPLIED_WITH_ADDITIONAL_SOURCE_REVIEW")
        new_row = next(row for row in rows if row["name"] == "New Apple")
        self.assertEqual(new_row["working_list_status"], "NEW_OR_AMBIGUOUS_PLU_IDENTITY_REVIEW")

    def test_non_identity_source_field_change_blocks_decision_reuse(self):
        self.write_registry([self.merge_decision()])
        root = ET.parse(self.source).getroot()
        root.find("./Items/Item[2]").set("VendorCode", "changed")
        self.source.write_bytes(ET.tostring(root, encoding="utf-16"))

        rows, _, summary = rebuild_working_list(self.root, self.audit)
        decision = next(row for row in summary["decisions"] if row["decision_id"] == "00042")
        self.assertEqual(decision["status"], "DECISION_SOURCE_RECORD_CHANGED_REVIEW")
        self.assertEqual([row["name"] for row in rows if row["plu"] == "00042"],
                         ["Apple Red Prince", "Kiwi Small"])
        self.assertEqual(summary["source_records_with_changed_fingerprints"], 1)
        working, _ = read_working_list(self.root)
        changed = next(row for row in working if row["name"] == "Kiwi Small")
        self.assertTrue(changed["source_record_changed"])
        self.assertEqual(changed["source_record_status"], "SOURCE_RECORD_CHANGED_REVIEW")

    def test_removed_baseline_identity_is_reported_as_orphaned(self):
        self.write_source([
            ("00042", "Apple Red Prince", True),
            ("00042", "Kiwi Small", True),
        ])
        _, _, summary = rebuild_working_list(self.root, self.audit)
        self.assertEqual(summary["orphaned_record_baseline_identities"], 1)
        with (self.audit / "PICKLIST_RECORD_CHANGES.csv").open(
                encoding="utf-8-sig", newline="") as file:
            report = list(csv.DictReader(file))
        removed = [row for row in report if row["status"] == "SOURCE_IDENTITY_REMOVED_REVIEW"]
        self.assertEqual(len(removed), 1)
        self.assertEqual(removed[0]["plu"], "00043")

    def test_invalid_selected_source_ids_are_rejected(self):
        decision = self.merge_decision()
        decision["selected_source_ids"] = ["f" * 64]
        self.write_registry([decision])
        with self.assertRaisesRegex(ValueError, "selected_source_ids must be a unique subset"):
            rebuild_working_list(self.root, self.audit)

    def test_conflicting_decisions_for_same_plu_are_rejected(self):
        decision = self.merge_decision()
        conflict = dict(decision, canonical_name="Different Apple")
        self.write_registry([decision, conflict])
        with self.assertRaisesRegex(ValueError, "conflicting duplicate WorkingList decision"):
            rebuild_working_list(self.root, self.audit)

    def test_stale_working_list_is_rejected_after_source_change(self):
        rebuild_working_list(self.root, self.audit)
        self.write_source([("00042", "Changed", True)])
        with self.assertRaisesRegex(ValueError, "WorkingList.xml is stale"):
            read_working_list(self.root)

    def write_revisions(self, revisions):
        (self.root / "data/working_list_revisions.json").write_text(
            json.dumps(dict(schema_version=1, revisions=revisions)))

    def test_owner_revisions_delete_rename_and_add_without_changing_source(self):
        source_before = self.source.read_bytes()
        kiwi, pear = self.items[1]["source_id"], self.items[2]["source_id"]
        self.write_revisions([
            dict(plu="00042", action="DELETE", source_ids=[kiwi], condition="Struck through"),
            dict(plu="00043", action="RENAME", name="Pear Bartlett", source_ids=[pear],
                 book="Fruit", section="Pears", condition="Handwritten rename"),
            dict(plu="00099", action="ADD", name="Sumo Oranges", source_ids=[],
                 book="Fruit", section="Citrus", condition="New PLU"),
        ])
        _, _, summary = rebuild_working_list(self.root, self.audit)
        working, _ = read_working_list(self.root)
        by_plu = {row["plu"]: row for row in working}
        self.assertNotIn(kiwi, {identity for row in working for identity in row["source_ids"]})
        self.assertEqual(by_plu["00043"]["name"], "Pear Bartlett")
        self.assertTrue(by_plu["00043"]["identity_changed"])
        self.assertEqual(by_plu["00043"]["classification_override"],
                         dict(book="Fruit", section="Pears"))
        added = by_plu["00099"]
        self.assertEqual((added["name"], added["included"]), ("Sumo Oranges", True))
        self.assertEqual(summary["owner_deleted_source_records"], 1)
        self.assertEqual(summary["review_required_records"], 0)
        with (self.audit / "WORKING_LIST_RECONCILIATION.csv").open(
                encoding="utf-8-sig", newline="") as file:
            deleted = next(row for row in csv.DictReader(file) if row["source_id"] == kiwi)
        self.assertEqual(deleted["disposition"], "EXCLUDED_OWNER_DELETED")
        self.assertEqual(self.source.read_bytes(), source_before)

    def test_owner_revision_is_flagged_when_pinned_source_changes(self):
        pear = self.items[2]["source_id"]
        self.write_revisions([dict(plu="00043", action="DELETE", source_ids=[pear],
                                   condition="Struck through")])
        self.write_source([
            ("00042", "Apple Red Prince", True),
            ("00042", "Kiwi Small", True),
            ("00043", "Pears", True),
        ])
        rows, _, summary = rebuild_working_list(self.root, self.audit)
        self.assertEqual(sum(row["plu"] == "00043" for row in rows), 1)
        self.assertEqual(summary["owner_revisions"].get("DELETE", 0), 0)


if __name__ == "__main__":
    unittest.main()
