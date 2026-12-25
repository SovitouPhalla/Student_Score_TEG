import unittest
import tempfile
from unittest.mock import patch
from pathlib import Path

import pandas as pd

import app


class ClassSelectionTests(unittest.TestCase):
    def test_letter_grade_cutoffs_are_consistent(self):
        self.assertEqual(app.en_letter_grade(84), "B")
        self.assertEqual(app.en_letter_grade(84.99), "A")
        self.assertEqual(app.en_letter_grade(84.01), "A")
        self.assertEqual(app.en_letter_grade(85), "A")
        self.assertEqual(app.en_letter_grade(86), "A")
        self.assertEqual(app.cn_letter_grade(84.99)[0], "A")
        self.assertEqual(app.cn_letter_grade(85)[0], "A")
        self.assertEqual(app.cn_letter_grade(86)[0], "A")

    def test_chinese_report_resolves_display_score_and_letter_grade(self):
        grade = app.cn_enrich_grade({
            "Behavior": 80,
            "CP": 100,
            "Homework": 93.33,
            "Quiz": 93.33,
            "MidTerm": 80,
            "FinalTest": 80,
        })
        self.assertEqual(grade["DisplayScore"], 85)
        self.assertEqual(grade["LetterGrade"], "A")

        grade = app.cn_enrich_grade({
            "Behavior": 80,
            "CP": 80,
            "Homework": 80,
            "Quiz": 80,
            "MidTerm": 80,
            "FinalTest": 80,
        })
        self.assertEqual(grade["DisplayScore"], 80)
        self.assertEqual(grade["LetterGrade"], "B")

    def test_chinese_grading_scale_matches_english(self):
        for score in (49.99, 50, 59.99, 60, 69.99, 70, 84.99, 85, 100):
            with self.subTest(score=score):
                chinese_letter, _, _ = app.cn_letter_grade(score)
                self.assertEqual(chinese_letter, app.en_letter_grade(score))
        self.assertEqual(app.CN_PASS_THRESHOLD, app.PASS_THRESHOLD)

    def test_whitespace_in_roster_class_label_does_not_break_selection(self):
        students = pd.DataFrame([
            {
                "StudentID": "S-001",
                "Name": "Test Student",
                "ClassLabel": "Level 5 Term 2 Evening ",
                "AcademicYear": app.CURRENT_ACADEMIC_YEAR,
            }
        ])

        self.assertEqual(
            app.get_class_labels(students),
            ["Level 5 Term 2 Evening"],
        )
        self.assertEqual(
            app.get_students_by_class(students, "Level 5 Term 2 Evening"),
            [{
                "StudentID": "S-001",
                "Name": "Test Student",
                "AcademicYear": app.CURRENT_ACADEMIC_YEAR,
            }],
        )

    def test_chinese_roster_selection_preserves_chinese_name(self):
        students = pd.DataFrame([
            {
                "StudentID": "S-001",
                "Name": "English Student",
                "Name in Chinese": "测试学生",
                "ClassLabel": "Level 1 Monday",
            }
        ])

        self.assertEqual(
            app.get_students_by_class(students, "Level 1 Monday"),
            [{
                "StudentID": "S-001",
                "Name": "English Student",
                "Name in Chinese": "测试学生",
            }],
        )

    def test_chinese_admin_print_displays_both_student_names(self):
        students = pd.DataFrame([
            {
                "StudentID": "S-001",
                "Name": "English Student",
                "Name in Chinese": "测试学生",
                "ClassLabel": "Level 1 Monday",
                "ParentPassword": "S-001",
            }
        ])
        grades = pd.DataFrame([
            {
                "No": "S-001",
                "Term": 1,
                "Behavior": 90,
                "CP": 90,
                "Homework": 90,
                "Quiz": 90,
                "MidTerm": 90,
                "FinalTest": 90,
                "TotalGrade": 90,
                "Status": "Pass",
            }
        ])
        approval = pd.DataFrame([
            {
                "StudentID": "S-001",
                "Term": 1,
                "Approved": True,
                "AcademicYear": app.CURRENT_ACADEMIC_YEAR,
            }
        ])

        with (
            patch.object(
                app,
                "_admin_load",
                return_value=(students, grades, "No", None),
            ),
            patch.object(app, "load_cn_approval", return_value=approval),
            patch.object(app, "get_class_teacher", return_value="Yang Na"),
        ):
            client = app.app.test_client()
            with client.session_transaction() as session:
                session["role"] = "admin"
                session["admin_user"] = "test"

            response = client.get(
                "/admin/class-reports",
                query_string={
                    "dept": "cn",
                    "class_label": "Level 1 Monday",
                    "term": "1",
                },
            )

        body = response.get_data(as_text=True)
        self.assertEqual(response.status_code, 200)
        self.assertIn("English Student", body)
        self.assertIn("(测试学生)", body)

    def test_update_route_preserves_class_and_loads_rows(self):
        students = pd.DataFrame([
            {
                "StudentID": "S-001",
                "Name": "Test Student",
                "ClassLabel": "Level 5 Term 2 Evening ",
                "AcademicYear": app.CURRENT_ACADEMIC_YEAR,
            }
        ])
        grades = pd.DataFrame(columns=["No", "Term"])

        with patch.object(
            app,
            "_load_for_update",
            return_value=(students, grades, app.get_class_labels(students)),
        ):
            client = app.app.test_client()
            with client.session_transaction() as session:
                session["teacher_user"] = "test"
                session["teacher_dept"] = "cn"

            response = client.get(
                "/update",
                query_string={
                    "class_label": "Level 5 Term 2 Evening",
                    "term": "2",
                },
            )

        body = response.get_data(as_text=True)
        self.assertEqual(response.status_code, 200)
        self.assertIn(
            '<option value="Level 5 Term 2 Evening" selected>',
            body,
        )
        self.assertIn("Test Student", body)
        self.assertIn('name="student_ids" value="S-001"', body)

    def test_chinese_roster_uses_english_names_for_hod_only(self):
        students = pd.DataFrame([
            {
                "No": "S-001",
                "Name in Chinese": "测试学生",
                "Name": "English Student",
                "Class": "Level 1",
                "Password": "S-001",
            }
        ])
        grades = pd.DataFrame(columns=["No", "Term"])

        with patch.object(
            app,
            "load_cn_sheets",
            return_value=(students, grades),
        ):
            teacher_students, _, _ = app._load_for_update("cn")
            hod_students, _, _ = app._load_for_update(
                "cn", prefer_english_names=True
            )

        self.assertEqual(teacher_students.iloc[0]["Name"], "测试学生")
        self.assertEqual(hod_students.iloc[0]["Name"], "English Student")

    def test_update_route_requests_english_names_for_chinese_hod(self):
        with patch.object(
            app,
            "_load_for_update",
            return_value=(
                pd.DataFrame(columns=["StudentID", "Name", "ClassLabel"]),
                pd.DataFrame(columns=["No", "Term"]),
                [],
            ),
        ) as load_for_update:
            client = app.app.test_client()
            with client.session_transaction() as session:
                session["teacher_user"] = "Lim Muykim"
                session["teacher_dept"] = "cn"
                session["is_hod"] = True

            response = client.get("/update")

        self.assertEqual(response.status_code, 200)
        load_for_update.assert_called_once_with(
            "cn", prefer_english_names=True
        )

    def test_chinese_hod_review_loads_chinese_classes(self):
        students = pd.DataFrame([
            {
                "StudentID": "S-001",
                "Name": "English Student",
                "ClassLabel": "Level 1 Monday",
                "AcademicYear": app.CURRENT_ACADEMIC_YEAR,
            }
        ])
        grades = pd.DataFrame([
            {
                "No": "S-001",
                "Term": 1,
                "Behavior": 90,
                "CP": 90,
                "Homework": 90,
                "Quiz": 90,
                "MidTerm": 90,
                "FinalTest": 90,
                "TotalGrade": 90,
                "Status": "Pass",
            }
        ])

        with patch.object(
            app,
            "_load_for_update",
            return_value=(students, grades, ["Level 1 Monday"]),
        ) as load_for_update:
            client = app.app.test_client()
            with client.session_transaction() as session:
                session["teacher_user"] = "Lim Muykim"
                session["teacher_dept"] = "cn"
                session["is_hod"] = True

            response = client.get(
                "/hod/review",
                query_string={
                    "class_label": "Level 1 Monday",
                    "term": "1",
                },
            )

        body = response.get_data(as_text=True)
        self.assertEqual(response.status_code, 200)
        self.assertIn("Level 1 Monday", body)
        self.assertIn("English Student", body)
        self.assertIn("Pending", body)
        self.assertIn("Approve Selected", body)
        load_for_update.assert_called_once_with(
            "cn", prefer_english_names=True
        )

    def test_chinese_hod_approval_only_updates_approval_sheet(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            workbook_path = Path(temp_dir) / "chinese_grades.xlsx"
            students = pd.DataFrame([{
                "StudentID": "D001",
                "Name in Chinese": "测试学生",
                "Name in English": "English Student",
                "ClassLabel": "Level 1 Monday",
                "ParentPassword": "D001",
            }])
            grades = pd.DataFrame([{
                "StudentID": "D001",
                "Term": 1,
                "Conduct": 80,
                "CP": 81,
                "HW_ASS": 82,
                "QUIZ": 83,
                "MidTerm": 84,
                "Final": 85,
                "FinalReport": 83.1,
                "Status": "Pass",
            }])
            teachers = pd.DataFrame([{
                "Username": "HOD",
                "Password": "1234",
                "Role": "HOD",
            }])
            with pd.ExcelWriter(workbook_path, engine="openpyxl") as writer:
                students.to_excel(writer, sheet_name="Students", index=False)
                grades.to_excel(writer, sheet_name="Grades", index=False)
                teachers.to_excel(writer, sheet_name="Teachers", index=False)

            approval = pd.DataFrame([{
                "StudentID": "D001",
                "Term": 1,
                "Approved": True,
                "RequestNote": "",
                "AcademicYear": app.CURRENT_ACADEMIC_YEAR,
            }])
            original_path = app.CN_EXCEL_PATH
            try:
                app.CN_EXCEL_PATH = str(workbook_path)
                grades_before = pd.read_excel(
                    workbook_path, sheet_name="Grades"
                )
                students_before = pd.read_excel(
                    workbook_path, sheet_name="Students"
                )
                app.save_cn_approval(approval)
                grades_after = pd.read_excel(
                    workbook_path, sheet_name="Grades"
                )
                students_after = pd.read_excel(
                    workbook_path, sheet_name="Students"
                )
                saved_approval = pd.read_excel(
                    workbook_path, sheet_name="ApprovalStatus"
                )
            finally:
                app.CN_EXCEL_PATH = original_path

        pd.testing.assert_frame_equal(grades_after, grades_before)
        pd.testing.assert_frame_equal(students_after, students_before)
        self.assertTrue(bool(saved_approval.iloc[0]["Approved"]))

    def test_chinese_parent_report_hides_unapproved_scores(self):
        students = pd.DataFrame([{
            "No": "D001",
            "Name in Chinese": "测试学生",
            "Name": "English Student",
            "Class": "Level 1 Monday",
            "Password": "D001",
        }])
        grades = pd.DataFrame([{
            "No": "D001",
            "Term": 1,
            "Behavior": 90,
            "CP": 90,
            "Homework": 90,
            "Quiz": 90,
            "MidTerm": 90,
            "FinalTest": 90,
            "TotalGrade": 90,
            "Status": "Pass",
        }])
        approval = pd.DataFrame(columns=[
            "StudentID", "Term", "Approved", "RequestNote", "AcademicYear"
        ])

        with (
            patch.object(app, "load_cn_sheets", return_value=(students, grades)),
            patch.object(app, "load_cn_approval", return_value=approval),
        ):
            client = app.app.test_client()
            with client.session_transaction() as session:
                session["cn_student_no"] = "D001"

            response = client.get("/cn/report")

        body = response.get_data(as_text=True)
        self.assertEqual(response.status_code, 200)
        self.assertEqual(body.count("— Pending"), 4)
        self.assertNotIn("90.00", body)

    def test_chinese_report_uses_english_single_term_layout(self):
        students = pd.DataFrame([{
            "No": "D001",
            "Name in Chinese": "测试学生",
            "Name": "English Student",
            "Class": "Level 1 Monday",
            "Password": "D001",
        }])
        grades = pd.DataFrame([{
            "No": "D001",
            "Term": 1,
            "Behavior": 90,
            "CP": 90,
            "Homework": 90,
            "Quiz": 90,
            "MidTerm": 90,
            "FinalTest": 90,
            "TotalGrade": 90,
            "Status": "Pass",
        }])
        approval = pd.DataFrame([{
            "StudentID": "D001",
            "Term": 1,
            "Approved": True,
            "RequestNote": "",
            "AcademicYear": app.CURRENT_ACADEMIC_YEAR,
        }])

        with (
            patch.object(app, "load_cn_sheets", return_value=(students, grades)),
            patch.object(app, "load_cn_approval", return_value=approval),
            patch.object(app, "get_class_teacher", return_value="Yang Na"),
        ):
            client = app.app.test_client()
            with client.session_transaction() as session:
                session["cn_student_no"] = "D001"

            response = client.get("/cn/report")

        body = response.get_data(as_text=True)
        self.assertEqual(response.status_code, 200)
        self.assertIn('id="term-selector"', body)
        self.assertIn("Contribution", body)
        self.assertIn("Term 1 Report", body)
        self.assertIn("English Student (测试学生)", body)
        self.assertNotIn("4.50", body)
        self.assertIn("Score: <strong>93%</strong>", body)
        self.assertIn("Lim Muykim", body)
        self.assertIn("Chinese Department Head", body)
        self.assertIn("Class Advisor", body)
        self.assertIn('/static/signatures/LimMuykim.png', body)
        self.assertIn('/static/signatures/YangNa.png', body)
        self.assertNotIn("Master Overview", body)
        self.assertNotIn("Grading Scale", body)

    def test_chinese_teacher_signature_lookup_normalizes_names(self):
        self.assertEqual(
            app.teacher_signature_filename("  yang   na "),
            "signatures/YangNa.png",
        )
        self.assertEqual(
            app.teacher_signature_filename("KONG-FEIFAN"),
            "signatures/KongFeifan.png",
        )
        self.assertIsNone(app.teacher_signature_filename("Unknown Teacher"))

    def test_report_display_rounds_up_without_changing_source_values(self):
        self.assertEqual(app.ceiling_contribution(91.5, 0.10), 10)
        self.assertEqual(app.ceiling_contribution(9.0, 1.0), 9)
        scores = {"a": 91.5, "b": 87}
        weights = {"a": 0.10, "b": 0.15}
        self.assertEqual(
            app.rounded_contribution_total(scores, ["a", "b"], weights),
            24,
        )


if __name__ == "__main__":
    unittest.main()
