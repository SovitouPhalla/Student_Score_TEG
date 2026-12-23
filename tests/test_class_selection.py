import unittest
from unittest.mock import patch

import pandas as pd

import app


class ClassSelectionTests(unittest.TestCase):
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
        self.assertIn("Available", body)
        self.assertNotIn("Approve Selected", body)
        load_for_update.assert_called_once_with(
            "cn", prefer_english_names=True
        )


if __name__ == "__main__":
    unittest.main()
