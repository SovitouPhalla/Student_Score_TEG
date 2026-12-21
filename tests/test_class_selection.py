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


if __name__ == "__main__":
    unittest.main()
