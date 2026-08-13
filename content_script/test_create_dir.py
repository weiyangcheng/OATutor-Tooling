import json
import os
import sys
import tempfile
import unittest


sys.path.insert(0, os.path.dirname(__file__))

from create_dir import (  # noqa: E402
    commit_problem_build,
    create_problem_build_dir,
    get_problem_id,
    get_problem_path,
    preserve_previous_problem,
    reconcile_lesson_problems,
)


class ProblemDirectoryLifecycleTests(unittest.TestCase):
    def test_uncommitted_build_does_not_replace_existing_problem(self):
        with tempfile.TemporaryDirectory() as output_dir:
            target = get_problem_path("Lesson", "problem1", output_dir)
            os.makedirs(target)
            marker = os.path.join(target, "old.txt")
            with open(marker, "w", encoding="utf-8") as marker_file:
                marker_file.write("old content")

            _, build_path, _, build_root = create_problem_build_dir(
                "Lesson", "problem1", output_dir
            )
            try:
                self.assertTrue(os.path.exists(marker))
                self.assertNotEqual(build_path, target)
            finally:
                import shutil
                shutil.rmtree(build_root)

    def test_commit_replaces_existing_problem(self):
        with tempfile.TemporaryDirectory() as output_dir:
            target = get_problem_path("Lesson", "problem1", output_dir)
            os.makedirs(target)
            with open(os.path.join(target, "old.txt"), "w", encoding="utf-8") as old_file:
                old_file.write("old content")

            _, build_path, _, build_root = create_problem_build_dir(
                "Lesson", "problem1", output_dir
            )
            with open(os.path.join(build_path, "new.txt"), "w", encoding="utf-8") as new_file:
                new_file.write("new content")

            commit_problem_build(build_path, target)

            self.assertFalse(os.path.exists(os.path.join(target, "old.txt")))
            self.assertTrue(os.path.exists(os.path.join(target, "new.txt")))
            os.rmdir(build_root)

    def test_full_rebuild_preserves_previous_problem_after_failure(self):
        with tempfile.TemporaryDirectory() as output_dir:
            archive = os.path.join(output_dir, "archive")
            target = os.path.join(output_dir, "current")
            os.makedirs(archive)
            with open(os.path.join(archive, "problem.json"), "w", encoding="utf-8") as problem_file:
                problem_file.write("last valid version")

            self.assertTrue(preserve_previous_problem(archive, target))
            with open(os.path.join(target, "problem.json"), encoding="utf-8") as problem_file:
                self.assertEqual(problem_file.read(), "last valid version")

    def test_reconcile_removes_only_stale_problems_from_same_lesson(self):
        with tempfile.TemporaryDirectory() as output_dir:
            current_id = get_problem_id("Lesson", "current")
            stale_id = get_problem_id("Lesson", "stale")
            other_id = get_problem_id("Other Lesson", "problem")

            for problem_id, lesson_id in (
                (current_id, "lesson-1"),
                (stale_id, "lesson-1"),
                (other_id, "lesson-2"),
            ):
                problem_dir = os.path.join(output_dir, problem_id)
                os.makedirs(problem_dir)
                with open(os.path.join(problem_dir, problem_id + ".json"), "w", encoding="utf-8") as problem_file:
                    json.dump({"id": problem_id, "lessonId": lesson_id}, problem_file)

            removed = reconcile_lesson_problems(output_dir, "lesson-1", {current_id})

            self.assertEqual(removed, [stale_id])
            self.assertTrue(os.path.isdir(os.path.join(output_dir, current_id)))
            self.assertFalse(os.path.exists(os.path.join(output_dir, stale_id)))
            self.assertTrue(os.path.isdir(os.path.join(output_dir, other_id)))


if __name__ == "__main__":
    unittest.main()
