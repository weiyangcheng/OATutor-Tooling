import os
import hashlib
import shutil
import json
import tempfile

BASE_DIR = os.path.dirname(os.path.realpath(__file__))


def get_problem_id(sheet_name, name):
    return 'a' + hashlib.sha1(sheet_name.encode('utf-8')).hexdigest()[:6] + name


def get_problem_path(sheet_name, name, path):
    return os.path.join(path, get_problem_id(sheet_name, name))


def create_problem_dir(sheet_name, name, path, verbosity):
    #creates directory for problem
    if verbosity:
        print(path, name)
    name = get_problem_id(sheet_name, name)
    target = path + "/" + name

    # remove old content
    if os.path.isdir(target):
        shutil.rmtree(target)

    os.makedirs(target)
    os.mkdir(target + "/steps")
    problem_json_path = target + "/" + name+".json"
    with open(problem_json_path, "x"):
        pass
    return name, target, problem_json_path


def create_problem_build_dir(sheet_name, name, path, verbosity=False):
    """Create a problem under a temporary parent for transactional generation."""
    os.makedirs(path, exist_ok=True)
    build_root = tempfile.mkdtemp(prefix=".problem-build-", dir=path)
    try:
        problem_name, target, problem_json_path = create_problem_dir(
            sheet_name, name, build_root, verbosity
        )
        return problem_name, target, problem_json_path, build_root
    except Exception:
        shutil.rmtree(build_root, ignore_errors=True)
        raise


def commit_problem_build(build_path, target_path):
    """Replace a problem only after its complete replacement was generated."""
    parent = os.path.dirname(target_path)
    backup_path = tempfile.mkdtemp(prefix=".problem-backup-", dir=parent)
    os.rmdir(backup_path)
    had_target = os.path.isdir(target_path)
    try:
        if had_target:
            os.replace(target_path, backup_path)
        os.replace(build_path, target_path)
    except Exception:
        if had_target and not os.path.exists(target_path) and os.path.exists(backup_path):
            os.replace(backup_path, target_path)
        raise
    else:
        if os.path.isdir(backup_path):
            shutil.rmtree(backup_path)


def preserve_previous_problem(old_path, target_path):
    """Keep the last valid problem during a full rebuild when replacement fails."""
    if old_path and os.path.isdir(old_path) and not os.path.exists(target_path):
        shutil.copytree(old_path, target_path)
        return True
    return False


def reconcile_lesson_problems(path, lesson_id, expected_problem_ids):
    """Remove generated problems no longer present in a successfully read lesson."""
    if not lesson_id or not os.path.isdir(path):
        return []
    expected_problem_ids = set(expected_problem_ids)
    removed = []
    for entry in os.scandir(path):
        if not entry.is_dir() or entry.name.startswith('.') or entry.name in expected_problem_ids:
            continue
        problem_json_path = os.path.join(entry.path, entry.name + ".json")
        try:
            with open(problem_json_path, encoding="utf-8") as problem_file:
                problem = json.load(problem_file)
        except (OSError, ValueError):
            continue
        if str(problem.get("lessonId", "")) == str(lesson_id):
            shutil.rmtree(entry.path)
            removed.append(entry.name)
    return removed

def create_fig_dir(path):
    figures = path+"/figures"
    os.mkdir(figures)
    return figures

def create_step_dir(name, path, verbosity):
    target = path + "/" + name
    os.mkdir(target)
    os.mkdir(target + "/tutoring")
    step_reg_json_path = target + "/" + name+".json"
    default_pathway = target + "/tutoring/" + name + "DefaultPathway.json"
    if verbosity:
        print("This is the pathway for " + name, default_pathway)
    with open(step_reg_json_path, "x"):
        pass
    with open(default_pathway, "x"):
        pass
    return target, step_reg_json_path, default_pathway

def create_validator_dir(name, path):
    target = path + "/" + name
    # os.makedirs(target)
    return target

def rename_problem_dir(sheet_name, name, path, mode="full"):
    '''
    mode: either "final" or "process_sheet". Denote which script is being run.
    '''

    if mode == "process_sheet" or mode == "final":
        # handle namespace collision
        target = get_problem_path(sheet_name, name, path)
        name = os.path.basename(target)

        # rename old content
        if os.path.isdir(target):
            new_target = path + "/." + name
            os.makedirs(new_target)
            for file in os.listdir(target):
                shutil.move(os.path.join(target, file), new_target)
            return new_target
        else:
            return ""
    
    elif mode == "full":
        name = get_problem_id(sheet_name, name)
        new_target = os.path.dirname(path) + "/.OpenStax Content/" + name
        if os.path.isdir(new_target):
            return new_target
        else:
            return ""
