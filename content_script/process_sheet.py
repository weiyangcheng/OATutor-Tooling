import sys
import os
import shutil
import time
import uuid
import hashlib
import json
from datetime import datetime
import gspread
import pandas as pd
import numpy as np
import warnings
import shortuuid
import pytz
from gspread_dataframe import set_with_dataframe
from oauth2client.service_account import ServiceAccountCredentials
from dotenv import load_dotenv
from pathlib import Path
from openpyxl import load_workbook
from gspread.exceptions import APIError

pd.options.display.html.use_mathjax = False
warnings.simplefilter(action='ignore', category=FutureWarning)

from create_dir import *
from create_content import *
from validate_problem import *
from create_problem_js_files import *

import functools

print = functools.partial(print, flush=True)

# load problem bank url
env_path = Path('.') / '.env'
load_dotenv(dotenv_path=env_path)
try:
    URL_SPREADSHEET_KEY = os.environ['URL_SPREADSHEET_KEY']
except:
    URL_SPREADSHEET_KEY = ""

def get_sheet_with_retries(book, sheet_name, retries=5, delay=5):
    attempt = 0
    while attempt < retries:
        try:
            worksheet = book.worksheet(sheet_name)
            return worksheet
        except APIError as e:
            print(f"APIError encountered: {e}. Retrying in {delay} seconds... (Attempt {attempt + 1}/{retries})")
            time.sleep(delay)
            attempt += 1
            delay *= 2
    raise Exception(f"Failed to fetch worksheet '{sheet_name}' after {retries} retries.")
    
def get_sheet_online(spreadsheet_key, retries=5):
    scope = ['https://spreadsheets.google.com/feeds', 'https://www.googleapis.com/auth/drive.metadata.readonly']
    credentials = ServiceAccountCredentials.from_json_keyfile_name("/home/runner/work/oatutor-askoski-705644bfdf34.json", scope)
    gc = gspread.authorize(credentials)
    
    attempt = 0
    while attempt < retries:
        try:
            book = gc.open_by_key(spreadsheet_key)
            return book
        except APIError as e:
            print(f"APIError encountered: {e}.")
            attempt += 1
            exponential_backoff(attempt)
    
    raise Exception("Max retries reached. Could not connect to Google Sheets.")
    
def get_sheet_values(worksheet, retries=5):
    attempt = 0
    while attempt < retries:
        try:
            return worksheet.get_all_values()
        except APIError as e:
            print(f"APIError encountered while fetching sheet values: {e}.")
            attempt += 1
            exponential_backoff(attempt)
    raise Exception("Max retries reached. Could not fetch sheet values.")
    
def compute_sheet_hash(values):
    """Compute MD5 hash of worksheet content columns only (excludes validator/debug columns written by the script).
    Detects 'Validator Check' in the header row and only hashes columns before it."""
    if not values or len(values) < 1:
        return hashlib.md5(b'').hexdigest()
    header = values[0]
    # Find where script-written columns start
    try:
        cutoff = header.index('Validator Check')
    except ValueError:
        cutoff = len(header)  # No validator columns yet, hash everything
    trimmed = [row[:cutoff] for row in values]
    content = json.dumps(trimmed, sort_keys=True)
    return hashlib.md5(content.encode('utf-8')).hexdigest()

def get_all_url(bank_url, is_local):
    if is_local == "online":

        if not bank_url:
            bank_url = URL_SPREADSHEET_KEY

        book = get_sheet_online(bank_url)
        url_sheet = book.worksheet('URLs')
        url_table = url_sheet.get_all_values()
        url_df = pd.DataFrame(url_table[1:], columns=url_table[0])

        try:
            hash_sheet = book.worksheet('!!Content Hash')
            hash_table = hash_sheet.get_all_values()
            hash_df = pd.DataFrame(hash_table[1:], columns=hash_table[0])
        except gspread.exceptions.WorksheetNotFound:
            hash_df = pd.DataFrame(columns=["Sheet Name", "Content Hash", "Spreadsheet Key", "Last Checked"])
    
    else:
        url_df = pd.read_excel(bank_url, sheet_name='URLs', engine='openpyxl')
        hash_df = pd.DataFrame(columns=["Sheet Name", "Content Hash", "Spreadsheet Key", "Last Checked"])

    
    # url_df = url_df[["Book", "URL", "OER", "License", "Editor Sheet", "Editor OER", "Editor License"]]

    if "Language" not in url_df.columns:
        url_df["Language"] = "en"

    url_df = url_df[["Book", "Language", "URL", "OER", "License", "Editor Sheet", "Editor OER", "Editor License"]]

    url_df = url_df.astype(str)
    url_df['Language'] = url_df['Language'].replace('', 'en').replace('nan', 'en')

    
    for col in url_df.columns:
        if col != "Language":
            url_df[col] = url_df[col].replace('', 0.0)
            url_df[col] = url_df[col].replace('nan', 0.0)

    # Handle both old and new Content Hash tab formats
    expected_cols = ["Sheet Name", "Content Hash", "Spreadsheet Key", "Last Checked"]
    for col in expected_cols:
        if col not in hash_df.columns:
            hash_df[col] = ""
    hash_df = hash_df[expected_cols]
    hash_df = hash_df.astype(str)
    hash_df.replace('nan', '', inplace=True)

    return url_df, hash_df


def next_available_row(worksheet):
    str_list = list(filter(None, worksheet.col_values(1)))
    return str(len(str_list) + 1)

def exponential_backoff(attempt, max_wait=40):
    wait_time = max_wait
    print(f"Retrying in {wait_time:.2f} seconds...")
    time.sleep(wait_time)
    
def validate_question(question, variabilization, latex, verbosity, old_path):
    problem_row = question.iloc[0]
    previous_tutor = ""
    hint_dic = {}
    problem_name = question.iloc[0]['Problem Name']
    error_message = ''
    scaff_lst = []

    if not question['Row Type'].str.contains('problem').any() and not question['Row Type'].str.contains(
            'Problem').any():
        raise Exception("Missing problem row")

    try:
        problem_skills = re.split("\||,", question.iloc[0]["openstax KC"])
        problem_skills = ["_".join(skill.lower().split()).replace("-", "_") for skill in problem_skills]
    except:
        error_message = error_message + "Problem Skills broken" + '\n'

    if type(problem_row["OER src"]) != str:
        error_message = error_message + "Problem OER src missing" + '\n'

    if not question['Row Type'].str.contains('step').any() and not question['Row Type'].str.contains('Step').any():
        raise Exception("Problem does not have step(s)")

    for index, row in question.iterrows():
        # checks row type
        try:
            if type(row["Row Type"]) == float or type(row["Row Type"]) == np.float64:
                raise Exception("Row type is missing")

            row_type = row['Row Type'].strip().lower()
            if index != 0:
                if row_type == "step":
                    validate_step(row, variabilization, latex, verbosity, old_path)

                elif row_type == "hint" and type(row["Answer"]) != float:
                    raise Exception("{} is \"hint\" but has answer".format(row["HintID"]))

                elif (row_type == 'hint' or row_type == "scaffold") and type(row['Parent']) != float:
                    scaff_lst, hint_dic = validate_hint_with_parent(row, scaff_lst, row_type, hint_dic, 
                                            previous_tutor, variabilization, latex, verbosity, old_path)

                elif row_type == "hint" or row_type == "scaffold":
                    previous_tutor, hint_dic = validate_hint_without_parent(row, scaff_lst, row_type, 
                                                hint_dic, variabilization, latex, verbosity, old_path)

        except Exception as e:
            error_message = error_message + str(e) + '\n'
            continue

    problem_images = ""
    if type(problem_row["Images (space delimited)"]) == str:
        validate_image(problem_row["Images (space delimited)"], problem_row["Image Checksum"], old_path)
    if variabilization and type(problem_row["Variabilization"]) != float:
        create_problem_json(problem_name, problem_row["Title"], problem_row["Body Text"],
                            problem_row["OER src"], problem_images,
                            var_str=problem_row["Variabilization"], latex=latex, verbosity=verbosity)
    else:
        create_problem_json(problem_name, problem_row["Title"], problem_row["Body Text"],
                            problem_row["OER src"], problem_images, latex=latex, verbosity=verbosity)

    return error_message[:-1]  # get rid of the last newline


def process_sheet(spreadsheet_key, sheet_name, default_path, is_local, latex, verbosity=False, course_name="", mode="full",
                  prefetched_table=None, prefetched_worksheet=None):
    source_sheet_name = sheet_name
    variabilization = meta = False
    if is_local == "online":
        if prefetched_table is not None:
            table = prefetched_table
            worksheet = prefetched_worksheet if prefetched_worksheet is not None else get_sheet_with_retries(get_sheet_online(spreadsheet_key), sheet_name)
        else:
            book = get_sheet_online(spreadsheet_key)
            worksheet = get_sheet_with_retries(book, sheet_name)
            table = get_sheet_values(worksheet)
        try:
            df = pd.DataFrame(table[1:], columns=table[0])
        except:
            print("[{}] data frame not found, returning early".format(sheet_name))
            return None, None, None, {}
        if "Problem ID" not in df.columns:
            df["Problem ID"] = ""
        if "Lesson ID" not in df.columns:
            df["Lesson ID"] = ""
        if "Image Checksum" not in df.columns:
            df["Image Checksum"] = ""
        # Only keep columns we need
        variabilization = 'Variabilization' in df.columns
        meta = 'Meta' in df.columns
        preserved = ["Problem Name", "Row Type", "Title", "Body Text", "Answer", "answerType", "HintID", "Dependency",
                     "mcChoices", "Images (space delimited)", "Parent", "OER src", "openstax KC", "KC", "Taxonomy", "License", 
                     "Problem ID", "Lesson ID", "Image Checksum"]
        if variabilization:
            preserved.append("Variabilization")
        if meta: 
            preserved.append("Meta")
        try:
            df = df[preserved]
        except KeyError as e:
            print("[{}] error found: {}".format(sheet_name, e))
            error_df = pd.DataFrame(index=range(len(df)), columns=['Validator Check', 'Time Last Checked'])
            pacific_tz = pytz.timezone('America/Los_Angeles')
            error_df.at[0, 'Time Last Checked'] = datetime.now(pacific_tz).strftime("%d/%m/%Y %H:%M:%S")
            error_df.at[0, 'Validator Check'] = str(e)
            try:
                if variabilization:
                    set_with_dataframe(worksheet, error_df, col=19)
                else:
                    set_with_dataframe(worksheet, error_df, col=18)
            except Exception as e:
                print('Fail to write to google sheet. Waiting...')
                print('sheetname:', sheet_name, e)
                time.sleep(40)
            return None, None, None, {}
        df = df.astype(str)
        df.replace('', 0.0, inplace=True)
        df.replace(' ', 0.0, inplace=True)


    elif is_local == "local":
        df = pd.read_excel(spreadsheet_key, sheet_name=sheet_name, engine='openpyxl')
        
        if "Problem ID" not in df.columns:
            df["Problem ID"] = ""
        if "Lesson ID" not in df.columns:
            df["Lesson ID"] = ""
        if "Image Checksum" not in df.columns:
            df["Image Checksum"] = ""
        variabilization = 'Variabilization' in df.columns
        meta = 'Meta' in df.columns
        try:
            keep = []
            if variabilization and meta:
                keep = ["Problem Name", "Row Type", "Variabilization", "Title", "Body Text", "Answer", "answerType",
                         "HintID", "Dependency", "mcChoices", "Images (space delimited)", "Parent", "OER src",
                         "openstax KC", "KC", "Taxonomy", "License", "Problem ID", "Lesson ID", "Image Checksum", "Meta"]
               
            elif variabilization:
                keep = ["Problem Name", "Row Type", "Variabilization", "Title", "Body Text", "Answer", "answerType",
                         "HintID", "Dependency", "mcChoices", "Images (space delimited)", "Parent", "OER src",
                         "openstax KC", "KC", "Taxonomy", "License", "Problem ID", "Lesson ID", "Image Checksum"]
            elif meta:
                keep = ["Problem Name", "Row Type", "Title", "Body Text", "Answer", "answerType",
                         "HintID", "Dependency", "mcChoices", "Images (space delimited)", "Parent", "OER src",
                         "openstax KC", "KC", "Taxonomy", "License", "Problem ID", "Lesson ID", "Image Checksum", "Meta"]
            else:
                keep = ["Problem Name", "Row Type", "Title", "Body Text", "Answer", "answerType", "HintID", "Dependency",
                     "mcChoices", "Images (space delimited)", "Parent", "OER src", "openstax KC", "KC", "Taxonomy", "License", 
                     "Problem ID", "Lesson ID", "Image Checksum"]
            df = df[keep]

            with pd.ExcelWriter(spreadsheet_key, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                df.to_excel(writer, sheet_name=sheet_name, index=False)  # Save changes

        except KeyError as e:
            print("[{}] error found: {}".format(sheet_name, e))
            error_df = pd.DataFrame(index=range(len(df)), columns=['Validator Check', 'Time Last Checked', 'Debug Link', 'Problem ID', 'Lesson ID'])
            pacific_tz = pytz.timezone('America/Los_Angeles')
            error_df.at[0, 'Time Last Checked'] = datetime.now(pacific_tz).strftime("%d/%m/%Y %H:%M:%S")
            error_df.at[0, 'Validator Check'] = str(e)
            if 'Lesson ID' in df.columns:
                error_df.at[0, 'Lesson ID'] = df['Lesson ID'][0]
            try:
                empty_col = pd.DataFrame(index=range(len(df)), columns=[''])
                if "Validator Check" in df.columns:
                    val_col = df.columns.get_loc("Validator Check") - 1
                else:
                    val_col = 16 + int(variabilization)

                if meta:
                    add = ['Meta']
                else:
                    add = []

                df.replace(0.0, '', inplace=True)
                df.replace('nan', '', inplace=True)
                excel_df = pd.concat([df.drop(columns=df.columns[val_col:]), empty_col, error_df, df[add]], axis=1)
                with pd.ExcelWriter(spreadsheet_key, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                    excel_df.to_excel(writer, sheet_name=source_sheet_name, index=False, na_rep='')

            except Exception as e:
                print('Fail to write to excel document')
                print('sheetname:', sheet_name, e)
            return None, None, None, {}

        df = df.astype(str)
        df.replace('', 0.0, inplace=True)
        df.replace(' ', 0.0, inplace=True)
        df.replace('nan', 0.0, inplace=True)


    elif is_local != "local" and is_local != "online":
        raise NameError(
            'Please enter either \'local\' to indicate a locally stored file, or \'online\' to indicate a file stored as a google sheet.')
    raw_problem_names = df["Problem Name"].copy()
    try:
        df["Problem Name"] = df["Problem Name"].str.replace(r"\s", "", regex=True)
    except AttributeError:
        pass

    if sheet_name[:2] == "##":
        sheet_name = sheet_name[2:]

    skills: dict = {}
    skills_unformatted = []

    error_data = []
    error_df = pd.DataFrame(index=range(len(df)), columns=['Validator Check', 'Time Last Checked'])
    pacific_tz = pytz.timezone('America/Los_Angeles')
    error_df.at[0, 'Time Last Checked'] = datetime.now(pacific_tz).strftime("%d/%m/%Y %H:%M:%S")

    normalized_name_collisions = set()
    problem_rows = df['Row Type'].str.strip().str.lower().eq('problem')
    collision_names = pd.DataFrame({
        'raw': raw_problem_names[problem_rows],
        'normalized': df.loc[problem_rows, 'Problem Name'],
    })
    for normalized_name, names in collision_names.groupby('normalized')['raw']:
        distinct_names = sorted({name for name in names if isinstance(name, str)})
        if len(distinct_names) > 1:
            normalized_name_collisions.add(normalized_name)
            message = "Problem names collide after whitespace removal: {}".format(
                ", ".join(repr(name) for name in distinct_names)
            )
            for index in names.index:
                error_df.at[index, 'Validator Check'] = message

    debug_df = pd.DataFrame(index=range(len(df)), columns=['Debug Link', 'Problem ID', 'Lesson ID', 'Image Checksum'])
    debug_platform_template = "https://cahlr.github.io/OATutor-Content-Staging/#/debug/{}"

    print("[{}] Start validating".format(sheet_name))

    try:
        lesson_id = df.at[0, "Lesson ID"]
    except KeyError:
        lesson_id = ""
    if type(lesson_id) is pd.Series:
        lesson_id = lesson_id[0]
    if not lesson_id or len(str(lesson_id)) <= 3:
        lesson_id = generate_id()  # DF sometimes infer float for this col
    debug_df.at[0, "Lesson ID"] = lesson_id

    questions = [x for _, x in df.groupby(df['Problem Name'])]
    expected_problem_ids = {
        get_problem_id(sheet_name, problem_name)
        for problem_name in df.loc[problem_rows, 'Problem Name']
        if isinstance(problem_name, str)
    }

    for question in questions:
        first_problem_index = min(question.index)
        problem_name = question.iloc[0]['Problem Name']

        # skip empty rows
        if type(problem_name) != str:
            continue

        target_path = get_problem_path(sheet_name, problem_name, default_path)
        if os.path.isdir(target_path):
            old_path = target_path
        elif mode == "full":
            old_path = rename_problem_dir(sheet_name, problem_name, default_path, mode=mode)
        else:
            old_path = ""

        if problem_name in normalized_name_collisions:
            preserve_previous_problem(old_path, target_path)
            continue

        # validate all fields that relate to this problem
        try:
            question_error_message = validate_question(question, variabilization, latex, verbosity, old_path)
            if question_error_message:
                error_row = (df[df['Problem Name'] == problem_name].index)[0]
                error_df.at[error_row, 'Validator Check'] = question_error_message
                raise Exception("Error encountered in validator")
        except Exception as e:
            if str(e) != "Error encountered in validator":  # unknown error
                error_row = (df[df['Problem Name'] == problem_name].index)[0]
                error_df.at[error_row, 'Validator Check'] = str(e)
            preserve_previous_problem(old_path, target_path)
            continue

        # process problem skill(s)
        try:
            problem_skills = re.split("\||,", question.iloc[0]["openstax KC"])
            problem_skills = ["_".join(skill.lower().split()).replace("-", "_") for skill in problem_skills]
        except:
            if verbosity:
                print("Problem skills empty for: ", problem_name)
            error_df.at[first_problem_index, 'Validator Check'] = "Problem Skills broken"
            preserve_previous_problem(old_path, target_path)
            continue

        build_root = ""
        try:
            problem_name, path, problem_json_path, build_root = create_problem_build_dir(
                sheet_name, problem_name, default_path, verbosity
            )
        except Exception as e:
            preserve_previous_problem(old_path, target_path)
            error_df.at[first_problem_index, 'Validator Check'] = str(e)
            continue
        step_count = 0 # used for naming steps (first step is a, second is b, etc.)

        # creates debug link from the name of the problem on the first index row of the problem
        debug_df.at[first_problem_index, 'Debug Link'] = debug_platform_template.format(problem_name)
        debug_df.at[first_problem_index, 'Problem ID'] = problem_name

        current_step_name = default_pathway_json_path = ""
        images = False
        image_names = image_df_str = ""
        figure_path = ""
        problem_row = question.iloc[0]
        tutoring = []
        current_subhints = []
        previous_tutor = ""
        previous_images = ""
        hint_dic = {}
        hint_oer = hint_license = ""

        skills_before_build = skills.copy()
        try:
            for index, row in question.iterrows():
                # checks row type
                row_type = row['Row Type'].strip().lower()
                if row_type == "problem":
                    continue
                if row_type == "step":
                    hint_oer = hint_license = "" # reset hint oer and license for each step
                    step_count, current_step_name, tutoring, skills, images, figure_path, default_pathway_json_path, image_df_str = \
                        write_step_json(default_path, problem_name, row, step_count, tutoring, skills, images, 
                        figure_path, default_pathway_json_path, path, verbosity, variabilization, latex, problem_skills, old_path)

                if (row_type == 'hint' or row_type == "scaffold") and type(row['Parent']) != float:
                    images, hint_dic, current_subhints, tutoring, figure_path, image_df_str = \
                        write_subhint_json(row, row_type, current_step_name, current_subhints, hint_oer, hint_license, tutoring, 
                                           previous_tutor, previous_images, images, path, figure_path, hint_dic, verbosity, variabilization, latex, old_path)

                elif row_type == "hint":
                    if type(row["OER src"]) != float and row["OER src"] != "":
                        hint_oer = row["OER src"]
                    if type(row["License"]) != float and row["License"] != "":
                        hint_license = row["License"]
                    images, hint_dic, current_subhints, tutoring, previous_tutor, previous_images, figure_path, image_df_str = \
                        write_hint_json(row, current_step_name, hint_oer, hint_license, tutoring, images, figure_path, path, hint_dic, 
                        verbosity, variabilization, latex, old_path)
                
                elif row_type == "scaffold":
                    if type(row["OER src"]) != float and row["OER src"] != "":
                        hint_oer = row["OER src"]
                    if type(row["License"]) != float and row["License"] != "":
                        hint_license = row["License"]
                    images, hint_dic, current_subhints, tutoring, previous_tutor, previous_images, figure_path, image_df_str = \
                        write_scaffold_json(row, current_step_name, hint_oer, hint_license, tutoring, images, figure_path, path, hint_dic,
                                    verbosity, variabilization, latex, old_path)

                # add md5 checksum to image_df
                debug_df.iloc[index, 3] = image_df_str

            default_pathway_str = create_default_pathway(tutoring)
            with open(default_pathway_json_path, "w", encoding="utf-8") as default_pathway_json_file:
                default_pathway_json_file.write(default_pathway_str)
            figure_path, image_df_str = write_problem_json(problem_row, problem_name, problem_json_path, course_name, sheet_name,
                                                          images, path, figure_path, verbosity, variabilization, latex, old_path, lesson_id)
            commit_problem_build(path, target_path)
            skills_unformatted.extend(problem_skills)
        except Exception as e:
            skills = skills_before_build
            preserve_previous_problem(old_path, target_path)
            error_df.at[first_problem_index, 'Validator Check'] = str(e)
            continue
        finally:
            if build_root and os.path.isdir(build_root):
                shutil.rmtree(build_root)
        
        # add md5 checksum to image_df
        debug_df.iloc[first_problem_index, 3] = image_df_str

    removed_problem_ids = reconcile_lesson_problems(default_path, lesson_id, expected_problem_ids)
    if verbosity and removed_problem_ids:
        print("[{}] Removed stale problems: {}".format(sheet_name, ", ".join(removed_problem_ids)))

    print("[{}] Problems validated and written".format(sheet_name))

    skills_unformatted = ["_".join(skill.lower().split()) for skill in skills_unformatted]

    meta_dict = {}
    if meta:
        for m in df["Meta"]:
            if m and type(m) != float:
                try:
                    key, value = m.split(": ")
                    if value.lower() == "true":
                        meta_dict[key] = True
                    elif value.lower() == "false":
                        meta_dict[key] = False
                    elif value.isnumeric():
                        meta_dict[key] = int(value)
                    else:
                        meta_dict[key] = value
                except ValueError:
                    continue

    # write error checks to content google sheets
    for col in ['Validator Check']:
        if error_df[col].isnull().values.all():
            error_df.at[0, col] = "No errors found"

    error_debug_df = pd.concat([error_df, debug_df], axis=1)
    col = len(df.columns) if not meta else len(df.columns) - 1

    if is_local == "online":
        try:
            set_with_dataframe(worksheet, error_debug_df, col=col)
        except Exception as e:
            print('Fail to write to google sheet. Waiting...')
            print('sheetname:', sheet_name, e)
            time.sleep(40)

    elif is_local == "local":
        empty_col = pd.DataFrame(index=range(len(df)), columns=[''])
        if meta:
            drop = ['Problem ID', 'Lesson ID', 'Image Checksum', 'Meta']
            add = ['Meta']
        else:
            drop = ['Problem ID', 'Lesson ID', 'Image Checksum']
            add = []
        df.replace(0.0, '', inplace=True)
        df.replace('nan', '', inplace=True)
        excel_df = pd.concat([df.drop(columns=drop), empty_col, error_debug_df, df[add]], axis=1)
        with pd.ExcelWriter(spreadsheet_key, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            excel_df.to_excel(writer, sheet_name=source_sheet_name, index=False, na_rep='')


    for e in error_data:
        print("====")
        print('Sheet name:', e[0])
        print('Problem name:', e[1])
        print('Error type:', e[2])
        print()

    print("[{}] Processing (and writing errors) complete".format(sheet_name))

    return list(set(skills_unformatted)), lesson_id, skills, meta_dict


def generate_id():
    shortuuid.set_alphabet("abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQSRTUVWXYZ1234567890")
    raw_id = shortuuid.encode(uuid.uuid4())
    return raw_id[:8] + "-" + raw_id[8:12] + "-" + raw_id[12:]



if __name__ == '__main__':
    # when calling:
    # if stored locally: python3 final.py "local" <filename> <sheet_names>
    # if store on google sheet: python3 final.py online <sheet_key> <sheet_names> <verbosity (true or false)>
    is_local = sys.argv[1]
    sheet_key = sys.argv[2]
    sheet_name = sys.argv[3]
    if sheet_name[:2] == '##':
        latex = 'FALSE'
    else:
        latex = 'TRUE'
    process_sheet(sheet_key, sheet_name, '../OpenStax1', is_local, latex, course_name="", mode="process_sheet")

# if __name__ == '__main__':
#     process_sheet("OpenStax_ Pre-Calculus.xlsx", "2.3 - Modeling with Linear Func", "../OpenStax", "local", "TRUE", course_name="", mode="process_sheet")
