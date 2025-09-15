import glob
import pandas as pd

################ UTIL FUNCTIONS ######################
def list_to_dict(keys, values):
    return dict(zip(keys, values))

def get_positions(rows=[], columns=[], manual_add_before=[], manual_add_after=[], manual_remove=[], exclude_rows=[], exclude_columns=[], offset=0):
    positions = []

    for row_column in manual_add_before:
        positions.append(row_column)

    for column in columns:
        if column in exclude_columns:
            continue
        for row in rows:
            if row in exclude_rows:
                continue
            target = (row, column)
            positions.append(target)

    for row_column in manual_add_after:
        positions.append(row_column)

    for row_column in manual_remove:
        positions.remove(row_column)

    for _ in range(offset):
        positions.pop()
    return positions

def get_positions_values(key_df, positions):
    values = []
    for position in positions:
        values.append(key_df.iloc[position[0], position[1]])
    return values

def grade(submission_df, answer_keys, decimals_round):
    answers = []
    answers_result = []
    
    for index, key in enumerate(answer_keys):
        try:
            if (type(answer_keys[key]) is str):
                answers.append(submission_df.iloc[key])
                answers_result.append(0)
            elif submission_df.iloc[key] == None or pd.isna(submission_df.iloc[key]):
                answers_result.append(0)
                answers.append(submission_df.iloc[key])
            elif (type(submission_df.iloc[key]) is str):
                if str(submission_df.iloc[key]).rstrip().lower() == str(answer_keys[key]).rstrip().lower():
                    answers_result.append(1)
                else: answers_result.append(0)
                answers.append(submission_df.iloc[key])
            else:
                try:     
                    if round(submission_df.iloc[key], decimals_round) == round(answer_keys[key], decimals_round):
                        answers_result.append(1)
                    else: answers_result.append(0)

                    answers.append(submission_df.iloc[key])
                # if student answer's file has more rows than the answer key's file -> out of alignment
                except IndexError:
                    answers_result.append(0)
                    answers.append('ERROR')
                # if student answer cells are a different type than the answer key cells -> out of alignment
                except TypeError:
                    answers_result.append(0)
                    answers.append('ERROR')
        # if student answer's file has more rows than the answer key's file -> out of alignment
        except IndexError:
            answers_result.append(0)
            answers.append('ERROR')
        # if student answer cells are a different type than the answer key cells -> out of alignment
        except TypeError:
            answers_result.append(0)
            answers.append('ERROR')
    
    return answers, answers_result


##################################################################
### SHOULD ONLY CHANGE THIS PORTION FOR SUBSEQUENT ASSIGNMENT ###

################# INITIAL FILEPATHS SETUP ####################
base_path = 'c:/Users/andan/OneDrive/Desktop/ms/GRA/Fall_2025/AAPL/'
target_folder = 'Zip File for An'
target_output_file = 'AAPL_Grading_test.xlsx'

submissions = glob.glob(base_path + target_folder + "/*.xlsx")

################## SET UP THE ANSWER KEYS #####################
answer_key_file = 'AAPL/APPL - CS and WC Ratios -HOMEWORK Key.xlsx'

sheets = [
    {
        'sheet_name': 'Consolidated  Income Statement',
        'rows': list(range(9,27)),
        'columns': [4,6],
        'manual_add_before': [],
        'manual_add_after': [],
        'manual_remove': [],
        'exclude_rows': [18],
        'exclude_columns': [],
        'offset': 0
    },
    {
        'sheet_name': 'Consolidated  Income Statement',
        'rows': list(range(8,13)),
        'columns': [14,15],
        'manual_add_before': [],
        'manual_add_after': [],
        'manual_remove': [],
        'exclude_rows': [],
        'exclude_columns': [],
        'offset': 0
    },
    {
        'sheet_name': 'Consolidated  Income Statement',
        'rows': list(range(25,34)),
        'columns': [9,10],
        'manual_add_before': [],
        'manual_add_after': [],
        'manual_remove': [],
        'exclude_rows': [28,29,30],
        'exclude_columns': [],
        'offset': 0
    },
    {
        'sheet_name': 'CONSOLIDATED BALANCE SHEETS',
        'rows': list(range(4,38)),
        'columns': [2,4],
        'manual_add_before': [],
        'manual_add_after': [],
        'manual_remove': [],
        'exclude_rows': [11,17,24,29,32],
        'exclude_columns': [],
        'offset': 0
    },
    {
        'sheet_name': 'CONSOLIDATED BALANCE SHEETS',
        'rows': [40,41,42],
        'columns': [1,3],
        'manual_add_before': [],
        'manual_add_after': [],
        'manual_remove': [],
        'exclude_rows': [],
        'exclude_columns': [],
        'offset': 0
    }
]

# blacklists = ['Sami Khimani']
### SHOULD ONLY CHANGE THIS PORTION FOR SUBSEQUENT ASSIGNMENT ###
#################################################################


key_df = []

for sheet in sheets:
    sheet_key_df = pd.read_excel(answer_key_file, sheet_name=sheet['sheet_name'], header=None)
    sheet_positions = get_positions(
        rows=sheet['rows'], 
        columns=sheet['columns'], 
        manual_add_before=sheet['manual_add_before'],
        manual_add_after=sheet['manual_add_after'],
        manual_remove=sheet['manual_remove'],
        exclude_rows=sheet['exclude_rows'], 
        offset=sheet['offset'])
    sheet_positions_values = get_positions_values(key_df=sheet_key_df, positions=sheet_positions)
    sheet_keys = list_to_dict(sheet_positions, sheet_positions_values)
    key_df.append(sheet_keys)

### only need to change the rows and columns of positions for subsequent homework keys ###
sheet_to_key_mapping = list_to_dict([f"{i}_{sheet['sheet_name']}" for i,sheet in enumerate(sheets)], key_df)

grading_df = pd.DataFrame()
answer_df = pd.DataFrame()

############ GRADING ##################

for sheet_dict, key in sheet_to_key_mapping.items():
    sheet = sheet_dict.split('_')[1]
    max = len(key)
    final_grade = 0
    base = ['Kimberly', 'Kraft', max, max] 
    all_answers = base + list(key.values())
    all_grading = base + [1 for _ in list(key.values())]
    
    answer_row_df = pd.DataFrame([all_answers])
    answer_df = pd.concat([answer_df, answer_row_df], ignore_index=True)

    grading_row_df = pd.DataFrame([all_grading])
    grading_df = pd.concat([grading_df, grading_row_df], ignore_index=True)

    for file in submissions:
        submission_df = pd.DataFrame()
        name = file.split(' - ')[1]
        first_name = name.split(' ', 1)[0]
        last_name = name.split(' ', 1)[1]
        print(name)
        print(sheet)
        final_answers = []
        final_answers_result = []

        submission_df = pd.read_excel(file, sheet_name=sheet, header=None)
        answers, answers_result = grade(submission_df=submission_df, answer_keys=key, decimals_round=4)
        final_answers += answers
        final_answers_result += answers_result

        correct = sum(final_answers_result)
        formatted_final_answers = [first_name, last_name, max, correct] + final_answers
        formatted_final_answers_result = [first_name, last_name, max, correct] + final_answers_result

        answers_row_df = pd.DataFrame([formatted_final_answers])
        answers_result_row_df = pd.DataFrame([formatted_final_answers_result])

        answer_df = pd.concat([answer_df, answers_row_df], ignore_index=True)
        grading_df = pd.concat([grading_df, answers_result_row_df], ignore_index=True)

# # ##################### OUTPUT THE RESULT ###############################

writer = pd.ExcelWriter(base_path + target_output_file)

grading_df.to_excel(writer, sheet_name='Grading')
answer_df.to_excel(writer, sheet_name='Answer')
writer.close()

# # grading_df.to_csv(base_path + '/' + section_002_grading, encoding='utf-8', index=False)
# # grading_df.to_csv(base_path + '/' + section_006_grading, encoding='utf-8', index=False)

