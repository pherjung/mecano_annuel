import os
import sys
import re
import sqlite3
import calendar
import pdf_parser
import PySimpleGUI as sg
from datetime import datetime, timedelta
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Border, Side, PatternFill, Font
from openpyxl.utils.dataframe import dataframe_to_rows



LEAVES = {'name': ['RT', 'RTV', 'CT', 'CTV', 'CTS', 'K', 'TZT', 'TrP', '?', 'F']}
DF_LEAVES = pd.DataFrame(LEAVES)
# Sum start after line 34
SUM = 34
PATTERN = PatternFill(fill_type='solid', start_color='00FFFF00', end_color='00FFFF00')
MONTH_COLUMN = {'January': 'A', 'February': 'C', 'March': 'E', 'April': 'G',
                'May': 'I', 'June': 'K', 'July': 'M', 'August': 'O',
                'September': 'Q', 'October': 'S', 'November': 'U', 'December': 'W'}


def check_db():
    """
    Check if a database is present
    """
    name = 'zeitManagement.db'
    directory = os.path.dirname(sys.executable)
    files = os.listdir(directory)
    r = re.compile(r'.*\.db')
    r_files = list(filter(r.match, files))
    if name not in files and not r_files:
        sg.popup(f'Aucune base de données trouvée dans le dossier {directory}')
        sys.exit()

    if len(r_files) > 1:
        sg.popup("Plusieurs base de données trouvés. Veuillez n'en garder qu'une")
        sys.exit()

    if r_files[0] != name:
        name = r_files[0]
        if 'zeitManagement.db' in files:
            sg.popup("Plusieurs base de données trouvés. Veuillez n'en garder qu'une")
            sys.exit()

    return os.path.join(directory, name)


def age_db(db_name):
    """
    Check if the database is current
    :option db_name: str
    """
    now = datetime.now()
    directory = os.path.dirname(sys.executable)
    db = os.path.join(directory, db_name)
    con = sqlite3.connect(db)
    cur = con.cursor()
    cur.execute('SELECT MAX(inserted_at) FROM Leave')
    newest = cur.fetchone()
    date = datetime.strptime(newest[0], '%Y-%m-%d %H:%M:%S.%f')
    con.close()
    if date.month != now.month:
        value = sg.popup_yes_no(f'Les données ne concordent pas. Les dernières données stockées datent du {date.date()}. Continuer ?')
        if value == 'Non' or value is None:
            sys.exit()


def retrieve_u():
    """
    Ask user for username
    """
    layout = [
        [sg.Text('Veuillez insérer un ou plusieurs numéros U. Veuillez séparer les valeurs par une ,')],
        [sg.Text('Par exemple : ')],
        [sg.Text('U231211, U121211')],
        [sg.InputText(focus=True)],
        [sg.Button('Valider')]
    ]
    window = sg.Window('zeitManagement', layout)
    events, values = window.read()
    while True:
        if events == sg.WIN_CLOSED:
            sys.exit()
        if values:
            break
    window.close()
    values_raw = values[0]
    values_raw = values_raw.split(',')
    u_names = list()
    for index, user in enumerate(values_raw):
        user = user.lstrip()
        user = user.strip()
        u_names.append(user.capitalize())

    return u_names


def psn_u_filename(u_name):
    """
    Pick up the right Fiori PDF
    :option u_name: username
    :type u_name: str
    return full path to the PDF file
    """
    pdf = sg.popup_get_file(f"Sélectionnez le PDF pour {u_name} (facultatif)")
    return pdf


def df_year(con, date, u_name):
    """
    Return a DataFrame from January to December
    :option con: SQLite3 Connection
    :option date: datetime with current year
    :type date: DateTime
    :option u_name: Username
    :type u_name: str
    """
    end = date.replace(month=12, day=31)
    query = f"""SELECT Leave.date AS date, Leave.name AS name
        FROM Leave
        JOIN Mecano ON Leave.mecano_id = Mecano.id
        WHERE Mecano.u_name = :u_name
            AND Leave.date >= :start_date
            AND Leave.date <= :end_date
        """
    params = {'u_name': u_name,
              'start_date': date,
              'end_date': end}
    df = pd.read_sql(query, con, parse_dates='date', params=params)
    return df



def newest_month(df, year, month, fiori):
    """
    Return merged DataFrame for a given month
    :option df: DataFrame fetched from DataBase
    :type df: DataFrame
    :option year: current year
    :type year: int
    :option month: wished month
    :type month: int
    :option new_fiori: DataFrame with corrected values
    :type new_fiori: DataFrame
    """
    last_day = calendar.monthrange(year, month)
    start = datetime(year, month, 1)
    end = start.replace(day=last_day[1])
    month_txt = start.strftime('%B')
    df_db = df[(df['date'] >= start) & (df['date'] <= end)].copy()
    df_db.rename(columns={'date': month_txt}, inplace=True)
    date_idx = pd.date_range(start=start, end=end, freq='D')
    date_idx = pd.Series(date_idx, name=month_txt)
    weekends = date_idx.dt.weekday.isin([5, 6])
    weekends.name = 'weekend'
    date_idx = pd.concat([date_idx, weekends], axis=1)
    column = MONTH_COLUMN[month_txt]
    full_df = pd.merge(date_idx, df_db, how='left')
    full_df[month_txt] = full_df[month_txt].dt.strftime('%d')
    full_df[month_txt] = full_df[month_txt].astype(int)
    # Replace old data from DB with correct one from PSN
    right = fiori[(fiori.index >= start) & (fiori.index <= end)]
    right.reset_index(inplace=True)
    if len(right):
        full_df['name'] = right[1]

    # Add empty values to align all sum
    if end.day < 31:
        last = date_idx[month_txt].iloc[-1].day
        rows = full_df.reindex(range(last, 31))
        full_df = pd.concat([full_df, rows])

    full_df.reset_index(drop=True, inplace=True)
    return full_df


def colorize_weekend(dataframe, sheet):
    """
    Colorize the background of each weekend
    :option dataframe: DataFrame
    :option sheet: xlwings.main.Sheet
    """
    month_name = dataframe.columns[0]
    month = MONTH_COLUMN[month_name]
    index = dataframe.loc[dataframe['weekend'] == True].index.to_list()
    for i in index:
        rg = sheet[f'{month}{i+4}']
        rg.fill = PATTERN


def together(df_db, year, fiori):
    """
    Concatenate all dataframe together
    :option df_db: DataFrame with all data from current year from db
    :type df_db: DataFrame
    :option year: current year
    :type year: int
    :option fiori: DataFrame with all data from fiori
    :type fiori: DataFrame
    return a list with DataFrame
    """
    all_df = [newest_month(df_db, year, month, fiori) for month in range(1, 13)]
    return all_df


def sum_values(sheet):
    """
    Sum of each leaves
    :option sheet: xlwings.main.Sheet
    """
    sheet['Y1'].value = 'Total'
    for i in range(0, len(DF_LEAVES)):
        value_range = f'=SUM(B{SUM+i+1}:X{SUM+i+1})'
        sheet[f'Y{SUM+i+1}'].value = value_range

    # Keep only CT* and RT*
    sheet['Y2'].value = f'=SUM(Y{SUM+1}:Y{SUM+4})'


def add_border(sheet):
    """
    Separate months with borders
    :option sheet: sheet
    :type sheet: xlwings.main.Sheet object
    """
    border = Border(right=Side(border_style='thin', color='00000000'))
    for i in MONTH_COLUMN.values():
        nb = ord(i)+1
        pos = chr(nb)
        row = sheet[f'{pos}3:{pos}{SUM}']
        for a in row:
            a[0].border = border


def stripe_past(start_date, end_date, sheet):
    """
    Stripe past month
    :option start_date: last date from PSN
    :type start_date: datetime object
    :option end_date: current date
    :type date: datetime object
    :option sheet: sheet
    :type sheet: xwings.main.Sheet object
    """
    pattern = PatternFill(fill_type='lightUp')
    from_month = MONTH_COLUMN[start_date.strftime('%B')]
    until_month = MONTH_COLUMN[end_date.strftime('%B')]
    position_end = ord(until_month)-1
    until = chr(position_end)
    if from_month == 'A':
        start = 'A'
    else:
        position_start = ord(from_month)
        start = chr(position_start)
    striped_range = sheet[f'{start}3:{until}{SUM}']
    for u in striped_range:
        for a in u:
            a.fill = pattern


def calculate_values(sheet):
    """
    Insert formula on each cell
    :option sheet: Sheet file
    :type sheet: xlwings.main.Sheet
    """
    for index, name in enumerate(LEAVES['name']):
        for letter in MONTH_COLUMN.values():
            numb = ord(letter)+1
            pos = chr(numb)
            sheet[f'{pos}{SUM+1+index}'].value = f'=COUNTIF({pos}4:{pos}{SUM}, "{name}")'


def to_excel(u_name, path, con, psn):
    """
    Export all data to an excel file
    :option u_name: username
    :type u_name: str
    :option path: Full path where to store the file
    :type path: str
    :option con: sqlite3 connection
    :option PSN: Ask for a PSN
    :type PSN: boolean
    """
    date = datetime.now()
    QUERY = 'SELECT first_name || " " || last_name AS value FROM Mecano WHERE u_name=:user'
    if psn:
        value = {'user': u_name}
        full_name = pd.read_sql(QUERY, con, params=value)
        user = f'{full_name.loc[0].value} - {u_name}'
        psn_filename = psn_u_filename(user)
    else:
        psn_filename = None

    query = f"""SELECT first_name as Prénom, last_name as Nom,
    u_name as U, Group_name.name AS Groupe,
    Group_name.leaves AS Congé, Depot.name AS Dépôt
    FROM Mecano
    JOIN Depot ON Group_name.depot_id = Depot.id
    JOIN Group_name on Mecano.group_name_id = Group_name.id
    WHERE u_name='{u_name}'"""
    header = pd.read_sql(query, con)
    header['Généré :'] = date.strftime('%d.%m.%Y')
    trp_fiori = False
    if psn_filename and psn:
        fiori = pdf_parser.extract_raw_text(psn_filename)
        start_PSN, end_PSN = pdf_parser.date_range(fiori)
        fiori = pdf_parser.keep_date(fiori, start_PSN, end_PSN)
        fiori = pdf_parser.convert_to_pd(fiori)
        trp_fiori = fiori[fiori[1] == 'TrP'].size
        date_range = f"Données PSN du {start_PSN.strftime('%d.%m.%Y')} au {end_PSN.strftime('%d.%m.%Y')}"
        end_PSN = end_PSN + timedelta(days=1)
        header['fiori'] = date_range
        year = start_PSN.year
    else:
        start_PSN = date.replace(day=1, month=1)
        end_PSN = date.replace(day=1, month=1)
        fiori = pd.DataFrame()
        year = date.year

    l_name = header.iloc[0]['Nom']
    f_name = header.iloc[0]['Prénom']
    file_name = f'{l_name}_{f_name}-{date.month}-{date.year}.xlsx'
    file_path = os.path.join(path, file_name)
    header.to_excel(file_path, index=False)
    df_db = df_year(con, datetime(year, 1, 1), u_name)
    trp_db = df_db[df_db['name'] == 'TrP'].size
    all_df = together(df_db, year, fiori)
    wb = load_workbook(filename=file_path)
    sheet = wb.active
    concated_df = pd.concat(all_df, axis=1)
    concated_df.drop(columns='weekend', inplace=True)
    for d in dataframe_to_rows(concated_df, index=False, header=True):
        sheet.append(d)

    index = 1
    for a in dataframe_to_rows(DF_LEAVES, index=False, header=False):
        value = [a][0][0]
        sheet[f'A{SUM+index}'].value = value
        sheet[f'Z{SUM+index}'].value = value
        index += 1

    sum_values(sheet)
    array = sheet[f'A{SUM+1}:X{SUM+1}']
    border = Border(top=Side(border_style='thin', color='00000000'))
    for e in array[0]:
        e.border = border

    # Freeze
    freeze = sheet['A4']
    sheet.freeze_panes = freeze
    # Strip past month if necessary
    if start_PSN.year == date.year:
        if date.month > 1 and end_PSN.month != date.month or date.month > 1 and end_PSN.month == 1:
            stripe_past(end_PSN, date, sheet)

    for df in all_df:
        colorize_weekend(df, sheet)

    add_border(sheet)
    calculate_values(sheet)
    if trp_db or trp_fiori:
        sheet['I1'].value = 'Attention TrP affiché comme CT'
        sheet['I1'].font = Font(bold=True)

    sheet.page_setup.orientation = sheet.ORIENTATION_LANDSCAPE
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.blackAndWhite = False
    wb.save(file_path)


if __name__ == '__main__':
    db_name = check_db()
    con = sqlite3.connect(db_name)
    age_db(db_name)
    values = retrieve_u()
    for i in values:
        to_excel(i, '.', con, True)

    con.close()
