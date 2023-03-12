import os
import sys
import re
import sqlite3
from openpyxl import load_workbook
from openpyxl.styles import Color, Fill
from openpyxl.styles.colors import RGB
import calendar
import pdf_parser
import PySimpleGUI as sg
from datetime import datetime, timedelta
import xlwings as xw
import pandas as pd



LEAVES = {'name': ['RT', 'RTV', 'CT', 'CTV', 'CTS', 'K', 'TZT', '?']}
DF_LEAVES = pd.DataFrame(LEAVES)
# One letter ahead because once column A is deleted, everything move to the left
MONTH_COLUMN = {'January': 'B', 'February': 'D', 'March': 'F', 'April': 'H',
                'May': 'J', 'June': 'L', 'July': 'N', 'August': 'P',
                'September': 'R', 'October': 'T', 'November': 'V', 'December': 'X'}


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
        [sg.Text('Veuillez insérer le numéro U. Veuillez séparer les valeurs par une ,')],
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


def newest_month(con, date, u_name, fiori):
    """
    Return newest data for a given month
    :option con: SQLite3 Connection
    :option date: datetime
    :option u_name: str
    :option new_fiori: DataFrame with corrected values
    :type new_fiori: DataFrame
    """
    last_day = calendar.monthrange(date.year, date.month)
    end = date.replace(day=last_day[1])
    month_txt = date.strftime('%B')
    column = MONTH_COLUMN[month_txt]
    query = f"""SELECT Leave.date AS '{month_txt}', Leave.name AS name
        FROM Leave
        JOIN Mecano ON Leave.mecano_id = Mecano.id
        WHERE Mecano.u_name = :u_name
            AND Leave.date >= :date.strftime('%Y-%m-%d')}'
            AND Leave.date <= '{end.strftime('%Y-%m-%d')}'
            AND Leave.inserted_at = (SELECT MAX(Leave.inserted_at) FROM Leave)
        """
    params = {'u_name': u_name,
              'start_date': date,
              'end_date': end}
    df = pd.read_sql(query, con, parse_dates=month_txt, params=params)
    date_idx = pd.date_range(start=date, end=end, freq='D')
    date_idx = pd.Series(date_idx, name=month_txt)
    weekends = date_idx.dt.weekday.isin([5, 6])
    weekends.name = 'weekend'
    date_idx = pd.concat([date_idx, weekends], axis=1)
    full_df = pd.merge(date_idx, df, how='left')
    # Replace old data from DB with correct one from PSN
    right = fiori[(fiori.index >= date) & (fiori.index <= end)]
    right.reset_index(inplace=True)
    if len(right):
        full_df['name'] = right[1]

    # Add empty values to align all sum
    if end.day < 31:
        last = date_idx[month_txt].iloc[-1].day
        rows = full_df.reindex(range(last, 31))
        full_df = pd.concat([full_df, rows])

    full_df[month_txt] = full_df[month_txt].dt.strftime('%d')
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
        breakpoint()
        #sheet.range(f'{month}{i+3}').color = (255, 254, 158)
        sheet[f"{month}{i+3}"].fill = Fill(fill_type="solid")


def together(u_name, con, year, fiori):
    """
    Concatenate all dataframe together
    :option u_name: str
    :option con:
    :option year: int
    :option fiori: DataFrame with all data from fiori
    :type fiori: DataFrame
    return a list with DataFrame
    """
    all_df = [newest_month(con, datetime(year, i, 1), u_name, fiori) for i in range(1, 13)]
    return all_df


def sum_values(sheet):
    """
    Sum of each leaves
    :option sheet: xlwings.main.Sheet
    """
    sheet.range('Y1').value = 'Total'
    for i in range(0, len(DF_LEAVES)):
        # Sum start from line 34
        value_range = f'=SUM(B{34+i}:X{34+i})'
        sheet.range(f'Y{34+i}').value = value_range

    sheet.range('Z1').value = '=SUM(Y34:Y37)'


def add_border(sheet):
    """
    Separate months with borders
    :option sheet: sheet
    :type sheet: xlwings.main.Sheet object
    """
    for i in MONTH_COLUMN.values():
        # sheet.range(f'{i}2:{i}33').api.Borders(xw.constants.BordersIndex.xlEdgeRight).Weight = 2
        sheet.range(f'{i}2:{i}33').border(right=Side(border_style='medium'))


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
    from_month = MONTH_COLUMN[start_date.strftime('%B')]
    until_month = MONTH_COLUMN[end_date.strftime('%B')]
    position_end = ord(until_month)-2
    until = chr(position_end)
    if from_month == 'B':
        start = 'A'
    else:
        position_start = ord(from_month)-2
        start = chr(position_start)

    #sheet.range(f'{start}2:{until}33').api.Interior.Pattern = xw.constants.Pattern.xlPatternLightUp
    sheet.range(f'{start}2:{until}33').api.Interior.Pattern = 'solid'


def calculate_values(sheet):
    """
    Insert formula on each cell
    :option sheet: Sheet file
    :type sheet: xlwings.main.Sheet
    """
    for index, name in enumerate(LEAVES['name']):
        for pos in MONTH_COLUMN.values():
            #sheet.range(f'{pos}{34+index}').formula2 = f'=SUM(LEN({pos}3:{pos}33)-LEN(SUBSTITUTE({pos}3:{pos}33, "{name}", "")))/LEN("{name}")'
            sheet[f'{pos}{34+index}'] = f'=SUM(LEN({pos}3:{pos}33)-LEN(SUBSTITUTE({pos}3:{pos}33, "{name}", "")))/LEN("{name}")'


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
    if psn:
        psn_filename = psn_u_filename(u_name)
    else:
        psn_filename = None

    query = f"""SELECT first_name, first_name, last_name,
    u_name, Group_name.name AS mecano_group,
    Group_name.leaves, Depot.name AS Depot
    FROM Mecano
    JOIN Depot ON Group_name.depot_id = Depot.id
    JOIN Group_name on Mecano.group_name_id = Group_name.id
    WHERE u_name='{u_name}'"""
    header = pd.read_sql(query, con)
    header[date] = date.year
    if psn_filename and psn:
        fiori = pdf_parser.extract_raw_text(psn_filename)
        start_PSN, end_PSN = pdf_parser.date_range(fiori)
        fiori = pdf_parser.keep_date(fiori, start_PSN, end_PSN)
        fiori = pdf_parser.convert_to_pd(fiori)
        date_range = f"Données PSN du {start_PSN.strftime('%d.%m.%Y')} au {end_PSN.strftime('%d.%m.%Y')}"
        header['fiori'] = date_range
    else:
        end_PSN = date.replace(day=1, month=1)
        fiori = pd.DataFrame()

    file_name = f'{u_name}-{date.month}-{date.year}.xlsx'
    file_path = os.path.join(path, file_name)
    header.to_excel(file_path, index=False, header=False)
    all_df = together(u_name, con, date.year, fiori)
    #wb = xw.Book(file_path)
    wb = load_workbook(filename=file_path)
    #sheet = wb.sheets.active
    sheet = wb.active
    for df in all_df:
        colorize_weekend(df, sheet)

    all_df = pd.concat(all_df, axis=1)
    all_df.drop(columns='weekend', inplace=True)
    sheet.range('A2').value = all_df
    sheet.range('A34').value = DF_LEAVES['name']
    sheet.range('A:A').api.Delete()
    sheet.range('A34').api.Delete()  # Delete name
    sum_values(sheet)
    sheet.range('A34:X34').api.Borders(xw.constants.BordersIndex.xlEdgeTop).Weight = 2
    # Freeze
    active_window = wb.app.api.ActiveWindow
    active_window.SplitRow = 2
    active_window.FreezePanes = True
    sheet.range('AA34').value = DF_LEAVES['name']
    sheet.range('AA:AA').api.Delete()
    sheet.range('AA34').api.Delete()
    if date.month > 1 and end_PSN.month+1 != date.month or date.month > 1 and not len(fiori):
        stripe_past(end_PSN, date, sheet)

    add_border(sheet)
    calculate_values(sheet)
    sheet.autofit()
    wb.save()
    app = xw.apps.active
    app.quit()


if __name__ == '__main__':
    db_name = check_db()
    con = sqlite3.connect(db_name)
    age_db(db_name)
    values = retrieve_u()
    for i in values:
        to_excel(i, '.', con, True)
