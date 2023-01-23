import calendar
from datetime import datetime, timedelta
import xlwings as xw
import pandas as pd



LEAVES = {'name': ['RT', 'RTV', 'CT', 'CTV', 'CTS', 'K', 'TZT']}
DF_LEAVES = pd.DataFrame(LEAVES)
MONTH_COLUMN = {'January': 'B', 'February': 'D', 'March': 'F', 'April': 'H',
                'May': 'J', 'June': 'L', 'July': 'N', 'August': 'P',
                'September': 'R', 'October': 'T', 'November': 'V', 'December': 'X'}



def values(row):
    """
    Write formula counting amount of leaves
    :option row:
    """
    column = row.index[0]
    leave_name = row['leaves']
    return f'=SUM(LEN(INDIRECT("{column}3:{column}33"))-LEN(SUBSTITUTE(INDIRECT("{column}3:{column}33"), "{leave_name}", "")))/LEN("{leave_name}")'


def newest_month(con, date, u_name):
    """
    Return newest data for a given month
    :option con: SQLite3 Connection
    :option date: datetime
    :option u_name: str
    """
    last_day = calendar.monthrange(date.year, date.month)
    end = date.replace(day=last_day[1])
    month_txt = date.strftime('%B')
    column = MONTH_COLUMN[month_txt]
    # Doesn't work because of Excel
    #sum_leave = DF_LEAVES.rename(columns={'name': column})
    sum_leave = DF_LEAVES.rename(columns={'name': 'leaves'})
    query = f"""SELECT Leave.date AS '{month_txt}', Leave.name AS name
        FROM Leave
        JOIN Mecano ON Leave.mecano_id = Mecano.id
        WHERE Mecano.u_name = '{u_name}'
            AND Leave.date >= '{date.strftime('%Y-%m-%d')}'
            AND Leave.date <= '{end.strftime('%Y-%m-%d')}'
            AND Leave.inserted_at = (SELECT MAX(Leave.inserted_at) FROM Leave)
        """
    df = pd.read_sql(query, con, parse_dates=month_txt)
    # Doesn't work because of Excel
    #sum_leave['values'] = sum_leave.apply(values, axis=1)
    # sum_leave.drop(columns=column, inplace=True)
    sum_leave = df.groupby('name').size()
    sum_leave = sum_leave.reset_index()
    sum_leave = DF_LEAVES.merge(sum_leave, how='outer')
    #sum_leave.drop(columns='leaves', inplace=True)
    sum_leave.drop(columns='name', inplace=True)
    sum_leave.rename(columns={0: 'name'}, inplace=True)
    date_idx = pd.date_range(start=date, end=end, freq='D')
    date_idx = pd.Series(date_idx, name=month_txt)
    weekends = date_idx.dt.weekday.isin([5, 6])
    weekends.name = 'weekend'
    date_idx = pd.concat([date_idx, weekends], axis=1)
    full_df = pd.merge(date_idx, df, how='left')
    # Add empty values to align all sum
    if end.day < 31:
        last = date_idx[month_txt].iloc[-1].day
        rows = full_df.reindex(range(last, 31))
        full_df = pd.concat([full_df, rows])

    full_df[month_txt] = full_df[month_txt].dt.strftime('%d')
    full_df = pd.concat([full_df, sum_leave])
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
        sheet.range(f'{month}{i+3}').color = (255, 254, 158)


def together(u_name, con, year):
    """
    Concatenate all dataframe together
    :option u_name: str
    :option con:
    :option year: int
    """
    all_df = [newest_month(con, datetime(year, i, 1), u_name) for i in range(1, 13)]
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


def to_excel(u_name, con):
    date = datetime.now()
    query = f"SELECT first_name, last_name, u_name FROM Mecano WHERE u_name='{u_name}'"
    header = pd.read_sql(query, con)
    header[date] = date.year
    file_name = f'{u_name}-{date.month}-{date.year}.xlsx'
    header.to_excel(file_name, index=False, header=False)
    all_df = together(u_name, con, date.year)
    wb = xw.Book(file_name)
    sheet = wb.sheets.active
    for df in all_df:
        colorize_weekend(df, sheet)

    all_df = pd.concat(all_df, axis=1)
    all_df.drop(columns='weekend', inplace=True)
    sheet.range('A2').value = all_df
    sheet.range('A34').value = DF_LEAVES['name']
    sheet.range('A:A').api.Delete()
    sheet.range('A34').api.Delete()  # Delete name
    all_df.to_excel(f'{u_name}.xlsx', index=False)
    sum_values(sheet)
    sheet.range('A34:X34').api.Borders(xw.constants.BordersIndex.xlEdgeTop).Weight = 2
    # Freeze
    active_window = wb.app.api.ActiveWindow
    active_window.SplitRow = 2
    active_window.FreezePanes = True
    sheet.range('AA34').value = DF_LEAVES['name']
    sheet.range('AA:AA').api.Delete()
    sheet.range('AA34').api.Delete()
    wb.save()
