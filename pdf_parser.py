import re
import sys
from datetime import datetime, timedelta
from PyPDF2 import PdfReader
import pandas as pd


def extract_raw_text(filename):
    """
    Extract all the text of a given PDF file
    :option filename: PDF file name
    :type filename: str
    return a list
    """
    reader = PdfReader(filename)
    text = str()
    for page in reader.pages:
        text += page.extract_text()
        text += '\n'

    text = text.split('\n')
    return text


def return_datetime(date_range):
    """
    Convert a date range
    :option date_range: List with str
    :type date_range: list
    return 2 datetime
    """
    pattern_range = '^Période traitée du'
    date_range = re.split(pattern_range, date_range)[1]
    date_range = date_range.replace(' ', '')
    date_range = date_range.split('au')
    date_range[0] = datetime.strptime(date_range[0], '%d.%m.%Y')
    date_range[1] = datetime.strptime(date_range[1], '%d.%m.%Y')
    return date_range


def date_range(text):
    """
    Find out the date range from the PDF file
    :option text: All extracted text
    :type text: list with strings
    return 2 datetime
    """
    pattern_range = '^Période traitée du'
    full_range = []
    for line in text:
        if re.match(pattern_range, line):
            full_range.append(line)

    # Keep only first and last item of full_range
    if len(full_range) > 1:
        first_range = return_datetime(full_range[0])
        last_range = return_datetime(full_range[-1])
        full_range = [first_range[0], last_range[1]]
    else:
        full_range = return_datetime(full_range[0])

    return full_range[0], full_range[1]



def keep_date(text, start_date, end_date):
    """
    Keep only lines with a date
    :option text: All extracted text
    :option start_date: Full date to start to
    :type start_date: datetime
    :option end_date: Full date to end to
    :type end_date: datetime
    :type text: list with strings
    return a list
    """
    end_date += timedelta(days=1)
    pattern_date = '^\d{2} '
    filtered = []
    for line in text:
        if (re.match(pattern_date, line)):
            if len(line) > 30:
                line = line.replace('Jour de repos', 'RT')
                line = line.replace('Jour de compensation', 'CT')
                line = line.replace('Maladie', 'K')
                line = line.replace('Jour libre temps par', 'TZT')
                line = line.replace("Comp. CTS", 'CTS')
            
            line = re.sub(pattern_date, start_date.strftime('%Y-%m-%d'), line)
            line = line.split(' ')
            filtered.append(line)
            start_date += timedelta(days=1)

    if start_date != end_date:
        print('There is an error with my code')
    
    return filtered
    

def convert_to_pd(data):
    """
    Convert the list to a dataframe
    :option data: list
    :type data: list
    return a DataFrame
    """
    WEEK = ('Lu', 'Ma', 'Me', 'Je', 'Ve', 'Sa', 'Di')
    df = pd.DataFrame(data)
    df = df[[0, 1]]
    df[0] = pd.to_datetime(df[0])
    df.set_index(0, inplace=True)
    # Remove week name
    df[1].loc[df[1].isin(WEEK)] = None
    return df


def return_data(filename):
    """
    Return a full working dataframe with all necessary data
    :option filename: Filename where data are stored
    :type filename: str
    return a DataFrame
    """
    raw_data = extract_raw_text(filename)
    start_date, end_date = date_range(raw_data)
    raw_data = keep_date(raw_data, start_date, end_date)
    return convert_to_pd(raw_data)

