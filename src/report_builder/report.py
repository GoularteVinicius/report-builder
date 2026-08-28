# forked from https://github.com/GoularteVinicius/BacterialGenomeComparison/blob/main/code/ReportTables2.py
# Original author: GoularteVinicius from a project for exporting reports to Excel

import re
from datetime import datetime
import os
from pathlib import Path

import pandas as pd

SETTABLE_METADATA_FIELDS = (
    'project_name',
    'project_code',
    'client_sponsor',
    'author',
    'data_provider',
    'version',
)
METADATA_FIELDS = SETTABLE_METADATA_FIELDS + ('execution_date',)

def _sanitize_filename_part(value):
    if value is None:
        return None
    text = str(value).strip()
    text = re.sub(r'[<>:"/\\|?*]+', '_', text)
    text = re.sub(r'\s+', '_', text)
    text = re.sub(r'_+', '_', text).strip('._')
    return text or None


class Report:
    """
    
    A class used to represent a Report

    ...

    Attributes
    ----------
    report : dict
        a dictionary to store the tables and their titles for each sheet
    metadata : dict
        project metadata (name, code, client, author, data provider, version, execution date)
    filename : str
        output Excel path derived from client, project name, and version
    writer : pandas.ExcelWriter
        XlsxWriter-backed writer opened when the report is created

    Methods
    -------
    set_metadata(**fields):
        Sets or updates project metadata fields.
    add_to_report(sheet, table, table_title):
        Adds a table to the report under the specified sheet with the given title.
    write_report(title_format):
        Writes all tables and metadata, then closes the Excel file.
    write_contents(worksheet, toc_entries, title_format):
        Fills the Contents sheet with table numbers, titles, and links.
    write_sheet(list_of_dfs, table_titles, sheet_name, title_format, include_sheet_name, sheet_index):
        Writes data from a list of dataframes to an Excel file using XlsxWriter.

        Made by: github.com/GoularteVinicius
    """

    def __init__(
        self,
        project_name=None,
        project_code=None,
        client_sponsor=None,
        author=None,
        data_provider=None,
        version=None,
        output_dir='.',
    ):
        """
        Constructs all the necessary attributes for the report object
        and starts the Excel writer.

        Parameters
        ----------
        project_name : str, optional
            Name of the project.
        project_code : str, optional
            Internal or client project code.
        client_sponsor : str, optional
            Client or sponsor of the project.
        author : str, optional
            Author of the report.
        data_provider : str, optional
            Source or provider of the data.
        version : str, optional
            Version of the report.
        output_dir : str, optional
            Directory where the Excel file will be written.
        """

        self.report = {}
        self.metadata = {
            'project_name': project_name,
            'project_code': project_code,
            'client_sponsor': client_sponsor,
            'author': author,
            'data_provider': data_provider,
            'version': version,
            'execution_date': None,
        }
        self._written = False
        if not os.path.exists(output_dir):
            os.makedirs(output_dir, exist_ok=True)
        self.filename = self._build_filename(output_dir)
        self.writer = pd.ExcelWriter(self.filename, engine='xlsxwriter')

    def _build_filename(self, output_dir):
        parts = [
            _sanitize_filename_part(self.metadata.get('client_sponsor')),
            _sanitize_filename_part(self.metadata.get('project_name')),
            _sanitize_filename_part(self.metadata.get('version')),
        ]
        stem = '_'.join(part for part in parts if part) or 'report'
        return str(Path(output_dir) / f'{stem}.xlsx')

    def set_metadata(self, **fields):
        """
        Sets or updates project metadata fields.

        Does not rename the Excel file after the writer has been started.

        Parameters:
            **fields: One or more of project_name, project_code, client_sponsor,
                author, data_provider, version. execution_date is set automatically
                when the report is written.

        Returns:
            None
        """

        unknown = set(fields) - set(SETTABLE_METADATA_FIELDS)
        if unknown:
            raise ValueError(
                f"Unknown or read-only metadata field(s): {', '.join(sorted(unknown))}. "
                f"Allowed: {', '.join(SETTABLE_METADATA_FIELDS)}"
            )
        self.metadata.update(fields)

    def add_to_report(self, sheet, table, table_title):
        """
        Adds a table to the report under the specified sheet with the given title.

        Parameters:
            sheet (str): The name of the sheet in the Excel file.
            table (DataFrame): A pandas dataframe to be added to the report.
            table_title (str): The title of the table.

        Returns:
            None
        """

        if self._written:
            raise RuntimeError('Cannot add tables after write_report() has been called.')
        reserved = {'Metadata', 'Contents'}
        if sheet in reserved:
            raise ValueError(f'Sheet name {sheet!r} is reserved.')
        if sheet not in self.report:
            self.report[sheet] = {
                'sheet_index': len(self.report) + 1,
                'table_titles': [],
                'tables': [],
            }
        self.report[sheet]['table_titles'].append(table_title)
        self.report[sheet]['tables'].append(table)

    def write_report(self, title_format={'bold': True, 'font_size': 14}):
        """
        Writes all tables and metadata to the Excel file, then closes the writer.

        Stamps execution_date with the current date and time before writing.

        Parameters:
            title_format (dict): A dictionary defining the format for the titles.

        Returns:
            None
        """

        if self._written:
            raise RuntimeError('write_report() has already been called.')

        self.metadata['execution_date'] = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        self.write_metadata(title_format)
        contents_sheet = self._create_contents_sheet()
        toc_entries = []
        for sheet_name, data in self.report.items():
            toc_entries.extend(
                self.write_sheet(
                    data['tables'],
                    data['table_titles'],
                    sheet_name,
                    title_format,
                    sheet_index=data['sheet_index'],
                )
            )
        self.write_contents(contents_sheet, toc_entries, title_format)
        self.writer.close()
        self._written = True
        print(f'Finish Writing {self.filename}')

    def write_metadata(self, title_format, sheet_name='Metadata'):
        """
        Writes project metadata to a dedicated Excel sheet.

        Parameters:
            title_format (dict): A dictionary defining the format for the titles.
            sheet_name (str): The name of the metadata sheet.

        Returns:
            None
        """

        title_fmt = self.writer.book.add_format(title_format)
        label_fmt = self.writer.book.add_format({'bold': True})
        worksheet = self.writer.book.add_worksheet(sheet_name)
        self.writer.sheets[sheet_name] = worksheet

        worksheet.write('B1', 'Project metadata', title_fmt)
        for row, field in enumerate(METADATA_FIELDS, start=3):
            worksheet.write(row, 1, field, label_fmt)
            value = self.metadata.get(field)
            if value is not None:
                worksheet.write(row, 2, str(value))
        print('Write metadata')

    def _create_contents_sheet(self, sheet_name='Contents'):
        worksheet = self.writer.book.add_worksheet(sheet_name)
        self.writer.sheets[sheet_name] = worksheet
        return worksheet

    def _internal_link(self, sheet_name, cell):
        escaped = sheet_name.replace("'", "''")
        return f"internal:'{escaped}'!{cell}"

    def write_contents(self, worksheet, toc_entries, title_format):
        """
        Fills the Contents sheet with table numbers, titles, and links.

        Parameters:
            worksheet: The Contents worksheet.
            toc_entries (list): Dicts with number, title, sheet_name, and cell.
            title_format (dict): A dictionary defining the format for the titles.

        Returns:
            None
        """

        title_fmt = self.writer.book.add_format(title_format)
        header_fmt = self.writer.book.add_format({'bold': True})
        worksheet.write('B1', 'Contents', title_fmt)
        worksheet.write(2, 1, 'number', header_fmt)
        worksheet.write(2, 2, 'title', header_fmt)
        worksheet.write(2, 3, 'link', header_fmt)
        for row, entry in enumerate(toc_entries, start=3):
            worksheet.write(row, 1, entry['number'])
            worksheet.write(row, 2, entry['title'])
            worksheet.write_url(
                row,
                3,
                self._internal_link(entry['sheet_name'], entry['cell']),
                string=entry['sheet_name'],
            )
        worksheet.set_column(1, 3, 24)
        print('Write contents')

    def write_sheet(
        self,
        list_of_dfs,
        table_titles,
        sheet_name,
        title_format,
        include_sheet_name=True,
        sheet_index=1,
    ):
        """
        Writes data from a list of dataframes to an Excel file using XlsxWriter.

        Parameters:
            list_of_dfs (list): A list of pandas dataframes to be written to the Excel file.
            table_titles (list): A list of titles for the tables.
            sheet_name (str): The name of the sheet in the Excel file.
            title_format (dict): A dictionary defining the format for the titles.
            include_sheet_name (bool): A flag indicating whether to include the sheet name in the title.
            sheet_index (int): 1-based sheet number used for table IDs (T1.1, T1.2, ...).

        Returns:
            list: Contents entries for the tables written on this sheet.
        """

        title_format = self.writer.book.add_format(title_format)
        row_position = 2
        toc_entries = []
        for table_index, (title, table) in enumerate(zip(table_titles, list_of_dfs), start=1):
            table_number = f'T{sheet_index}.{table_index}'
            table.to_excel(self.writer, sheet_name=sheet_name, startrow=row_position, startcol=2)
            title_cell = f'B{row_position-1}'
            title_text = f'{table_number} {title}'
            if include_sheet_name:
                title_text = f'{title_text} - {sheet_name}'
            self.writer.sheets[sheet_name].write(title_cell, title_text, title_format)
            toc_entries.append({
                'number': table_number,
                'title': title,
                'sheet_name': sheet_name,
                'cell': title_cell,
            })
            row_position += (len(table) + table.columns.nlevels + 3)
            print(f'Write {table_number} {title}')
        return toc_entries
