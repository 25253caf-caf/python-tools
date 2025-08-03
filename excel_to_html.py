import subprocess
import sys

def install_package(package):
    try:
        __import__(package)
    except ImportError:
        subprocess.check_call([sys.executable, "-m", "pip", "install", package])

# Install required packages
install_package("pandas")
install_package("pyxlsb")
install_package("tk")

import pandas as pd
from tkinter import filedialog, simpledialog, Tk
import webbrowser
import os

def select_excel_file():
    """Opens a file dialog to select an Excel file."""
    root = Tk()
    root.withdraw()  # Hide the main window
    filepath = filedialog.askopenfilename(
        title="Select an Excel file",
        filetypes=(("Excel Binary Workbook", "*.xlsb"), ("All files", "*.*"))
    )
    return filepath

def select_sheet(excel_file):
    """
    If an Excel file has multiple sheets, prompts the user to select one.
    Returns the name of the selected sheet.
    """
    sheet_names = excel_file.sheet_names
    if len(sheet_names) == 1:
        return sheet_names[0]
    else:
        # Using a simple dialog for sheet selection
        root = Tk()
        root.withdraw()
        choice = simpledialog.askstring(
            "Select Sheet",
            "Please enter the name of the sheet to use from the following list:\n\n" + "\n".join(sheet_names),
            initialvalue=sheet_names[0]
        )
        return choice

def create_html_table(df):
    """
    Converts a DataFrame to an HTML table with DataTables.js for filtering and styling.
    """
    html = f"""
    <html>
    <head>
        <title>Excel Data</title>
        <link rel="stylesheet" type="text/css" href="https://cdn.datatables.net/1.11.5/css/jquery.dataTables.css">
        <script type="text/javascript" charset="utf8" src="https://code.jquery.com/jquery-3.5.1.js"></script>
        <script type="text/javascript" charset="utf8" src="https://cdn.datatables.net/1.11.5/js/jquery.dataTables.js"></script>
        <style>
            body {{
                font-family: sans-serif;
            }}
            table.dataTable thead th {{
                border-bottom: 2px solid #4F81BD;
            }}
            table.dataTable.no-footer {{
                border-bottom: 2px solid #4F81BD;
            }}
            .dataTables_filter input {{
                border: 1px solid #aaa;
                border-radius: 3px;
                padding: 5px;
            }}
        </style>
    </head>
    <body>
        <table id="dataTable" class="display">
            {df.to_html(classes='display', table_id='dataTable', index=False)}
        </table>
        <script>
            $(document).ready(function() {{
                $('#dataTable thead th').each(function() {{
                    var title = $(this).text();
                    $(this).html(title + '<br><input type="text" placeholder="Search ' + title + '" />');
                }});

                var table = $('#dataTable').DataTable({{
                    initComplete: function() {{
                        this.api().columns().every(function() {{
                            var that = this;
                            $('input', this.header()).on('keyup change clear', function() {{
                                if (that.search() !== this.value) {{
                                    that.search(this.value).draw();
                                }}
                            }});
                        }});
                    }}
                }});
            }});
        </script>
    </body>
    </html>
    """
    return html

def main():
    """Main function to run the script."""
    filepath = select_excel_file()
    if not filepath:
        print("No file selected. Exiting.")
        return

    try:
        excel_file = pd.ExcelFile(filepath, engine='pyxlsb')
        sheet_name = select_sheet(excel_file)
        if not sheet_name or sheet_name not in excel_file.sheet_names:
            print("Invalid sheet name or no sheet selected. Exiting.")
            return

        df = pd.read_excel(excel_file, sheet_name=sheet_name)

        html_content = create_html_table(df)

        output_path = os.path.abspath("output.html")
        with open(output_path, "w", encoding="utf-8") as f:
            f.write(html_content)

        print(f"Successfully created HTML file at: {output_path}")
        webbrowser.open(f"file://{output_path}")

    except Exception as e:
        print(f"An error occurred: {e}")

if __name__ == "__main__":
    main()
