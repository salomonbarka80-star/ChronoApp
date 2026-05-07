import os
os.environ['KIVY_GL_BACKEND'] = 'sdl2'

import sys
import io
import tempfile

sys.path.append(os.path.dirname(os.path.abspath(__file__)))
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

import webbrowser
from kivy.clock import Clock
from kivy.uix.checkbox import CheckBox
from kivy.graphics import Rectangle, Color, Ellipse, Line
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, PageBreak, Paragraph
from reportlab.lib import colors
from kivy.uix.dropdown import DropDown
from reportlab.lib.styles import getSampleStyleSheet
from docutils.nodes import description, container
from kivy.app import App
from kivy.lang import Builder
from kivy.properties import StringProperty, NumericProperty
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.button import Button
from kivy.uix.gridlayout import GridLayout
from kivy.uix.label import Label
from kivy.uix.screenmanager import ScreenManager, Screen
from kivy.uix.checkbox import CheckBox
from kivy.core.window import Window
from kivy.uix.popup import Popup
from datetime import datetime, timedelta
import holidays
from kivy.uix.textinput import TextInput
from kivy.metrics import dp
from kivy.uix.scrollview import ScrollView
from kivy.graphics import Color, Rectangle
import time
from Scheduler import schedule
import pandas as pd
from openpyxl import load_workbook, Workbook
from kivy.core.window import Window
from kivy.properties import BooleanProperty, StringProperty, ListProperty
from kivy.graphics import Color, RoundedRectangle
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

no_interns = 1                  # total number of interns
no_activities = 1               # total number of interns
str_date = ""                   # Internship start date
ed_date = ""                    # Internship end date
sat = ""                        # Y/N value for considering saturdays as workdays
workdaylists = []               # list of generated workdays
intern_names = []               # list of intern names
activities_per_intern = []      # list if the number of activities a particular intern must complete. this is linked to intern names through their indexes
activity_details = []           # list of activities and thier properties
scheduler_info = []             # final information list
initial_str_date = ""
initial_ed_date = ""
scheduler_size = 0
view_val = 0
chrono_ID = ""
service_ids = []


styles = getSampleStyleSheet()
cell_style = styles["Normal"]  # Base style for all cells

def resource_path(rel_path):
    """Return absolute path to resource, works for dev and for PyInstaller."""
    if getattr(sys, "frozen", False):
        # PyInstaller single-file app unpacks to _MEIPASS
        base = sys._MEIPASS
    else:
        base = os.path.abspath(os.path.dirname(__file__))
    return os.path.join(base, rel_path)

excel_path1 = os.path.join(BASE_DIR, "Service_Sheet.xlsx")
excel_path2 = os.path.join(BASE_DIR, "History_Sheet.xlsx")

file1 = resource_path(excel_path1)
file2 = resource_path(excel_path2)


def make_table(data):
    """Convert all strings in data to Paragraphs so they wrap automatically."""
    # Wrap all text values into Paragraphs
    wrapped_data = [
        [Paragraph(str(cell), cell_style) for cell in row]
        for row in data
    ]

    table = Table(wrapped_data, repeatRows=1)
    last_col = len(data[1]) - 1

    style = TableStyle([
        ("SPAN", (0, 0), (last_col, 0)),
        ("ALIGN", (0, 0), (last_col, 0), "CENTER"),
        ("FONTNAME", (0, 0), (last_col, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (last_col, 0), 14),
        ("BACKGROUND", (0, 0), (last_col, 0), colors.lightgrey),
        ("BACKGROUND", (0, 1), (-1, 1), colors.grey),
        ("TEXTCOLOR", (0, 1), (-1, 1), colors.whitesmoke),
        ("ALIGN", (0, 1), (-1, -1), "CENTER"),
        ("FONTNAME", (0, 1), (-1, 1), "Helvetica-Bold"),
        ("BOTTOMPADDING", (0, 1), (-1, 1), 12),
        ("BACKGROUND", (0, 2), (-1, -1), colors.beige),
        ("GRID", (0, 0), (-1, -1), 1, colors.black),
        ("VALIGN", (0, 0), (-1, -1), "TOP")
    ])
    table.setStyle(style)
    return table

def generate_schedule_excel(scheduled, work_dates, title=f"Chronogramme {chrono_ID}"):
    """
    Create an in-memory XLSX (BytesIO) where:
      - top row (from column 2) = intern names
      - left column (from row 2) = dates
      - cell (date_row, intern_col) = service name performed by that intern on that date
    Returns: BytesIO (seeked to 0)
    """
    work_dates_str = [str(d) for d in work_dates]

    # Gather interns in order and build mapping intern -> {date_str: service}
    interns = []
    assignments = {}  # intern -> {date_str: service_name}
    for row in scheduled:
        try:
            intern = str(row[0])
            service = "" if row[1] is None else str(row[1])
            assigned = row[5]
        except Exception:
            continue

        if intern not in assignments:
            assignments[intern] = {}
            interns.append(intern)

        if assigned is None:
            assigned_list = []
        elif isinstance(assigned, (list, tuple)):
            assigned_list = [str(x) for x in assigned]
        else:
            assigned_list = [p.strip() for p in str(assigned).split(",") if p.strip()]

        for d in assigned_list:
            ds = str(d)
            if ds in work_dates_str:
                assignments[intern][ds] = service
            else:
                for wds in work_dates_str:
                    if ds in wds or wds in ds:
                        assignments[intern][wds] = service
                        break

    # Build workbook
    wb = Workbook()
    ws = wb.active
    ws.title = title[:31]

    # Styles
    header_font = Font(bold=True)
    header_fill = PatternFill(start_color="FFDCE6F1", end_color="FFDCE6F1", fill_type="solid")
    thin = Side(border_style="thin", color="000000")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # Top-left cell label
    ws.cell(row=1, column=1, value="Date \\ Stagiaire")
    c00 = ws.cell(row=1, column=1)
    c00.font = header_font
    c00.fill = header_fill
    c00.alignment = align_center
    c00.border = border_all

    # Write interns across top row starting at column 2
    for col_idx, intern in enumerate(interns, start=2):
        c = ws.cell(row=1, column=col_idx, value=intern)
        c.font = header_font
        c.fill = header_fill
        c.alignment = align_center
        c.border = border_all

    # Write dates down the first column starting at row 2, and fill services per intern
    for row_idx, d in enumerate(work_dates_str, start=2):
        date_cell = ws.cell(row=row_idx, column=1, value=d)
        date_cell.font = header_font
        date_cell.fill = header_fill
        date_cell.alignment = align_center
        date_cell.border = border_all

        for col_idx, intern in enumerate(interns, start=2):
            svc = assignments.get(intern, {}).get(d, "")
            cell = ws.cell(row=row_idx, column=col_idx, value=svc)
            cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            cell.border = border_all

    # Auto-fit column widths (heuristic)
    for column_cells in ws.columns:
        max_length = 0
        column = column_cells[0].column_letter
        for cell in column_cells:
            if cell.value is not None:
                l = len(str(cell.value))
                if l > max_length:
                    max_length = l
        adjusted_width = min(max(10, max_length + 2), 50)
        ws.column_dimensions[column].width = adjusted_width

    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio

def export_schedule_excel(scheduled, work_dates, prefix=f"chronogramme {chrono_ID}"):
    """
    Generate the XLSX in memory and open it for preview (temp file).
    Returns (tmp_path, BytesIO)
    """
    buf = generate_schedule_excel(scheduled, work_dates, title=prefix)
    with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
        tmp.write(buf.read())
        tmp.flush()
        temp_path = tmp.name
    webbrowser.open(f"file://{temp_path}")
    buf.seek(0)
    return temp_path, buf


def start_pdf_generator(info, number_activities):
    story = []
    pointer = 0
    group_idx = 0

    while pointer < len(info) and group_idx < len(number_activities):
        count = int(number_activities[group_idx])
        end = min(pointer + count, len(info))
        hold_arr = info[pointer:end]

        title = str(f" Planning de pasage de {hold_arr[0][0]}") if hold_arr else ""
        header = ["DATE", "SERVICE CONCERNES", "FORMATEUR", "KPI"]
        body_rows = [
            [ic[5], ic[1], ic[4], ic[3]]
            for ic in hold_arr
        ]

        # Title row must have same number of columns for merge
        data = [[title, "", "", ""]] + [header] + body_rows
        story.append(make_table(data))

        pointer = end
        group_idx += 1
        if pointer < len(info):
            story.append(PageBreak())

    # Create PDF in memory
    buffer = io.BytesIO()
    pdf = SimpleDocTemplate(buffer, pagesize=A4)
    pdf.build(story)
    buffer.seek(0)
    return buffer

def create_popup(text, title):
    content = BoxLayout(orientation='vertical', spacing=10, padding=10)
    content.add_widget(
        Label(text= text)
    )
    btn = Button(text='OK', size_hint_y=None, height=40)
    content.add_widget(btn)

    popup = Popup(
        title= title,
        content=content,
        size_hint=(0.5, 0.4),
        height=200,
        auto_dismiss=False
    )
    btn.bind(on_release=popup.dismiss)
    popup.open()

def workdays_getter(start_date_str, endt_date_str, saturday_str):
    global str_date
    global ed_date

    work_days_list = []

    try:
        start_date = datetime.strptime(start_date_str, "%d-%m-%Y").date()
        end_date = datetime.strptime(endt_date_str, "%d-%m-%Y").date()
        str_date = datetime.strptime(start_date_str, "%d-%m-%Y").date()
        ed_date = datetime.strptime(endt_date_str, "%d-%m-%Y").date()
    except:
        create_popup("Format de Date est Invalide\n", "Erreur de Date")

    else:
        if start_date >= end_date:

            create_popup("L'intervalle des Dates est Invalide","Erreur de Date")

        else:

            years_range = range(start_date.year, end_date.year + 1)
            cameroon_holidays = holidays.Cameroon(years=years_range)

            singleday = timedelta(days=1)
            current_day = start_date
            work_days_list = []

            while current_day <= end_date:
                weekday_test = True

                if saturday_str == "Yes" or saturday_str == "yes" or saturday_str == "YES" or saturday_str == "Oui" or saturday_str == "oui" or saturday_str == "OUI":
                    weekday_test = current_day.weekday() < 6
                else:
                    weekday_test = current_day.weekday() < 5

                holiday_test = current_day in cameroon_holidays

                if weekday_test and not holiday_test:
                    work_days_list.append(current_day)

                current_day += singleday

                str_date = datetime.strptime(start_date_str, "%d-%m-%Y").date()
                ed_date = datetime.strptime(endt_date_str, "%d-%m-%Y").date()

    return work_days_list

def get_activities():
    global activity_details
    global no_activities
    global  service_ids

    activity_details = []
    service_ids = []

    var_array = []

    doc = pd.read_excel(file1)

    for index, row in doc.iterrows():
        service_ids.append(row["Service_ID"])
        var_array.append(row["Service_Name"])
        var_array.append(row["Supervisor"])
        var_array.append(row["KPI"])
        var_array.append(row["Capacity"])


        activity_details.append(var_array)
        var_array = []

    no_activities = len(activity_details)

def get_ids():

    history = pd.read_excel(file2)
    hist_IDs = history["Chronogram_ID"].unique().tolist()

    return hist_IDs

existing_IDs = get_ids()

class MainWindow(Screen):
    global activity_details

    def go_forth(self, *args):

        if not activity_details:
            create_popup("Ajouter au moins un service pour continuer", "Erreur")
        else:
            self.manager.current = "second"
            self.manager.transition.direction = "left"


class SecondWindow(Screen):
    global no_interns
    global no_activities
    global ed_date
    global str_date
    global sat
    global workdaylists
    global activity_details
    global chrono_ID
    global existing_IDs


    def validate_and_submit(self):
        global chrono_ID

        # Collect your TextInput widgets by id:
        fields = {
            'Start Date': self.ids.start_date,
            'End Date':  self.ids.end_date,
            'Work Saturdays':      self.ids.saturdayval,
        }
        # Find which ones are empty
        missing = [name for name, widget in fields.items()
                   if not widget.text.strip()]


        if missing:
            create_popup("Veiller remplir:\n" + "\n".join(missing),"Information Manquante")

        else:
            ind = pd.read_excel(file2)

            if not self.ids.chronoid.text:
                chrono_ID = "chrono" + str(len(ind))
            else:
                chrono_ID = self.ids.chronoid.text

            existing_IDs = get_ids()
            if chrono_ID in existing_IDs:
                create_popup("Cette Identifiant existe deja", "Erreur")

            else:

                global workdaylists
                ed_date = self.ids.end_date.text
                str_date = self.ids.start_date.text
                sat = self.ids.saturdayval.text

                workdaylists = workdays_getter(str_date, ed_date, sat)
                if not workdaylists:
                    pass
                else:
                    global initial_str_date
                    global initial_ed_date

                    initial_ed_date = ed_date
                    initial_str_date = str_date

                    for i in workdaylists:
                        print(i)

                    self.manager.current = 'third'
                    self.manager.transition.direction = 'left'


class ScrollableDropDown(Button):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)

        self.name_arr = []
        global activity_details
        for i in activity_details:
            self.name_arr.append(str(i[0]))

        # create dropdown and scroll-area
        self.dropdown = DropDown()
        scroll = ScrollView(size_hint=(1, None), size=(200, dp(150)))

        # container must have size_hint_y=None so ScrollView can scroll it
        container = BoxLayout(
            orientation='vertical',
            spacing=dp(5),
            padding=dp(5),
            size_hint_y=None
        )
        # ensure container height grows to fit children (required for scrolling)
        container.bind(minimum_height=container.setter('height'))

        # Add many options
        for option in self.name_arr:
            btn = Button(text=str(option), size_hint_y=None, height=dp(44))
            # capture current option with a default arg to avoid late-binding issue
            btn.bind(on_release=lambda instance, opt=option: self.dropdown.select(opt))
            container.add_widget(btn)

        scroll.add_widget(container)
        self.dropdown.add_widget(scroll)

        # open the dropdown anchored to this button

        def do_stuff(*args):
            container.clear_widgets()
            get_activities()

            self.name_arr = []
            global activity_details
            for i in activity_details:
                self.name_arr.append(str(i[0]))

            for option in self.name_arr:
                btn = Button(text=str(option), size_hint_y=None, height=dp(44))
                # capture current option with a default arg to avoid late-binding issue
                btn.bind(on_release=lambda instance, opt=option: self.dropdown.select(opt))
                container.add_widget(btn)




        self.bind(on_release= do_stuff)
        self.bind(on_release=lambda instance: self.dropdown.open(self))

        # when an option is selected, update this button's text
        global service_ids
        try:

            self.dropdown.bind(on_select=lambda instance, value: setattr(self, "text", service_ids[self.name_arr.index(value)]))
        except:
            create_popup("Cet element n'existe plus", "Erreur")


class ScrollableDropDown2(Button):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)

        name_arr = []
        global activity_details
        for i in activity_details:
            name_arr.append(str(i[0]))

        # create dropdown and scroll-area
        self.dropdown = DropDown()
        scroll = ScrollView(size_hint=(1, None), size=(200, dp(150)))

        # container must have size_hint_y=None so ScrollView can scroll it
        container = BoxLayout(
            orientation='vertical',
            spacing=dp(5),
            padding=dp(5),
            size_hint_y=None
        )
        # ensure container height grows to fit children (required for scrolling)
        container.bind(minimum_height=container.setter('height'))

        # Add many options
        for option in name_arr:
            btn = Button(text=str(option), size_hint_y=None, height=dp(44))
            # capture current option with a default arg to avoid late-binding issue
            btn.bind(on_release=lambda instance, opt=option: self.dropdown.select(opt))
            container.add_widget(btn)

        scroll.add_widget(container)
        self.dropdown.add_widget(scroll)

        # open the dropdown anchored to this button

        def do_stuff(*args):
            container.clear_widgets()

            name_arr = []
            global activity_details
            for i in activity_details:
                name_arr.append(str(i[0]))

            for option in name_arr:
                btn = Button(text=str(option), size_hint_y=None, height=dp(44))
                # capture current option with a default arg to avoid late-binding issue
                btn.bind(on_release=lambda instance, opt=option: self.dropdown.select(opt))
                container.add_widget(btn)
            print("fngknufgbgf")




        self.bind(on_release= do_stuff)
        self.bind(on_release=lambda instance: self.dropdown.open(self))

        # when an option is selected, update this button's text
        global service_ids
        try:
            self.dropdown.bind(on_select=lambda instance, value: setattr(self, "text",value))
        except:
            create_popup("Cet element n'existe plus", "Erreur")


class ThirdWindow(Screen):


    global intern_names
    global activities_per_intern
    input_name_array = []
    chosen_services = []
    depatments = []
    time_in_department = []

    def back(self, *args):
        self.manager.current = "second"
        self.manager.transition.direction = "right"

    def val_and_submit(self, instance):
        global activities_per_intern
        global no_activities
        global intern_names
        global scheduler_size
        global scheduler_info
        counter = 0

        scheduler_size = 0
        j = 0
        k = 0
        h = 1
        tst1 = 0
        tst2 = 0
        stop = 0
        halt = 0

        for i in self.input_name_array:
            if not i.text:
                j = 0
                break

            else:
                j = 1


        for i in self.time_in_department:
            if not i.text:
                k = 0
                break

            else:
                k = 1

        for i in self.chosen_services:
            counter += 1
            if i.active == False:
                stop += 1

            if counter == int(no_activities) and stop == counter:
                tst1 = 0
                break
            else:
                tst1 = 1

        for i in self.depatments:
            if i.text == "Selectioner Un Service liee a la filiere du stagiere":
                tst2 = 0
                break
            else:
                tst2 = 1


        if k == 1 and j == 1 and tst1 == 1 and tst2 == 1:
            var_array = []
            activ_names = []
            for z in activity_details:
                activ_names.append(z[0])

            for i in self.time_in_department:
                if not i.text or i.text == "-" or int(i.text) < 1:
                    create_popup("Le stagiaiare ne peut faire moins dune journee dans son service", "Erreur")
                    halt = 1
                    h = 0

            if halt == 0:
                counter = 0
                index = 0
                scheduler_info = []
                for i in self.chosen_services:

                    if counter == activ_names.index(self.depatments[index].text) and i.active == False:
                        create_popup("Le departement du stagiere doit etre \nselectione paermis ces activite", "Erreur")
                        h = 0
                        break

                    if counter == int(no_activities):
                        index += 1
                        counter = 0
                    if i.active == True:
                        var_array.append(self.input_name_array[index].text)
                        var_array.append(activity_details[counter][0])
                        if activity_details[counter][0] == self.depatments[index].text:
                            var_array.append(self.time_in_department[index].text)
                        else:
                            var_array.append('')
                        var_array.append(activity_details[counter][2])
                        var_array.append(activity_details[counter][1])
                        var_array.append('')

                        scheduler_info.append(var_array)
                        var_array = []

                    counter += 1

                intern_names = []
                for i in self.input_name_array:
                    intern_names.append(i.text)

                activities_per_intern = []
                for i in intern_names:
                    numb = 0
                    for n in scheduler_info:

                        if i == n[0]:
                            numb += 1

                    activities_per_intern.append(int(numb))

                for g in scheduler_info:
                    print(g)

            if h == 1:

                    date2 = []
                    for u in workdaylists:
                        date3 = str(u).replace("datetime.date(", "").replace(")", "").replace(" ,",
                                                                                              "-").replace(
                            "'", "")

                        date4 = '-'.join(reversed(date3.split('-')))
                        date2.append(date4)


                    usable_data = schedule(intern_names, activities_per_intern, scheduler_info, date2, activity_details)
                    scheduler_info = schedule(intern_names, activities_per_intern, scheduler_info, date2, activity_details)
                    if usable_data == []:
                        create_popup("Impossible de generer ce choronogramme", "Erreur")
                    else:
                        for inj in usable_data:
                            print(inj)

                        for ij in usable_data:
                            ij[5] = str(ij[5]).replace("'", "").replace("[", "").replace("]", "")

                        buffer_var = start_pdf_generator(usable_data, activities_per_intern)

                        with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp:
                            tmp.write(buffer_var.read())
                            temp_path = tmp.name

                        webbrowser.open(f"file://{temp_path}")
                        self.container.clear_widgets()
                        self.manager.current = 'lastwindow'
                        global initial_str_date
                        global initial_ed_date
                        global file1
                        global file2

                        for kj in usable_data:
                            new_data = {
                                "Chronogram_ID": [chrono_ID],
                                "Chronogram_Period": ["Du " + initial_str_date + " au " + initial_ed_date],
                                "Intern_Name": [kj[0]],
                                "Service_Name": [kj[1]],
                                "Duration": [kj[2]],
                                "KPI": [kj[3]],
                                "Coordinator": [kj[4]],
                                "Dates": [kj[5]],
                                "Activities_Per_Intern": [str(activities_per_intern).replace("[", "").replace("]", "")]
                            }
                            new_df = pd.DataFrame(new_data)

                            file_path = file2

                            # Load existing workbook
                            book = load_workbook(file_path)

                            # Use ExcelWriter in append mode
                            with pd.ExcelWriter(file_path, engine="openpyxl", mode="a",
                                                if_sheet_exists="overlay") as writer:
                                # Write starting BELOW the existing data
                                for sheet in writer.book.sheetnames:
                                    startrow = writer.book[sheet].max_row  # find last row
                                    new_df.to_excel(writer, sheet_name=sheet, index=False, header=False,
                                                    startrow=startrow)

                        self.depatments = []
                        self.input_name_array = []
                        self.chosen_services = []
                        self.time_in_department = []

        else:
            create_popup("Veuiller remplire toute les entree vide", "Information Manquante")

    def __init__(self, **kwargs):
        super().__init__(**kwargs)

        # 1) Root layout for the screen
        root = BoxLayout(orientation='vertical', spacing=dp(10), padding=dp(10))
        self.add_widget(root)

        # 2) Create and configure the ScrollView
        scroll = ScrollView(
            size_hint=(1, 1),
            do_scroll_x=False,
            do_scroll_y=True
        )
        root.add_widget(scroll)

        # 3) Inner container whose height grows with its children
        self.container = BoxLayout(
            orientation='vertical',
            spacing=dp(5),
            size_hint_y=None
        )
        # bind its height to its minimum_height
        self.container.bind(minimum_height=self.container.setter('height'))
        scroll.add_widget(self.container)

        # 4) A button at the bottom (outside the scroll area)
        btn1 = Button(
            text="Ajouter un Stagiaire",
            size_hint=(1, None),
            height=dp(40),
            background_normal= '',
            background_color= (0.2, 0.6, 0.86, 1)
        )

        btn2 = Button(
            text="Valider",
            size_hint=(1, None),
            height=dp(40),
            background_normal= '',
            background_color= (0.3, 0.7, 0.5, 1)
        )

        btn3 = Button(
            text="<--        Retour",
            size_hint=(1, None),
            height=dp(40),
            background_normal='',
            background_color=(0.3, 0.7, 0.5, 1)
        )

        btn1.bind(on_release=self.add_fields)
        btn2.bind(on_release= self.val_and_submit)
        btn3.bind(on_release=self.back)
        root.add_widget(btn1)
        root.add_widget(btn2)
        root.add_widget(btn3)

        # counter for limit
        self.additions = 0


    def add_fields(self, *args):

        self.container.add_widget(Label(size_hint_y= None, height= dp(30)))

        # add two label+input pairs
        idx = self.additions + 1


        intern_name = TextInput(size_hint_y=None, height=dp(40), multiline=False,
                                background_color=(0.70, 0.90, 0.96, 1), foreground_color=(0, 0, 0, 1),
                                background_normal='')

        self.input_name_array.append(intern_name)

        dept_check_boxes = BoxLayout(orientation="vertical")
        dept_check_boxes.add_widget(Label(text="Selectioner les service a visiter du stagiere", size_hint_y=None, height=dp(30),
                  color=(0, 0, 0, 1)))

        # Horizontal ScrollView
        dept_check_boxes_scroll = ScrollView(size_hint=(1, None), size=(400, 120),
                                             do_scroll_x=True, do_scroll_y=False)

        # Horizontal container
        dept_check_boxes_values = ColoredBoxLayoutH(bg_color=(0,0,0,1),orientation="horizontal",
                              size_hint_x=None, height=100, spacing=dp(150))
        dept_check_boxes_values.bind(minimum_width=dept_check_boxes_values.setter("width"))

        # Add several label + checkbox pairs
        global activity_details
        for i in activity_details:
            item_box = BoxLayout(orientation="vertical", size_hint=(None, 1), width=100)
            label = Label(text= i[0], size_hint=(1, 0.6), color=(1,1,1,1))
            checkbox = CheckBox(size_hint=(None, None), size=(40, 40), pos_hint={"center_x": 0.5})
            self.chosen_services.append(checkbox)
            item_box.add_widget(label)
            item_box.add_widget(checkbox)
            dept_check_boxes_values.add_widget(item_box)

        dept_check_boxes_scroll.add_widget(dept_check_boxes_values)
        dept_check_boxes.add_widget(dept_check_boxes_scroll)


        dept_button = ScrollableDropDown2(text= "Selectioner Un Service liee a la filiere du stagiere", size_hint_y=None, height=dp(39), background_normal='',background_color= (0.70, 0.90, 0.96, 1), color= (0,0,0,1))
        self.depatments.append(dept_button)



        self.container.add_widget(dept_button)
        self.container.add_widget(
            Label(text=f"Nom du Stagiaire No{idx} :", size_hint_y=None, height=dp(30), color=(0, 0, 0, 1)))
        self.container.add_widget(intern_name)

        self.container.add_widget(
            Label(text=f"Nombre de jour a passer dans son service:", size_hint_y=None, height=dp(30),
                  color=(0, 0, 0, 1)))
        dept_time = TextInput(size_hint_y=None, height=dp(40), input_filter='int', multiline=False,
                                      background_color=(0.70, 0.90, 0.96, 1), foreground_color=(0, 0, 0, 1),
                                      background_normal='')

        self.container.add_widget(dept_time)
        self.time_in_department.append(dept_time)

        self.container.add_widget(Label(size_hint_y=None, height=dp(90)))
        self.container.add_widget(dept_check_boxes)
        self.additions += 1


class LastWindow(Screen):

    def restart_app(self):
        python = sys.executable
        os.execl(python, python, *sys.argv)

    def generate_schedule_xlsx_bytes(self):
        date2 = []
        for u in workdaylists:
            date3 = str(u).replace("datetime.date(", "").replace(")", "").replace(" ,",
                                                                                  "-").replace(
                "'", "")

            date4 = '-'.join(reversed(date3.split('-')))
            date2.append(date4)
        export_schedule_excel(scheduler_info, date2)


class ColoredBoxLayout(BoxLayout):
    def __init__(self, bg_color=(0, 0, 1, 1), **kwargs):
        super().__init__(**kwargs)
        self.orientation = "vertical"
        self.padding = dp(10)
        self.spacing = dp(10)

        # create color + rectangle once
        with self.canvas.before:
            Color(*bg_color)
            self._rect = Rectangle()

        # keep rect in sync
        self.bind(pos=self._update_rect, size=self._update_rect)

        # if the parent changes layout (siblings added/removed) make sure we update after that layout pass
        self.bind(parent=self._on_parent)

        # update once after the first layout pass to avoid transient wrong values
        Clock.schedule_once(self._update_rect, 0)

    def _on_parent(self, *args):
        # schedule an update after parent's layout passes (defensive)
        Clock.schedule_once(self._update_rect, 0)

    def _update_rect(self, *args):
        # guard against temporary negative/zero sizes
        w = max(0, self.width)
        h = max(0, self.height)
        self._rect.pos = self.pos
        self._rect.size = (w, h)


class ColoredBoxLayoutH(BoxLayout):
    def __init__(self, bg_color=(0, 0, 1, 1), **kwargs):
        super().__init__(**kwargs)
        self.orientation = "horizontal"
        self.padding = dp(10)
        self.spacing = dp(140)

        # create color + rectangle once
        with self.canvas.before:
            Color(*bg_color)
            self._rect = Rectangle()

        # keep rect in sync
        self.bind(pos=self._update_rect, size=self._update_rect)

        # if the parent changes layout (siblings added/removed) make sure we update after that layout pass
        self.bind(parent=self._on_parent)

        # update once after the first layout pass to avoid transient wrong values
        Clock.schedule_once(self._update_rect, 0)

    def _on_parent(self, *args):
        # schedule an update after parent's layout passes (defensive)
        Clock.schedule_once(self._update_rect, 0)

    def _update_rect(self, *args):
        # guard against temporary negative/zero sizes
        w = max(0, self.width)
        h = max(0, self.height)
        self._rect.pos = self.pos
        self._rect.size = (w, h)


class HoverBehavior:

    hovered = BooleanProperty(False)
    hover_pos = ListProperty([0, 0])

    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        # Bind once to window mouse pos
        Window.bind(mouse_pos=self._on_mouse_pos)

    def _on_mouse_pos(self, window, pos):
        # widget needs to be in a window to work
        if not self.get_root_window():
            return

        # translate window coords to widget coords then test collision
        inside = self.collide_point(*self.to_widget(*pos))
        if inside and not self.hovered:
            self.hovered = True
            self.hover_pos = pos
            try:
                self.on_enter()
            except Exception:
                pass
        elif not inside and self.hovered:
            self.hovered = False
            try:
                self.on_leave()
            except Exception:
                pass

    def on_enter(self):
        """Override in subclass"""
        pass

    def on_leave(self):
        """Override in subclass"""
        pass


class Tooltip(Label):
    """A small label with a rounded background used as the tooltip."""
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.size_hint = (None, None)
        self.padding = (8, 6)
        self.opacity = 0  # hidden by default
        self.markup = True
        self.halign = "left"
        self.valign = "middle"
        with self.canvas.before:
            # background color (semi-transparent dark)
            Color(0, 0, 0, 0.8)
            self._bg_rect = RoundedRectangle(radius=[6], pos=self.pos, size=self.size)

        # keep background geometry in sync
        self.bind(pos=self._update_bg, size=self._update_bg)

    def _update_bg(self, *a):
        self._bg_rect.pos = self.pos
        self._bg_rect.size = self.size


class TooltipManager:
    """Singleton manager that displays a single tooltip Label on top of the Window."""
    _tooltip = None

    @classmethod
    def _ensure_tooltip(cls):
        if cls._tooltip is None:
            cls._tooltip = Tooltip()
            Window.add_widget(cls._tooltip)

    @classmethod
    def show(cls, text, mouse_pos, delay=0):
        """
        Show tooltip text at mouse_pos (window coords). If delay > 0, caller should schedule this.
        """
        cls._ensure_tooltip()
        t = cls._tooltip
        t.text = str(text)
        # force texture/size calculation
        t.texture_update()
        # size slightly larger than content
        tw, th = t.texture_size
        t.size = (tw + t.padding[0] * 2, th + t.padding[1] * 2)

        # position near mouse, adjust to stay on screen
        x, y = mouse_pos
        x += 12  # small offset from cursor
        y -= t.height + 12
        if x + t.width > Window.width:
            x = Window.width - t.width - 6
        if y < 6:
            y = 6
        t.pos = (x, y)
        t.opacity = 1

    @classmethod
    def hide(cls):
        if cls._tooltip:
            cls._tooltip.opacity = 0


class HoverTextInput(HoverBehavior, TextInput):
    tooltip_text = StringProperty("")  # set this to show tooltip on hover

    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self._tooltip_event = None

    def on_enter(self):
        # schedule the tooltip after a short delay (so it doesn't flash when moving across)
        if self._tooltip_event:
            self._tooltip_event.cancel()
        # schedule show after 0.4 seconds
        self._tooltip_event = Clock.schedule_once(self._show_tooltip, 1.5)

    def on_leave(self):
        # cancel scheduled show and hide immediately
        if self._tooltip_event:
            self._tooltip_event.cancel()
            self._tooltip_event = None
        TooltipManager.hide()

    def _show_tooltip(self, dt):
        # show tooltip near the last-known mouse position
        TooltipManager.show(self.tooltip_text or "", Window.mouse_pos)
        self._tooltip_event = None


class ServiceEditorMainPage(Screen):
    global view_val
    global service_ids


    def __init__(self, **kwargs):
        super().__init__(**kwargs)

        root = ColoredBoxLayout(size_hint_y=1, bg_color=(0.55, 0.85, 0.96, 1))
        self.add_widget(root)

        scroll = ScrollView(
            size_hint=(1, 1),
            do_scroll_x=False,
            do_scroll_y=True
        )
        root.add_widget(scroll)

        container = BoxLayout(orientation='vertical', spacing=dp(5), padding=dp(10), pos_hint= {"y": 0})

        container1 = BoxLayout(orientation='horizontal', spacing=dp(20), padding=dp(10), pos_hint= {"y": 0})
        container1_Inputs = ColoredBoxLayout(size_hint_y=1, bg_color=(0.53, 0.83, 1, 1))
        container2_Inputs = ColoredBoxLayout(size_hint_y=1, bg_color=(0.53, 0.83, 1, 1))

        container2 = ColoredBoxLayout(size_hint_y=.25, bg_color=(0.53, 0.83, 1, 1))


        scroll.add_widget(container)

        container.add_widget(
            Label(
                text= 'Edition Des Service',
                font_size= '32sp',
                bold= True,
                size_hint= (1, 0.15),
                halign= 'center',
                valign= 'middle',
                color= (0.1, 0.1, 0.1, 1),

            )
        )


        container.add_widget(container1)
        container.add_widget(container2)


        container1_Inputs.add_widget(
            Label(
                text='Ajouter Un Service',
                font_size='26sp',
                bold=True,
                size_hint=(1, 0.15),
                halign='center',
                valign='middle',
                color=(0.1, 0.1, 0.1, 1),

            )
        )
        container2_Inputs.add_widget(
            Label(
                text='Modifier Un Service',
                font_size='26sp',
                bold=True,
                size_hint=(1, 0.15),
                halign='center',
                valign='middle',
                color=(0.1, 0.1, 0.1, 1),

            )
        )

        container1.add_widget(container1_Inputs)
        container1.add_widget(container2_Inputs)


        self.serv_name_input = TextInput(font_size='14sp', background_normal='', background_color= (0.6, 1, 0.92, 1),foreground_color=(0, 0, 0, 1), size_hint_y=None, height=dp(39),multiline=False, padding=dp(10), hint_text= 'Nom Du Service')

        self.serv_supervisor_input = TextInput(font_size='14sp', background_normal='', background_color= (0.6, 1, 0.92, 1),foreground_color=(0, 0, 0, 1), size_hint_y=None, height=dp(39),multiline=False, padding=dp(10), hint_text= 'Nom Du Superviseur')
        self.serv_kpi_input = HoverTextInput(tooltip_text="Description et indicateur \nde performance du service",font_size='14sp', background_normal='', background_color= (0.6, 1, 0.92, 1),foreground_color=(0, 0, 0, 1), size_hint_y=None, height=dp(39),multiline=True, padding=dp(10), hint_text= 'KPI')
        self.serv_capacity_input = HoverTextInput(tooltip_text="Le nombre maximum de stagiere que le\nservice peut contenir a la fois",font_size='14sp', background_normal='', background_color= (0.6, 1, 0.92, 1),foreground_color=(0, 0, 0, 1), size_hint_y=None, height=dp(39),multiline=False, padding=dp(10), hint_text= 'Capacite', input_filter= 'int')
        self.add_serv_button1 = Button(text= "Ajouter", size_hint_y=None, height=dp(50), background_normal='',background_color= (0.3, .7, 0.3, 1))
        self.serv_ID_input = HoverTextInput(tooltip_text="Cree un identifiant ou laisser vide\npour etre attribuer un identifiant",font_size='14sp', background_normal='', background_color=(0.6, 1, 0.92, 1),foreground_color=(0, 0, 0, 1), size_hint_y=None, height=dp(39), multiline=False,padding=dp(10), hint_text='Identifiant Du Service')
        self.add_serv_button1.bind(on_release=self.add_service)


        self.modif_name_input = HoverTextInput(tooltip_text="Remplir pour modifier le nom du service\nLaisser vide pour ne rien changer", font_size='14sp', background_normal='',background_color= (0.6, 1, 0.92, 1), foreground_color= (0,0,0,1), size_hint_y=None, height=dp(39),multiline=False, padding=dp(10), hint_text= 'Nom Du Service')
        self.modif_supervisor_input = HoverTextInput(tooltip_text="Remplir pour modifier le nom du superviseur\nLaisser vide pour ne rien changer",font_size='14sp', background_normal='',background_color= (0.6, 1, 0.92, 1), foreground_color= (0,0,0,1),size_hint_y=None, height=dp(39), multiline=False, padding=dp(10), hint_text= 'Superviseur Du Service')
        self.modif_kpi_input = HoverTextInput(tooltip_text="Remplir pour modifier le KPI\nLaisser vide pour ne rien changer", font_size='14sp', background_normal='', background_color= (0.6, 1, 0.92, 1),foreground_color=(0, 0, 0, 1), size_hint_y=None, height=dp(39), multiline=True,padding=dp(10), hint_text= 'KPI')



        self.main_button = ScrollableDropDown(text= "Selectioner Un Service", size_hint_y=None, height=dp(39), background_normal='',background_color= (0.6, 1, 0.92, 1), color= (0,0,0,1))


        self.modif_capacity_input = HoverTextInput(tooltip_text="Remplir pour modifier la capacite du service\nLaisser vide pour ne rien changer",font_size='14sp', background_normal='',background_color= (0.6, 1, 0.92, 1), foreground_color=(0, 0, 0, 1),size_hint_y=None, height=dp(39), multiline=False, padding=dp(10), hint_text= 'Capacite', input_filter= 'int')
        self.add_modif_button = Button(text="Modifier", size_hint_y=None, height=dp(50), background_normal='',background_color= (0.3, .7, 0.3, 1))
        self.add_modif_button.bind(on_release=self.modify_service)

        container1_Inputs.add_widget(self.serv_ID_input)
        container1_Inputs.add_widget(self.serv_name_input)
        container1_Inputs.add_widget(self.serv_supervisor_input)
        container1_Inputs.add_widget(self.serv_kpi_input)
        container1_Inputs.add_widget(self.serv_capacity_input)
        container1_Inputs.add_widget(self.add_serv_button1)

        container2_Inputs.add_widget(self.main_button)
        container2_Inputs.add_widget(self.modif_name_input)
        container2_Inputs.add_widget(self.modif_supervisor_input)
        container2_Inputs.add_widget(self.modif_kpi_input)
        container2_Inputs.add_widget(self.modif_capacity_input)
        container2_Inputs.add_widget(self.add_modif_button)

        container2_1 = BoxLayout(orientation='horizontal', spacing=dp(10), padding=dp(10), pos_hint= {"y": 0})

        container2.add_widget(
            Label(
                text='Supprimer Un Service',
                font_size='26sp',
                bold=True,
                size_hint=(1, 0.15),
                halign='center',
                valign='middle',
                color=(0.1, 0.1, 0.1, 1),

            )
        )

        container2.add_widget(container2_1)

        self.main_button_del = ScrollableDropDown(text= "Selectioner Un Service", size_hint_y=None, height=dp(39), background_normal='',background_color= (0.6, 1, 0.92, 1), color= (0,0,0,1))
        self.delete_button = Button(text= "Suprimer Ce Service", size_hint_y=None, height=dp(40), background_normal='',background_color= (1, 0.3, 0.3, 1))
        self.delete_button.bind(on_release = self.delete_service)

        container2_1.add_widget(self.main_button_del)
        container2_1.add_widget(self.delete_button)
        btn = Button(text='Retour      -->', size_hint_y=None, height=dp(40),background_normal='',background_color= (0.3, .7, 0.3, 1))

        def back_to_start(*args):

            get_activities()
            self.manager.current = 'main'
            self.manager.transition.direction = 'left'

        btn.bind(on_release= back_to_start)
        root.add_widget(btn)


    def add_service(self, *args):

        fields = {
            'Nom_Du_Service': self.serv_name_input,
            'Superviseur': self.serv_supervisor_input,
            'KPI': self.serv_kpi_input,
            'Capacite': self.serv_capacity_input
        }
        # Find which ones are empty
        missing = [name for name, widget in fields.items()
                   if not widget.text.strip()]

        if self.serv_capacity_input == "-":
            self.serv_capacity_input.text= "1"


        if missing:
            create_popup("Veiller remplir:\n" + "\n".join(missing), "Information Manquant")



        elif int(self.serv_capacity_input.text) < 0:
            create_popup("Capacite Invalide", "Quantite Invalid")

        else:
            ind = pd.read_excel(file1)
            if not self.serv_ID_input.text:
                id_val = "serv" + str(len(ind))
            else:
                id_val = self.serv_ID_input.text

            new_data = {
                "Service_ID": [id_val],
                "Service_Name": [self.serv_name_input.text],
                "Supervisor": [self.serv_supervisor_input.text],
                "KPI": [self.serv_kpi_input.text],
                "Capacity": [self.serv_capacity_input.text]
            }
            new_df = pd.DataFrame(new_data)

            file_path = file1
            ind = pd.read_excel(file1)



            # Load existing workbook
            book = load_workbook(file_path)

            # Use ExcelWriter in append mode
            with pd.ExcelWriter(file_path, engine="openpyxl", mode="a", if_sheet_exists="overlay") as writer:
                # Write starting BELOW the existing data
                for sheet in writer.book.sheetnames:
                    startrow = writer.book[sheet].max_row  # find last row
                    new_df.to_excel(writer, sheet_name=sheet, index=False, header=False, startrow=startrow)

                    create_popup("Service Enregistré", "Notice")
                    get_activities()


    def modify_service(self, *args):

        if not self.main_button.text:
            create_popup("Identifiant Invalide", "Erreur")
        else:
            path = file1

            modif = pd.read_excel(path)

            key = modif["Service_ID"] == self.main_button.text

            if key.any():
                if self.modif_name_input.text:
                    modif.loc[key, "Service_Name"] = self.modif_name_input.text

                if self.modif_supervisor_input.text:
                    modif.loc[key, "Supervisor"] = self.modif_supervisor_input.text

                if self.modif_kpi_input.text:
                    modif.loc[key, "KPI"] = self.modif_kpi_input.text

                if self.modif_capacity_input.text:
                    modif.loc[key, "Capacity"] = int(self.modif_capacity_input.text)

                modif.to_excel(path, index= False)
                create_popup("Modifications Effectué","Notice")
                get_activities()

            else:
                create_popup("Service Introuvable", "Erreur")


    def delete_service(self, *args):
        path = pd.read_excel(file1)
        key = path["Service_ID"] == self.main_button_del.text

        if key.any():
            path = path[path["Service_ID"] != self.main_button_del.text]
            path.to_excel(file1, index= False)
            create_popup("Service Supprimé", "Notice")
            get_activities()
        else:
            create_popup("Service Introuvable", "Erreur")


class HistoryWindow(Screen):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        global initial_str_date
        global initial_ed_date
        global existing_IDs
        self.period = "Du " + initial_str_date + " au " + initial_ed_date
        self.retreived_list = []



        root = ColoredBoxLayout(size_hint_y=1, bg_color=(0.55, 0.85, 0.96, 1))

        scroll = ScrollView(
            size_hint=(1, 1),
            do_scroll_x=False,
            do_scroll_y=True
        )
        self.add_widget(root)
        root.add_widget(scroll)


        container = BoxLayout(orientation='vertical', spacing=dp(20), padding=dp(10), size_hint_y = None)
        container.bind(minimum_height=container.setter('height'))

        scroll.add_widget(container)

        self.history = pd.read_excel(file2)


        self.history_buttons_array = []
        existing_IDs = get_ids()
        self.index_to_use = -1

        for i in existing_IDs:
            key = self.history["Chronogram_ID"] == i
            j = str(self.history.loc[key, "Chronogram_Period"].values[0])

            btn = Button(text= f"Identifiant: {i}\nPeriode: {j}", size_hint_y=None, height=dp(50), background_normal='',background_color= (0.3, .7, 0.3, 1))
            btn.bind(on_release=self.on_button_click)
            self.history_buttons_array.append(btn)

            container.add_widget(btn)

        container2 = BoxLayout(orientation='horizontal', spacing=dp(20), padding=dp(10), size_hint_y=None, height=dp(35))

        bt1 = Button(text=f"Voir PDF", size_hint_y=None, height=dp(50), background_normal='',background_color=(0.3, .7, 0.3, 1))
        bt1.bind(on_release= self.view_chrono)
        bt2 = Button(text=f"Retour", size_hint_y=None, height=dp(50), background_normal='',background_color=(0.3, .7, 0.3, 1))
        bt2.bind(on_release= self.back_to_start)
        bt3 = Button(text=f"Voir PDF Generale", size_hint_y=None, height=dp(50), background_normal='',background_color=(0.3, .7, 0.3, 1))
        bt3.bind(on_release=self.veiw_chrono_general)

        root.add_widget(
            Label(
                text='',
                font_size='32sp',
                bold=True,
                size_hint=(1, 0.15),
                halign='center',
                valign='middle',
                color=(0.1, 0.1, 0.1, 1),

            )
        )

        container2.add_widget(bt1)
        container2.add_widget(bt3)
        container2.add_widget(bt2)

        root.add_widget(container2)
        root.add_widget(
            Label(
                text='Historique des chronogramme',
                font_size='32sp',
                bold=True,
                size_hint=(1, 0.15),
                halign='center',
                valign='middle',
                color=(0.1, 0.1, 0.1, 1),

            )
        )
        self.activs = []

    def back_to_start(self, *args):
        self.clear_widgets()
        self.__init__()
        self.manager.current = 'main'
        self.manager.transition.direction = 'up'



    def on_button_click(self, instance):

        self.retreived_list = []

        self.index_to_use = self.history_buttons_array.index(instance)
        print(self.index_to_use)


        var_array = []
        key = self.history[self.history["Chronogram_ID"] == existing_IDs[self.index_to_use]]

        for index, row in key.iterrows():
            var_array.append(row["Intern_Name"])
            var_array.append(row["Service_Name"])
            var_array.append(row["Duration"])
            var_array.append(row["KPI"])
            var_array.append(row["Coordinator"])
            var_array.append(row["Dates"])

            self.activs = row["Activities_Per_Intern"]

            self.retreived_list.append(var_array)
            var_array = []

    def view_chrono(self, *args):

        if self.index_to_use == -1:
            create_popup("Selectioner un Chronogramme dabord", "Erreur")
        else:
            actv_arr = []
            temp = ""

            for i, val in enumerate(self.activs):

                if val == " ":
                    pass

                elif val == ",":
                    actv_arr.append(int(temp))
                    temp = ""

                elif i == len(self.activs) - 1:
                    temp = temp + str(val)
                    actv_arr.append(int(temp))

                else:
                    temp = temp + str(val)

            print(actv_arr)
            buffer_var = start_pdf_generator(self.retreived_list, actv_arr)

            with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp:
                tmp.write(buffer_var.read())
                temp_path = tmp.name

            webbrowser.open(f"file://{temp_path}")

    def veiw_chrono_general(self, *args):
        global workdaylists

        printable = self.retreived_list
        date_val = []

        buffer = ""
        var_array = []

        for i in printable :
            j = 0
            for val in i[5]:
                j += 1
                if val == ","  :
                    var_array.append(buffer)

                    if buffer in date_val:
                        pass
                    else:
                        date_val.append(buffer)

                    buffer = ""
                elif j == len(i[5]) :
                    buffer += val
                    var_array.append(buffer)

                    if buffer in date_val:
                        pass
                    else:
                        date_val.append(buffer)

                    buffer = ""


                elif val == " ":
                    pass
                else:
                    buffer += val

            i[5] = var_array
            var_array = []

        sorted_dates = sorted(date_val, key=lambda d: datetime.strptime(d, "%d-%m-%Y"))

        export_schedule_excel(printable, sorted_dates )


class WindowManager(ScreenManager):
    pass


class CreateurChronogramme(App):

    def build(self):
        pass

if __name__ == "__main__":
    get_activities()
    CreateurChronogramme().run()
    Window.clearcolor = (1, 1, 1, 1)

