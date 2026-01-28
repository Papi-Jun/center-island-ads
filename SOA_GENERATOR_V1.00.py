from pathlib import Path
import datetime
from num2words import num2words
import FreeSimpleGUI as sg
from docxtpl import DocxTemplate

VERSION = "1.00"
BASE_DIR = Path(__file__).parent
document_path = BASE_DIR / "templates" / "SOA_TEMPLATE.docx"
doc = DocxTemplate(document_path)

headings = ["Tarp Count", "Tarp Location", "Tarp Unit Price"]
header = [[sg.Text("", size=(2, 1))] + [sg.Text(h, size=(25, 1)) for h in headings]]

input_rows = [
    [sg.Input(size=(30, 1), key=(row, col)) for col in range(3)]
    for row in range(10)
]

layout = [
    [sg.Text("Contract Information", font=("Century Gothic", 12))],
    [sg.Text("Contract Status:", size=(25, 1)), sg.Combo(["New", "Renewal"], default_value="New", key="CONTRACT_STATUS", readonly=True)],
    [sg.Text("SOA Number:", size=(25, 1)), sg.Input(key="SOA_NUMBER")],
    [sg.Text("Advertisement Name:", size=(25, 1)), sg.Input(key="ADVERTISEMENT_NAME")],
    [sg.Text("Duration (Months):", size=(25, 1)), sg.Input(key="DURATION")],
    [sg.Text("Client Information", font=("Century Gothic", 12))],
    [sg.Text("Salutation: (e.g. Mr., Mrs., Ms.)", size=(25, 1)), sg.Input(key="SALUTATION")],
    [sg.Text("First Name:", size=(25, 1)), sg.Input(key="CLIENTS_FIRSTNAME")],
    [sg.Text("Last Name:", size=(25, 1)), sg.Input(key="CLIENTS_LASTNAME")],
    [sg.Text("Position:", size=(25, 1)), sg.Input(key="CLIENTS_POSITION")],
    [sg.Text("Company Name:", size=(25, 1)), sg.Input(key="COMPANY_NAME")],
    [sg.Text("Tarpaulin Details", font=("Century Gothic", 12))],
    header + input_rows,
    [sg.Button("Generate SOA"), sg.Button("Exit")]
]

window = sg.Window("SOA Generator", layout)

while True:
    event, values = window.read()
    if event in (sg.WINDOW_CLOSED, "Exit"):
        break

    if event == "Generate SOA":
        try:
            duration = int(values["DURATION"])
            soa_number = values["SOA_NUMBER"]
            contract_status = values.get("CONTRACT_STATUS", "New")

            tarp_rows = []
            total_payable = 0
            total_tarp_count = 0
            installation_fee = 0
            installation_fee_line = ""

            for row in range(10):
                try:
                    tarp_count = int(values[(row, 0)])
                    tarp_location = values[(row, 1)]
                    tarp_unit_price = int(values[(row, 2)])

                    if tarp_count <= 0 or not tarp_location:
                        continue

                    tarp_total_price = tarp_unit_price * tarp_count * duration

                    description = (
                        f"\t{tarp_count} One-side Print Tarpaulins @ {tarp_location.title()}\n"
                        f"\t\t{tarp_unit_price:,} x {tarp_count} tarpaulins x {duration} months \t\t\t=\t "
                        f"₱ {tarp_total_price:,.2f}"
                    )

                    tarp_rows.append({
                        "DESCRIPTION": description,
                        "COUNT": tarp_count,
                        "LOCATION": tarp_location.title(),
                        "UNIT_PRICE": tarp_unit_price,
                        "TOTAL_PRICE": tarp_total_price
                    })

                    total_payable += tarp_total_price
                    total_tarp_count += tarp_count

                except (ValueError, TypeError):
                    continue

            if contract_status == "New" and total_tarp_count > 0:
                installation_fee = 500 * total_tarp_count
                total_payable += installation_fee
                installation_fee_line = (
                    f"\tInstallation and Dismantling Fee \n"
                    f"\t\t₱500.00 x {total_tarp_count} tarpaulins \t\t\t\t=\t ₱ {installation_fee:,.2f}"
                )
            else:
                installation_fee = 0
                installation_fee_line = ""

            context = {
                "DATE": datetime.date.today().strftime("%B %d, %Y"),
                "SALUTATION": values["SALUTATION"].title(),
                "CLIENTS_FIRSTNAME": values["CLIENTS_FIRSTNAME"].title(),
                "CLIENTS_LASTNAME": values["CLIENTS_LASTNAME"].title(),
                "CLIENTS_FULLNAME": f"{values['CLIENTS_FIRSTNAME'].upper()} {values['CLIENTS_LASTNAME'].upper()}",
                "CLIENTS_POSITION": values["CLIENTS_POSITION"].title(),
                "COMPANY_NAME": values["COMPANY_NAME"].title(),
                "COMPANY_NAME_FOOTER": values["COMPANY_NAME"].upper(),
                "ADVERTISEMENT_NAME": values["ADVERTISEMENT_NAME"].title(),
                "ADVERTISEMENT_NAME_FOOTER": values["ADVERTISEMENT_NAME"].upper(),
                "SOA_FOOTER": f"{datetime.date.today().strftime('%y-%m-')}{str(int(soa_number)).zfill(4)}",
                "DURATION": duration,
                "DURATION_WORD": num2words(duration),
                "TARP_ROWS": tarp_rows,
                "TOTAL_TARP_COUNT": total_tarp_count,
                "TOTAL_TARP_COUNT_WORD": num2words(total_tarp_count),
                "TOTAL_PAYABLE": f"₱ {total_payable:,.2f}",
                "CONTRACT_STATUS": contract_status,
                "INSTALLATION_FEE": installation_fee,
                "INSTALLATION_FEE_LINE": installation_fee_line,
                "VERSION": VERSION
            }

            doc.render(context)
            output_file = BASE_DIR / f"SOA-{datetime.date.today().strftime('%Y-%m-')}{str(int(soa_number)).zfill(4)}.docx"
            doc.save(output_file)

            sg.popup("Success", f"SOA generated:\n{output_file}")

        except Exception as e:
            sg.popup("Error", str(e))

window.close()
