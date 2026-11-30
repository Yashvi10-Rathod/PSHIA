"""
========================================================================================
 Automated Daily Duty Roster Excel Workbook Generator for Gujarat Police
 
 Generates standardized Gujarat Police F-12 Company Daily Shift Rosters (.xlsx)
 with authentic ranks (WPC, ASI, AHC, WLR), bandobast posts, shift timings,
 and operational remarks (On duty, Leave, Absent, 24-hr Control Room Watch).
 
 Can automatically deposit generated workbooks into data/incoming/ for zero-touch
 ingestion by the autonomous orchestrator.
========================================================================================
"""

from datetime import date, datetime
import os
from pathlib import Path
import sys
from typing import Dict, List, Optional

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from src.config import DATA_DIR, INCOMING_DIR

# Authentic Gujarat Police F-12 Company baseline personnel
BASE_PERSONNEL = [
    {"rank": "-", "badge": "-", "name": "શ્રી આર જે યોગી સાહેબ", "duty": "એફ -૧૨ કંપની કમાન્ડરશ્રી", "remark": "હક્ક રજા"},
    {"rank": "WPC", "badge": "૧૭૧૨", "name": "વંદના જસુભાઇ", "duty": "કંપની મેજર", "remark": ""},
    {"rank": "WPC", "badge": "૨૦૦૨૭", "name": "કોમલ દિનેશભાઈ", "duty": "મદદનીશ મેજર", "remark": ""},
    {"rank": "ASI", "badge": "૨૩૦૭", "name": "ભૂપતરાય ઊમિયાશંકર", "duty": "કંપની રાયટર હેડ", "remark": ""},
    {"rank": "WPC", "badge": "૧૮૭૩", "name": "શ્વેતા પ્રતિક", "duty": "કંપની રાયટર પો. કો.", "remark": ""},
    {"rank": "WPC", "badge": "૧૧૪૧", "name": "રૂપાકુમારી પરમાત્માભાઇ", "duty": "કંપની કમ્પ્યુટર ઓપરેટર", "remark": ""},
    {"rank": "WPC", "badge": "૧૫૩", "name": "અર્ચનાબેન મનુભાઇ", "duty": "સી-શાખા", "remark": ""},
    {"rank": "WPC", "badge": "૨૦૦૩૦", "name": "સુમિતાબેન રસિકભાઈ", "duty": "સી-શાખા", "remark": ""},
    {"rank": "WPC", "badge": "૨૦૯", "name": "દિશા જગદીશભાઇ", "duty": "સી-શાખા PSO CM સાહેબ શ્રી", "remark": ""},
    {"rank": "WPC", "badge": "૨૦૬૧", "name": "આશા અશ્વિનકુમાર", "duty": "આઇ-શાખા", "remark": ""},
    {"rank": "WPC", "badge": "૧૧૫૩", "name": "ભાગ્યશ્રી નવનીતભાઈ", "duty": "A1 બ્રાન્ચ સી.પી ઓફિસ", "remark": ""},
    {"rank": "WPC", "badge": "૧૯૧૭", "name": "મિનલ જીતેંદ્રભાઇ", "duty": "A2 બ્રાન્ચ સી.પી ઓફિસ", "remark": ""},
    {"rank": "WPC", "badge": "૨૭૬૬", "name": "પાયલબેન વિનોદભાઇ", "duty": "D3 બ્રાન્ચ સી.પી ઓફિસ", "remark": ""},
    {"rank": "WPC", "badge": "૨૫૫૧", "name": "યોગીતાબહેન જયંતિલાલ", "duty": "ઈ-પેમેંટ ખાતે", "remark": ""},
    {"rank": "WPC", "badge": "૨૫૦૯", "name": "મનિષાબા ધર્મેન્દ્રસિંહ", "duty": "MPF શાખા સી.પી.ઓ", "remark": ""},
    {"rank": "WPC", "badge": "૨૬૮૨", "name": "કાનન ગોવિંદભાઈ", "duty": "કંટ્રોલ રૂમ ૨૪ કલાક ફરજ (08:00 to 08:00)", "remark": ""},
    {"rank": "WPC", "badge": "૧૭૫૬", "name": "કિંજલબેન રમેશભાઇ", "duty": "સી.પી. ઓફીસ (ફેસ રિડીગ)", "remark": ""},
    {"rank": "WPC", "badge": "૬૨૯", "name": "હેતલ ધિરુભાઈ", "duty": "ડી સી પી કંટ્રોલ ૧૧૨", "remark": ""},
    {"rank": "ASI", "badge": "૨૫૨૭", "name": "હસમુખભાઈ કાલીદાસ", "duty": "સીપીઓફિસ (PSI શ્રી બિલ્ડિંગ મદદમાં)", "remark": ""},
    {"rank": "WPC", "badge": "૨૭૦૯", "name": "આશા વિનુભાઇ", "duty": "CCTV કામગીરી માટે", "remark": "કે. રજા"},
    {"rank": "WPC", "badge": "૨૦૮૨", "name": "રમિલાબેન હડમતભાઈ", "duty": "CCTV કામગીરી માટે", "remark": ""},
    {"rank": "WPC", "badge": "૨૪૩૬", "name": "નેહલ દેવજીભાઇ", "duty": "CCTV કામગીરી માટે", "remark": ""},
    {"rank": "WPC", "badge": "૨૫૪૮", "name": "ગૃપા જયંતિભાઈ", "duty": "CCTV કામગીરી માટે", "remark": ""},
    {"rank": "WPC", "badge": "૧૩૫૪", "name": "બિનલબા રોનકસિંહ", "duty": "સાઇબર ક્રાઇમ બ્રાન્ચ", "remark": ""},
    {"rank": "WPC", "badge": "૨૫૩૩", "name": "અવની કનૈયાલાલ", "duty": "DCP ભારતીબેન પંડ્યા સાહેબ - ઓર્ડલી", "remark": ""},
    {"rank": "WPC", "badge": "૧૭૪૯", "name": "હેતલ અજમલભાઇ", "duty": "DCP ઝોન ૧ સાહેબ શ્રી - ઓર્ડલી", "remark": ""},
    {"rank": "WPC", "badge": "૨૦૦૯૦", "name": "હિનાબા હરપાલસિંહ", "duty": "DCP ઝોન ૭ સાહેબ શ્રી - ઓર્ડલી", "remark": ""},
    {"rank": "ASI", "badge": "૨૫૨૨", "name": "રાજેંન્દ્રસિંહ શંકરસિંહ", "duty": "ક્રાઇમ બ્રાન્ચ", "remark": "કે. રજા"},
    {"rank": "WPC", "badge": "૧૩૯૪", "name": "સીમા ભરતભાઈ", "duty": "ક્રાઇમ બ્રાન્ચ", "remark": ""},
    {"rank": "AHC", "badge": "૮૪૦", "name": "લક્ષ્મણ ભાઇ જયરામભાઇ", "duty": "ક્રાઇમ બ્રાન્ચ", "remark": ""},
    {"rank": "WPC", "badge": "૨૪૬૭", "name": "વર્ષા બળદેવભાઈ", "duty": "એસ.સી.આર.બી. ગાંધીનગર", "remark": ""},
    {"rank": "WPC", "badge": "૨૦૦૦", "name": "સંગીતા નરશીભાઈ", "duty": "બી.ડી.ડી.એસ", "remark": ""},
    {"rank": "WPC", "badge": "૨૦૧૧૦", "name": "ધૃતિબેન ભુપતભાઇ", "duty": "બી.ડી.ડી.એસ", "remark": ""},
    {"rank": "WPC", "badge": "૧૯૬૧", "name": "વૈશાલી રમેશભાઇ", "duty": "ગ્રોસરી સ્ટોર", "remark": ""},
    {"rank": "ASI", "badge": "૨૧૧૫", "name": "દશરથસિંહ તખતસિંહ", "duty": "HQ ગેટ નં- ૨", "remark": "ગેર હાજર વર્ધી"},
    {"rank": "ASI", "badge": "૨૪૦૧", "name": "શરદ દત્તારામ", "duty": "વેલ્ફેલ હોસ્પિટલ ખાતે", "remark": ""},
    {"rank": "WPC", "badge": "૨૬૬", "name": "રાધિકા નાનજીભાઈ", "duty": "મેટ્રો બંદોબસ્ત", "remark": ""},
    {"rank": "WPC", "badge": "૨૦૬૬", "name": "ચેતના અંકિતકુમાર", "duty": "મેટ્રો બંદોબસ્ત", "remark": "ગેર હાજર વર્ધી"},
    {"rank": "WPC", "badge": "૨૪૭૪", "name": "પ્રજ્ઞા ઈશ્વરભાઈ", "duty": "મેટ્રો બંદોબસ્ત", "remark": ""},
    {"rank": "WLR", "badge": "૬૮૯", "name": "દિપિકા દાંનસિહ", "duty": "મેટ્રો બંદોબસ્ત", "remark": ""},
    {"rank": "WPC", "badge": "૨૫૯૯", "name": "વનિતા નિતિનકુમાર", "duty": "મેટ્રો બંદોબસ્ત", "remark": ""},
    {"rank": "WPC", "badge": "૨૯૯૫", "name": "શિવાની સંજયકુમાર", "duty": "મેટ્રો બંદોબસ્ત", "remark": ""},
    {"rank": "WPC", "badge": "૨૬૪૩", "name": "દિપિકા શંભુભાઇ", "duty": "મેટ્રો બંદોબસ્ત", "remark": ""},
    {"rank": "WLR", "badge": "૯૭૭", "name": "જયશ્રી તુલશીભાઈ", "duty": "મેટ્રો બંદોબસ્ત", "remark": ""},
    {"rank": "WLR", "badge": "૮૮૪", "name": "નિશા જગદિશભાઈ", "duty": "મેટ્રો બંદોબસ્ત", "remark": ""},
    {"rank": "WPC", "badge": "૨૦૦૨૫", "name": "સંગીતા વેલજીભાઈ", "duty": "મેટ્રો બંદોબસ્ત", "remark": "રજા થી ગેરહાજર"},
    {"rank": "WPC", "badge": "૨૯૯૬", "name": "નિકિતા મુળજીભાઈ", "duty": "મેટ્રો બંદોબસ્ત", "remark": ""},
    {"rank": "WPC", "badge": "૧૬૫૧", "name": "મનિષા નાથાભાઈ", "duty": "મેટ્રો બંદોબસ્ત", "remark": ""},
    {"rank": "WPC", "badge": "૧૮૭૯", "name": "દક્ષા ભુરજીભાઈ", "duty": "C.M. સાહેબ શ્રી P.S.O.", "remark": "કે. રજા"},
    {"rank": "WPC", "badge": "૨૪૯૦", "name": "કાજલ વાલાભાઈ", "duty": "સીપી ઓફિસ (સ્વાગત કક્ષ)", "remark": ""},
]


class AutoExcelGenerator:
    """Creates formatted Gujarat Police Shift Roster Excel workbooks."""

    @classmethod
    def generate_daily_roster(
        cls,
        target_date: Optional[str] = None,
        output_path: Optional[Path] = None,
        deposit_to_incoming: bool = False,
    ) -> Path:
        """
        Builds a full Excel workbook with Nominal Roll and Summary tabs.
        If deposit_to_incoming is True, saves into data/incoming/ for automatic ingestion.
        """
        d_str = target_date or date.today().strftime("%Y-%m-%d")

        if output_path:
            dest = Path(output_path)
        elif deposit_to_incoming:
            INCOMING_DIR.mkdir(parents=True, exist_ok=True)
            dest = INCOMING_DIR / f"roster_auto_{d_str}.xlsx"
        else:
            DATA_DIR.mkdir(parents=True, exist_ok=True)
            dest = DATA_DIR / f"roster_f12_{d_str}.xlsx"

        dest.parent.mkdir(parents=True, exist_ok=True)

        wb = openpyxl.Workbook()
        ws_roster = wb.active
        ws_roster.title = "રોસ્ટર (Nominal Roster)"

        # Police Color Palette
        NAVY = "1B365D"
        GOLD = "D4AF37"
        SLATE = "334155"
        WHITE = "FFFFFF"
        LIGHT_BG = "F8FAFC"
        BORDER_CLR = "CBD5E1"

        thin_side = Side(style="thin", color=BORDER_CLR)
        thin_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

        # Header Titles
        ws_roster.merge_cells("A1:G1")
        ws_roster["A1"] = "અમદાવાદ શહેર પોલીસ મુખ્યાલય -- હેડ ક્વાર્ટર અમદાવાદ"
        ws_roster["A1"].font = Font(name="Calibri", size=14, bold=True, color=WHITE)
        ws_roster["A1"].fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
        ws_roster["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws_roster.row_dimensions[1].height = 28

        ws_roster.merge_cells("A2:G2")
        ws_roster["A2"] = f"એફ -૧૨ કંપની દૈનિક ડ્યુટી તથા હાજરી પત્રક | તારીખ: {d_str}"
        ws_roster["A2"].font = Font(name="Calibri", size=12, bold=True, color=NAVY)
        ws_roster["A2"].alignment = Alignment(horizontal="center", vertical="center")
        ws_roster.row_dimensions[2].height = 22

        # Column Headers
        headers = [
            ("A4", "અનુક્રમ\n(Sr No.)", 10),
            ("B4", "હોદ્દો\n(Rank)", 12),
            ("C4", "બકલ નં.\n(Badge)", 14),
            ("D4", "કર્મચારીનું નામ\n(Officer Name)", 28),
            ("E4", "હાલની ફરજ / પોઈન્ટ\n(Duty / Post)", 38),
            ("F4", "શિફ્ટ સમય\n(Shift Hours)", 18),
            ("G4", "રિમાર્ક્સ / નોંધ\n(Remarks / Status)", 20),
        ]

        ws_roster.row_dimensions[4].height = 28
        for cell_ref, text, col_width in headers:
            cell = ws_roster[cell_ref]
            cell.value = text
            cell.font = Font(name="Calibri", size=10, bold=True, color=WHITE)
            cell.fill = PatternFill(start_color=SLATE, end_color=SLATE, fill_type="solid")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            col_letter = cell_ref[0]
            ws_roster.column_dimensions[col_letter].width = col_width

        # Populate rows
        curr_row = 5
        for idx, p in enumerate(BASE_PERSONNEL, start=1):
            duty_text = p["duty"]
            shift_timing = "૨૪ કલાક (08:00 to 08:00)" if "૨૪ કલાક" in duty_text else "૧૦:૩૦ થી ૧૮:૦૦ (Day Watch)"
            if "બંદોબસ્ત" in duty_text:
                shift_timing = "૦૭:૦૦ થી ૧૫:૩૦ / ૨૦:૦૦ (Bandobast)"

            ws_roster.cell(row=curr_row, column=1, value=idx).alignment = Alignment(horizontal="center")
            ws_roster.cell(row=curr_row, column=2, value=p["rank"]).alignment = Alignment(horizontal="center")
            ws_roster.cell(row=curr_row, column=3, value=p["badge"]).alignment = Alignment(horizontal="center")
            ws_roster.cell(row=curr_row, column=4, value=p["name"]).alignment = Alignment(horizontal="left")
            ws_roster.cell(row=curr_row, column=5, value=duty_text).alignment = Alignment(horizontal="left")
            ws_roster.cell(row=curr_row, column=6, value=shift_timing).alignment = Alignment(horizontal="center")
            ws_roster.cell(row=curr_row, column=7, value=p["remark"]).alignment = Alignment(horizontal="center")

            # Border & zebra striping
            fill = PatternFill(start_color=LIGHT_BG, end_color=LIGHT_BG, fill_type="solid") if idx % 2 == 0 else PatternFill(fill_type=None)
            for c in range(1, 8):
                cell = ws_roster.cell(row=curr_row, column=c)
                cell.border = thin_border
                cell.font = Font(name="Calibri", size=10)
                if fill.fill_type:
                    cell.fill = fill

            ws_roster.row_dimensions[curr_row].height = 20
            curr_row += 1

        # Summary Tab
        ws_sum = wb.create_sheet(title="હાજરી સારાંશ (Summary)")
        ws_sum.merge_cells("A1:C1")
        ws_sum["A1"] = f"એફ-૧૨ કંપની હાજરી અને ફરજ સમરી ({d_str})"
        ws_sum["A1"].font = Font(size=12, bold=True, color=WHITE)
        ws_sum["A1"].fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
        ws_sum["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws_sum.row_dimensions[1].height = 24

        summary_rows = [
            ("કુલ મંજૂર મહેકમ (Sanctioned Strength)", len(BASE_PERSONNEL)),
            ("હાજર કર્મચારી સંખ્યા (Present On Duty)", len([p for p in BASE_PERSONNEL if not p["remark"]])),
            ("રજા પર રહેલા કર્મચારી (On Approved Leave)", len([p for p in BASE_PERSONNEL if "રજા" in p["remark"] and "ગેરહાજર" not in p["remark"]])),
            ("ગેરહાજર / ગેરહાજર વર્ધી (Absent / AWOL)", len([p for p in BASE_PERSONNEL if "ગેર" in p["remark"]])),
            ("બંદોબસ્ત / સ્પેશિયલ ડ્યુટી (Bandobast Detail)", len([p for p in BASE_PERSONNEL if "બંદોબસ્ત" in p["duty"]])),
            ("૨૪ કલાક કંટ્રોલ રૂમ ફરજ (24-Hour Duty)", len([p for p in BASE_PERSONNEL if "૨૪ કલાક" in p["duty"]])),
        ]

        ws_sum.cell(row=3, column=1, value="વિગત (Metric)").font = Font(bold=True, color=WHITE)
        ws_sum.cell(row=3, column=1).fill = PatternFill(start_color=SLATE, end_color=SLATE, fill_type="solid")
        ws_sum.cell(row=3, column=2, value="સંખ્યા (Count)").font = Font(bold=True, color=WHITE)
        ws_sum.cell(row=3, column=2).fill = PatternFill(start_color=SLATE, end_color=SLATE, fill_type="solid")
        ws_sum.cell(row=3, column=2).alignment = Alignment(horizontal="center")

        for r_idx, (label, val) in enumerate(summary_rows, start=4):
            ws_sum.cell(row=r_idx, column=1, value=label).border = thin_border
            ws_sum.cell(row=r_idx, column=2, value=val).border = thin_border
            ws_sum.cell(row=r_idx, column=2).alignment = Alignment(horizontal="center")
            ws_sum.cell(row=r_idx, column=2).font = Font(bold=True)

        ws_sum.column_dimensions["A"].width = 46
        ws_sum.column_dimensions["B"].width = 16

        wb.save(dest)
        print(f"[+] Successfully generated standardized Excel Roster at: {dest.resolve()}")
        return dest


def main():
    import argparse
    parser = argparse.ArgumentParser(description="Gujarat Police Daily Roster Excel Generator")
    parser.add_argument("--date", default=None, help="Target roster date (YYYY-MM-DD)")
    parser.add_argument("--dest", choices=["incoming", "data", "custom"], default="incoming", help="Destination directory")
    parser.add_argument("--path", default=None, help="Custom output path if dest=custom")

    args = parser.parse_args()
    if args.dest == "incoming":
        AutoExcelGenerator.generate_daily_roster(target_date=args.date, deposit_to_incoming=True)
    elif args.dest == "custom" and args.path:
        AutoExcelGenerator.generate_daily_roster(target_date=args.date, output_path=Path(args.path))
    else:
        AutoExcelGenerator.generate_daily_roster(target_date=args.date)


if __name__ == "__main__":
    main()
