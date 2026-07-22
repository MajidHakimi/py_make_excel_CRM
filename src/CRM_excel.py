# =============================================================================
# Lean CRM - Clean Production Version
# Version: v1.0.0
# Description: Generates a blank, production-ready CRM with formulas intact.
# =============================================================================
import xlsxwriter

OUTPUT_FILE = "Lean_CRM_v1.0.0_Production.xlsx"

# 1. Colors & Constants
COLORS = {
    "green_bg": "#E2EFDA", "green_font": "#375623",
    "yellow_bg": "#FFF2CC", "yellow_font": "#7D6608",
    "red_bg": "#FCE4D6", "red_font": "#843C0C",
    "header_bg": "#F2F2F2", "header_font": "#000000",
    "border_color": "#D9D9D9",
}

STAGES = [
    (1, "Outreach Sent"), (2, "Reply Received"), (3, "Interest Confirmed"),
    (4, "Micro-Commitment Received"), (5, "Offer & Payment Link Sent"),
    (6, "Payment Received"), (7, "Delivery Completed")
]

CHANNELS = ["LinkedIn", "X (Twitter)", "Instagram", "Cold Email", "Referral"]
HYPOTHESES = ["H1 - Pain", "H2 - Angle", "H3 - Trust", "H4 - Value"]
LOSS_REASONS = ["", "No Response", "Not Interested", "No Budget", "Payment Failed / Refunded"]
FOLLOWUPS = ["Type 1 - Soft Check", "Type 2 - Value Add", "Type 3 - Direct Ask", "Type 4 - Break-up"]

# 2. Format Factory
class FormatFactory:
    def __init__(self, wb):
        self.wb = wb
        self.cache = {}

    def get(self, key, props):
        if key not in self.cache:
            self.cache[key] = self.wb.add_format(props)
        return self.cache[key]

    def header(self):
        return self.get("header", {"bold": True, "bg_color": COLORS["header_bg"], "font_color": COLORS["header_font"],
                                   "border": 1, "border_color": COLORS["border_color"], "align": "center", "valign": "vcenter"})
    
    def cell(self, align="left", bg=None, font_color=None, num_format=None, bold=False):
        props = {"border": 1, "border_color": COLORS["border_color"], "align": align, "valign": "vcenter", "bold": bold}
        if bg: props["bg_color"] = bg
        if font_color: props["font_color"] = font_color
        if num_format: props["num_format"] = num_format
        return self.get(f"cell_{align}_{bg}_{font_color}_{num_format}_{bold}", props)

# 3. Config Sheet Builder
class ConfigBuilder:
    def __init__(self, wb, fmt):
        self.wb, self.fmt = wb, fmt
        self.ws = self.wb.add_worksheet("Config & Targets")

    def build(self):
        ws, fmt = self.ws, self.fmt
        ws.hide_gridlines(2)
        ws.set_column('A:F', 25)

        headers = ['Stage Index', 'Stage Name', 'Channels', 'Hypotheses', 'Loss Reasons', 'Follow-ups']
        for col, h in enumerate(headers):
            ws.write(0, col, h, fmt.header())

        for i, (idx, name) in enumerate(STAGES, 1):
            ws.write(i, 0, idx, fmt.cell(align='center'))
            ws.write(i, 1, name, fmt.cell())
            
        clean_loss = [r for r in LOSS_REASONS if r != ""]
        for c_idx, data_list in enumerate([CHANNELS, HYPOTHESES, clean_loss, FOLLOWUPS], start=2):
            for r_idx, item in enumerate(data_list, 1):
                ws.write(r_idx, c_idx, item, fmt.cell())

        ws.write(10, 0, "Transition Step", fmt.header())
        ws.write(10, 1, "Benchmark Target", fmt.header())
        
        benchmarks = [
            ("Outreach Sent → Reply Received", 0.15),
            ("Reply Received → Interest Confirmed", 0.40),
            ("Interest Confirmed → Micro-Commitment Received", 0.50),
            ("Micro-Commitment Received → Offer & Payment Link Sent", 0.60),
            ("Offer & Payment Link Sent → Payment Received", 0.30),
            ("Payment Received → Delivery Completed", 0.95),
        ]
        for idx, (step, val) in enumerate(benchmarks, 11):
            ws.write(idx, 0, step, fmt.cell())
            ws.write(idx, 1, val, fmt.cell(align="center", num_format="0.0%"))

# 4. Lead Tracker Builder (Blank but Formula-Ready)
class TrackerBuilder:
    def __init__(self, wb, fmt):
        self.wb, self.fmt = wb, fmt
        self.ws = self.wb.add_worksheet("Lead Tracker")

    def build(self):
        ws, fmt = self.ws, self.fmt
        ws.hide_gridlines(2)
        ws.freeze_panes(5, 0)
        
        ws.merge_range("A1:C1", "⚔️ Daily War Room", fmt.header())
        ws.write("A2", "🟡 Today's Tasks", fmt.cell(bg=COLORS["yellow_bg"], bold=True))
        ws.write_formula("B2", '=COUNTIFS(O6:O105, TODAY(), N6:N105, "")', fmt.cell(align="center", bg=COLORS["yellow_bg"]))
        
        ws.write("A3", "🔴 Overdue", fmt.cell(bg=COLORS["red_bg"], bold=True))
        ws.write_formula("B3", '=COUNTIFS(O6:O105, "<"&TODAY(), O6:O105, "<>", N6:N105, "")', fmt.cell(align="center", bg=COLORS["red_bg"]))
        
        ws.write("A4", "🟢 Active Leads", fmt.cell(bg=COLORS["green_bg"], bold=True))
        ws.write_formula("B4", '=COUNTIFS(C6:C105, "<>", N6:N105, "")', fmt.cell(align="center", bg=COLORS["green_bg"]))

        cols = [
            "Lead ID", "Date Added", "Brand Name", "Source Channel", "Hypothesis", "Current Stage", 
            "Stage Index", "Finance ID", "Pre-sale Time", "Reply Date", "Micro-Commit Date", 
            "Payment Date", "Current Friction", "Loss Reason", "Next Action Date", "Last Follow-up", "Notes"
        ]
        
        ws.set_column('A:Q', 18)
        ws.set_column(0, 0, 12)
        ws.set_column(6, 6, None, None, {'hidden': True})
        ws.set_column(12, 12, 28)
        ws.set_column(16, 16, 35)

        for i, c in enumerate(cols):
            ws.write(4, i, c, fmt.header())

        # Generate 100 Blank Rows with Formulas and Validations
        for r in range(5, 105):
            excel_row = r + 1
            # Auto ID Formula
            ws.write_formula(r, 0, f'=IF(C{excel_row}<>"", "L-" & 99 + ROW() - ROW($A$6), "")', fmt.cell(align="center", bold=True))
            # Hidden Stage Index Formula
            ws.write_formula(r, 6, f'=IFERROR(INDEX(\'Config & Targets\'!$A$2:$A$8, MATCH(F{excel_row}, \'Config & Targets\'!$B$2:$B$8, 0)), "")', fmt.cell(align="center"))
            
            for c in range(1, 17):
                if c != 6:
                    is_date = c in [1, 9, 10, 11, 14]
                    ws.write_blank(r, c, "", fmt.cell(num_format="yyyy-mm-dd" if is_date else None))

        # Excel Table for auto-expansion
        ws.add_table(4, 0, 104, 16, {
            'name': 'LeadTrackerTable',
            'style': 'Table Style Light 1',
            'columns': [{'header': c} for c in cols]
        })

        # Data Validations
        ws.data_validation('D6:D105', {'validate': 'list', 'source': "='Config & Targets'!$C$2:$C$6"})
        ws.data_validation('E6:D105', {'validate': 'list', 'source': "='Config & Targets'!$D$2:$D$5"})
        ws.data_validation('F6:F105', {'validate': 'list', 'source': "='Config & Targets'!$B$2:$B$8"})
        ws.data_validation('N6:N105', {'validate': 'list', 'source': "='Config & Targets'!$E$2:$E$6"})
        ws.data_validation('P6:P105', {'validate': 'list', 'source': "='Config & Targets'!$F$2:$F$5"})

        # Conditional Formats
        ws.conditional_format('A6:Q105', {'type': 'formula', 'criteria': '=AND($O6<TODAY(), $O6<>"", $N6="")', 
                                           'format': fmt.cell(bg=COLORS["red_bg"], font_color=COLORS["red_font"])})
        ws.conditional_format('A6:Q105', {'type': 'formula', 'criteria': '=AND($O6=TODAY(), $N6="")', 
                                           'format': fmt.cell(bg=COLORS["yellow_bg"], font_color=COLORS["yellow_font"])})

# 5. Strategic Dashboard Builder
class StrategicBuilder:
    def __init__(self, wb, fmt):
        self.wb, self.fmt = wb, fmt
        self.ws = self.wb.add_worksheet("Strategic Dashboard")

    def build(self):
        ws, fmt = self.ws, self.fmt
        ws.hide_gridlines(2)
        ws.set_column('A:G', 20)

        TR = "'Lead Tracker'!"
        CFG = "'Config & Targets'!"
        
        ws.merge_range("A1:G1", "📈 Strategic Analytics & Benchmarking", fmt.header())
        
        # --- TABLE 1: Stage Distribution ---
        row = 2
        ws.write(row, 0, "🔽 Stage Distribution", fmt.header())
        row += 1
        headers_t1 = ["Stage", "Current Sitting Active", "Lost Exactly Here", "Total Reached This Stage"]
        for c, h in enumerate(headers_t1): ws.write(row, c, h, fmt.header())
        row += 1
        
        t1_start_excel = row + 1 
        for idx, name in STAGES:
            ws.write(row, 0, name, fmt.cell(bold=True))
            ws.write_formula(row, 1, f'=COUNTIFS({TR}$G$6:$G$105, {idx}, {TR}$N$6:$N$105, "")', fmt.cell(align="center"))
            ws.write_formula(row, 2, f'=COUNTIFS({TR}$G$6:$G$105, {idx}, {TR}$N$6:$N$105, "<>")', fmt.cell(align="center", bg=COLORS["red_bg"]))
            ws.write_formula(row, 3, f'=COUNTIFS({TR}$G$6:$G$105, ">="&{idx})', fmt.cell(align="center", bold=True))
            row += 1
            
        # --- TABLE 2: Conversion Rates ---
        row += 2
        ws.write(row, 0, "📊 Funnel Conversion vs. Benchmarks", fmt.header())
        row += 1
        headers_t2 = ["Transition", "From Top Layer Count", "To Low Layer Count", "Conversion Rate", "Benchmark", "Status / Health"]
        for c, h in enumerate(headers_t2): ws.write(row, c, h, fmt.header())
        row += 1
        
        for i in range(len(STAGES)-1):
            from_row = t1_start_excel + i
            to_row = t1_start_excel + i + 1
            cfg_row = 12 + i
            curr_row = row + 1
            
            ws.write(row, 0, f"{STAGES[i][1]} → {STAGES[i+1][1]}", fmt.cell())
            ws.write_formula(row, 1, f'=D{from_row}', fmt.cell(align="center"))
            ws.write_formula(row, 2, f'=D{to_row}', fmt.cell(align="center"))
            ws.write_formula(row, 3, f'=IFERROR(C{curr_row}/B{curr_row}, "-")', fmt.cell(align="center", num_format="0.0%"))
            ws.write_formula(row, 4, f'={CFG}B{cfg_row}', fmt.cell(align="center", num_format="0.0%"))
            ws.write_formula(row, 5, f'=IF(ISNUMBER(D{curr_row}), IF(D{curr_row}>=E{curr_row}, "🟢 Optimal", IF(D{curr_row}>=E{curr_row}*0.7, "🟡 Warning", "🔴 Critical")), "-")', fmt.cell(align="center"))
            row += 1

        ws.conditional_format(f'F{row-len(STAGES)+2}:F{row}', {'type': 'text', 'criteria': 'containing', 'value': '🟢 Optimal', 'format': fmt.cell(bg=COLORS["green_bg"], font_color=COLORS["green_font"], align="center")})
        ws.conditional_format(f'F{row-len(STAGES)+2}:F{row}', {'type': 'text', 'criteria': 'containing', 'value': '🟡 Warning', 'format': fmt.cell(bg=COLORS["yellow_bg"], font_color=COLORS["yellow_font"], align="center")})
        ws.conditional_format(f'F{row-len(STAGES)+2}:F{row}', {'type': 'text', 'criteria': 'containing', 'value': '🔴 Critical', 'format': fmt.cell(bg=COLORS["red_bg"], font_color=COLORS["red_font"], align="center")})

        # --- TABLE 3: Hypothesis Engine ---
        row += 2
        ws.write(row, 0, "🔬 Hypothesis Engine", fmt.header())
        row += 1
        headers_t3 = ["Hypothesis", "Reached Outreach", "Reached Reply", "Reached Payment", "Win Rate"]
        for c, h in enumerate(headers_t3): ws.write(row, c, h, fmt.header())
        row += 1
        
        for hyp in HYPOTHESES:
            ws.write(row, 0, hyp, fmt.cell(bold=True))
            ws.write_formula(row, 1, f'=COUNTIFS({TR}$E$6:$E$105, "{hyp}", {TR}$G$6:$G$105, ">=1")', fmt.cell(align="center"))
            ws.write_formula(row, 2, f'=COUNTIFS({TR}$E$6:$E$105, "{hyp}", {TR}$G$6:$G$105, ">=2")', fmt.cell(align="center"))
            ws.write_formula(row, 3, f'=COUNTIFS({TR}$E$6:$E$105, "{hyp}", {TR}$G$6:$G$105, ">=6")', fmt.cell(align="center", bg=COLORS["green_bg"]))
            ws.write_formula(row, 4, f'=IFERROR(D{row+1}/B{row+1}, "-")', fmt.cell(align="center", num_format="0.0%"))
            row += 1

        # --- TABLE 4: Loss Analysis ---
        row += 2
        ws.write(row, 0, "⚠️ Loss Analysis", fmt.header())
        row += 1
        ws.write(row, 0, "Loss Reason", fmt.header())
        ws.write(row, 1, "Count", fmt.header())
        ws.write(row, 2, "% of Total Lost", fmt.header())
        row += 1
        
        clean_loss = [r for r in LOSS_REASONS if r != ""]
        t4_start_excel = row + 1
        for reason in clean_loss:
            ws.write(row, 0, reason, fmt.cell())
            ws.write_formula(row, 1, f'=COUNTIFS({TR}$N$6:$N$105, "{reason}")', fmt.cell(align="center"))
            row += 1
            
        t4_end_excel = row
        for i in range(len(clean_loss)):
            curr_row = t4_start_excel + i
            ws.write_formula(curr_row - 1, 2, f'=IFERROR(B{curr_row}/SUM($B${t4_start_excel}:$B${t4_end_excel}), "-")', fmt.cell(align="center", num_format="0.0%"))

if __name__ == "__main__":
    wb = xlsxwriter.Workbook(OUTPUT_FILE)
    fmt = FormatFactory(wb)
    
    ConfigBuilder(wb, fmt).build()
    TrackerBuilder(wb, fmt).build()
    StrategicBuilder(wb, fmt).build()
    
    wb.close()
    print(f"✅ فایل عملیاتی {OUTPUT_FILE} (نسخه v1.0.0) باموفقیت ایجاد شد!")