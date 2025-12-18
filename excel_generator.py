"""
Cost Sheet Excel Generator
Creates Excel cost sheets with formulas matching the original template
"""

import os
from datetime import datetime, date
from typing import Optional, List, Dict, Any
from dataclasses import dataclass, field
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter


@dataclass
class MediaEntry:
    """Data for a single media/billboard entry"""
    code: str = ""
    vendor: str = ""
    width: int = 0
    height: int = 0
    area: str = ""
    location: str = ""
    media_type: str = "Billboard"  # Billboard, DOOH, Bus Shelter, etc.
    traffic: str = "MT"  # MT (Morning Traffic), ET (Evening Traffic)
    lighting_type: str = "F-Lit"  # F-Lit, B-Lit, LED, N-Lit
    units: int = 1
    purchase_cost: float = 0
    availability: str = ""
    start_date: Optional[date] = None
    print_vendor: str = ""
    po_number: str = ""


@dataclass
class CostSheetConfig:
    """Configuration for the cost sheet"""
    client_name: str = ""
    days: int = 30
    profit_percentage: float = 1.2  # 20% markup (1.2x)
    po_prefix: str = "123/22-23"
    printing_rate_blit: float = 13  # Per sq ft for B-Lit
    printing_rate_flex: float = 8   # Per sq ft for Flex


class CostSheetGenerator:
    """Generate Excel cost sheets with all formulas"""
    
    def __init__(self, config: Optional[CostSheetConfig] = None):
        self.config = config or CostSheetConfig()
        self.wb = None
        self.ws = None
    
    def _apply_header_style(self, cell, bold=True, bg_color="1F4E79", font_color="FFFFFF"):
        """Apply header styling to a cell"""
        cell.font = Font(bold=bold, color=font_color, name="Calibri", size=10)
        cell.fill = PatternFill(start_color=bg_color, end_color=bg_color, fill_type="solid")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        cell.border = thin_border
    
    def _apply_data_style(self, cell, is_number=False):
        """Apply data cell styling"""
        cell.font = Font(name="Calibri", size=10)
        cell.alignment = Alignment(
            horizontal="right" if is_number else "left",
            vertical="center"
        )
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        cell.border = thin_border
    
    def _create_header_section(self):
        """Create the top header section with client info"""
        ws = self.ws
        
        # Row 2 - Labels
        ws['D2'] = "Sr. No."
        ws['E2'] = "Particular"
        ws.merge_cells('E2:F2')
        ws['G2'] = "Detail"
        ws.merge_cells('G2:H2')
        
        # Row 3 - Client Name
        ws['D3'] = 1
        ws['E3'] = "Client Name"
        ws.merge_cells('E3:F3')
        ws['G3'] = self.config.client_name
        ws.merge_cells('G3:H3')
        
        # Row 4 - Days
        ws['D4'] = "=D3+1"
        ws['E4'] = "Days"
        ws.merge_cells('E4:F4')
        ws['G4'] = self.config.days
        ws.merge_cells('G4:H4')
        
        # Profit configuration
        ws['X4'] = "% Profit"
        ws['Y4'] = self.config.profit_percentage
        ws.merge_cells('Y4:AB4')
        
        # PO Number
        ws['X5'] = "P.O No."
        ws['Y5'] = self.config.po_prefix
        ws.merge_cells('Y5:AB5')
        
        # Printing rates (hidden reference)
        ws['AG3'] = self.config.printing_rate_blit  # B-Lit printing rate
        ws['AG4'] = self.config.printing_rate_flex  # Flex printing rate
        
        # Client name reference
        ws['I7'] = "=G3"
    
    def _create_data_headers(self, start_row=8):
        """Create the main data table headers"""
        ws = self.ws
        
        # Main section headers
        headers = {
            'B': 'Code',
            'C': 'Vendor',
            'D': 'Sr. No.',
            'E': 'W',
            'F': 'H',
            'G': 'Sq. Ft.',
            'H': 'Area',
            'I': 'Location',
            'J': 'Media',
            'K': 'Traffic',
            'L': 'Type',
            'M': 'Units',
            'N': 'Cost PM',
            'O': 'Days',
            'P': 'Cost As per Days',
            'Q': 'P&M',
            'R': 'Total',
            'S': 'GST 18%',
            'T': 'Net Total',
            'U': 'Availability',
            'V': 'Start Date',
            'W': 'End Date',
            'X': 'Purchase',
            'Y': 'Days',
            'Z': 'Pur. P Days',
            'AA': 'Printing',
            'AB': 'Mounting',
            'AC': 'Print Ven.',
            'AD': 'Total',
            'AE': 'Profit',
            'AF': 'P.O No.',
        }
        
        for col, header in headers.items():
            cell = ws[f'{col}{start_row}']
            cell.value = header
            self._apply_header_style(cell)
        
        # Set column widths
        column_widths = {
            'B': 8, 'C': 12, 'D': 6, 'E': 5, 'F': 5, 'G': 10,
            'H': 12, 'I': 25, 'J': 12, 'K': 8, 'L': 8, 'M': 6,
            'N': 12, 'O': 6, 'P': 14, 'Q': 12, 'R': 12, 'S': 12,
            'T': 14, 'U': 12, 'V': 12, 'W': 12, 'X': 12, 'Y': 6,
            'Z': 12, 'AA': 12, 'AB': 12, 'AC': 12, 'AD': 12,
            'AE': 12, 'AF': 15
        }
        
        for col, width in column_widths.items():
            ws.column_dimensions[col].width = width
    
    def _add_data_row(self, row_num: int, entry: MediaEntry, is_first: bool = False):
        """Add a data row with all formulas"""
        ws = self.ws
        
        # Basic info
        ws[f'B{row_num}'] = entry.code
        ws[f'C{row_num}'] = entry.vendor
        
        # Sr. No. (auto-increment formula)
        if is_first:
            ws[f'D{row_num}'] = 1
        else:
            ws[f'D{row_num}'] = f'=D{row_num-1}+1'
        
        ws[f'E{row_num}'] = entry.width
        ws[f'F{row_num}'] = entry.height
        
        # Sq. Ft. formula - special calculation for Bus Shelter
        ws[f'G{row_num}'] = f'=IF(J{row_num}="Bus Shelter",(230*M{row_num}),(E{row_num}*F{row_num})*M{row_num})'
        
        ws[f'H{row_num}'] = entry.area
        ws[f'I{row_num}'] = entry.location
        ws[f'J{row_num}'] = entry.media_type
        ws[f'K{row_num}'] = entry.traffic
        ws[f'L{row_num}'] = entry.lighting_type
        ws[f'M{row_num}'] = entry.units
        
        # Cost PM = Purchase * Profit %
        if entry.purchase_cost > 0:
            ws[f'N{row_num}'] = f'=X{row_num}*$Y$4'
        else:
            ws[f'N{row_num}'] = f'=X{row_num}*$Y$4'
        
        # Days (from config)
        ws[f'O{row_num}'] = '=$G$4'
        
        # Cost As per Days
        ws[f'P{row_num}'] = f'=N{row_num}/30*O{row_num}*(M{row_num})'
        
        # P&M (Printing & Mounting) - different rates based on type
        ws[f'Q{row_num}'] = f'=IF(L{row_num}="LED",0,(IF(L{row_num}="B-Lit",G{row_num}*22*M{row_num},G{row_num}*17*M{row_num})))'
        
        # Total
        ws[f'R{row_num}'] = f'=P{row_num}+Q{row_num}'
        
        # GST 18%
        ws[f'S{row_num}'] = f'=R{row_num}*18%'
        
        # Net Total
        ws[f'T{row_num}'] = f'=R{row_num}+S{row_num}'
        
        # Availability
        ws[f'U{row_num}'] = entry.availability
        
        # Start Date
        if entry.start_date:
            ws[f'V{row_num}'] = entry.start_date
            ws[f'V{row_num}'].number_format = 'DD-MMM-YYYY'
        
        # End Date
        ws[f'W{row_num}'] = f'=V{row_num}+O{row_num}-1'
        ws[f'W{row_num}'].number_format = 'DD-MMM-YYYY'
        
        # Purchase cost
        ws[f'X{row_num}'] = entry.purchase_cost
        
        # Purchase Days
        ws[f'Y{row_num}'] = f'=O{row_num}'
        
        # Purchase per Days
        ws[f'Z{row_num}'] = f'=X{row_num}/30*Y{row_num}*M{row_num}'
        
        # Printing cost
        ws[f'AA{row_num}'] = f'=IF(Q{row_num}>1,IF(L{row_num}="B-Lit",(G{row_num}*$AG$3),(G{row_num}*$AG$4))*M{row_num},0)'
        
        # Mounting cost
        ws[f'AB{row_num}'] = f'=IF(Q{row_num}>1,(IF(C{row_num}="Roshan",G{row_num}*8,G{row_num}*4))*M{row_num},0)'
        
        # Print Vendor
        ws[f'AC{row_num}'] = entry.print_vendor
        
        # Total (Purchase side)
        ws[f'AD{row_num}'] = f'=Z{row_num}+AA{row_num}+AB{row_num}'
        
        # Profit
        ws[f'AE{row_num}'] = f'=R{row_num}-AD{row_num}'
        
        # P.O Number
        ws[f'AF{row_num}'] = f'="PO/"&C{row_num}&"/"&$Y$5'
        
        # Apply styling to all data cells
        for col in range(2, 33):  # B to AF
            cell = ws.cell(row=row_num, column=col)
            self._apply_data_style(cell, is_number=(col not in [3, 8, 9, 10, 12, 21, 29]))
    
    def _add_ppt_merge_columns(self, row_num: int):
        """Add the PPT merge name formula column"""
        ws = self.ws
        
        # BU column - Merge Name for PPT
        ws[f'BU{row_num}'] = f'=CONCATENATE(BH{row_num}," ",BI{row_num},","," ",BE{row_num},"x",BF{row_num},","," ",BL{row_num},","," ",BK{row_num}," ")'
    
    def _add_terms_and_conditions(self, start_row: int):
        """Add terms and conditions section"""
        ws = self.ws
        
        terms = [
            "Terms & Condition",
            "* Media's are subject to availability at the time of confirmation",
            "* Flex Printing & Mounting Charges will be additional as mentioned.",
            "* GST Will be Additional @18% on Total Amount",
            "* Any Kind of Flex Stolen or damaged due to natural calamities or any other reason, we will not be responsible",
            "* Mail Confirmation or Purchase order is Mandatory to start the campaign",
            '* 100% Payment has to be made in advance in the name of "Media Buying House LLP"',
            "* Campaign Execution will take 2 Days so Artwork has to be in Advance.",
            "* Incase of any Cancellation, You will be charged 7 Days of Rental as per the IOAAA Mandate."
        ]
        
        for i, term in enumerate(terms):
            cell = ws[f'D{start_row + i}']
            cell.value = term
            if i == 0:
                cell.font = Font(bold=True, name="Calibri", size=11)
            else:
                cell.font = Font(name="Calibri", size=10)
    
    def generate(self, entries: List[MediaEntry], output_path: str = "cost_sheet.xlsx") -> str:
        """
        Generate the cost sheet Excel file
        
        Args:
            entries: List of MediaEntry objects
            output_path: Output file path
            
        Returns:
            Path to the generated file
        """
        self.wb = Workbook()
        self.ws = self.wb.active
        self.ws.title = "Sheet1"
        
        # Create header section
        self._create_header_section()
        
        # Create data table headers
        self._create_data_headers(start_row=8)
        
        # Add data rows
        data_start_row = 9
        for i, entry in enumerate(entries):
            row_num = data_start_row + i
            self._add_data_row(row_num, entry, is_first=(i == 0))
        
        # Add terms and conditions
        terms_start_row = data_start_row + len(entries) + 5
        self._add_terms_and_conditions(terms_start_row)
        
        # Save the file
        self.wb.save(output_path)
        return output_path


def create_cost_sheet(
    entries: List[Dict],
    client_name: str = "",
    days: int = 30,
    profit_percentage: float = 1.2,
    output_path: str = "cost_sheet.xlsx"
) -> str:
    """
    Convenience function to create a cost sheet
    
    Args:
        entries: List of dictionaries with media entry data
        client_name: Client name
        days: Campaign days
        profit_percentage: Profit markup (1.2 = 20%)
        output_path: Output file path
        
    Returns:
        Path to generated file
    """
    config = CostSheetConfig(
        client_name=client_name,
        days=days,
        profit_percentage=profit_percentage
    )
    
    generator = CostSheetGenerator(config)
    
    media_entries = []
    for entry in entries:
        media_entries.append(MediaEntry(
            code=entry.get('code', ''),
            vendor=entry.get('vendor', ''),
            width=entry.get('width', 0),
            height=entry.get('height', 0),
            area=entry.get('area', ''),
            location=entry.get('location', ''),
            media_type=entry.get('media_type', 'Billboard'),
            traffic=entry.get('traffic', 'MT'),
            lighting_type=entry.get('lighting_type', 'F-Lit'),
            units=entry.get('units', 1),
            purchase_cost=entry.get('purchase_cost', 0),
            availability=entry.get('availability', ''),
            start_date=entry.get('start_date'),
            print_vendor=entry.get('print_vendor', ''),
            po_number=entry.get('po_number', '')
        ))
    
    return generator.generate(media_entries, output_path)


if __name__ == "__main__":
    # Example usage
    sample_entries = [
        MediaEntry(
            code="8758",
            vendor="Zen",
            width=20,
            height=20,
            area="Andheri",
            location="Jog Flyover",
            media_type="DOOH",
            traffic="MT",
            lighting_type="B-Lit",
            units=1,
            purchase_cost=100000,
            start_date=date(2025, 1, 5),
            print_vendor="Splash"
        ),
        MediaEntry(
            code="4543",
            vendor="Bright",
            width=40,
            height=40,
            area="Powai",
            location="towards IIT",
            media_type="Billboard",
            traffic="ET",
            lighting_type="F-Lit",
            units=1,
            purchase_cost=200000,
            start_date=date(2025, 1, 5)
        )
    ]
    
    config = CostSheetConfig(
        client_name="Test Client",
        days=30,
        profit_percentage=1.2
    )
    
    generator = CostSheetGenerator(config)
    result = generator.generate(sample_entries, "sample_cost_sheet.xlsx")
    print(f"Cost sheet generated: {result}")
