#!/usr/bin/env python3

import json
from datetime import datetime
import os
import tempfile
import traceback
from typing import Any
from collections.abc import Generator
from dify_plugin import Tool
from dify_plugin.entities.tool import ToolInvokeMessage
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

class ApartmentExcelGeneratorTool(Tool):
    """
    Dify Tool để tạo Excel file giống y hệt sheet "Phương án TTC (NVN)" 
    từ thông tin căn hộ đầu vào.
    """
    
    def _invoke(self, tool_parameters: dict[str, Any]) -> Generator[ToolInvokeMessage, None, None]:
        """
        Tạo Excel file từ thông tin căn hộ theo format TTC NVN.
        Yêu cầu người dùng nhập: creation_date, unit_code, area
        """
        try:
            # Parse input parameters
            apartments_json = tool_parameters.get('apartments_data', '[]')
            file_name = tool_parameters.get('file_name', '')
            
            # REQUIRED USER INPUTS
            creation_date = tool_parameters.get('creation_date')
            unit_code = tool_parameters.get('unit_code') 
            area = tool_parameters.get('area')
            
            # Parse apartments data if it's a string
            if isinstance(apartments_json, str):
                try:
                    apartments_data = json.loads(apartments_json)
                except json.JSONDecodeError:
                    # If not JSON, treat as single apartment name/info  
                    name = apartments_json or "CT2A"
                    price = tool_parameters.get('price', '3000000000')
                    apartments_data = [{'name': name, 'price': price}]
            else:
                apartments_data = apartments_json
            
            # Ensure we have at least one apartment
            if not apartments_data:
                apartments_data = [{'name': 'CT2A', 'price': '3000000000'}]
            
            # Create TTC NVN Excel file with required user inputs
            excel_file_path = self._create_ttc_nvn_excel(
                apartments_data, 
                file_name,
                creation_date=creation_date,
                unit_code=unit_code, 
                area=area
            )
            
            # Get file info
            file_size = os.path.getsize(excel_file_path)
            filename = os.path.basename(excel_file_path)
            
            yield self.create_text_message(
                f"""✅ Đã tạo thành công file Excel Phương án TTC (NVN)!

📁 Tên file: {filename}  
💾 Kích thước: {file_size:,} bytes
📊 Format: Giống y hệt sheet "Phương án TTC (NVN)" từ template gốc

🏠 Thông tin người dùng đã nhập:
• Ngày lập: {creation_date}
• Mã sản phẩm: {unit_code}
• Diện tích: {area} m²

🏠 Thông tin căn hộ:
{self._format_apartments_summary(apartments_data)}

📋 Cấu trúc file bao gồm:
• Header: BẢNG TÍNH GIÁ DỰ ÁN - Masteri Rivera DaNang - Tower B
• Thông tin chính sách bán hàng và ngày tạo (từ user input)
• Chi tiết mã sản phẩm, diện tích, giá bán thuần (từ user input)
• Các loại chiết khấu: Early Bird, KH mua trong tháng, thanh toán chuẩn
• Tính toán VAT và kinh phí bảo trì
• Tổng cần thanh toán (hiển thị màu đỏ)
• Khung định nghĩa các thuật ngữ ở bên phải

📁 File đã lưu tại: {excel_file_path}"""
            )
            
        except Exception as e:
            error_msg = f"❌ Lỗi tạo file Excel: {str(e)}"
            print(f"ERROR: {error_msg}")
            traceback.print_exc()
            raise Exception(error_msg)

    def _create_ttc_nvn_excel(self, apartments_data: list, file_name: str = None, creation_date=None, unit_code=None, area=None) -> str:
        """
        Tạo Excel file giống y hệt sheet "Phương án TTC (NVN)".
        Yêu cầu user input: creation_date, unit_code, area
        """
        
        if not file_name:
            timestamp = datetime.now().strftime('%Y.%m.%d')
            file_name = f"{timestamp} - PTG - MRD - TTC.xlsx"
        elif not file_name.endswith('.xlsx'):
            file_name = f"{file_name}.xlsx"
        
        # Validate required user inputs
        if unit_code is None or unit_code == "":
            raise ValueError("Mã sản phẩm/Tên căn hộ là thông tin bắt buộc phải nhập!")
        
        if area is None:
            raise ValueError("Diện tích thông thủy là thông tin bắt buộc phải nhập!")
        
        if creation_date is None:
            raise ValueError("Ngày lập là thông tin bắt buộc phải nhập!")
        
        # Process creation_date
        if isinstance(creation_date, str):
            try:
                # Try to parse string date
                creation_date = datetime.strptime(creation_date, '%d/%m/%Y')
            except ValueError:
                try:
                    creation_date = datetime.strptime(creation_date, '%Y-%m-%d')
                except ValueError:
                    raise ValueError("Định dạng ngày lập không hợp lệ. Vui lòng sử dụng DD/MM/YYYY hoặc YYYY-MM-DD")
        
        # Validate area is numeric
        try:
            area = float(area)
            if area <= 0:
                raise ValueError("Diện tích phải là số dương!")
        except (ValueError, TypeError):
            raise ValueError("Diện tích phải là số!")
        
        # Create workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "Phương án TTC (NVN)"
        
        # Set up styles
        title_font = Font(bold=True, size=14, color="000000")
        header_font = Font(bold=True, size=11, color="000000")
        bold_font = Font(bold=True, size=10)
        normal_font = Font(size=10)
        small_font = Font(size=9)
        
        # Border styles
        border = Border(
            left=Side(border_style="thin"),
            right=Side(border_style="thin"),
            top=Side(border_style="thin"),
            bottom=Side(border_style="thin")
        )
        
        # Alignment styles
        center_alignment = Alignment(horizontal="center", vertical="center")
        right_alignment = Alignment(horizontal="right", vertical="center")
        left_alignment = Alignment(horizontal="left", vertical="center")
        
        # Take first apartment for calculation (or use defaults)
        apt = apartments_data[0] if apartments_data else {}
        
        # Use user-provided inputs instead of apartment data
        # unit_code, area, creation_date are now required parameters from user
        base_price = self._extract_price_number(apt.get('base_price', apt.get('price', '3000000000')))
        
        # Header section - Row 1-2  
        # Row 1: BẢNG TÍNH GIÁ DỰ ÁN
        ws.merge_cells("A1:P1")
        ws["A1"] = "BẢNG TÍNH GIÁ DỰ ÁN"
        ws["A1"].font = title_font
        ws["A1"].alignment = center_alignment
        
        # Row 2: Project and Tower info
        ws.merge_cells("A2:H2")
        ws["A2"] = "Masteri Rivera DaNang"
        ws["A2"].font = title_font
        ws["A2"].alignment = center_alignment
        
        ws.merge_cells("I2:P2")
        ws["I2"] = "Tower B"
        ws["I2"].font = title_font
        ws["I2"].alignment = center_alignment
        
        # Policy period - Row 3
        ws["A3"] = "Theo chính sách bán hàng:"
        ws["A3"].font = bold_font
        ws["B3"] = "01/06/2025 - 30/06/2025"
        ws["B3"].font = normal_font
        
        # Created date - Row 4 (USER INPUT REQUIRED)
        ws["A4"] = "Lập ngày:"
        ws["A4"].font = bold_font
        ws["C4"] = creation_date  # User-provided date
        ws["C4"].number_format = "DD/MM/YYYY"
        ws["C4"].font = normal_font
        
        # Product information - Rows 5-7
        ws["A5"] = "Mã sản phẩm:"
        ws["A5"].font = bold_font
        ws["C5"] = unit_code  # User-provided unit code
        ws["C5"].font = normal_font
        
        ws["A6"] = "Diện tích thông thủy (m2):"
        ws["A6"].font = bold_font
        ws["C6"] = area  # User-provided area
        ws["C6"].font = normal_font
        ws["C6"].number_format = "0.0"
        
        ws["A7"] = "Giá bán thuần:"
        ws["A7"].font = bold_font
        ws["C7"] = base_price
        ws["C7"].font = bold_font
        ws["C7"].number_format = '#,##0'
        
        # Discount section - Rows 8-13
        # CS Quà tặng: Chiết khấu chương trình Early Bird
        ws["A8"] = "CS Quà tặng: Chiết khấu chương trình Early Bird"
        ws["A8"].font = normal_font
        ws["B8"] = 0.01  # 1%
        ws["B8"].number_format = "0.00"
        early_bird_discount = base_price * 0.01
        ws["C8"] = early_bird_discount
        ws["C8"].number_format = '#,##0'
        
        # CS Quà tặng: Chiết khấu cho KH mua trong tháng
        ws["A9"] = "CS Quà tặng: Chiết khấu cho KH mua trong tháng"
        ws["A9"].font = normal_font
        ws["B9"] = 0.02  # 2%
        ws["B9"].number_format = "0.00"
        monthly_discount = base_price * 0.02
        ws["C9"] = monthly_discount
        ws["C9"].number_format = '#,##0'
        
        # Chiết khấu thanh toán sớm
        ws["A11"] = "- Chiết khấu thanh toán sớm"
        ws["A11"].font = normal_font
        ws["B11"] = 0
        ws["B11"].number_format = "0.00"
        ws["C11"] = 0
        ws["C11"].number_format = '#,##0'
        
        # Chiết khấu thanh toán chuẩn
        ws["A12"] = "- Chiết khấu thanh toán chuẩn"
        ws["A12"].font = normal_font
        ws["B12"] = 0.06  # 6%
        ws["B12"].number_format = "0.00"
        standard_payment_discount = (base_price - early_bird_discount - monthly_discount) * 0.06
        ws["C12"] = standard_payment_discount
        ws["C12"].number_format = '#,##0'
        
        # Chiết khấu khác (CTBL)
        ws["A13"] = "- Chiết khấu khác (CTBL)"
        ws["A13"].font = normal_font
        ws["B13"] = ""
        ws["C13"] = 0
        ws["C13"].number_format = '#,##0'
        
        # Giá bán thuần sau chiết khấu - Row 14
        total_discount = early_bird_discount + monthly_discount + standard_payment_discount
        price_after_discount = base_price - total_discount
        ws["A14"] = "Giá bán thuần sau chiết khấu:"
        ws["A14"].font = bold_font
        ws["C14"] = price_after_discount
        ws["C14"].font = bold_font
        ws["C14"].number_format = '#,##0'
        
        # VAT - Row 15
        ws["A15"] = "VAT"
        ws["A15"].font = bold_font
        vat_amount = price_after_discount * 0.1
        ws["C15"] = vat_amount
        ws["C15"].font = bold_font
        ws["C15"].number_format = '#,##0'
        
        # Giá bán thuần (có VAT) sau chiết khấu - Row 16
        ws["A16"] = "Giá bán thuần (có VAT) sau chiết khấu:"
        ws["A16"].font = bold_font
        price_with_vat = price_after_discount + vat_amount
        ws["C16"] = price_with_vat
        ws["C16"].font = bold_font
        ws["C16"].number_format = '#,##0'
        
        # Kinh phí bảo trì - Row 17
        ws["A17"] = "Kinh phí bảo trì:"
        ws["A17"].font = bold_font
        maintenance_fee = area * 15000000  # 15 triệu/m2
        ws["C17"] = maintenance_fee
        ws["C17"].font = bold_font
        ws["C17"].number_format = '#,##0'
        
        # Tổng cần thanh toán - Row 18
        ws["A18"] = "Tổng cần thanh toán (Bao gồm VAT + KPBT):"
        ws["A18"].font = Font(bold=True, size=12, color="FF0000")  # Red color like in original
        total_payment = price_with_vat + maintenance_fee
        ws["C18"] = total_payment
        ws["C18"].font = Font(bold=True, size=12, color="FF0000")
        ws["C18"].number_format = '#,##0'
        
        # Definitions section (merged cell E3:J18)
        ws.merge_cells("E3:J18")
        definitions_text = """Định nghĩa:
(1) Giá bán thuần : Là giá bán trước VAT và KPBT của sản phẩm chưa trừ đi các hình thức chiết khấu.
(2) Chiết khấu : Được trừ vào giá bán thuần.
(3) Giá bán thuần sau chiết khấu : Là (1) Giá bán thuần - (2) Chiết khấu (nếu có).
(4) Giá bán thuần (có VAT) sau chiết khấu: Là ( 3 ) Giá bán thuần sau chiết khấu + VAT
(5) Kinh phí bảo trì: Là chi phí bảo trì của KH (chi phí này sẽ không được Ngân hàng tài trợ).
(6) Giá bán thuần (gồm VAT và KPBT) sau chiết khấu: Là (4) Giá bán thuần (có VAT) sau chiết khấu + (5) Kinh phí bảo trì"""
        
        ws["E3"] = definitions_text
        ws["E3"].font = small_font
        ws["E3"].alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        ws["E3"].border = border
        
        # Auto-adjust column widths
        column_widths = {
            'A': 35,  # Description column
            'B': 12,  # Percentage column
            'C': 18,  # Amount column
            'D': 5,   # Spacer
            'E': 80,  # Definitions (will be adjusted by merge)
            'F': 15,
            'G': 15,
            'H': 15,
            'I': 15,
            'J': 15
        }
        
        for column, width in column_widths.items():
            ws.column_dimensions[column].width = width
        
        # Set row heights for better appearance
        ws.row_dimensions[1].height = 20
        ws.row_dimensions[3].height = 16
        ws.row_dimensions[18].height = 18
        
        # Save file to temp directory
        temp_dir = tempfile.gettempdir()
        output_path = os.path.join(temp_dir, file_name)
        wb.save(output_path)
        
        return output_path

    def _extract_price_number(self, price_str) -> float:
        """Extract numeric value from price string."""
        if isinstance(price_str, (int, float)):
            return float(price_str)
        
        if isinstance(price_str, str):
            import re
            clean_price = re.sub(r'[^\d.]', '', price_str)
            try:
                if clean_price:
                    return float(clean_price)
            except ValueError:
                pass
        
        return 3000000000  # Default value (3 billion)
    
    def _format_apartments_summary(self, apartments_data: list) -> str:
        """Format apartments data for summary display."""
        if not apartments_data:
            return "Không có dữ liệu căn hộ"
        
        summary_lines = []
        for i, apt in enumerate(apartments_data[:3], 1):  # Limit to first 3
            name = apt.get('name', apt.get('unit_code', f'Căn hộ {i}'))
            price = self._extract_price_number(apt.get('price', apt.get('base_price', 0)))
            area = apt.get('area', 'N/A')
            summary_lines.append(f"• {name}: {price:,.0f} VNĐ - {area} m²")
        
        if len(apartments_data) > 3:
            summary_lines.append(f"• ... và {len(apartments_data) - 3} căn hộ khác")
        
        return "\n".join(summary_lines)
