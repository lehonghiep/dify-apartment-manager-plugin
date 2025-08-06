# 🏢 Apartment Manager Plugin for Dify

A comprehensive apartment management tool that creates Excel reports from apartment data including prices, names, and detailed information following Vietnamese real estate standards.

## ✨ Features

- 📊 **Excel Report Generation**: Creates professional TTC (NVN) format Excel files
- 💰 **Price Calculations**: Automatic discount calculations (Early Bird 1%, Monthly 2%, Standard 6%)
- 🧾 **VAT Processing**: Built-in 10% VAT calculations
- 📋 **User Input Validation**: Mandatory fields validation (Creation Date, Unit Code, Area)
- 🌐 **Multilingual Support**: English, Chinese, Vietnamese interface
- 🎨 **Professional Styling**: Matches Vietnamese real estate report templates

## 📦 Installation

### Method 1: Direct Upload (.difypkg file)
1. Download the latest release from [Releases](../../releases)
2. In your Dify workspace, go to Plugins → Install Plugin → Via Local File
3. Upload the `apartment-manager-clean.difypkg` file

### Method 2: Install via GitHub Repository
1. In your Dify workspace, go to Plugins → Install Plugin → Via GitHub
2. Enter repository URL: `https://github.com/hieplh4/dify-apartment-manager-plugin`
3. Select version and package file
4. Click Install

## 🛠️ Usage

### Required Parameters:
- **Creation Date** (creation_date): Date when the report is generated (format: YYYY-MM-DD)
- **Unit Code** (unit_code): Apartment unit identifier/name
- **Area** (area): Net floor area in square meters
- **Apartment Info** (apartment_info): Additional apartment details including prices

### Example Input:
```json
{
  "creation_date": "2025-08-06",
  "unit_code": "CT2A-1001",
  "area": "85.5",
  "apartment_info": "Giá bán: 4.5 tỷ VNĐ, Tầng 10, Hướng Đông Nam"
}
```

### Output:
- Professional Excel file in TTC (NVN) format
- Automatic price calculations with discounts
- VAT and maintenance fee calculations
- Formatted according to Vietnamese real estate standards

## 📋 Requirements

- Python 3.8+
- Dependencies:
  - openpyxl >= 3.1.0
  - pandas >= 2.0.0
  - xlsxwriter >= 3.1.0
  - python-dotenv
  - requests

## 🔧 Development

### Project Structure:
```
apartment-manager-plugin/
├── manifest.yaml                    # Plugin metadata
├── main.py                         # Entry point
├── requirements.txt                # Python dependencies
├── _assets/
│   └── apartment.png              # Plugin icon
├── provider/
│   ├── apartment_manager.py       # Provider implementation
│   └── apartment_manager.yaml     # Provider configuration
└── tools/
    ├── apartment_excel_generator.py   # Tool implementation
    └── apartment_excel_generator.yaml # Tool configuration
```

### Local Development:
1. Clone this repository
2. Install Dify Plugin Development Tools
3. Run `dify plugin dev` for local testing
4. Package with `dify plugin package ./apartment-manager-plugin`

## 📄 License

MIT License - feel free to use and modify for your projects.

## 🤝 Contributing

1. Fork the repository
2. Create a feature branch (`git checkout -b feature/amazing-feature`)
3. Commit your changes (`git commit -m 'Add amazing feature'`)
4. Push to branch (`git push origin feature/amazing-feature`)
5. Open a Pull Request

## 📞 Support

- **Issue Tracker**: [GitHub Issues](../../issues)
- **Email**: hieplh4@example.com
- **Documentation**: [Dify Plugin Development Guide](https://docs.dify.ai/plugin-dev-en)

## 🎯 Use Cases

- Real estate agencies for customer quotations
- Property developers for unit pricing reports
- Investment consultants for property analysis
- Internal reporting for real estate companies

## 📊 Sample Output

The plugin generates Excel files with:
- Customer information section
- Unit details and specifications
- Price breakdown with discounts
- VAT and maintenance fee calculations
- Payment schedule options
- Professional Vietnamese formatting

---

**Made with ❤️ for Vietnamese Real Estate Industry**
