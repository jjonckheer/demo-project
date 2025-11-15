# PDF to Excel Add-in

A powerful Excel add-in that converts PDF files into Excel spreadsheets with automatic table detection and formatting.

## Features

- **PDF to Excel Conversion**: Extract text and tables from PDF files directly into Excel
- **Automatic Table Detection**: Intelligently identifies and structures tabular data
- **Page Range Selection**: Convert specific pages or entire documents
- **Formatting Preservation**: Maintains data structure with optional formatting
- **User-Friendly Interface**: Simple drag-and-drop interface in Excel's task pane
- **Progress Tracking**: Real-time progress updates during conversion

## Installation

### Prerequisites

- Node.js (v14 or higher)
- npm or yarn
- Microsoft Excel (Desktop or Excel Online)

### Setup

1. Clone the repository:
   ```bash
   git clone <repository-url>
   cd demo-project
   ```

2. Install dependencies:
   ```bash
   npm install
   ```

3. Build the project:
   ```bash
   npm run build
   ```

## Development

### Running in Development Mode

1. Start the development server:
   ```bash
   npm run dev
   ```

2. In a separate terminal, start the Office add-in:
   ```bash
   npm start
   ```

3. Excel will open with the add-in loaded in the task pane

### Project Structure

```
pdf-to-excel-addin/
├── src/
│   ├── taskpane/
│   │   ├── taskpane.html    # Main UI
│   │   ├── taskpane.js      # Conversion logic
│   │   └── taskpane.css     # Styling
│   └── commands/
│       ├── commands.html    # Office commands
│       └── commands.js      # Command handlers
├── manifest.xml             # Office add-in manifest
├── webpack.config.js        # Build configuration
└── package.json            # Project dependencies
```

## Usage

1. **Open Excel** and look for the "PDF Tools" section in the Home ribbon
2. **Click "Convert PDF"** to open the task pane
3. **Select a PDF file** using the file picker
4. **Configure options**:
   - Auto-detect tables: Automatically identify tabular data
   - Preserve formatting: Apply styling to the Excel output
   - Start/End page: Specify which pages to convert
5. **Click "Convert to Excel"** to start the conversion
6. The data will be inserted into a new worksheet in your workbook

## How It Works

The add-in uses PDF.js to parse PDF files and extract text content. It then:

1. Reads the PDF file structure page by page
2. Extracts text items with their positions
3. Groups items by Y-coordinate to identify rows
4. Groups items by X-coordinate to identify columns
5. Writes the structured data to Excel using Office.js
6. Applies formatting and styling as specified

## Conversion Options

- **Auto-detect tables**: When enabled, the add-in attempts to identify column boundaries and group related text
- **Preserve formatting**: Applies borders, header styling, and auto-fits columns
- **Page range**: Convert specific pages or all pages (set end page to 0 for all pages)

## Limitations

- PDF files with images or scanned content may not convert well (OCR not supported)
- Complex multi-column layouts may require manual adjustment
- Very large PDF files may take longer to process
- Table detection works best with well-structured PDF documents

## Technologies Used

- **Office.js**: Microsoft Office JavaScript API for Excel integration
- **PDF.js**: Mozilla's PDF parsing library
- **Webpack**: Module bundling and build tool
- **HTML/CSS/JavaScript**: Core web technologies

## Browser Support

- Microsoft Edge (Chromium)
- Google Chrome
- Safari
- Firefox

## Troubleshooting

**Issue**: Add-in doesn't load
- Ensure the development server is running on port 3000
- Check that your Excel version supports Office Add-ins
- Clear Office cache and reload

**Issue**: PDF conversion returns no data
- The PDF may contain images or scanned content
- Try a PDF with selectable text
- Check browser console for errors

**Issue**: Table structure is incorrect
- Disable "Auto-detect tables" for simpler parsing
- Adjust the conversion manually after import

## Contributing

Contributions are welcome! Please feel free to submit a Pull Request.

## License

MIT License - feel free to use this project for personal or commercial purposes.

## Support

For issues and questions, please open an issue on GitHub.