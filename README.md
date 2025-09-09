# BOM Component Counter & Analyzer

A modern, feature-rich web application for analyzing Excel BOM (Bill of Materials) files to count different component types for PCB assembly quoting purposes. Built with HTML5, CSS3, and modern JavaScript with a beautiful red-blue gradient design and smooth animations.

## 🚀 Features

### Core Functionality
- **Modern UI**: Beautiful red-blue diagonal gradient design with smooth animations and glass-morphism effects
- **Excel Support**: Handles both .xlsx and .xls files with robust header detection
- **Smart Auto-classification**: Automatically categorizes components based on description, footprint, and value patterns
- **Manual Correction**: Interactive dropdown menus for manual classification adjustments
- **Custom Categories**: Add, manage, and delete custom component categories with persistent storage
- **Results Export**: Download analysis results as formatted Excel files with styling
- **Data Persistence**: Save, retrieve, edit, and delete analysis results using localStorage
- **Responsive Design**: Optimized for desktop and mobile devices

### Advanced Features
- **Drag & Drop Upload**: Intuitive file upload with visual feedback
- **Smart Column Detection**: Automatically finds relevant columns regardless of file structure
- **Component Review Ordering**: Intelligent sorting for efficient manual review
- **Visual Analytics**: Interactive doughnut charts for component distribution
- **Assembly Name Management**: Save results with custom assembly names
- **Custom Confirmation System**: Modern modal dialogs instead of browser alerts
- **Smart Navigation**: Previous button intelligently enabled/disabled based on context
- **Saved Results Display**: Beautiful card-based grid with animations on home page
- **Toast Notifications**: Animated feedback system for user actions
- **Error Handling**: Comprehensive error messages and validation
- **Reference Limiting**: Smart display of reference designators (max 5 with overflow indicator)
- **Data Management**: Clear all history functionality with confirmation dialogs

## 🏷️ Component Categories

The application automatically classifies components into these categories:

| Category | Description | Examples |
|----------|-------------|----------|
| **SMD** | Surface Mount Devices | 0402, 0603, 0805, 1206, 1210, 2010, 2512, PLCC, SOT23, QFP |
| **QFN** | Quad Flat No-lead packages | QFN-32, QFN-48, QFN-64 |
| **DFN** | Dual Flat No-lead packages | DFN-8, DFN-10, DFN-14 |
| **Thru-hole** | Through-hole components | Headers, connectors, DIP, PDIP, CDIP, CERDIP |
| **BGA** | Ball Grid Array packages | BGA-256, FBGA, PBGA |
| **UBGA** | Micro Ball Grid Array packages | UBGA-100, MicroBGA |
| **DO NOT PLACE** | Components not to be assembled | DNP, DNI, DNS, NF, N/A, OMIT, DO NOT STUFF |
| **Misc** | Miscellaneous or unclassified components | Unclear or custom components |

## 🛠️ Technologies Used

### Frontend Stack
- **HTML5**: Semantic markup with modern features
- **CSS3**: Advanced styling with gradients, animations, and responsive design
- **Vanilla JavaScript (ES6+)**: Modern JavaScript without frameworks
- **SheetJS (xlsx)**: Excel file processing and generation
- **Chart.js**: Interactive data visualization

### Key JavaScript Features
- **ES6 Classes**: Object-oriented architecture
- **Async/Await**: Modern asynchronous programming
- **LocalStorage API**: Client-side data persistence
- **File API**: Drag & drop file handling
- **Canvas API**: Chart rendering
- **Regular Expressions**: Advanced pattern matching

### CSS Features
- **CSS Grid & Flexbox**: Modern layout systems
- **CSS Variables**: Dynamic theming
- **CSS Animations**: Smooth transitions and effects
- **Media Queries**: Responsive design
- **Glass-morphism**: Modern UI effects

## 📋 How to Use

### 1. Upload BOM File
- **Drag & Drop**: Drag your Excel file onto the upload area
- **File Selection**: Click "Choose File" to browse for files
- **Supported Formats**: .xlsx and .xls files
- **Auto-Detection**: The application automatically finds relevant columns

### 2. Review Classifications
- **Auto-Classification**: Components are automatically categorized
- **Review Order**: Components appear in optimized review sequence:
  1. Misc (need manual review)
  2. QFN, DFN, BGA, UBGA (specialized components)
  3. Thru-hole (connectors, headers)
  4. SMD (most common components)
  5. DO NOT PLACE (excluded components)
- **Manual Correction**: Use dropdown menus to fix classifications
- **Re-classify**: Click "Re-classify" to run auto-classification again
- **Generate Results**: Click when satisfied with classifications

### 3. View & Export Results
- **Summary Table**: Component counts by category
- **Visual Chart**: Interactive doughnut chart
- **Excel Export**: Download formatted results with totals
- **Save Results**: Store analysis with custom assembly name

### 4. Manage Data
- **Custom Categories**: Add project-specific categories
- **Saved Results**: View, load, and delete previous analyses from beautiful card grid
- **Assembly Names**: Organize results by assembly name
- **Data Management**: Clear all history with confirmation dialogs
- **Smart Navigation**: Previous button adapts based on navigation context

## 📁 File Format Requirements

### Required Columns (Auto-detected)
Your Excel BOM file should contain these columns (names are flexible):

| Column | Purpose | Example | Required |
|--------|---------|---------|----------|
| **Reference Designator** | Component references | R1, C2, U3, J4 | ✅ Required |
| **Value** | Component values | 10K, 100nF, 3.3V | ✅ Required |
| **Quantity** | Component counts | 100, 50, 25 | ✅ Required |
| **Description** | Component descriptions | Ceramic Capacitor, Resistor | ⭐ Recommended |
| **Footprint** | Package types | 0402, 0805, QFN-32 | ⭐ Recommended |

### File Structure Tips
- **Headers**: Can be in any row (auto-detected)
- **Metadata**: Files with metadata at the top are supported
- **Flexible Names**: Column names are flexible (e.g., "Part Number" = "Reference Designator")
- **Quantity Required**: Quantity column is essential for accurate component counting
- **Missing Data**: If quantity is missing, the application will default to 1

### File Size & Performance Limits
| Metric | Recommended | Maximum | Notes |
|--------|-------------|---------|-------|
| **File Size** | Up to 10 MB | 25 MB | Browser file upload limit |
| **Components** | Up to 1,000 | 5,000 | Processing time increases with size |
| **Processing Time** | 2-5 seconds | 10-30 seconds | For large files (>500 components) |
| **Memory Usage** | Standard | High | Very large files may require more browser memory |

### Example BOM Structure
```
Reference Designator | Value | Description | Footprint | Quantity
R1, R2, R3          | 10K   | Resistor    | 0402      | 100
C1, C2              | 100nF | Capacitor   | 0805      | 50
U1                  | -     | MCU         | QFN-32    | 25
J1                  | -     | Header      | T/H       | 10
```

## 🧠 Classification Logic

### SMD Components (Highest Priority)
- **Keywords**: chip resistor, ceramic capacitor, capacitor, resistor, inductor
- **Footprints**: 0402, 0603, 0805, 1206, 1210, 2010, 2512
- **Packages**: SMD, surface mount, PLCC, SOT23, SOT89, SOT143, SSOT, QFP, LQFP, TQFP, PQFP, VQFP

### QFN Components
- **Keywords**: QFN, quad flat no-lead, quad flat no lead

### DFN Components
- **Keywords**: DFN, dual flat no-lead, dual flat no lead

### BGA Components
- **Keywords**: BGA, ball grid array, FBGA, PBGA

### UBGA Components
- **Keywords**: UBGA, micro ball grid array, microbga

### Thru-hole Components
- **Keywords**: T/H, thru hole, through hole, thru-hole, through-hole
- **Components**: header, connector, DIP, PDIP, CDIP, CERDIP
- **Packages**: radial, axial, pin, socket

### DO NOT PLACE Components
- **Keywords**: NOB, not on board, not assembled, DNP, do not place, do not populate, DNI, do not install, do not insert, DNS, do not stuff, do not solder, NF, no fit, not fitted, N/A, not applicable, not available, OMIT, omitted, omitting, do not mount, not mounted, not populated, not stuffed
- **Pattern Matching**: Uses word boundaries to prevent false positives

## 🎯 Application Functions

### Core Functions
- **File Processing**: Excel parsing with SheetJS
- **Data Analysis**: Component classification and counting
- **UI Management**: Multi-step workflow with navigation
- **Data Persistence**: localStorage for custom categories and saved results
- **Export Generation**: Excel file creation with formatting
- **Error Handling**: Comprehensive validation and user feedback

### Advanced Functions
- **Smart Sorting**: Optimized component review ordering
- **Pattern Matching**: Regular expression-based classification
- **Reference Management**: Smart display of component references
- **Chart Generation**: Interactive data visualization
- **Modal Management**: Category and results management dialogs
- **Toast System**: Animated notification system

## 🌐 Browser Compatibility

| Browser | Minimum Version | Features |
|---------|----------------|----------|
| **Chrome** | 60+ | Full support |
| **Firefox** | 55+ | Full support |
| **Safari** | 12+ | Full support |
| **Edge** | 79+ | Full support |

## 📂 File Structure

```
├── index.html          # Main HTML structure with modern UI
├── styles.css          # CSS styles with red-blue gradient and animations
├── script.js           # JavaScript application logic (1,124 lines)
├── sample_bom.csv      # Sample BOM file for testing
├── sample_bom.xlsx     # Sample Excel BOM file (excluded from git)
├── .gitignore          # Git ignore file (excludes .xlsx files)
└── README.md           # This comprehensive documentation
```

## 🚀 Getting Started

1. **Open Application**: Open `index.html` in a modern web browser
2. **Test with Sample**: Use the provided `sample_bom.xlsx` file for testing
3. **Upload Your BOM**: Drag & drop or select your Excel BOM file
4. **Review & Correct**: Check auto-classifications and make corrections
5. **Generate Results**: View summary and download Excel report

## ❓ Frequently Asked Questions

### **Q: What file formats are supported?**
A: The application supports both .xlsx and .xls Excel files. CSV files can be converted to Excel format for use.

### **Q: Can I use files with metadata at the top?**
A: Yes! The application automatically detects headers in any row, so files with metadata, company info, or other data at the top are fully supported.

### **Q: What if my column names are different?**
A: The application auto-detects columns based on common names. For example, "Part Number" will be recognized as "Reference Designator", and "Description" as "Value".

### **Q: Do I need all columns?**
A: Reference, Value, and Quantity are required for accurate calculations. Description and Footprint improve classification accuracy.

### **Q: How big can my BOM file be?**
A: Recommended up to 10 MB (1,000 components) for best performance. Maximum 25 MB (5,000 components). Larger files will take longer to process.

### **Q: How accurate is the auto-classification?**
A: The classification is highly accurate for standard components. SMD components are prioritized to prevent misclassification. Manual correction is always available via dropdown menus.

### **Q: Can I add custom categories?**
A: Yes! You can add custom categories that will be available in all future analyses. These are saved locally and persist between sessions.

### **Q: What happens to my saved results?**
A: All saved results are stored locally in your browser using localStorage. You can view, edit, delete, and reload previous analyses at any time.

### **Q: Can I edit saved results?**
A: Yes! You can load saved results into the current session for modifications, delete old results, and clear all history with confirmation dialogs.

### **Q: Why are some components classified as "Misc"?**
A: Components are classified as "Misc" when the classification logic cannot determine the component type. You can manually correct these using the dropdown menus.

### **Q: What's the difference between BGA and UBGA?**
A: BGA (Ball Grid Array) refers to standard ball grid array packages, while UBGA (Micro Ball Grid Array) refers to smaller, micro-sized BGA packages.

### **Q: How do I handle components that shouldn't be placed?**
A: Components marked with keywords like DNP, DNI, DNS, NF, N/A, OMIT, or "DO NOT PLACE" are automatically classified as "DO NOT PLACE" and won't be counted in assembly quotes.

### **Q: Can I use this for large BOM files?**
A: Yes, the application can handle large BOM files. For files with hundreds of components, the review process is optimized with smart ordering to make manual corrections efficient.

### **Q: What if I make a mistake in classification?**
A: You can always go back to the classification screen using the "Previous" button (when available), make corrections, and regenerate results. The Previous button is intelligently enabled/disabled based on your navigation context.

### **Q: How do I clear all saved data?**
A: You can delete individual saved results using the delete button on each card, or use the "Clear All History" button on the home page with confirmation dialog. The application will continue to work with default categories.

## 🔧 Troubleshooting

### File Upload Issues
- **Corrupted Files**: Ensure your Excel file is not corrupted
- **Column Detection**: Check that the file contains recognizable column headers
- **Format Issues**: Try converting to .xlsx format if using .xls
- **Large Files**: Very large files may take longer to process

### Classification Issues
- **Review Logic**: Check the classification logic in this README
- **Manual Correction**: Use dropdown menus for edge cases
- **Custom Categories**: Add custom categories for specific component types
- **Re-classification**: Use the "Re-classify" button to run auto-classification again

### Performance Issues
- **Large BOMs**: Files with >500 components may take longer to process (10-30 seconds)
- **File Size**: Keep files under 10 MB for optimal performance, maximum 25 MB
- **Component Count**: Recommended up to 1,000 components, maximum 5,000
- **Storage**: Clear saved results periodically to free up localStorage space
- **Browser**: Ensure you're using a modern browser with sufficient memory
- **Processing Time**: Very large files may require patience during upload and classification

### UI Issues
- **Responsive Design**: The application adapts to different screen sizes
- **Mobile Use**: Touch-friendly interface for mobile devices
- **Browser Compatibility**: Use a modern browser for best experience

## 📞 Support

For issues or questions:
1. **Check FAQ**: Review the frequently asked questions above
2. **File Format**: Ensure your BOM file meets the format requirements
3. **Browser**: Use a modern browser with JavaScript enabled
4. **Classification**: Review the classification logic for your component types

## 🎉 Features Summary

✅ **Modern UI** with red-blue gradient and animations  
✅ **Excel Support** for .xlsx and .xls files  
✅ **Smart Auto-classification** with pattern matching  
✅ **Manual Correction** via dropdown menus  
✅ **Custom Categories** with persistent storage  
✅ **Results Export** as formatted Excel files  
✅ **Data Persistence** for saved results  
✅ **Responsive Design** for all devices  
✅ **Drag & Drop** file upload  
✅ **Visual Analytics** with interactive charts  
✅ **Error Handling** with user-friendly messages  
✅ **Assembly Management** with custom names  
✅ **Optimized Review** with smart component ordering  
✅ **Custom Confirmation System** with modern modal dialogs  
✅ **Smart Navigation** with context-aware Previous button  
✅ **Card-based Results Display** with animations  
✅ **Data Management** with clear all history functionality  
✅ **Production Ready** with optimized, clean code  

---

*Built with ❤️ using HTML5, CSS3, and modern JavaScript*