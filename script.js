// BOM Component Counter Application
class BOMAnalyzer {
    constructor() {
        this.components = [];
        this.categories = ['SMD', 'QFN', 'DFN', 'Thru-hole', 'BGA', 'UBGA', 'DO NOT PLACE', 'Misc'];
        this.customCategories = this.loadCustomCategories();
        this.savedResults = this.loadSavedResults();
        this.currentStep = 'upload';
        this.init();
    }

    init() {
        this.setupEventListeners();
        this.updateCategoriesList();
        this.updateSavedResultsList();
    }

    setupEventListeners() {
        // File upload
        const fileInput = document.getElementById('file-input');
        const uploadArea = document.getElementById('upload-area');
        
        fileInput.addEventListener('change', (e) => this.handleFileUpload(e));
        
        // Drag and drop
        uploadArea.addEventListener('dragover', (e) => this.handleDragOver(e));
        uploadArea.addEventListener('dragleave', (e) => this.handleDragLeave(e));
        uploadArea.addEventListener('drop', (e) => this.handleDrop(e));
        
        // Classification controls
        document.getElementById('home-btn').addEventListener('click', () => this.goHome());
        document.getElementById('reclassify-btn').addEventListener('click', () => this.reclassifyComponents());
        document.getElementById('proceed-btn').addEventListener('click', () => this.generateResults());
        
        // Category management in classification section
        document.getElementById('add-category-btn-classification').addEventListener('click', () => this.addCustomCategoryFromClassification());
        document.getElementById('new-category-input-classification').addEventListener('keypress', (e) => {
            if (e.key === 'Enter') this.addCustomCategoryFromClassification();
        });
        document.getElementById('manage-categories-btn-classification').addEventListener('click', () => this.openCategoriesModal());
        
        // Results actions
        document.getElementById('previous-btn').addEventListener('click', () => this.goToPreviousStep());
        document.getElementById('download-excel-btn').addEventListener('click', () => this.downloadExcel());
        
        // Save results button - with error handling
        const saveResultsBtn = document.getElementById('save-results-btn');
        if (saveResultsBtn) {
            saveResultsBtn.addEventListener('click', (e) => {
                e.preventDefault();
                this.saveResults();
            });
            
            // Ensure button is clickable
            saveResultsBtn.style.cursor = 'pointer';
            saveResultsBtn.disabled = false;
        }
        
        document.getElementById('new-analysis-btn').addEventListener('click', () => this.newAnalysis());
        document.getElementById('clear-all-history-btn').addEventListener('click', () => this.clearAllHistory());
        
        // Custom categories
        document.getElementById('add-category-btn').addEventListener('click', () => this.addCustomCategory());
        document.getElementById('new-category-input').addEventListener('keypress', (e) => {
            if (e.key === 'Enter') this.addCustomCategory();
        });

        // Toast dismiss functionality
        document.getElementById('error-toast').addEventListener('click', () => this.hideAllToasts());
        document.getElementById('success-toast').addEventListener('click', () => this.hideAllToasts());
        
        // Confirmation modal functionality
        document.getElementById('confirm-cancel').addEventListener('click', () => this.closeConfirmationModal());
        document.getElementById('confirm-ok').addEventListener('click', () => this.confirmAction());

        // Assembly name input Enter key
        const assemblyNameInput = document.getElementById('assembly-name-input');
        if (assemblyNameInput) {
            assemblyNameInput.addEventListener('keypress', (e) => {
                if (e.key === 'Enter') {
                    this.saveResults();
                }
            });
        } else {
            console.error('Assembly name input not found');
        }
    }

    handleDragOver(e) {
        e.preventDefault();
        e.currentTarget.classList.add('dragover');
    }

    handleDragLeave(e) {
        e.preventDefault();
        e.currentTarget.classList.remove('dragover');
    }

    handleDrop(e) {
        e.preventDefault();
        e.currentTarget.classList.remove('dragover');
        const files = e.dataTransfer.files;
        if (files.length > 0) {
            this.processFile(files[0]);
        }
    }

    handleFileUpload(e) {
        const file = e.target.files[0];
        if (file) {
            this.processFile(file);
        }
    }

    async processFile(file) {
        try {
            this.showLoading();
            
            // Validate file type
            if (!file.name.match(/\.(xlsx|xls)$/i)) {
                throw new Error('Please select a valid Excel file (.xlsx or .xls)');
            }
            
            // Validate file size (max 10MB)
            if (file.size > 10 * 1024 * 1024) {
                throw new Error('File size too large. Please select a file smaller than 10MB');
            }
            
            const data = await this.readExcelFile(file);
            this.components = this.parseBOMData(data);
            this.currentSavedResult = null; // Clear any saved result data when processing new file
            this.autoClassifyComponents();
            this.showClassificationStep();
            this.hideLoading();
            this.showSuccess(`File processed successfully! Found ${this.components.length} components.`);
        } catch (error) {
            this.hideLoading();
            console.error('File processing error:', error);
            this.showError('Error processing file: ' + error.message);
        }
    }

    readExcelFile(file) {
        return new Promise((resolve, reject) => {
            const reader = new FileReader();
            reader.onload = (e) => {
                try {
                    const data = new Uint8Array(e.target.result);
                    const workbook = XLSX.read(data, { type: 'array' });
                    const sheetName = workbook.SheetNames[0];
                    const worksheet = workbook.Sheets[sheetName];
                    const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
                    resolve(jsonData);
                } catch (error) {
                    reject(error);
                }
            };
            reader.onerror = () => reject(new Error('Failed to read file'));
            reader.readAsArrayBuffer(file);
        });
    }

    parseBOMData(data) {
        if (!data || data.length < 2) {
            throw new Error('Invalid Excel file format');
        }

        // Find the header row by looking for common BOM column names
        let headerRowIndex = this.findHeaderRow(data);
        if (headerRowIndex === -1) {
            throw new Error('Could not find header row with Part Number and Description columns');
        }

        const headers = data[headerRowIndex];
        const rows = data.slice(headerRowIndex + 1);
        const components = [];

        // Auto-detect relevant columns
        const referenceCol = this.findColumn(headers, ['part', 'part number', 'partnumber', 'ref', 'reference', 'designator', 'reference designator']);
        const valueCol = this.findColumn(headers, ['value', 'part value', 'component value']);
        const descriptionCol = this.findColumn(headers, ['description', 'desc', 'component', 'part description', 'part name']);
        const footprintCol = this.findColumn(headers, ['footprint', 'package', 'pkg', 'footprint type', 'package type']);
        const quantityCol = this.findColumn(headers, ['quantity', 'qty', 'count', 'amount']);

        if (referenceCol === -1 || valueCol === -1) {
            const availableHeaders = headers.map(h => `"${h}"`).join(', ');
            throw new Error(`Required columns not found. Available headers: ${availableHeaders}\n\nPlease ensure your BOM has columns with headers like:\n- Reference Designator (or Part Number, Ref, etc.)\n- Value (or Description, Component Value, etc.)\n\nSee the file format requirements below for more details.`);
        }

        rows.forEach((row, index) => {
            if (row.length === 0) return; // Skip empty rows

            const component = {
                id: index,
                reference: row[referenceCol] || '',
                value: row[valueCol] || '',
                description: descriptionCol !== -1 ? (row[descriptionCol] || '') : '',
                footprint: footprintCol !== -1 ? (row[footprintCol] || '') : '',
                quantity: quantityCol !== -1 ? (parseInt(row[quantityCol]) || 1) : 1,
                category: 'Misc'
            };

            if (component.reference && component.value) {
                components.push(component);
            }
        });

        if (components.length === 0) {
            throw new Error('No valid components found in the BOM file. Please check your data format.');
        }

        return components;
    }

    findHeaderRow(data) {
        // Look for header row by checking for common BOM column names
        const headerKeywords = [
            ['part', 'part number', 'partnumber', 'ref', 'reference', 'designator', 'reference designator'],
            ['description', 'desc', 'component', 'part description', 'value', 'part value', 'component value']
        ];

        // Search through all rows, but prioritize earlier rows
        for (let rowIndex = 0; rowIndex < data.length; rowIndex++) {
            const row = data[rowIndex];
            if (!row || row.length === 0) continue;

            // Check if this row contains header keywords
            const rowText = row.map(cell => (cell || '').toString().toLowerCase()).join(' ');
            
            let foundKeywords = 0;
            let keywordMatches = [];
            
            headerKeywords.forEach(keywordGroup => {
                const matchedKeyword = keywordGroup.find(keyword => rowText.includes(keyword));
                if (matchedKeyword) {
                    foundKeywords++;
                    keywordMatches.push(matchedKeyword);
                }
            });

            // If we found at least 2 keyword groups, this is likely the header row
            if (foundKeywords >= 2) {
                return rowIndex;
            }
        }

        // If no header row found, try a more lenient approach
        for (let rowIndex = 0; rowIndex < data.length; rowIndex++) {
            const row = data[rowIndex];
            if (!row || row.length === 0) continue;

            const rowText = row.map(cell => (cell || '').toString().toLowerCase()).join(' ');
            
            // Look for any single important keyword
            if (rowText.includes('reference') || rowText.includes('part') || 
                rowText.includes('value') || rowText.includes('description')) {
                return rowIndex;
            }
        }

        return -1;
    }

    findColumn(headers, keywords) {
        for (let i = 0; i < headers.length; i++) {
            const header = (headers[i] || '').toString().toLowerCase();
            if (keywords.some(keyword => header.includes(keyword.toLowerCase()))) {
                return i;
            }
        }
        return -1;
    }

    autoClassifyComponents() {
        this.components.forEach(component => {
            component.category = this.classifyComponent(component);
        });
    }

    classifyComponent(component) {
        const value = (component.value || '').toLowerCase();
        const description = (component.description || '').toLowerCase();
        const footprint = (component.footprint || '').toLowerCase();
        const reference = (component.reference || '').toLowerCase();

        // Create allText variable early for use throughout the function
        const allText = `${value} ${description} ${footprint} ${reference}`;


        // SMD patterns - check these first as they are more specific
        const smdPatterns = [
            'chip resistor', 'ceramic capacitor', 'capacitor', 'resistor', 'inductor',
            '0402', '0603', '0805', '1206', '1210', '2010', '2512',
            'smd', 'surface mount', 'plcc', 'sot23', 'sot89', 'sot143', 'ssot',
            'qfp', 'lqfp', 'tqfp', 'pqfp', 'vqfp'
        ];

        // Check SMD patterns first (higher priority)
        if (smdPatterns.some(pattern => allText.includes(pattern))) {
            return 'SMD';
        }

        // QFN patterns
        const qfnPatterns = ['qfn', 'quad flat no-lead', 'quad flat no lead'];

        // DFN patterns
        const dfnPatterns = ['dfn', 'dual flat no-lead', 'dual flat no lead'];

        // BGA patterns
        const bgaPatterns = ['bga', 'ball grid array', 'fbga', 'pbga'];

        // UBGA patterns
        const ubgaPatterns = ['ubga', 'micro ball grid array', 'microbga'];

        // Thru-hole patterns
        const thruHolePatterns = [
            't/h', 'thru hole', 'through hole', 'thru-hole', 'through-hole',
            'header', 'connector', 'dip', 'pdip', 'cdip', 'cerdip',
            'radial', 'axial', 'pin', 'socket'
        ];

        // DO NOT PLACE patterns (NOB, DNP, DNI, DNS, NF, N/A, OMIT, DO NOT STUFF)
        // Use word boundaries to avoid false positives
        const doNotPlacePatterns = [
            /\bnob\b/i, /\bnot on board\b/i, /\bnot assembled\b/i,
            /\bdnp\b/i, /\bdo not place\b/i, /\bdo not populate\b/i,
            /\bdni\b/i, /\bdo not install\b/i, /\bdo not insert\b/i,
            /\bdns\b/i, /\bdo not stuff\b/i, /\bdo not solder\b/i,
            /\bnf\b/i, /\bno fit\b/i, /\bnot fitted\b/i,
            /\bn\/a\b/i, /\bnot applicable\b/i, /\bnot available\b/i,
            /\bomit\b/i, /\bomitted\b/i, /\bomitting\b/i,
            /\bdo not mount\b/i, /\bnot mounted\b/i, /\bnot populated\b/i, /\bnot stuffed\b/i
        ];

        // Check DO NOT PLACE patterns with detailed logging
        for (let pattern of doNotPlacePatterns) {
            if (pattern.test(allText)) {
                return 'DO NOT PLACE';
            }
        }

        if (ubgaPatterns.some(pattern => allText.includes(pattern))) {
            return 'UBGA';
        }

        if (bgaPatterns.some(pattern => allText.includes(pattern))) {
            return 'BGA';
        }

        if (qfnPatterns.some(pattern => allText.includes(pattern))) {
            return 'QFN';
        }

        if (dfnPatterns.some(pattern => allText.includes(pattern))) {
            return 'DFN';
        }

        if (thruHolePatterns.some(pattern => allText.includes(pattern))) {
            return 'Thru-hole';
        }

        return 'Misc';
    }

    showClassificationStep() {
        this.currentStep = 'classification';
        document.getElementById('upload-section').classList.remove('active');
        document.getElementById('classification-section').classList.add('active');
        this.renderComponentsTable();
    }

    renderComponentsTable() {
        const tbody = document.getElementById('components-tbody');
        tbody.innerHTML = '';

        // Sort components in preferred review order
        const sortedComponents = this.sortComponentsForReview(this.components);

        sortedComponents.forEach(component => {
            const row = document.createElement('tr');
            row.innerHTML = `
                <td class="reference-cell">${this.limitReferenceDisplay(component.reference)}</td>
                <td class="value-cell">${component.value}</td>
                <td class="description-cell">${component.description}</td>
                <td class="footprint-cell">${component.footprint}</td>
                <td class="quantity-cell">${component.quantity}</td>
                <td class="category-cell">
                    <select onchange="bomAnalyzer.updateComponentCategory(${component.id}, this.value)">
                        ${this.getAllCategories().map(cat => 
                            `<option value="${cat}" ${cat === component.category ? 'selected' : ''}>${cat}</option>`
                        ).join('')}
                    </select>
                </td>
            `;
            tbody.appendChild(row);
        });
    }

    sortComponentsForReview(components) {
        // Define the preferred review order
        const categoryOrder = {
            'Misc': 1,           // 1st: Misc (need manual review)
            'QFN': 2,            // 2nd: QFN variants
            'DFN': 2,            // 2nd: DFN variants  
            'BGA': 2,            // 2nd: BGA variants
            'UBGA': 2,           // 2nd: UBGA variants
            'Thru-hole': 3,      // 3rd: Thru-hole components
            'SMD': 4,            // 4th: SMD (most common, review last)
            'DO NOT PLACE': 5    // 5th: DO NOT PLACE (review at the end)
        };

        return components.sort((a, b) => {
            const orderA = categoryOrder[a.category] || 6; // Custom categories get order 6
            const orderB = categoryOrder[b.category] || 6;
            
            // First sort by category order
            if (orderA !== orderB) {
                return orderA - orderB;
            }
            
            // Then sort by reference designator for consistent ordering within same category
            return (a.reference || '').localeCompare(b.reference || '');
        });
    }

    getAllCategories() {
        return [...this.categories, ...this.customCategories];
    }

    limitReferenceDisplay(reference) {
        if (!reference) return '';
        
        // Split by common separators (space, comma, semicolon)
        const references = reference.split(/[\s,;]+/).filter(ref => ref.trim());
        
        if (references.length <= 5) {
            return references.join(' ');
        } else {
            // Show first 5 references and indicate there are more
            const firstFive = references.slice(0, 5);
            return firstFive.join(' ') + ` (+${references.length - 5} more)`;
        }
    }

    updateComponentCategory(id, category) {
        const component = this.components.find(c => c.id === id);
        if (component) {
            component.category = category;
        }
    }

    reclassifyComponents() {
        this.autoClassifyComponents();
        this.renderComponentsTable();
        this.showSuccess('Components re-classified successfully!');
    }

    generateResults() {
        this.currentStep = 'results';
        document.getElementById('classification-section').classList.remove('active');
        document.getElementById('results-section').classList.add('active');
        
        // Enable the Previous button since we're going through normal flow
        const previousBtn = document.getElementById('previous-btn');
        if (previousBtn) {
            previousBtn.disabled = false;
            previousBtn.style.opacity = '1';
            previousBtn.style.cursor = 'pointer';
            previousBtn.title = 'Go back to classification step';
        }
        
        this.renderResults();
    }

    renderResults() {
        const counts = this.getComponentCounts();
        this.renderSummary(counts);
        this.renderChart(counts);
    }

    getComponentCounts() {
        const counts = {};
        this.getAllCategories().forEach(category => {
            counts[category] = 0;
        });

        this.components.forEach(component => {
            if (counts.hasOwnProperty(component.category)) {
                counts[component.category] += component.quantity;
            }
        });

        return counts;
    }

    renderSummary(counts) {
        const summary = document.getElementById('results-summary');
        let html = '<h3>Component Summary</h3>';
        
        let total = 0;
        Object.entries(counts).forEach(([category, count]) => {
            if (count > 0) {
                html += `
                    <div class="summary-item">
                        <span class="summary-label">${category}</span>
                        <span class="summary-count">${count}</span>
                    </div>
                `;
                total += count;
            }
        });

        html += `
            <div class="summary-item">
                <span class="summary-label">Total Components</span>
                <span class="summary-count">${total}</span>
            </div>
        `;

        summary.innerHTML = html;
    }

    renderChart(counts) {
        const ctx = document.createElement('canvas');
        ctx.id = 'results-chart';
        document.getElementById('results-chart').innerHTML = '';
        document.getElementById('results-chart').appendChild(ctx);

        const data = Object.entries(counts).filter(([_, count]) => count > 0);
        
        new Chart(ctx, {
            type: 'doughnut',
            data: {
                labels: data.map(([category, _]) => category),
                datasets: [{
                    data: data.map(([_, count]) => count),
                    backgroundColor: [
                        '#ff6b6b', '#4ecdc4', '#45b7d1', '#96ceb4', '#feca57',
                        '#ff9ff3', '#54a0ff', '#5f27cd', '#00d2d3', '#ff9f43'
                    ],
                    borderWidth: 2,
                    borderColor: '#fff'
                }]
            },
            options: {
                responsive: true,
                maintainAspectRatio: false,
                plugins: {
                    legend: {
                        position: 'bottom',
                        labels: {
                            padding: 20,
                            usePointStyle: true
                        }
                    }
                }
            }
        });
    }

    downloadExcel() {
        // Use saved result counts if available, otherwise use current components
        let counts;
        if (this.currentSavedResult && this.currentSavedResult.counts) {
            counts = this.currentSavedResult.counts;
        } else {
            counts = this.getComponentCounts();
        }
        
        const data = Object.entries(counts).filter(([_, count]) => count > 0);
        
        // Calculate total components
        const totalComponents = Object.values(counts).reduce((sum, count) => sum + count, 0);
        
        // Create Excel data with total
        const excelData = [
            ['Component Category', 'Count'],
            ...data.map(([category, count]) => [category, count]),
            ['', ''], // Empty row for spacing
            ['TOTAL COMPONENTS', totalComponents]
        ];

        const ws = XLSX.utils.aoa_to_sheet(excelData);
        
        // Style the total row (make it bold and highlighted)
        const totalRowIndex = excelData.length - 1;
        if (!ws['!rows']) ws['!rows'] = [];
        ws['!rows'][totalRowIndex] = { hpt: 20 }; // Set row height
        
        // Add styling for the total row
        const totalCellRef = XLSX.utils.encode_cell({ r: totalRowIndex, c: 0 });
        const totalCountRef = XLSX.utils.encode_cell({ r: totalRowIndex, c: 1 });
        
        if (!ws[totalCellRef]) ws[totalCellRef] = { v: 'TOTAL COMPONENTS' };
        if (!ws[totalCountRef]) ws[totalCountRef] = { v: totalComponents };
        
        ws[totalCellRef].s = {
            font: { bold: true, color: { rgb: "FFFFFF" } },
            fill: { fgColor: { rgb: "4ECDC4" } },
            alignment: { horizontal: "center" }
        };
        
        ws[totalCountRef].s = {
            font: { bold: true, color: { rgb: "FFFFFF" } },
            fill: { fgColor: { rgb: "4ECDC4" } },
            alignment: { horizontal: "center" }
        };

        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, 'Component Counts');

        XLSX.writeFile(wb, 'bom_component_counts.xlsx');
        this.showSuccess(`Excel file downloaded successfully! Total: ${totalComponents} components`);
    }

    saveResults() {
        const assemblyNameInput = document.getElementById('assembly-name-input');
        if (!assemblyNameInput) {
            this.showError('Assembly name input not found. Please refresh the page.');
            return;
        }
        
        const assemblyName = assemblyNameInput.value.trim();
        
        if (!assemblyName) {
            this.showError('Please enter an assembly name before saving.');
            return;
        }

        // Check for duplicate assembly names
        const existingResult = this.savedResults.find(result => 
            result.assemblyName.toLowerCase() === assemblyName.toLowerCase()
        );

        if (existingResult) {
            this.showConfirmation(
                `An assembly named "${assemblyName}" already exists. Do you want to overwrite it?`,
                () => {
                    // Remove the existing result
                    this.savedResults = this.savedResults.filter(result => 
                        result.assemblyName.toLowerCase() !== assemblyName.toLowerCase()
                    );
                    this.saveResultsData(assemblyName);
                }
            );
            return;
        }

        this.saveResultsData(assemblyName);
    }

    saveResultsData(assemblyName) {

        const counts = this.getComponentCounts();
        const result = {
            id: Date.now(),
            assemblyName: assemblyName,
            timestamp: new Date().toLocaleString(),
            counts: counts,
            totalComponents: Object.values(counts).reduce((sum, count) => sum + count, 0),
            components: this.components // Save the actual component data
        };

        this.savedResults.push(result);
        this.saveSavedResults();
        this.updateSavedResultsList();
        
        // Clear the input field
        document.getElementById('assembly-name-input').value = '';
        
        this.showSuccess(`Results saved successfully as "${assemblyName}"!`);
    }

    newAnalysis() {
        this.components = [];
        this.currentSavedResult = null; // Clear any saved result data
        this.currentStep = 'upload';
        document.getElementById('results-section').classList.remove('active');
        document.getElementById('upload-section').classList.add('active');
        document.getElementById('file-input').value = '';
        
        // Reset Previous button state for new analysis
        const previousBtn = document.getElementById('previous-btn');
        if (previousBtn) {
            previousBtn.disabled = false;
            previousBtn.style.opacity = '1';
            previousBtn.style.cursor = 'pointer';
            previousBtn.title = 'Go back to classification step';
        }
    }

    goHome() {
        // Go back to the main upload page
        this.currentStep = 'upload';
        document.getElementById('classification-section').classList.remove('active');
        document.getElementById('results-section').classList.remove('active');
        document.getElementById('upload-section').classList.add('active');
        document.getElementById('file-input').value = '';
        
        // Reset Previous button state when going home
        const previousBtn = document.getElementById('previous-btn');
        if (previousBtn) {
            previousBtn.disabled = false;
            previousBtn.style.opacity = '1';
            previousBtn.style.cursor = 'pointer';
            previousBtn.title = 'Go back to classification step';
        }
        
        this.showSuccess('Returned to home page. You can upload a new file or view saved results.');
    }

    clearAllHistory() {
        this.showConfirmation(
            'Are you sure you want to clear all saved results?\n\n' +
            'This will permanently delete:\n' +
            '• All saved analysis results\n' +
            '• All custom categories\n' +
            '• All stored data\n\n' +
            'This action cannot be undone!',
            () => {
                // Clear all localStorage data
                localStorage.removeItem('bomSavedResults');
                localStorage.removeItem('bomCustomCategories');
                
                // Reset application state
                this.savedResults = [];
                this.customCategories = [];
                this.currentSavedResult = null;
                
                // Update the UI
                this.updateSavedResultsList();
                this.updateCategoriesList();
                
                // Show success message
                this.showSuccess('All saved data has been cleared successfully!');
            }
        );
    }

    goToPreviousStep() {
        // Go back to classification step
        this.currentStep = 'classification';
        document.getElementById('results-section').classList.remove('active');
        document.getElementById('classification-section').classList.add('active');
        this.showSuccess('Returned to classification step. You can now make changes to component categories.');
    }

    openCategoriesModal() {
        document.getElementById('categories-modal').style.display = 'block';
    }

    openSavedResultsModal() {
        document.getElementById('saved-results-modal').style.display = 'block';
    }

    // Custom Categories Management
    addCustomCategory() {
        const input = document.getElementById('new-category-input');
        const categoryName = input.value.trim();
        
        if (categoryName && !this.customCategories.includes(categoryName)) {
            this.customCategories.push(categoryName);
            this.saveCustomCategories();
            this.updateCategoriesList();
            input.value = '';
            this.showSuccess('Custom category added successfully!');
        } else if (this.customCategories.includes(categoryName)) {
            this.showError('Category already exists!');
        }
    }

    addCustomCategoryFromClassification() {
        const input = document.getElementById('new-category-input-classification');
        const categoryName = input.value.trim();
        
        if (categoryName && !this.customCategories.includes(categoryName)) {
            this.customCategories.push(categoryName);
            this.saveCustomCategories();
            this.updateCategoriesList();
            input.value = '';
            this.showSuccess('Custom category added successfully!');
            
            // Refresh the components table to show the new category in dropdowns
            this.renderComponentsTable();
        } else if (this.customCategories.includes(categoryName)) {
            this.showError('Category already exists!');
        }
    }

    deleteCustomCategory(categoryName) {
        this.customCategories = this.customCategories.filter(cat => cat !== categoryName);
        this.saveCustomCategories();
        this.updateCategoriesList();
        this.showSuccess('Custom category deleted successfully!');
    }

    updateCategoriesList() {
        const list = document.getElementById('categories-list');
        list.innerHTML = '';

        this.customCategories.forEach(category => {
            const item = document.createElement('div');
            item.className = 'category-item';
            item.innerHTML = `
                <span class="category-name">${category}</span>
                <button class="delete-category" onclick="bomAnalyzer.deleteCustomCategory('${category}')">
                    <i class="fas fa-trash"></i> Delete
                </button>
            `;
            list.appendChild(item);
        });
    }

    // Saved Results Management
    retrieveSavedResult(id) {
        const result = this.savedResults.find(r => r.id === id);
        
        if (!result) {
            this.showError('Saved result not found!');
            return;
        }

        // Display the saved result directly in the results section
        this.displaySavedResult(result);
        this.showSuccess('Saved result loaded successfully!');
    }

    displaySavedResult(result) {
        
        // Store the current saved result for download functionality
        this.currentSavedResult = result;
        
        // Set the current step to results
        this.currentStep = 'results';
        
        // Hide other sections and show results section
        document.getElementById('upload-section').classList.remove('active');
        document.getElementById('classification-section').classList.remove('active');
        document.getElementById('results-section').classList.add('active');

        // Display the saved counts
        this.renderSummary(result.counts);
        this.renderChart(result.counts);
        
        // Update the assembly name input with the saved name
        const assemblyNameInput = document.getElementById('assembly-name-input');
        if (assemblyNameInput) {
            assemblyNameInput.value = result.assemblyName;
        }
        
        // Disable the Previous button since we're loading from saved results (no previous step)
        const previousBtn = document.getElementById('previous-btn');
        if (previousBtn) {
            previousBtn.disabled = true;
            previousBtn.style.opacity = '0.5';
            previousBtn.style.cursor = 'not-allowed';
            previousBtn.title = 'No previous step available when loading saved results';
        }
    }


    deleteSavedResult(id) {
        this.showConfirmation(
            'Are you sure you want to delete this saved result? This action cannot be undone.',
            () => {
                this.savedResults = this.savedResults.filter(result => result.id !== id);
                this.saveSavedResults();
                this.updateSavedResultsList();
                this.showSuccess('Saved result deleted successfully!');
            }
        );
    }


    closeSavedResultsModal() {
        document.getElementById('saved-results-modal').style.display = 'none';
    }

    // Custom Confirmation System
    showConfirmation(message, onConfirm) {
        document.getElementById('confirmation-message').textContent = message;
        document.getElementById('confirmation-modal').style.display = 'block';
        this.pendingConfirmation = onConfirm;
    }

    closeConfirmationModal() {
        document.getElementById('confirmation-modal').style.display = 'none';
        this.pendingConfirmation = null;
    }

    confirmAction() {
        if (this.pendingConfirmation) {
            this.pendingConfirmation();
        }
        this.closeConfirmationModal();
    }

    updateSavedResultsList() {
        const grid = document.getElementById('saved-results-grid');
        const clearAllBtn = document.getElementById('clear-all-history-btn');
        if (!grid) return;
        
        grid.innerHTML = '';

        // Show/hide clear all button based on whether there are saved results
        if (clearAllBtn) {
            clearAllBtn.style.display = this.savedResults.length > 0 ? 'block' : 'none';
        }

        if (this.savedResults.length === 0) {
            grid.innerHTML = `
                <div style="grid-column: 1 / -1; text-align: center; color: #666; padding: 40px;">
                    <i class="fas fa-inbox" style="font-size: 3rem; color: #ddd; margin-bottom: 15px;"></i>
                    <p style="font-size: 1.1rem;">No saved results found</p>
                    <p style="font-size: 0.9rem; margin-top: 5px;">Upload and analyze a BOM file to get started!</p>
                </div>
            `;
            return;
        }

        this.savedResults.forEach((result, index) => {
            const card = document.createElement('div');
            card.className = 'saved-result-card';
            card.style.animationDelay = `${index * 0.1}s`;
            
            // Create category breakdown with badges
            const categoryBadges = Object.entries(result.counts)
                .filter(([_, count]) => count > 0)
                .map(([category, count]) => `<span class="saved-result-category">${category}: ${count}</span>`)
                .join('');
            
            card.innerHTML = `
                <div class="saved-result-card-header">
                    <h4 class="saved-result-title">${result.assemblyName || 'Unnamed Assembly'}</h4>
                    <span class="saved-result-timestamp">${result.timestamp || 'Unknown date'}</span>
                </div>
                <div class="saved-result-summary">
                    <div class="saved-result-total">Total: ${result.totalComponents} components</div>
                    <div class="saved-result-breakdown">
                        ${categoryBadges}
                    </div>
                </div>
                <div class="saved-result-actions">
                    <button class="btn btn-primary" onclick="bomAnalyzer.retrieveSavedResult(${result.id})" title="Load this result">
                        <i class="fas fa-download"></i> Load
                    </button>
                    <button class="btn btn-danger" onclick="bomAnalyzer.deleteSavedResult(${result.id})" title="Delete this result">
                        <i class="fas fa-trash"></i> Delete
                    </button>
                </div>
            `;
            grid.appendChild(card);
        });
    }

    // Local Storage Management
    saveCustomCategories() {
        localStorage.setItem('bomCustomCategories', JSON.stringify(this.customCategories));
    }

    loadCustomCategories() {
        const saved = localStorage.getItem('bomCustomCategories');
        return saved ? JSON.parse(saved) : [];
    }

    saveSavedResults() {
        localStorage.setItem('bomSavedResults', JSON.stringify(this.savedResults));
    }

    loadSavedResults() {
        const saved = localStorage.getItem('bomSavedResults');
        return saved ? JSON.parse(saved) : [];
    }

    // UI Helpers
    showLoading() {
        // Add loading animation
        const uploadArea = document.getElementById('upload-area');
        uploadArea.innerHTML = `
            <div class="upload-content">
                <i class="fas fa-spinner fa-spin upload-icon"></i>
                <h3>Processing File...</h3>
                <p>Please wait while we analyze your BOM file</p>
            </div>
        `;
    }

    hideLoading() {
        // Restore original upload area
        const uploadArea = document.getElementById('upload-area');
        uploadArea.innerHTML = `
            <div class="upload-content">
                <i class="fas fa-cloud-upload-alt upload-icon"></i>
                <h3>Upload Excel BOM File</h3>
                <p>Drag and drop your .xlsx or .xls file here, or click to browse</p>
                <input type="file" id="file-input" accept=".xlsx,.xls" hidden>
                <button class="upload-btn" onclick="document.getElementById('file-input').click()">
                    <i class="fas fa-folder-open"></i> Choose File
                </button>
            </div>
        `;
        // Re-attach event listener
        document.getElementById('file-input').addEventListener('change', (e) => this.handleFileUpload(e));
    }

    showError(message) {
        // Hide any existing toasts first
        this.hideAllToasts();
        
        const toast = document.getElementById('error-toast');
        const messageElement = document.getElementById('error-message');
        
        if (toast && messageElement) {
            messageElement.textContent = message;
            toast.classList.add('show');
            
            // Clear any existing timeout
            if (this.errorTimeout) {
                clearTimeout(this.errorTimeout);
            }
            
            this.errorTimeout = setTimeout(() => {
                toast.classList.remove('show');
            }, 5000);
        }
    }

    showSuccess(message) {
        // Hide any existing toasts first
        this.hideAllToasts();
        
        const toast = document.getElementById('success-toast');
        const messageElement = document.getElementById('success-message');
        
        if (toast && messageElement) {
            messageElement.textContent = message;
            toast.classList.add('show');
            
            // Clear any existing timeout
            if (this.successTimeout) {
                clearTimeout(this.successTimeout);
            }
            
            this.successTimeout = setTimeout(() => {
                toast.classList.remove('show');
            }, 3000);
        }
    }

    hideAllToasts() {
        const errorToast = document.getElementById('error-toast');
        const successToast = document.getElementById('success-toast');
        
        if (errorToast) {
            errorToast.classList.remove('show');
        }
        if (successToast) {
            successToast.classList.remove('show');
        }
        
        // Clear any existing timeouts
        if (this.errorTimeout) {
            clearTimeout(this.errorTimeout);
            this.errorTimeout = null;
        }
        if (this.successTimeout) {
            clearTimeout(this.successTimeout);
            this.successTimeout = null;
        }
    }
}

// Modal Functions
function closeCategoriesModal() {
    document.getElementById('categories-modal').style.display = 'none';
}

function closeSavedResultsModal() {
    document.getElementById('saved-results-modal').style.display = 'none';
}

// Close modals when clicking outside
window.addEventListener('click', (event) => {
    const categoriesModal = document.getElementById('categories-modal');
    const savedResultsModal = document.getElementById('saved-results-modal');
    
    if (event.target === categoriesModal) {
        closeCategoriesModal();
    }
    if (event.target === savedResultsModal) {
        closeSavedResultsModal();
    }
});

// Toggle Requirements Section
function toggleRequirements() {
    const content = document.getElementById('requirements-content');
    const toggle = document.getElementById('requirements-toggle');
    
    if (content.style.display === 'none') {
        content.style.display = 'block';
        toggle.style.transform = 'rotate(0deg)';
    } else {
        content.style.display = 'none';
        toggle.style.transform = 'rotate(-90deg)';
    }
}

// Initialize the application
let bomAnalyzer;
document.addEventListener('DOMContentLoaded', () => {
    bomAnalyzer = new BOMAnalyzer();
    
    // Initially hide the requirements content
    const content = document.getElementById('requirements-content');
    const toggle = document.getElementById('requirements-toggle');
    if (content && toggle) {
        content.style.display = 'none';
        toggle.style.transform = 'rotate(-90deg)';
        toggle.style.transition = 'transform 0.3s ease';
    }
    
});
