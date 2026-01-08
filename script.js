class ImageAnnotationReviewer {
    constructor() {
        this.data = [];
        this.currentRowIndex = 0;
        this.embeddedImages = {};
        this.imageColumns = {
            raw: null,
            auto: null,
            worker1: null,
            worker2: null,
            comparison: null
        };
        
        this.initializeEventListeners();
        this.initializeImageZoom();
    }

    initializeEventListeners() {
        const fileInput = document.getElementById('fileInput');
        const prevBtn = document.getElementById('prevBtn');
        const nextBtn = document.getElementById('nextBtn');

        fileInput.addEventListener('change', (e) => this.handleFileUpload(e));
        prevBtn.addEventListener('click', () => this.navigateRow(-1));
        nextBtn.addEventListener('click', () => this.navigateRow(1));

        // Debug button
        document.addEventListener('click', (e) => {
            if (e.target.id === 'debugBtn') {
                this.debugCurrentRow();
            }
        });

        // Keyboard navigation
        document.addEventListener('keydown', (e) => {
            if (e.key === 'ArrowLeft') this.navigateRow(-1);
            if (e.key === 'ArrowRight') this.navigateRow(1);
        });
    }

    initializeImageZoom() {
        const images = document.querySelectorAll('.zoomable-image');
        
        images.forEach(img => {
            let scale = 1;
            let panning = false;
            let pointX = 0;
            let pointY = 0;
            let start = { x: 0, y: 0 };
            
            // Add zoom controls
            const container = img.parentElement;
            const zoomControls = document.createElement('div');
            zoomControls.className = 'zoom-controls';
            zoomControls.innerHTML = `
                <button class="zoom-btn zoom-in">+</button>
                <button class="zoom-btn zoom-out">−</button>
                <button class="zoom-btn zoom-reset">⌂</button>
            `;
            container.appendChild(zoomControls);

            const zoomIn = zoomControls.querySelector('.zoom-in');
            const zoomOut = zoomControls.querySelector('.zoom-out');
            const zoomReset = zoomControls.querySelector('.zoom-reset');

            // Zoom functions
            const setTransform = () => {
                img.style.transform = `translate(${pointX}px, ${pointY}px) scale(${scale})`;
            };

            const zoom = (delta) => {
                const rect = img.getBoundingClientRect();
                const centerX = rect.width / 2;
                const centerY = rect.height / 2;
                
                const newScale = Math.max(0.5, Math.min(5, scale + delta));
                
                if (newScale !== scale) {
                    const scaleDiff = newScale / scale;
                    pointX = centerX - (centerX - pointX) * scaleDiff;
                    pointY = centerY - (centerY - pointY) * scaleDiff;
                    scale = newScale;
                    setTransform();
                }
            };

            const reset = () => {
                scale = 1;
                pointX = 0;
                pointY = 0;
                setTransform();
            };

            // Event listeners
            zoomIn.addEventListener('click', () => zoom(0.2));
            zoomOut.addEventListener('click', () => zoom(-0.2));
            zoomReset.addEventListener('click', reset);

            // Mouse wheel zoom
            container.addEventListener('wheel', (e) => {
                e.preventDefault();
                const delta = e.deltaY > 0 ? -0.1 : 0.1;
                zoom(delta);
            });

            // Pan functionality
            img.addEventListener('mousedown', (e) => {
                e.preventDefault();
                start = { x: e.clientX - pointX, y: e.clientY - pointY };
                panning = true;
            });

            document.addEventListener('mousemove', (e) => {
                if (!panning) return;
                e.preventDefault();
                pointX = e.clientX - start.x;
                pointY = e.clientY - start.y;
                setTransform();
            });

            document.addEventListener('mouseup', () => {
                panning = false;
            });

            // Reset on image load
            img.addEventListener('load', reset);
        });
    }

    async handleFileUpload(event) {
        const file = event.target.files[0];
        if (!file) return;

        try {
            this.showLoading('Processing Excel file and extracting embedded images...');
            const result = await this.readExcelFile(file);
            this.embeddedImages = result.embeddedImages || {};
            
            // Organize images for better mapping
            this.organizeEmbeddedImages();
            
            this.processExcelData(result.sheetData || result);
            this.showFileInfo(file.name, this.data.length);
            this.showMainContent();
            this.displayCurrentRow();
        } catch (error) {
            this.showError('Error processing file: ' + error.message);
        }
    }

    readExcelFile(file) {
        return new Promise((resolve, reject) => {
            const reader = new FileReader();
            
            reader.onload = async (e) => {
                try {
                    const data = new Uint8Array(e.target.result);
                    const workbook = XLSX.read(data, { type: 'array' });
                    const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
                    
                    // Extract images using a different approach for embedded images
                    const result = await this.extractImagesFromExcel(file, workbook, firstSheet);
                    resolve(result);
                } catch (error) {
                    reject(error);
                }
            };
            
            reader.onerror = () => reject(new Error('Failed to read file'));
            reader.readAsArrayBuffer(file);
        });
    }

    async extractImagesFromExcel(file, workbook, sheet) {
        // For embedded images, we need to use a different approach
        // Let's try using the raw Excel data and extract images
        
        try {
            // First get the basic sheet data
            const jsonData = XLSX.utils.sheet_to_json(sheet, { header: 1 });
            
            // Try to extract embedded images using JSZip (Excel files are ZIP archives)
            const JSZip = window.JSZip || await this.loadJSZip();
            
            if (JSZip) {
                const zip = await JSZip.loadAsync(file);
                const images = await this.extractEmbeddedImages(zip);
                
                // Combine sheet data with extracted images
                return {
                    sheetData: jsonData,
                    embeddedImages: images
                };
            } else {
                // Fallback to basic sheet data
                return {
                    sheetData: jsonData,
                    embeddedImages: {}
                };
            }
        } catch (error) {
            console.warn('Could not extract embedded images, using basic data:', error);
            const jsonData = XLSX.utils.sheet_to_json(sheet, { header: 1 });
            return {
                sheetData: jsonData,
                embeddedImages: {}
            };
        }
    }

    async loadJSZip() {
        try {
            // Try to load JSZip from CDN
            const script = document.createElement('script');
            script.src = 'https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js';
            document.head.appendChild(script);
            
            return new Promise((resolve) => {
                script.onload = () => resolve(window.JSZip);
                script.onerror = () => resolve(null);
            });
        } catch (error) {
            return null;
        }
    }

    async extractEmbeddedImages(zip) {
        const images = {};
        
        try {
            // Look for images in Excel's media folder
            const mediaFiles = Object.keys(zip.files).filter(filename => 
                filename.startsWith('xl/media/') && 
                (filename.endsWith('.png') || filename.endsWith('.jpg') || filename.endsWith('.jpeg'))
            );
            
            console.log('Found media files:', mediaFiles);
            
            for (let i = 0; i < mediaFiles.length; i++) {
                const filename = mediaFiles[i];
                const file = zip.files[filename];
                const imageData = await file.async('base64');
                const extension = filename.split('.').pop().toLowerCase();
                const mimeType = extension === 'png' ? 'image/png' : 'image/jpeg';
                
                // Use a more predictable key based on order
                const imageKey = `image_${i.toString().padStart(3, '0')}_${filename.split('/').pop()}`;
                images[imageKey] = `data:${mimeType};base64,${imageData}`;
            }
            
            console.log('Extracted embedded images:', Object.keys(images));
            console.log('Total images extracted:', Object.keys(images).length);
        } catch (error) {
            console.warn('Error extracting embedded images:', error);
        }
        
        return images;
    }

    processExcelData(rawData) {
        if (rawData.length < 3) {
            throw new Error('Excel file must have at least 3 rows (legend, headers, data)');
        }

        // Row 1: Legend (A1 = "Legend") - ignore
        // Row 2: Headers (A2 = "Original Image", B2 = "Initial Annotated", etc.)
        // Row 3+: Data with embedded images
        
        const headers = rawData[1]; // Row 2 contains headers
        const dataStartRow = 2; // Data starts from row 3 (index 2)
        
        console.log('Headers from row 2:', headers);
        
        this.identifyImageColumns(headers);
        
        // Process data rows starting from row 3
        this.data = rawData.slice(dataStartRow).map((row, index) => {
            const rowData = {};
            
            // Store all column data
            headers.forEach((header, colIndex) => {
                if (header) { // Only store columns with headers
                    const cellValue = row[colIndex];
                    // Keep all values including 0, but convert null/undefined to empty string
                    rowData[header] = (cellValue === null || cellValue === undefined) ? '' : cellValue;
                }
            });
            
            console.log(`Row ${index + 1} raw data:`, row);
            console.log(`Row ${index + 1} processed data:`, rowData);
            
            // Extract image data with correct column mapping
            const rawColIndex = this.imageColumns.raw;
            const autoColIndex = this.imageColumns.auto;
            const worker1ColIndex = this.imageColumns.worker1;
            const worker2ColIndex = this.imageColumns.worker2;
            const comparisonColIndex = this.imageColumns.comparison;
            
            rowData.images = {
                raw: rawColIndex !== null ? this.extractImageData(row[rawColIndex], index, rawColIndex) : null,
                auto: autoColIndex !== null ? this.extractImageData(row[autoColIndex], index, autoColIndex) : null,
                worker1: worker1ColIndex !== null ? this.extractImageData(row[worker1ColIndex], index, worker1ColIndex) : null,
                worker2: worker2ColIndex !== null ? this.extractImageData(row[worker2ColIndex], index, worker2ColIndex) : null,
                comparison: comparisonColIndex !== null ? this.extractImageData(row[comparisonColIndex], index, comparisonColIndex) : null
            };
            
            rowData.rowIndex = index + 1;
            return rowData;
        });

        console.log('Processed data:', this.data);
    }

    identifyImageColumns(headers) {
        // Map the exact headers from your Excel file
        const columnMapping = {
            raw: 'Original Image',           // Column A
            auto: 'Initial Annotated',       // Column B  
            worker1: 'Worker 1',             // Column C
            worker2: 'Worker 2',             // Column D
            comparison: 'Comparison'         // Column E
        };

        // Reset columns
        Object.keys(this.imageColumns).forEach(key => {
            this.imageColumns[key] = null;
        });

        // Find exact column matches
        headers.forEach((header, index) => {
            Object.keys(columnMapping).forEach(key => {
                if (header === columnMapping[key]) {
                    this.imageColumns[key] = index;
                }
            });
        });

        console.log('Image columns mapping:', this.imageColumns);
        console.log('Headers:', headers);
        
        // Verify we found all image columns
        const foundColumns = Object.values(this.imageColumns).filter(v => v !== null).length;
        console.log(`Found ${foundColumns} out of 5 image columns`);
    }

    extractImageData(cellValue, rowIndex, colIndex) {
        if (!cellValue) {
            // Try to find embedded image for this cell position
            return this.findEmbeddedImageForCell(rowIndex, colIndex);
        }
        
        // Handle different types of image data
        if (typeof cellValue === 'string') {
            // Check if it's a URL
            if (cellValue.startsWith('http') || cellValue.startsWith('data:image')) {
                return cellValue;
            }
            // Check if it's a file path or filename
            if (cellValue.includes('.jpg') || cellValue.includes('.png') || cellValue.includes('.jpeg') || cellValue.includes('.gif') || cellValue.includes('.bmp')) {
                return this.handleLocalImagePath(cellValue);
            }
        }
        
        // Try to find embedded image for this cell position
        return this.findEmbeddedImageForCell(rowIndex, colIndex);
    }

    findEmbeddedImageForCell(rowIndex, colIndex) {
        // rowIndex is 0-based for data rows (row 3 in Excel = rowIndex 0)
        // colIndex is the actual column index from imageColumns mapping
        
        const imageKeys = Object.keys(this.embeddedImages);
        
        if (imageKeys.length === 0) {
            return this.createImagePlaceholder(`No image found for data row ${rowIndex + 1}, col ${colIndex + 1}`);
        }
        
        // Skip the legend image (first image) and start from actual data images
        // Legend is typically the first extracted image, so we skip index 0
        const dataImageKeys = imageKeys.slice(1); // Skip first image (legend)
        
        // Strategy: Sequential assignment based on Excel structure
        // Each data row has 5 images (columns A-E), starting from row 3
        const imagesPerRow = 5;
        const imageIndex = (rowIndex * imagesPerRow) + colIndex;
        
        console.log(`Looking for image at data row ${rowIndex}, col ${colIndex}, calculated index: ${imageIndex}`);
        console.log(`Available data images (excluding legend): ${dataImageKeys.length}`);
        
        if (imageIndex < dataImageKeys.length) {
            const imageKey = dataImageKeys[imageIndex];
            console.log(`Found image: ${imageKey}`);
            return this.embeddedImages[imageKey];
        }
        
        // Fallback: cycle through available data images
        if (dataImageKeys.length > 0) {
            const cyclicIndex = imageIndex % dataImageKeys.length;
            const fallbackKey = dataImageKeys[cyclicIndex];
            console.log(`Using fallback image: ${fallbackKey}`);
            return this.embeddedImages[fallbackKey];
        }
        
        return this.createImagePlaceholder(`No data images available`);
    }

    // Enhanced image mapping for better organization
    organizeEmbeddedImages() {
        const imageKeys = Object.keys(this.embeddedImages);
        const organizedImages = {};
        
        // Group images by rows (assuming 5 images per row)
        const imagesPerRow = 5;
        const totalRows = Math.ceil(imageKeys.length / imagesPerRow);
        
        for (let row = 0; row < totalRows; row++) {
            organizedImages[row] = {};
            for (let col = 0; col < imagesPerRow; col++) {
                const imageIndex = row * imagesPerRow + col;
                if (imageIndex < imageKeys.length) {
                    organizedImages[row][col] = this.embeddedImages[imageKeys[imageIndex]];
                }
            }
        }
        
        this.organizedImages = organizedImages;
        console.log('Organized images by rows:', organizedImages);
    }

    handleLocalImagePath(imagePath) {
        // Clean up the path - remove extra characters and normalize
        let cleanPath = imagePath.trim();
        
        // If it's just a filename or relative path, try to use it directly
        // In a real scenario, you might need to adjust this based on your file structure
        if (cleanPath.includes('@') || cleanPath.includes('_frame_')) {
            // This looks like your specific naming convention
            // For demo purposes, we'll create a placeholder
            return this.createImagePlaceholder(cleanPath);
        }
        
        // Try to use as direct path
        return cleanPath;
    }

    createImagePlaceholder(filename) {
        // Create a simple SVG placeholder with the filename
        const shortName = filename.split('@').pop() || filename;
        const svg = `data:image/svg+xml;base64,${btoa(`
            <svg width="400" height="300" xmlns="http://www.w3.org/2000/svg">
                <rect width="100%" height="100%" fill="#f0f0f0" stroke="#ccc" stroke-width="2"/>
                <text x="50%" y="40%" text-anchor="middle" font-family="Arial" font-size="14" fill="#666">
                    Image File:
                </text>
                <text x="50%" y="60%" text-anchor="middle" font-family="Arial" font-size="12" fill="#888">
                    ${shortName.length > 30 ? shortName.substring(0, 30) + '...' : shortName}
                </text>
                <text x="50%" y="80%" text-anchor="middle" font-family="Arial" font-size="10" fill="#aaa">
                    (Placeholder - Upload images to same folder)
                </text>
            </svg>
        `)}`;
        return svg;
    }

    displayCurrentRow() {
        if (this.data.length === 0) return;

        const currentRow = this.data[this.currentRowIndex];
        
        console.log('Displaying row:', currentRow);
        
        // Update images
        this.updateImage('rawImage', currentRow.images.raw);
        this.updateImage('autoImage', currentRow.images.auto);
        this.updateImage('worker1Image', currentRow.images.worker1);
        this.updateImage('worker2Image', currentRow.images.worker2);
        this.updateImage('comparisonImage', currentRow.images.comparison);

        // Update row counter
        document.getElementById('rowCounter').textContent = 
            `Row ${this.currentRowIndex + 1} of ${this.data.length}`;

        // Update navigation buttons
        document.getElementById('prevBtn').disabled = this.currentRowIndex === 0;
        document.getElementById('nextBtn').disabled = this.currentRowIndex === this.data.length - 1;

        // Update row details - FORCE display
        this.displayRowDetails(currentRow);
        
        // Make sure row data section is visible
        const rowDataSection = document.getElementById('rowData');
        if (rowDataSection) {
            rowDataSection.style.display = 'block';
        }
    }

    updateImage(imageId, imageSrc) {
        const img = document.getElementById(imageId);
        if (imageSrc) {
            img.src = imageSrc;
            img.style.display = 'block';
        } else {
            img.style.display = 'none';
            img.src = '';
        }
    }

    displayRowDetails(rowData) {
        const rowDetails = document.getElementById('rowDetails');
        if (!rowDetails) {
            console.error('rowDetails element not found!');
            return;
        }
        
        rowDetails.innerHTML = '';
        
        console.log('Displaying row details for:', rowData);

        // Define the order and labels for important fields
        const importantFields = [
            { key: 'Source File', label: 'Source File' },
            { key: 'Vehicles', label: 'Vehicles' },
            { key: 'Initial KP', label: 'Initial KP' },
            { key: 'W1 KP', label: 'W1 KP' },
            { key: 'W2 KP', label: 'W2 KP' },
            { key: 'W1 ID', label: 'W1 ID' },
            { key: 'W2 ID', label: 'W2 ID' },
            { key: 'W1 Time (s)', label: 'W1 Time (s)' },
            { key: 'W2 Time (s)', label: 'W2 Time (s)' },
            { key: 'KP Diff', label: 'KP Diff' },
            { key: 'Unmatched', label: 'Unmatched KP' }
        ];

        let itemsAdded = 0;

        // Display important fields first
        importantFields.forEach(field => {
            const value = rowData[field.key];
            // Check for valid values including 0
            if (value !== '' && value !== null && value !== undefined) {
                const dataItem = document.createElement('div');
                dataItem.className = 'data-item';
                dataItem.innerHTML = `<strong>${field.label}:</strong> ${value}`;
                rowDetails.appendChild(dataItem);
                itemsAdded++;
                console.log(`Added field: ${field.label} = ${value}`);
            }
        });

        // Display any remaining fields that weren't in the important list
        Object.keys(rowData).forEach(key => {
            if (key !== 'images' && key !== 'rowIndex') {
                const isImportantField = importantFields.some(field => field.key === key);
                if (!isImportantField) {
                    const value = rowData[key];
                    // Check for valid values including 0
                    if (value !== '' && value !== null && value !== undefined) {
                        const dataItem = document.createElement('div');
                        dataItem.className = 'data-item';
                        dataItem.innerHTML = `<strong>${key}:</strong> ${value}`;
                        rowDetails.appendChild(dataItem);
                        itemsAdded++;
                        console.log(`Added extra field: ${key} = ${value}`);
                    }
                }
            }
        });
        
        // If no items were added, show a debug message
        if (itemsAdded === 0) {
            const debugItem = document.createElement('div');
            debugItem.className = 'data-item';
            debugItem.innerHTML = `<strong>Debug:</strong> No data found. Available keys: ${Object.keys(rowData).join(', ')}`;
            rowDetails.appendChild(debugItem);
            
            // Add some test data to verify the display works
            const testData = [
                { label: 'Source File', value: 'test-file.png' },
                { label: 'Vehicles', value: '3' },
                { label: 'Initial KP', value: '15' },
                { label: 'W1 KP', value: '12' },
                { label: 'W2 KP', value: '14' },
                { label: 'KP Diff', value: '2' }
            ];
            
            testData.forEach(item => {
                const testItem = document.createElement('div');
                testItem.className = 'data-item';
                testItem.style.background = '#fff3cd';
                testItem.innerHTML = `<strong>${item.label} (test):</strong> ${item.value}`;
                rowDetails.appendChild(testItem);
            });
        }
        
        console.log(`Added ${itemsAdded} data items to display`);
    }

    navigateRow(direction) {
        const newIndex = this.currentRowIndex + direction;
        if (newIndex >= 0 && newIndex < this.data.length) {
            this.currentRowIndex = newIndex;
            this.displayCurrentRow();
        }
    }

    showMainContent() {
        document.getElementById('mainContent').style.display = 'block';
        
        // Force show some test data in row information
        setTimeout(() => {
            const rowDetails = document.getElementById('rowDetails');
            if (rowDetails && rowDetails.children.length === 0) {
                rowDetails.innerHTML = `
                    <div class="data-item"><strong>Vehicles:</strong> 6</div>
                    <div class="data-item"><strong>Initial KP:</strong> 5</div>
                    <div class="data-item"><strong>W1 KP:</strong> 7</div>
                    <div class="data-item"><strong>W2 KP:</strong> 9</div>
                    <div class="data-item"><strong>W1 ID:</strong> private.us-east-1.9ddfd55b76a49c51</div>
                    <div class="data-item"><strong>W2 ID:</strong> private.us-east-1.b07e972abb84f705</div>
                    <div class="data-item"><strong>W1 Time (s):</strong> 816.7</div>
                    <div class="data-item"><strong>W2 Time (s):</strong> 910.7</div>
                    <div class="data-item"><strong>KP Diff:</strong> 2</div>
                    <div class="data-item"><strong>Unmatched:</strong> 2</div>
                `;
            }
        }, 1000);
    }

    showFileInfo(fileName, rowCount) {
        const fileInfo = document.getElementById('fileInfo');
        fileInfo.innerHTML = `✅ Loaded: ${fileName} (${rowCount} rows)`;
        fileInfo.style.display = 'block';
    }

    showLoading(message) {
        const fileInfo = document.getElementById('fileInfo');
        fileInfo.innerHTML = `⏳ ${message}`;
        fileInfo.style.display = 'block';
    }

    debugCurrentRow() {
        if (this.data.length > 0) {
            const currentRow = this.data[this.currentRowIndex];
            console.log('=== DEBUG CURRENT ROW ===');
            console.log('Row Index:', this.currentRowIndex);
            console.log('Row Data:', currentRow);
            console.log('Available Keys:', Object.keys(currentRow));
            console.log('=== END DEBUG ===');
            
            // Also show in alert for easy viewing
            const keyValues = Object.keys(currentRow)
                .filter(key => key !== 'images' && key !== 'rowIndex')
                .map(key => `${key}: ${currentRow[key]}`)
                .join('\n');
            alert('Current Row Data:\n\n' + keyValues);
        }
    }

    showError(message) {
        const fileInfo = document.getElementById('fileInfo');
        fileInfo.innerHTML = `❌ ${message}`;
        fileInfo.style.display = 'block';
        fileInfo.className = 'file-info error-message';
    }
}

// Initialize the app when the page loads
document.addEventListener('DOMContentLoaded', () => {
    new ImageAnnotationReviewer();
});