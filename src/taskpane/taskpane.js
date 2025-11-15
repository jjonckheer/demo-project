/* global Office, console */

import * as pdfjsLib from 'pdfjs-dist';

// Configure PDF.js worker
pdfjsLib.GlobalWorkerOptions.workerSrc = `//cdnjs.cloudflare.com/ajax/libs/pdf.js/${pdfjsLib.version}/pdf.worker.min.js`;

let selectedFile = null;

Office.onReady((info) => {
  if (info.host === Office.HostType.Excel) {
    document.getElementById('pdfFile').addEventListener('change', handleFileSelect);
    document.getElementById('convertBtn').addEventListener('click', convertPdfToExcel);
    updateStatus('Ready to convert PDF files', 'success');
  }
});

function handleFileSelect(event) {
  const file = event.target.files[0];
  if (file && file.type === 'application/pdf') {
    selectedFile = file;
    document.getElementById('fileInfo').textContent = `Selected: ${file.name} (${formatFileSize(file.size)})`;
    document.getElementById('convertBtn').disabled = false;
    updateStatus('PDF file loaded successfully', 'success');
  } else {
    selectedFile = null;
    document.getElementById('fileInfo').textContent = '';
    document.getElementById('convertBtn').disabled = true;
    updateStatus('Please select a valid PDF file', 'error');
  }
}

function formatFileSize(bytes) {
  if (bytes === 0) return '0 Bytes';
  const k = 1024;
  const sizes = ['Bytes', 'KB', 'MB', 'GB'];
  const i = Math.floor(Math.log(bytes) / Math.log(k));
  return Math.round(bytes / Math.pow(k, i) * 100) / 100 + ' ' + sizes[i];
}

async function convertPdfToExcel() {
  if (!selectedFile) {
    updateStatus('Please select a PDF file first', 'error');
    return;
  }

  try {
    showProgress(true);
    updateProgress(0, 'Loading PDF...');
    document.getElementById('convertBtn').disabled = true;

    const detectTables = document.getElementById('detectTables').checked;
    const preserveFormatting = document.getElementById('preserveFormatting').checked;
    const startPage = parseInt(document.getElementById('startPage').value) || 1;
    const endPage = parseInt(document.getElementById('endPage').value) || 0;

    // Read the PDF file
    const arrayBuffer = await readFileAsArrayBuffer(selectedFile);

    updateProgress(10, 'Parsing PDF...');
    const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;

    const totalPages = pdf.numPages;
    const lastPage = endPage === 0 ? totalPages : Math.min(endPage, totalPages);
    const firstPage = Math.max(1, Math.min(startPage, lastPage));

    updateStatus(`Processing pages ${firstPage} to ${lastPage} of ${totalPages}`, 'info');

    // Extract text and data from PDF
    const extractedData = [];
    for (let pageNum = firstPage; pageNum <= lastPage; pageNum++) {
      const progress = 10 + (pageNum - firstPage) / (lastPage - firstPage + 1) * 60;
      updateProgress(progress, `Extracting page ${pageNum}/${lastPage}...`);

      const page = await pdf.getPage(pageNum);
      const textContent = await page.getTextContent();

      const pageData = processPageContent(textContent, detectTables, pageNum);
      if (pageData.length > 0) {
        extractedData.push(...pageData);
      }
    }

    if (extractedData.length === 0) {
      updateStatus('No data extracted from PDF. The PDF might contain images or non-selectable text.', 'warning');
      showProgress(false);
      document.getElementById('convertBtn').disabled = false;
      return;
    }

    updateProgress(70, 'Writing to Excel...');
    await writeToExcel(extractedData, preserveFormatting);

    updateProgress(100, 'Conversion complete!');
    updateStatus(`Successfully converted ${lastPage - firstPage + 1} pages to Excel`, 'success');

    setTimeout(() => {
      showProgress(false);
      document.getElementById('convertBtn').disabled = false;
    }, 1500);

  } catch (error) {
    console.error('Conversion error:', error);
    updateStatus(`Error: ${error.message}`, 'error');
    showProgress(false);
    document.getElementById('convertBtn').disabled = false;
  }
}

function processPageContent(textContent, detectTables, pageNum) {
  const items = textContent.items;
  const rows = [];

  // Group items by Y coordinate (rows)
  const rowMap = new Map();

  items.forEach(item => {
    const y = Math.round(item.transform[5]); // Y coordinate
    const text = item.str.trim();

    if (text) {
      if (!rowMap.has(y)) {
        rowMap.set(y, []);
      }
      rowMap.get(y).push({
        x: item.transform[4], // X coordinate
        text: text
      });
    }
  });

  // Convert to sorted rows
  const sortedYs = Array.from(rowMap.keys()).sort((a, b) => b - a); // Top to bottom

  sortedYs.forEach(y => {
    const rowItems = rowMap.get(y).sort((a, b) => a.x - b.x); // Left to right

    if (detectTables) {
      // Try to detect table structure by grouping items with similar X positions
      const cells = groupIntoColumns(rowItems);
      if (cells.length > 0) {
        rows.push(cells);
      }
    } else {
      // Simple mode: one item per cell
      rows.push(rowItems.map(item => item.text));
    }
  });

  // Add page separator if there's data
  if (rows.length > 0 && pageNum > 1) {
    rows.unshift([`--- Page ${pageNum} ---`]);
  }

  return rows;
}

function groupIntoColumns(items) {
  if (items.length === 0) return [];

  // Simple column detection: group items that are close together
  const columns = [];
  const threshold = 20; // X-axis threshold for grouping

  let currentColumn = [items[0].text];
  let lastX = items[0].x;

  for (let i = 1; i < items.length; i++) {
    if (items[i].x - lastX > threshold) {
      columns.push(currentColumn.join(' '));
      currentColumn = [items[i].text];
    } else {
      currentColumn.push(items[i].text);
    }
    lastX = items[i].x;
  }

  if (currentColumn.length > 0) {
    columns.push(currentColumn.join(' '));
  }

  return columns;
}

async function writeToExcel(data, preserveFormatting) {
  await Excel.run(async (context) => {
    // Create a new worksheet for the converted data
    const sheets = context.workbook.worksheets;
    const newSheet = sheets.add(`PDF Import ${new Date().getTime().toString().slice(-6)}`);

    // Activate the new sheet
    newSheet.activate();

    // Determine the maximum number of columns
    const maxCols = Math.max(...data.map(row => row.length));

    // Write the data
    if (data.length > 0 && maxCols > 0) {
      // Pad rows to have consistent column count
      const paddedData = data.map(row => {
        const newRow = [...row];
        while (newRow.length < maxCols) {
          newRow.push('');
        }
        return newRow;
      });

      const range = newSheet.getRangeByIndexes(0, 0, paddedData.length, maxCols);
      range.values = paddedData;

      if (preserveFormatting) {
        // Auto-fit columns
        range.format.autofitColumns();

        // Add borders
        range.format.borders.getItem('EdgeTop').style = 'Continuous';
        range.format.borders.getItem('EdgeBottom').style = 'Continuous';
        range.format.borders.getItem('EdgeLeft').style = 'Continuous';
        range.format.borders.getItem('EdgeRight').style = 'Continuous';
        range.format.borders.getItem('InsideHorizontal').style = 'Continuous';
        range.format.borders.getItem('InsideVertical').style = 'Continuous';

        // Format first row as header (if it looks like a header)
        const firstRow = newSheet.getRangeByIndexes(0, 0, 1, maxCols);
        firstRow.format.font.bold = true;
        firstRow.format.fill.color = '#4472C4';
        firstRow.format.font.color = 'white';
      }
    }

    await context.sync();
  });
}

function readFileAsArrayBuffer(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => resolve(e.target.result);
    reader.onerror = (e) => reject(new Error('Failed to read file'));
    reader.readAsArrayBuffer(file);
  });
}

function updateStatus(message, type = 'info') {
  const statusEl = document.getElementById('status');
  statusEl.textContent = message;
  statusEl.className = `status status-${type}`;
}

function showProgress(show) {
  document.getElementById('progress').style.display = show ? 'block' : 'none';
  if (!show) {
    updateProgress(0, '');
  }
}

function updateProgress(percent, message) {
  document.getElementById('progressBar').style.width = percent + '%';
  document.getElementById('progressText').textContent = message;
}
