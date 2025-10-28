// Add SheetJS CDN dynamically if not present
if (!window.XLSX) {
	var script = document.createElement('script');
	script.src = 'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js';
	script.onload = function() { try { window.XLSX = XLSX; console.log('SheetJS loaded'); } catch(e) {} };
	document.head.appendChild(script);
}

// ensure XLSX is loaded before attempting to parse files
function ensureXLSX(cb) {
    if (window.XLSX) return cb();
    // try to load script and call cb on load
    var s = document.createElement('script');
    s.src = 'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js';
    s.onload = function() { try { window.XLSX = XLSX; } catch(e){}; console.log('SheetJS loaded (from ensure)'); cb(); };
    s.onerror = function(){ alert('Failed to load XLSX library. Please check your internet connection.'); };
    document.head.appendChild(s);
}

// store parsed FPN data so we can recalc when keynum changes
var fpnDataStore = {};
// store parsed Stock data
var stockDataStore = null;
// user-selected stock usage column index (null = not selected). Defined to avoid ReferenceErrors.
var selectedStockUsageCol = null;
// (no fuzzy matching features enabled)

// normalize item keys for matching: trim, lowercase, remove spaces and common separators
function normalizeKey(s) {
	if (s === undefined || s === null) return '';
	var str = String(s).trim().toLowerCase();
	// try to normalize unicode and strip diacritics if available
	try { str = str.normalize('NFKD').replace(/[\u0300-\u036f]/g, ''); } catch (e) {}
	// remove any non-alphanumeric characters to maximize matching robustness
	str = str.replace(/[^a-z0-9]/g, '');
	return str;
}

function readExcel(idx) {
	var fileInput = document.getElementById('excelFile' + idx);
	var file = fileInput.files[0];
	if (!file) {
		alert('Please select an Excel file for FPN' + idx + ' BOM.');
		return;
	}
	ensureXLSX(function(){
		var reader = new FileReader();
		reader.onload = function(e) {
			var data = new Uint8Array(e.target.result);
			var workbook = XLSX.read(data, {type: 'array'});
			var firstSheet = workbook.SheetNames[0];
			var worksheet = workbook.Sheets[firstSheet];
			var json = XLSX.utils.sheet_to_json(worksheet, {header:1});
			// store parsed data
			fpnDataStore[idx] = json;
			displayTable(json, idx);
		};
		reader.readAsArrayBuffer(file);
	});
}

function displayTable(data, idx) {
	// ensure the parsed data is stored so counter changes can refresh the table
	try { fpnDataStore[idx] = data; } catch (e) {}
	// place per-FPN output directly below its label (left column)
	var outId = 'fpnOutput' + idx;
	var outContainer = document.getElementById(outId);
	if (!outContainer) {
		outContainer = document.createElement('div');
		outContainer.id = outId;
		outContainer.className = 'fpn-output';
		var fileInput = document.getElementById('excelFile' + idx);
		var parentLabel = fileInput ? fileInput.closest('label') : null;
		if (parentLabel && parentLabel.parentNode) {
			// insert right after the label so it appears under the button
			parentLabel.parentNode.insertBefore(outContainer, parentLabel.nextSibling);
		} else {
			// fallback: append to body
			document.body.appendChild(outContainer);
		}
	}

	if (!data || data.length === 0) {
		outContainer.innerHTML = '<div class="fpn-title">FPN' + idx + ' BOM</div><p>No data found in Excel file.</p>';
		return;
	}

	// get key number (counter) for this FPN
	var counterInput = document.getElementById('counter' + idx);
	var keynum = 0;
	if (counterInput && counterInput.value !== '') {
		var parsed = parseFloat(counterInput.value);
		if (!isNaN(parsed)) keynum = parsed;
	}

	// detect usage-like column index (case-insensitive). include 'unit usage' specifically
	var header = data[0] || [];
	var usageCol = -1;
	var usageColName = '';
	for (var c = 0; c < header.length; c++) {
		var h = (header[c] || '').toString().trim().toLowerCase();
		if (h === 'unit usage' || h === 'unit_usage' || h === 'unitusage' || h === 'usage' || h === 'use' || h === 'qty' || h === 'quantity') {
			usageCol = c;
			usageColName = header[c] || '';
			break;
		}
	}

	var counterValLabel = keynum !== 0 ? ' (Key: ' + keynum + ')' : '';
	var html = '<div class="fpn-title">FPN' + idx + ' BOM' + counterValLabel + '</div>';
	html += '<div class="fpn-table-wrap">';
	html += '<table class="fpn-table">';

	// Build rows, inserting additional header if usage column found
	for (var r = 0; r < data.length; r++) {
		var row = data[r] || [];
		html += '<tr>';
		for (var c2 = 0; c2 < row.length; c2++) {
			var cell = row[c2];
			if (r === 0) {
				// header
				html += '<th>' + (cell !== undefined ? cell : '') + '</th>';
			} else {
				html += '<td>' + (cell !== undefined ? cell : '') + '</td>';
			}
		}

		// add computed column (Usage x Keynum) if usage column found
		if (usageCol >= 0) {
			if (r === 0) {
				// use the original column name for clarity
				var computedHeader = (usageColName ? usageColName : 'Usage') + ' x Keynum';
				html += '<th>' + computedHeader + '</th>';
			} else {
				var usageVal = data[r][usageCol];
				var num = parseFloat(String(usageVal).replace(/[^0-9.\-]/g, ''));
				var computed = '';
				if (!isNaN(num) && keynum !== 0) {
					computed = (num * keynum);
					// format to remove long decimals
					if (Math.abs(computed - Math.round(computed)) > 1e-8) {
						computed = computed.toFixed(4).replace(/\.0+$/, '');
					}
				}
				html += '<td>' + (computed !== '' ? computed : '') + '</td>';
			}
		}

		html += '</tr>';
	}

	html += '</table>';
	html += '</div>';
	outContainer.innerHTML = html;
}

// Recalculate and refresh a displayed FPN table from stored data
function refreshFpnFromStore(idx) {
	var stored = fpnDataStore[idx];
	if (stored) displayTable(stored, idx);
}

// Refresh all displayed FPN tables from stored fpnDataStore
function refreshAllFpnDisplays() {
	var keys = Object.keys(fpnDataStore || {});
	if (!keys || keys.length === 0) {
		alert('No FPN data loaded to refresh.');
		return;
	}
	keys.forEach(function(k){
		var idx = parseInt(k,10);
		if (!isNaN(idx)) {
			var data = fpnDataStore[idx];
			if (data) displayTable(data, idx);
		}
	});
	setStockStatus('Refreshed ' + keys.length + ' FPN displays.');
}

// Refresh the stock display from stored stockDataStore (if loaded)
function refreshStockDisplay() {
	if (!stockDataStore || stockDataStore.length === 0) {
		alert('No Stock data loaded to refresh.');
		return;
	}
	displayStockTable(stockDataStore, true);
	setStockStatus('Stock display refreshed from loaded Stock data.');
}

// attach listeners to counter inputs so changing keynum recalculates table
function initCounterListeners() {
	for (var i = 1; i <= 30; i++) {
		(function(ii){
			var el = document.getElementById('counter' + ii);
			if (el) {
				el.addEventListener('input', function(){ refreshFpnFromStore(ii); });
				el.addEventListener('change', function(){ refreshFpnFromStore(ii); });
			}
		})(i);
	}
}

// initialize listeners now (script is loaded at end of body)
// initialize listeners now (script is loaded at end of body)
initCounterListeners();

// wire Check button
var checkBtn = document.getElementById('addBtn');
if (checkBtn) {
	console.log('Wiring Check button');
	checkBtn.addEventListener('click', function(){
		console.log('Check button clicked');
		try {
			computeAggregatedUsage();
		} catch (err) {
			console.error('computeAggregatedUsage error:', err);
			alert('Error during aggregation: ' + (err && err.message ? err.message : err));
		}
	});
}

// Read and display stock file in the right-side stockOutput container
function readStockFile() {
	var fileInput = document.getElementById('stockFile');
	var file = fileInput.files[0];
	if (!file) {
		alert('Please select a Stock Excel file.');
		return;
	}
	ensureXLSX(function(){
		var reader = new FileReader();
		reader.onload = function(e) {
			var data = new Uint8Array(e.target.result);
			var workbook = XLSX.read(data, {type: 'array'});
			var firstSheet = workbook.SheetNames[0];
			var worksheet = workbook.Sheets[firstSheet];
			var json = XLSX.utils.sheet_to_json(worksheet, {header:1});
			displayStockTable(json, true);
		};
		reader.readAsArrayBuffer(file);
	});
}

function displayStockTable(data, preserveOriginal) {
	// store stock data for later update only when preserveOriginal is true or omitted
	if (preserveOriginal === undefined || preserveOriginal === true) {
		try { stockDataStore = data; } catch (e) {}
	}
	// ensure stockOutput exists inside right column
	var mainContainer = document.getElementById('excelTableContainer') || document.body;
	var container = mainContainer.querySelector('#stockOutput');
	if (!container) {
		container = document.createElement('div');
		container.id = 'stockOutput';
		container.className = 'stock-output';
		mainContainer.appendChild(container);
	}
	if (!data || data.length === 0) {
		container.innerHTML = '<p>No data found in Stock file.</p>';
		return;
	}
	var html = '<div class="fpn-title">Stock Data</div>';
	html += '<div class="fpn-table-wrap">';
	html += '<table class="fpn-table">';

	// detect which column is the 'In stock Delta' column (if present) so we can style negatives
	var deltaColIndex = -1;
	// also detect the 'Current Stock' column so we can style negative current stock values after Clear
	var currentStockColIndex = -1;
	var headerRow = (data && data.length > 0) ? (data[0] || []) : [];
	for (var hci = 0; hci < headerRow.length; hci++) {
		var htxt = (headerRow[hci] || '').toString().trim().toLowerCase();
		if (deltaColIndex === -1 && (htxt === 'in stock delta' || htxt === 'instock delta' || htxt === 'in_stock_delta' || htxt === 'delta' || htxt === 'stock delta' || htxt === 'in stock_delta')) {
			deltaColIndex = hci; 
		}
		if (currentStockColIndex === -1 && (htxt === 'current stock' || htxt === 'current_stock' || htxt === 'in stock' || htxt === 'instock' || htxt.indexOf('on hand') >= 0 || htxt === 'stock')) {
			currentStockColIndex = hci;
		}
		if (deltaColIndex !== -1 && currentStockColIndex !== -1) break;
	}

	data.forEach(function(row, i) {
		html += '<tr>';
		row.forEach(function(cell, ci) {
			if (i === 0) {
				html += '<th>' + (cell !== undefined ? cell : '') + '</th>';
			} else {
				// If this column is the detected delta column or the Current Stock column, color negative numeric values red
				if (ci === deltaColIndex || ci === currentStockColIndex) {
					var cellTxt = (cell !== undefined && cell !== null) ? String(cell) : '';
					// try parse numeric value
					var parsed = parseFloat(String(cellTxt).replace(/[^0-9.\-]/g, ''));
					if (!isNaN(parsed) && parsed < 0) {
						html += '<td style="color: #c62828; font-weight:600;">' + cellTxt + '</td>'; // red and a bit bold for emphasis
					} else {
						html += '<td>' + cellTxt + '</td>';
					}
				} else {
					html += '<td>' + (cell !== undefined ? cell : '') + '</td>';
				}
			}
		});
		html += '</tr>';
	});
	html += '</table>';
	html += '</div>';
	container.innerHTML = html;

	// Add an export button to download the currently displayed stock data as an Excel file
	try {
		var existingExport = mainContainer.querySelector('#exportStockBtn');
		if (!existingExport) {
			var exportBtn = document.createElement('button');
			exportBtn.id = 'exportStockBtn';
			exportBtn.textContent = 'Extract Stock (Excel)';
			exportBtn.style.marginLeft = '8px';
			exportBtn.addEventListener('click', function(){
				try {
					ensureXLSX(function(){
						// data is the AoA passed into displayStockTable
						var ws = XLSX.utils.aoa_to_sheet(data || []);
						var wb = { SheetNames: ['Stock'], Sheets: { 'Stock': ws } };
						var wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
						var blob = new Blob([wbout], { type: 'application/octet-stream' });
						var url = URL.createObjectURL(blob);
						var a = document.createElement('a');
						a.href = url;
						var now = new Date().toISOString().replace(/[:\.]/g,'-');
						a.download = 'stock_export_' + now + '.xlsx';
						document.body.appendChild(a);
						a.click();
						document.body.removeChild(a);
						URL.revokeObjectURL(url);
						setStockStatus('Stock exported as Excel.');
					});
				} catch (err) { alert('Export failed: ' + (err && err.message ? err.message : err)); }
			});
			// place the button near the stock status if present, otherwise append to the stock container
			var statusElem = mainContainer.querySelector('#stockStatus');
			if (statusElem && statusElem.parentNode) statusElem.parentNode.insertBefore(exportBtn, statusElem.nextSibling);
			else container.appendChild(exportBtn);
		}
	} catch (e) { console.warn('Failed to add export button', e); }

	// If the user loaded a stock file (preserveOriginal true), show a small mapping UI
	// that lets them choose which Stock column will receive aggregated Usage values.
	// This requires explicit confirmation to prevent accidental writes into PN column.
	try {
		var mapId = 'stockMappingUI';
		var existing = mainContainer.querySelector('#' + mapId);
		if (existing) existing.parentNode.removeChild(existing);
		var stockHeader = (data && data.length > 0) ? (data[0] || []) : [];
		var mapDiv = document.createElement('div');
		mapDiv.id = mapId;
		mapDiv.style.marginTop = '8px';
		mapDiv.style.padding = '8px';
		mapDiv.style.background = '#fff';
		mapDiv.style.border = '1px solid #e2e2e2';
		mapDiv.style.fontSize = '13px';

		var label = document.createElement('span');
		label.textContent = 'Select Stock column to receive aggregated Usage values (column 0 is item/PN and is protected): ';
		mapDiv.appendChild(label);

		var select = document.createElement('select');
		select.id = 'stockUsageSelect';
		select.style.margin = '0 6px';

		// default placeholder
		var opt0 = document.createElement('option');
		opt0.value = '';
		opt0.textContent = '— choose column — (or select "Append new Usage column")';
		select.appendChild(opt0);

		// list existing columns (skip index 0 to avoid PN overwrite)
		for (var ci = 1; ci < stockHeader.length; ci++) {
			var o = document.createElement('option');
			o.value = String(ci);
			o.textContent = (stockHeader[ci] !== undefined && stockHeader[ci] !== null && String(stockHeader[ci]).trim() !== '') ? String(stockHeader[ci]) + ' (col ' + ci + ')' : 'Column ' + ci;
			select.appendChild(o);
		}
		// option to append new column
		var oAppend = document.createElement('option');
		oAppend.value = '__append__';
		oAppend.textContent = 'Append new display-only "Usage" column';
		select.appendChild(oAppend);

		mapDiv.appendChild(select);

		// (no fuzzy matching controls)

		var confirmBtn = document.createElement('button');
		confirmBtn.id = 'stockUsageConfirm';
		confirmBtn.textContent = 'Set Usage Column';
		confirmBtn.style.marginRight = '6px';
		confirmBtn.addEventListener('click', function(){
			var v = select.value;
			if (!v) { alert('Please choose a column or select Append new column.'); return; }
			var proceed = confirm('This will set where aggregated Usage values are shown in the Stock display (this will not modify your original uploaded file). Are you sure you want to proceed?');
			if (!proceed) return;
			if (v === '__append__') {
				// special marker meaning: user explicitly chose to append a new display-only Usage column
				selectedStockUsageCol = '__append__';
				setStockStatus('User chose to append a display-only Usage column for aggregated values.');
			} else {
				var idx = parseInt(v, 10);
				if (isNaN(idx) || idx <= 0) { alert('Invalid column selected.'); return; }
				selectedStockUsageCol = idx;
				setStockStatus('User selected Stock column index ' + idx + ' for aggregated values.');
			}
		});
		mapDiv.appendChild(confirmBtn);

		var resetBtn = document.createElement('button');
		resetBtn.textContent = 'Clear Selection';
		resetBtn.addEventListener('click', function(){ selectedStockUsageCol = null; document.getElementById('stockUsageSelect').value = ''; setStockStatus('Cleared selected Usage column.'); });
		mapDiv.appendChild(resetBtn);

		var help = document.createElement('div');
		help.style.marginTop = '6px';
		help.style.color = '#666';
		help.style.fontSize = '12px';
		help.textContent = 'Tip: If you don\'t set a column, pressing Check will prompt you to append a display-only Usage column before writing aggregated values.';
		// Hide the help/tip visually while keeping the element in DOM (non-destructive)
		help.style.display = 'none';
		mapDiv.appendChild(help);

		// Hide the whole mapping UI visually by default so it does not appear on the page
		// The element remains in the DOM so functionality (and future re-enable) is preserved.
		mapDiv.style.display = 'none';
		mainContainer.insertBefore(mapDiv, container.nextSibling);
	} catch (e) { console.warn('Failed to render stock mapping UI', e); }

	// If preserveOriginal true, show a small mapping dropdown so user can choose which Stock column to write aggregated Usage into
	// No mapping UI: we auto-detect a usage-like header or append a display-only 'Usage' column when needed.
}

// show a small status message in the stock area
function setStockStatus(msg) {
	try {
		var mainContainer = document.getElementById('excelTableContainer') || document.body;
		var status = mainContainer.querySelector('#stockStatus');
		if (!status) {
			status = document.createElement('div');
			status.id = 'stockStatus';
			status.style.marginTop = '8px';
			status.style.fontSize = '0.95em';
			status.style.color = '#333';
			mainContainer.appendChild(status);
		}
		status.textContent = msg;
	} catch (e) { console.warn('setStockStatus failed', e); }
}

// Compute aggregated usage across all FPNs and update stockDataStore then re-render stock table
function computeAggregatedUsage() {
	console.log('computeAggregatedUsage start', { fpnRendered: !!document.getElementById('fpnOutput1'), fpnCount: Object.keys(fpnDataStore).length, stockLoaded: !!stockDataStore });
	var agg = {}; // map itemKey -> total
	var originalNames = {}; // map normalized key -> representative original name (first seen)

	// Prefer reading the rendered FPN tables (these contain the computed "Usage x Keynum" column)
	var anyRendered = false;
	for (var idx = 1; idx <= 30; idx++) {
		var outContainer = document.getElementById('fpnOutput' + idx);
		if (!outContainer) continue;
		var table = outContainer.querySelector('table');
		if (!table) continue;
		anyRendered = true;
		var headers = Array.from(table.querySelectorAll('tr:first-child th')).map(function(th){ return (th.textContent||'').trim(); });
		var computedCol = -1;
		for (var hi = 0; hi < headers.length; hi++) {
			var hh = headers[hi].toString().toLowerCase();
			if (hh.indexOf('x keynum') >= 0 || hh.indexOf('x key') >= 0 || hh.indexOf('keynum') >= 0) { computedCol = hi; break; }
		}
		// fallback: if only one extra column at end, assume it's computed col
		if (computedCol === -1 && headers.length > 1) {
			// if header contains 'usage' and another header with same detected usageColName exists, try to find that
			for (var hi2 = 0; hi2 < headers.length; hi2++) {
				var hh2 = headers[hi2].toString().toLowerCase();
				if (hh2.indexOf('usage') >= 0 && hh2.indexOf('x') >= 0) { computedCol = hi2; break; }
			}
		}
		// assume item name is first column
		var itemCol = 0;
		var rows = table.querySelectorAll('tr');
		for (var ri = 1; ri < rows.length; ri++) {
			var cells = rows[ri].querySelectorAll('td,th');
			if (!cells || cells.length === 0) continue;
			var rawItem = (cells[itemCol] && cells[itemCol].textContent) ? cells[itemCol].textContent.trim() : '';
			var itemKey = rawItem ? normalizeKey(rawItem) : '';
			if (!itemKey) continue;
			if (!originalNames[itemKey]) originalNames[itemKey] = rawItem;
			var val = 0;
			if (computedCol >= 0 && computedCol < cells.length) {
				var txt = (cells[computedCol].textContent||'').trim();
				var num = parseFloat(String(txt).replace(/[^0-9.\-]/g, ''));
				if (!isNaN(num)) val = num;
			} else {
				// fallback: try to compute from any usage-like column in the rendered table
				// find a cell whose header contains 'usage'
				var usageIndex = -1;
				for (var h2 = 0; h2 < headers.length; h2++) {
					if ((headers[h2]||'').toString().toLowerCase().indexOf('usage') >= 0) { usageIndex = h2; break; }
				}
				if (usageIndex >= 0 && usageIndex < cells.length) {
					var txt2 = (cells[usageIndex].textContent||'').trim();
					var num2 = parseFloat(String(txt2).replace(/[^0-9.\-]/g, ''));
					if (!isNaN(num2)) {
						// get keynum
						var counterInput = document.getElementById('counter' + idx);
						var keynum = 1;
						if (counterInput && counterInput.value !== '') {
							var p = parseFloat(counterInput.value); if (!isNaN(p)) keynum = p;
						}
						val = num2 * keynum;
					}
				}
			}
			if (!agg[itemKey]) agg[itemKey] = 0;
			agg[itemKey] += val;
		}
	}

	// If no rendered tables found, fall back to original data parsing
	if (!anyRendered) {
		Object.keys(fpnDataStore).forEach(function(key) {
			var idx = parseInt(key, 10);
			var data = fpnDataStore[idx];
			if (!data || data.length < 2) return;
			var header = data[0] || [];
			var usageCol = -1;
			for (var c = 0; c < header.length; c++) {
				var h = (header[c] || '').toString().trim().toLowerCase();
				if (h === 'unit usage' || h === 'unit_usage' || h === 'unitusage' || h === 'usage' || h === 'use' || h === 'qty' || h === 'quantity') {
					usageCol = c; break;
				}
			}
			var itemCol = 0;
			var counterInput = document.getElementById('counter' + idx);
			var keynum = 1;
			if (counterInput && counterInput.value !== '') {
				var parsed = parseFloat(counterInput.value); if (!isNaN(parsed)) keynum = parsed;
			}
			for (var r = 1; r < data.length; r++) {
				var row = data[r] || [];
				var rawItem = (row[itemCol] !== undefined && row[itemCol] !== null) ? row[itemCol] : '';
				var itemKey = rawItem !== '' ? normalizeKey(rawItem) : '';
				if (!itemKey) continue;
				if (!originalNames[itemKey]) originalNames[itemKey] = String(rawItem).toString();
				var usageVal = 0;
				if (usageCol >= 0) {
					var raw = row[usageCol];
					var num = parseFloat(String(raw).replace(/[^0-9.\-]/g, ''));
					if (!isNaN(num)) usageVal = num;
				}
				var add = usageVal * keynum;
				if (!agg[itemKey]) agg[itemKey] = 0;
				agg[itemKey] += add;
			}
		});
	}

	// helper to format numbers (available to both branches)
	function formatVal(v) {
		var out = v;
		if (Math.abs(out - Math.round(out)) > 1e-8) out = parseFloat(out.toFixed(4));
		return out;
	}

	// if we have stock data, try to write aggregated values into its Usage column (display only — do not modify original file data)
	if (stockDataStore && stockDataStore.length > 0) {
		// create a deep-ish copy for display so we don't modify original stockDataStore
		var displayStock = stockDataStore.map(function(r){ return (r || []).slice(); });
		var stockHeader = displayStock[0] || [];
		var stockUsageCol = -1;
		// use user-selected column if available
		// Prefer a user-selected column only if it's a valid, non-zero index (do not allow column 0 which is assumed to be PN/item name)
		if (typeof selectedStockUsageCol === 'number' && selectedStockUsageCol !== null && selectedStockUsageCol !== undefined) {
			if (selectedStockUsageCol > 0 && selectedStockUsageCol < stockHeader.length) {
				stockUsageCol = selectedStockUsageCol;
			} else {
				// invalid selection (e.g. 0 or out of range) — ignore and fall back to auto-detect/append
				console.warn('Ignored invalid selectedStockUsageCol:', selectedStockUsageCol);
				selectedStockUsageCol = null;
			}
		}
		// if not provided or invalid, try to find exact 'usage' header first (case-insensitive)
		if (stockUsageCol === -1) {
			for (var sc = 0; sc < stockHeader.length; sc++) {
				var sh = (stockHeader[sc] || '').toString().trim().toLowerCase();
				if (sh === 'usage') { stockUsageCol = sc; break; }
			}
		}
		// if still not found, auto-append a new 'Usage' column silently (no user prompt)
		if (stockUsageCol === -1) {
			var doAppend = false;
			// If user explicitly chose the append action earlier, honor it
			if (selectedStockUsageCol === '__append__') {
				doAppend = true;
			} else {
				// No explicit selection: auto-append in background (no UI prompt)
				doAppend = true;
			}
			if (doAppend) {
				stockUsageCol = stockHeader.length;
				stockHeader.push('Usage');
				displayStock[0] = stockHeader;
				setStockStatus("Appended a display-only 'Usage' column and will write aggregated values there.");
			}
		}

		// detect 'Current Stock' column (common header names)
		var currentStockCol = -1;
		for (var sc2 = 0; sc2 < stockHeader.length; sc2++) {
			var sh2 = (stockHeader[sc2] || '').toString().trim().toLowerCase();
			if (sh2 === 'current stock' || sh2 === 'current_stock' || sh2 === 'in stock' || sh2 === 'instock' || sh2.indexOf('on hand') >= 0 || sh2.indexOf('stock on hand') >= 0 || sh2 === 'stock') {
				currentStockCol = sc2; break;
			}
		}

		// detect or append 'In stock Delta' column
		var deltaCol = -1;
		for (var sc3 = 0; sc3 < stockHeader.length; sc3++) {
			var sh3 = (stockHeader[sc3] || '').toString().trim().toLowerCase();
			if (sh3 === 'in stock delta' || sh3 === 'instock delta' || sh3 === 'in_stock_delta' || sh3 === 'delta' || sh3 === 'stock delta' || sh3 === 'in stock_delta') { deltaCol = sc3; break; }
		}
		if (deltaCol === -1) {
			// append a display-only In stock Delta column so user can see results
			deltaCol = stockHeader.length;
			stockHeader.push('In stock Delta');
			displayStock[0] = stockHeader;
			setStockStatus((currentStockCol === -1 ? "No 'Current Stock' header found; appended 'In stock Delta' column (will show -Usage when no current stock)." : "Appended a display-only 'In stock Delta' column and will write Current-Usage there."));
		}

		// update each displayStock row matching itemKey (compare first column)
		var matched = {};
		for (var r2 = 1; r2 < displayStock.length; r2++) {
			var srow = displayStock[r2] || [];
			var itemKeyRaw = (srow[0] !== undefined && srow[0] !== null) ? srow[0] : '';
			var itemKey = normalizeKey(itemKeyRaw);
			var aggVal = 0;
			if (itemKey && agg[itemKey]) {
				aggVal = agg[itemKey];
				matched[itemKey] = true;
			}
			// ensure row has enough columns
			while (srow.length <= stockUsageCol) srow.push('');
			// format aggregated value: integer when whole, otherwise up to 4 decimals
			if (aggVal !== 0) {
				srow[stockUsageCol] = formatVal(aggVal);
			} else {
				srow[stockUsageCol] = '';
			}

			// compute In stock Delta = Current Stock - Usage (write into deltaCol)
			// ensure row has enough columns up to deltaCol
			while (srow.length <= deltaCol) srow.push('');
			var currentVal = 0;
			var hasCurrent = false;
			if (currentStockCol >= 0 && currentStockCol < srow.length) {
				var curTxt = srow[currentStockCol];
				if (curTxt !== undefined && curTxt !== null && String(curTxt).toString().trim() !== '') {
					var parsedCur = parseFloat(String(curTxt).replace(/[^0-9.\-]/g,''));
					if (!isNaN(parsedCur)) { currentVal = parsedCur; hasCurrent = true; }
				}
			}
			var deltaVal = 0;
			if (hasCurrent) {
				deltaVal = currentVal - (aggVal || 0);
			} else {
				// no current stock value available; show negative usage to indicate deficit
				deltaVal = 0 - (aggVal || 0);
			}
			if (deltaVal !== 0) srow[deltaCol] = formatVal(deltaVal); else srow[deltaCol] = '';
			displayStock[r2] = srow;
		}

		// append any aggregated items that didn't match existing stock rows (to display copy only)
		Object.keys(agg).forEach(function(k){
			if (!matched[k] && agg[k] !== 0) {
				var newRow = [];
				newRow[0] = originalNames[k] || k;
				// ensure columns up to stockUsageCol exist
				for (var cc = 1; cc <= stockUsageCol; cc++) newRow[cc] = '';
				newRow[stockUsageCol] = formatVal(agg[k]);
				// ensure columns up to deltaCol exist and compute delta for appended row (no current stock -> -usage)
				for (var cc2 = stockUsageCol + 1; cc2 <= deltaCol; cc2++) newRow[cc2] = '';
				if (deltaCol >= 0) newRow[deltaCol] = formatVal(0 - agg[k]);
				displayStock.push(newRow);
			}
		});

	// re-render stock table from the display copy (original stockDataStore remains unchanged)
	displayStockTable(displayStock, false);
		var totalItems = Object.keys(agg).length;
		var appended = 0;
		Object.keys(agg).forEach(function(k){ if (!matched[k] && agg[k] !== 0) appended++; });
		setStockStatus('Aggregated ' + totalItems + ' items. Matched: ' + (totalItems - appended) + '. Appended: ' + appended + '.');

		// show debug panel with mapping details (use display header)
		showDebugPanel({ agg: agg, originalNames: originalNames, matched: matched, stockHeader: stockHeader, stockUsageCol: stockUsageCol });
	} else {
		// no stock file loaded: construct a stock-like table from aggregated results and render it
		var sd = [];
		sd.push(['Item','Usage']);
		Object.keys(agg).forEach(function(k){
			var name = originalNames[k] || k;
			sd.push([name, formatVal(agg[k])]);
		});
	var sdDisplay = sd;
	displayStockTable(sdDisplay, false);
	setStockStatus('Aggregated ' + Object.keys(agg).length + ' items (no stock file loaded).');
	showDebugPanel({ agg: agg, originalNames: originalNames, matched: {}, stockHeader: ['Item','Usage'], stockUsageCol: 1 });
	}
}

// Debug panel showing aggregation and matching results
function showDebugPanel(ctx) {
	try {
		var mainContainer = document.getElementById('excelTableContainer') || document.body;
		var panel = document.getElementById('debugPanel');
		if (!panel) {
			panel = document.createElement('div');
			panel.id = 'debugPanel';
			panel.style.marginTop = '12px';
			panel.style.padding = '10px';
			panel.style.background = '#f7f7f7';
			panel.style.border = '1px solid #ddd';
			panel.style.fontSize = '13px';
			panel.style.maxHeight = '260px';
			panel.style.overflow = 'auto';
			// Hide debug panel visually by default so the UI is cleaner; kept in DOM for troubleshooting if needed
			panel.style.display = 'none';
			mainContainer.appendChild(panel);
		}
		var agg = ctx.agg || {};
		var orig = ctx.originalNames || {};
		var matched = ctx.matched || {};
		// no fuzzy mapping data (feature removed)
		var fuzzyMappings = {};
		var fuzzyEnabled = false;
		var fuzzyThreshold = 0;
		var stockHeader = ctx.stockHeader || [];
		var stockUsageCol = ctx.stockUsageCol;
		var lines = [];
		lines.push('DEBUG: Aggregation result');
		if (fuzzyEnabled) lines.push('Fuzzy matching ENABLED, threshold=' + fuzzyThreshold);
		else lines.push('Fuzzy matching DISABLED');
		lines.push('Stock headers: ' + JSON.stringify(stockHeader));
		lines.push('Detected stock Usage column index: ' + stockUsageCol);
		lines.push('Number of aggregated keys: ' + Object.keys(agg).length);
		var sample = Object.keys(agg).slice(0,50);
		lines.push('Sample aggregated keys (up to 50):');
		sample.forEach(function(k){ lines.push(' - ' + k + ' => ' + agg[k] + ' (orig: ' + (orig[k]||'') + ') matched=' + (!!matched[k])); });
		var unmatched = Object.keys(agg).filter(function(k){ return !matched[k] && agg[k] !== 0; });
		lines.push('Unmatched count: ' + unmatched.length);
		if (unmatched.length > 0) {
			lines.push('Unmatched keys (up to 50):');
			unmatched.slice(0,50).forEach(function(k){ lines.push(' - ' + k + ' => ' + agg[k] + ' (orig: ' + (orig[k]||'') + ')'); });
		}
		// show fuzzy mappings if present
		var fkeys = Object.keys(fuzzyMappings || {});
		if (fkeys.length > 0) {
			lines.push('Fuzzy mappings applied (stockKey -> aggKey:score)');
			fkeys.slice(0,100).forEach(function(sk){ var m = fuzzyMappings[sk]; lines.push(' - ' + sk + ' => ' + (m.aggKey || '') + ':' + (m.score ? m.score.toFixed(3) : '0')); });
		}
		panel.innerHTML = '<pre style="white-space:pre-wrap; margin:0;">' + lines.join('\n') + '</pre>';
	} catch (e) { console.warn('showDebugPanel error', e); }
}

// Clear all FPN outputs and reset their file and counter inputs
function clearFpnOutputs() {
	for (var i = 1; i <= 30; i++) {
		var out = document.getElementById('fpnOutput' + i);
		if (out) out.innerHTML = '';
		var fileInput = document.getElementById('excelFile' + i);
		if (fileInput) fileInput.value = '';
		var counter = document.getElementById('counter' + i);
		if (counter) counter.value = '';
	}
}

// Clear only the stock output and reset stock file input
function clearStockOutput() {
	var container = document.getElementById('stockOutput');
	// If there's a displayed stock table with an 'In stock Delta' column, offer to apply those deltas
	try {
		if (container) {
			var table = container.querySelector('table');
			if (table && stockDataStore && stockDataStore.length > 0) {
				// Ask user for confirmation before updating original stock values
				var proceed = confirm('Are you sure do you want to current stock value updated?');
				if (proceed) {
					// locate header indices in the displayed table
					var headerCells = table.querySelectorAll('tr:first-child th');
					var deltaCol = -1;
					var displayCurrentCol = -1;
					for (var hi = 0; hi < headerCells.length; hi++) {
						var txt = (headerCells[hi].textContent || '').toString().trim().toLowerCase();
						if (txt === 'in stock delta' || txt === 'instock delta' || txt === 'in_stock_delta' || txt === 'delta' || txt === 'stock delta' || txt.indexOf('in stock') >= 0 && txt.indexOf('delta') >= 0) {
							deltaCol = hi; break;
						}
					}
					// try to detect current stock column in display as well (common names)
					for (var hi2 = 0; hi2 < headerCells.length; hi2++) {
						var t2 = (headerCells[hi2].textContent || '').toString().trim().toLowerCase();
						if (t2 === 'current stock' || t2 === 'current_stock' || t2 === 'in stock' || t2 === 'instock' || t2.indexOf('on hand') >= 0 || t2 === 'stock') { displayCurrentCol = hi2; break; }
					}

					if (deltaCol === -1) {
						alert('No "In stock Delta" column was found in the displayed Stock table. Please run Check first to compute deltas.');
					} else {
						// Map display rows to original stockDataStore rows by normalized first-column key
						var rows = table.querySelectorAll('tr');
						// Build a map of normalized key -> row index in stockDataStore for quick updates
						var stockIndexMap = {};
						for (var r = 1; r < stockDataStore.length; r++) {
							var keyRaw = stockDataStore[r] && stockDataStore[r][0] !== undefined && stockDataStore[r][0] !== null ? String(stockDataStore[r][0]) : '';
							var k = normalizeKey(keyRaw);
							if (k) stockIndexMap[k] = r;
						}

						// determine original 'Current Stock' column index in stockDataStore headers
						var stockHeader = stockDataStore[0] || [];
						var originalCurrentCol = -1;
						for (var si = 0; si < stockHeader.length; si++) {
							var sh = (stockHeader[si] || '').toString().trim().toLowerCase();
							if (sh === 'current stock' || sh === 'current_stock' || sh === 'in stock' || sh === 'instock' || sh.indexOf('on hand') >= 0 || sh === 'stock') { originalCurrentCol = si; break; }
						}

						// If originalCurrentCol not found, ask user whether to create it (append at end)
						if (originalCurrentCol === -1) {
							var createCol = confirm('Original Stock did not contain a "Current Stock" column. Do you want to create one in the original stock data and write the delta values into it?');
							if (createCol) {
								originalCurrentCol = stockHeader.length;
								stockHeader.push('Current Stock');
								stockDataStore[0] = stockHeader;
							}
						}

						if (originalCurrentCol === -1) {
							// user declined to create current column -> do not proceed with overwrite; still clear UI if desired
							// clear out displayed area but keep the original file selected
							container.innerHTML = '';
							var fileInput = document.getElementById('stockFile');
							if (fileInput) fileInput.value = '';
							setStockStatus('Cleared Stock display but did not update original stock (no Current Stock column).');
							return;
						}

						// Iterate display rows and transfer delta into stockDataStore for matching items
						var applied = 0;
						for (var dr = 1; dr < rows.length; dr++) {
							var dcells = rows[dr].querySelectorAll('td,th');
							if (!dcells || dcells.length === 0) continue;
							var itemRaw = (dcells[0] && dcells[0].textContent) ? dcells[0].textContent.trim() : '';
							var key = normalizeKey(itemRaw);
							if (!key) continue;
							var deltaTxt = (dcells[deltaCol] && dcells[deltaCol].textContent) ? dcells[deltaCol].textContent.trim() : '';
							var deltaNum = parseFloat(String(deltaTxt).replace(/[^0-9.\-]/g, ''));
							var hasDelta = !(isNaN(deltaNum));
							if (!stockIndexMap.hasOwnProperty(key)) continue; // skip appended display-only rows that aren't in original
							var sidx = stockIndexMap[key];
							// ensure the row has enough columns
							while (stockDataStore[sidx].length <= originalCurrentCol) stockDataStore[sidx].push('');
							// write delta value (as number) or empty string if delta missing
							if (hasDelta) stockDataStore[sidx][originalCurrentCol] = deltaNum; else stockDataStore[sidx][originalCurrentCol] = '';
							applied++;
						}

						// Re-render stock display from updated original stockDataStore
						displayStockTable(stockDataStore, true);
						setStockStatus('Applied In stock Delta to original Current Stock for ' + applied + ' items and refreshed display.');
					}
				} else {
					// user canceled the update — just clear the displayed output and input
					if (container) container.innerHTML = '';
					var fileInput = document.getElementById('stockFile');
					if (fileInput) fileInput.value = '';
					setStockStatus('Cleared Stock display (update canceled).');
				}
				return; // we handled clearing/updates here
			}
		}
	} catch (e) {
		console.warn('clearStockOutput special path failed', e);
		// fallback to simple clear
	}

	var fileInput = document.getElementById('stockFile');
	if (fileInput) fileInput.value = '';
	if (container) container.innerHTML = '';
}
