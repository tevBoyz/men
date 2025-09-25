// Global variables to store data and chart instances
let jsonData = [];
let categoryChart, offerTypeChart, trendsChart;

// Initialize charts with empty data
document.addEventListener('DOMContentLoaded', function() {
    initializeCharts();
    
    // Set up file input event listener
    document.getElementById('fileInput').addEventListener('change', handleFileUpload);
});

// Show loading spinner
function showLoading() {
    const spinner = document.getElementById('loadingSpinner');
    spinner.classList.remove('hidden');
    document.body.style.overflow = 'hidden'; // Prevent scrolling
}

// Hide loading spinner
function hideLoading() {
    const spinner = document.getElementById('loadingSpinner');
    spinner.classList.add('hidden');
    document.body.style.overflow = ''; // Re-enable scrolling
}

// Update loading progress
function updateLoadingProgress(current, total) {
    const progressElement = document.getElementById('loadingProgress');
    progressElement.textContent = `Processing records: ${current}/${total}`;
}

// Show table loading
function showTableLoading() {
    const tableSection = document.querySelector('#dataTable').closest('section');
    let tableLoading = document.getElementById('tableLoading');
    
    if (!tableLoading) {
        tableLoading = document.createElement('div');
        tableLoading.id = 'tableLoading';
        tableLoading.className = 'absolute inset-0 bg-white bg-opacity-70 flex items-center justify-center z-10 rounded-lg';
        tableLoading.innerHTML = `
            <div class="text-center">
                <div class="animate-spin rounded-full h-8 w-8 border-b-2 border-blue-500 mx-auto mb-2"></div>
                <p class="text-sm text-gray-600">Loading table data...</p>
            </div>
        `;
        tableSection.style.position = 'relative';
        tableSection.appendChild(tableLoading);
    }
    
    tableLoading.classList.remove('hidden');
}

// Hide table loading
function hideTableLoading() {
    const tableLoading = document.getElementById('tableLoading');
    if (tableLoading) {
        tableLoading.classList.add('hidden');
    }
}

// Initialize charts with empty data
function initializeCharts() {
    const categoryCtx = document.getElementById('categoryChart').getContext('2d');
    categoryChart = new Chart(categoryCtx, {
        type: 'bar',
        data: {
            labels: [],
            datasets: [{
                label: 'Number of Offers',
                data: [],
                backgroundColor: 'rgba(54, 162, 235, 0.7)',
                borderColor: 'rgba(54, 162, 235, 1)',
                borderWidth: 1
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            scales: {
                y: {
                    beginAtZero: true,
                    ticks: {
                        precision: 0
                    }
                }
            }
        }
    });

    const offerTypeCtx = document.getElementById('offerTypeChart').getContext('2d');
    offerTypeChart = new Chart(offerTypeCtx, {
        type: 'pie',
        data: {
            labels: [],
            datasets: [{
                data: [],
                backgroundColor: [
                    'rgba(255, 99, 132, 0.7)',
                    'rgba(54, 162, 235, 0.7)',
                    'rgba(255, 206, 86, 0.7)',
                    'rgba(75, 192, 192, 0.7)',
                    'rgba(153, 102, 255, 0.7)'
                ],
                borderColor: [
                    'rgba(255, 99, 132, 1)',
                    'rgba(54, 162, 235, 1)',
                    'rgba(255, 206, 86, 1)',
                    'rgba(75, 192, 192, 1)',
                    'rgba(153, 102, 255, 1)'
                ],
                borderWidth: 1
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false
        }
    });

    const trendsCtx = document.getElementById('trendsChart').getContext('2d');
    trendsChart = new Chart(trendsCtx, {
        type: 'line',
        data: {
            labels: [],
            datasets: [
                {
                    label: 'Posts',
                    data: [],
                    backgroundColor: 'rgba(54, 162, 235, 0.2)',
                    borderColor: 'rgba(54, 162, 235, 1)',
                    borderWidth: 2,
                    tension: 0.3
                },
                {
                    label: 'Views',
                    data: [],
                    backgroundColor: 'rgba(255, 99, 132, 0.2)',
                    borderColor: 'rgba(255, 99, 132, 1)',
                    borderWidth: 2,
                    tension: 0.3
                }
            ]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            scales: {
                y: {
                    beginAtZero: true,
                    ticks: {
                        precision: 0
                    }
                }
            }
        }
    });
}

// Handle file upload with loading state
function handleFileUpload(event) {
    const file = event.target.files[0];
    if (!file) return;
    
    document.getElementById('fileName').textContent = `Uploaded: ${file.name}`;
    
    showLoading();
    
    const reader = new FileReader();
    reader.onload = function(e) {
        const data = new Uint8Array(e.target.result);
        processExcelData(data, file.name);
    };
    reader.onerror = function() {
        hideLoading();
        alert('Error reading file. Please try again.');
    };
    reader.readAsArrayBuffer(file);
}

// Process Excel data using SheetJS
function processExcelData(data, fileName) {
    try {
        updateLoadingProgress(0, 1);
        
        // Simulate processing time for better UX
        setTimeout(() => {
            const workbook = XLSX.read(data, { type: 'array' });
            const firstSheetName = workbook.SheetNames[0];
            const worksheet = workbook.Sheets[firstSheetName];
            
            // Convert to JSON
            jsonData = XLSX.utils.sheet_to_json(worksheet);
            updateLoadingProgress(1, 1);
            
            // Update dashboard with new data
            setTimeout(() => {
                updateDashboard();
                hideLoading();
                console.log(jsonData)
            }, 500);
            
        }, 1000);
        
    } catch (error) {
        console.error('Error processing file:', error);
        hideLoading();
        alert('Error processing file. Please make sure it is a valid Excel or CSV file.');
    }
}

// Update dashboard with current data
function updateDashboard() {
    if (jsonData.length === 0) return;
    
    // Add fade-in animation to sections
    const sections = document.querySelectorAll('section');
    sections.forEach((section, index) => {
        section.classList.add('slide-up');
        section.style.animationDelay = `${index * 0.1}s`;
    });
    
    // Update KPIs with progress
    updateKPIs();
    
    // Update charts with progress
    updateCharts();
    
    // Update table with loading state
    updateTable();
}

// Also update the KPI calculation to use correct column names
function updateKPIs() {
    showLoading();
    updateLoadingProgress(1, 4);

    // Total Offers
    document.getElementById('totalOffers').textContent = jsonData.length;
        updateLoadingProgress(2, 4);

    
    // Unique Posters
    const uniquePosters = new Set(jsonData.map(row => row['Poster Name'] || ''));
    document.getElementById('uniquePosters').textContent = uniquePosters.size;
        updateLoadingProgress(3, 4);

    
    // Unique Viewers
    const uniqueViewers = new Set(jsonData.map(row => row['Viewer Name'] || ''));
    document.getElementById('uniqueViewers').textContent = uniqueViewers.size;
    updateLoadingProgress(4, 4);
    
    // Average View Delay - using correct column names
    let totalDelay = 0;
    let validDelays = 0;
    
    jsonData.forEach(row => {
        const postedOn = row['Postede ON'] || row['Posted On']; // Try both spellings
        const viewedAt = row['Viwed At'] || row['Viewed At']; // Try both spellings
        
        if (postedOn && viewedAt) {
            const postedDate = parseDate(postedOn);
            const viewedDate = parseDate(viewedAt);
            
            if (postedDate && viewedDate && !isNaN(postedDate.getTime()) && !isNaN(viewedDate.getTime())) {
                const delay = (viewedDate - postedDate) / (1000 * 60 * 60 * 24); // Convert to days
                if (delay >= 0) {
                    totalDelay += delay;
                    validDelays++;
                }
            }
        }
    });
    
    const avgDelay = validDelays > 0 ? (totalDelay / validDelays).toFixed(1) : 0;
    document.getElementById('avgViewDelay').textContent = `${avgDelay} days`;
}

// Update the trends chart to handle mixed date formats
function updateCharts() {
    // Bar Chart: Offers by Category
    const categoryCounts = {};
    jsonData.forEach(row => {
        // Try different possible column names for category
        const category = row['Category'] || row['offer_type'] || 'Unknown';
        categoryCounts[category] = (categoryCounts[category] || 0) + 1;
    });
    
    categoryChart.data.labels = Object.keys(categoryCounts);
    categoryChart.data.datasets[0].data = Object.values(categoryCounts);
    categoryChart.update();
    
    // Pie Chart: Offer Type Distribution
    const offerTypeCounts = {};
    jsonData.forEach(row => {
        const offerType = row['offer_type'] || 'Unknown';
        offerTypeCounts[offerType] = (offerTypeCounts[offerType] || 0) + 1;
    });
    
    offerTypeChart.data.labels = Object.keys(offerTypeCounts);
    offerTypeChart.data.datasets[0].data = Object.values(offerTypeCounts);
    offerTypeChart.update();
    
    // Line Chart: Trends Over Time - Handle mixed date formats
    const dateCounts = {};
    const viewCounts = {};
    
    let dateFormatsFound = {
        excelSerial: 0,
        formattedString: 0,
        invalid: 0
    };
    
    jsonData.forEach(row => {
        // Count posts by date - using "Postede ON" (note the typo)
        const postDate = row['Postede ON'] || row['Posted On']; // Try both spellings
        if (postDate) {
            const date = parseDate(postDate);
            if (date && !isNaN(date.getTime())) {
                const dateStr = formatDateForChart(date);
                dateCounts[dateStr] = (dateCounts[dateStr] || 0) + 1;
                
                // Track what format was found
                if (typeof postDate === 'number' || (typeof postDate === 'string' && /^\d+\.?\d*$/.test(postDate))) {
                    dateFormatsFound.excelSerial++;
                } else {
                    dateFormatsFound.formattedString++;
                }
            } else {
                dateFormatsFound.invalid++;
            }
        }
        
        // Count views by date - using "Viwed At" (note the typo)
        const viewDate = row['Viwed At'] || row['Viewed At']; // Try both spellings
        if (viewDate) {
            const date = parseDate(viewDate);
            if (date && !isNaN(date.getTime())) {
                const dateStr = formatDateForChart(date);
                viewCounts[dateStr] = (viewCounts[dateStr] || 0) + 1;
            }
        }
    });
    
    // console.log('Date formats found:', dateFormatsFound);
    
    // Combine and sort dates
    const allDates = [...new Set([...Object.keys(dateCounts), ...Object.keys(viewCounts)])];
    
    //console.log('Found dates for trends:', allDates.length, 'unique dates');
    
    if (allDates.length > 0) {
        allDates.sort((a, b) => new Date(a) - new Date(b));
        
        const postData = allDates.map(date => dateCounts[date] || 0);
        const viewData = allDates.map(date => viewCounts[date] || 0);
        
        // Format dates for display (short format)
        const displayDates = allDates.map(date => {
            const d = new Date(date);
            return `${d.getMonth()+1}/${d.getDate()}`; // MM/DD format
        });
        
        trendsChart.data.labels = displayDates;
        trendsChart.data.datasets[0].data = postData;
        trendsChart.data.datasets[1].data = viewData;   
        
        // console.log('Trends chart data - First 5 items:', {
        //     labels: displayDates.slice(0, 5),
        //     posts: postData.slice(0, 5),
        //     views: viewData.slice(0, 5)
        // });
    } else {
        // If no valid dates found, use empty data
        trendsChart.data.labels = [];
        trendsChart.data.datasets[0].data = [];
        trendsChart.data.datasets[1].data = [];
        console.warn('No valid dates found for trends chart');
    }
    
    trendsChart.update();
}

// Improved date parsing function that handles Excel serial numbers
function parseDate(dateValue) {
    if (!dateValue) return null;
    
    // console.log('Raw date value:', dateValue, 'Type:', typeof dateValue);
    
    // If it's already a Date object
    if (dateValue instanceof Date) {
        return dateValue;
    }
    
    // Handle Excel serial numbers (numbers like 45922.75533564815)
    if (typeof dateValue === 'number' || (typeof dateValue === 'string' && /^\d+\.?\d*$/.test(dateValue))) {
        const excelSerial = typeof dateValue === 'number' ? dateValue : parseFloat(dateValue);
        
        // Excel dates are days since 1900-01-01 (with 1900 bug)
        if (excelSerial > 0) {
            // Excel incorrectly considers 1900 as a leap year, so we need to adjust
            const baseDate = new Date(1900, 0, 1);
            const days = Math.floor(excelSerial);
            const timeFraction = excelSerial - days;
            
            // Adjust for Excel's 1900 leap year bug (it thinks Feb 29, 1900 exists)
            const adjustedDays = days > 60 ? days - 1 : days;
            
            const date = new Date(baseDate.getTime() + (adjustedDays - 1) * 86400 * 1000);
            
            // Add time portion if present
            if (timeFraction > 0) {
                const millisecondsInDay = 24 * 60 * 60 * 1000;
                date.setTime(date.getTime() + timeFraction * millisecondsInDay);
            }
            
            if (!isNaN(date.getTime())) {
                // console.log('Parsed as Excel serial number:', excelSerial, '->', date);
                return date;
            }
        }
    }
    
    // If it's a string, try different formats
    if (typeof dateValue === 'string') {
        // Remove any extra spaces
        const cleanValue = dateValue.trim();
        
        // Your specific format: MM/DD/YYYY HH:MM (e.g., "10/16/2024 5:41")
        const format1 = /(\d{1,2})\/(\d{1,2})\/(\d{4}) (\d{1,2}):(\d{1,2})/;
        const match1 = cleanValue.match(format1);
        if (match1) {
            const date = new Date(match1[3], match1[1] - 1, match1[2], match1[4], match1[5]);
            if (!isNaN(date.getTime())) {
                // console.log('Parsed as MM/DD/YYYY HH:MM:', date);
                return date;
            }
        }
        
        // Try parsing as ISO string
        let date = new Date(cleanValue);
        if (!isNaN(date.getTime())) {
            // console.log('Parsed as ISO string:', date);
            return date;
        }
    }
    
    console.warn('Could not parse date:', dateValue);
    return null;
}


// Helper function to format dates consistently
function formatDateForChart(date) {
    return date.toISOString().split('T')[0]; // YYYY-MM-DD format
}

// Helper function to format dates consistently
function formatDateForChart(date) {
    return date.toISOString().split('T')[0]; // YYYY-MM-DD format
}

// Update table with correct column names
function updateTable() {
    showTableLoading();


    const tableBody = document.getElementById('tableBody');
    tableBody.innerHTML = '';
    
    // First, let's log the actual column names to see what we're working with
    if (jsonData.length > 0) {
        // console.log('Actual column names:', Object.keys(jsonData[0]));
    }
    
    jsonData.forEach(row => {
        const tr = document.createElement('tr');
        
        // Use the actual column names from your Excel file
        const columns = [
            {key: 'offer_type', class: 'px-4 py-2 whitespace-nowrap text-sm text-gray-500 max-w-[120px] truncate'},
            {key: 'Quantity', class: 'px-4 py-2 whitespace-nowrap text-sm text-gray-500 max-w-[80px] truncate'},
            {key: 'Measurement', class: 'px-4 py-2 whitespace-nowrap text-sm text-gray-500 max-w-[100px] truncate'},
            {key: 'Poster Name', class: 'px-4 py-2 whitespace-nowrap text-sm text-gray-500 max-w-[120px] truncate'},
            {key: 'Phone Number', class: 'px-4 py-2 whitespace-nowrap text-sm text-gray-500 max-w-[120px] truncate'},
            {key: 'Poseter Bussiness Type', class: 'px-4 py-2 whitespace-nowrap text-sm text-gray-500 max-w-[150px] truncate'},
            {key: 'Poster Chat Id', class: 'px-4 py-2 whitespace-nowrap text-sm text-gray-500 max-w-[120px] truncate'},
            {key: 'Viewer Name', class: 'px-4 py-2 whitespace-nowrap text-sm text-gray-500 max-w-[120px] truncate'},
            {key: 'Viewer Phone Number', class: 'px-4 py-2 whitespace-nowrap text-sm text-gray-500 max-w-[120px] truncate'},
            {key: 'Viewer Business Type', class: 'px-4 py-2 whitespace-nowrap text-sm text-gray-500 max-w-[150px] truncate'},
            {key: 'Viewer Chat ID', class: 'px-4 py-2 whitespace-nowrap text-sm text-gray-500 max-w-[120px] truncate'},
            {key: 'Postede ON', class: 'px-4 py-2 whitespace-nowrap text-sm text-gray-500 max-w-[120px] truncate'},
            {key: 'Viwed At', class: 'px-4 py-2 whitespace-nowrap text-sm text-gray-500 max-w-[120px] truncate'}
        ];
        
        columns.forEach(col => {
            const td = document.createElement('td');
            td.className = col.class;
            td.textContent = row[col.key] || '';
            td.title = row[col.key] || ''; // Add tooltip for truncated text
            tr.appendChild(td);
        });
        
        tableBody.appendChild(tr);
    });
    hideTableLoading();
}

// Debug function to check what's happening with dates
function debugDates() {
    // console.log('=== DATE DEBUG INFO ===');
    // console.log('Total records:', jsonData.length);
    
    const sampleDates = jsonData.slice(0, 5).map((row, i) => {
        return {
            index: i,
            postedOn: row['Posted On'],
            viewedAt: row['Viewed At'],
            postedOnParsed: parseDate(row['Posted On']),
            viewedAtParsed: parseDate(row['Viewed At'])
        };
    });
    
    //console.log('Sample dates:', sampleDates);
    
    const validPostedDates = jsonData.filter(row => {
        const date = parseDate(row['Posted On']);
        return date && !isNaN(date.getTime());
    }).length;
    
    const validViewedDates = jsonData.filter(row => {
        const date = parseDate(row['Viewed At']);
        return date && !isNaN(date.getTime());
    }).length;
    
    // console.log('Valid Posted On dates:', validPostedDates);
    // console.log('Valid Viewed At dates:', validViewedDates);
    // console.log('========================');
}