let scrapedData = [];
let uploadedData = [];

function toggleInputMethod() {
    const method = document.querySelector('input[name="inputMethod"]:checked').value;
    const manualInput = document.getElementById('manualInput');
    const excelInput = document.getElementById('excelInput');
    
    if (method === 'manual') {
        manualInput.classList.remove('hidden');
        excelInput.classList.add('hidden');
    } else {
        manualInput.classList.add('hidden');
        excelInput.classList.remove('hidden');
    }
}

function handleFileUpload(event) {
    const file = event.target.files[0];
    if (!file) return;
    
    const reader = new FileReader();
    reader.onload = function(e) {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
            const jsonData = XLSX.utils.sheet_to_json(firstSheet, { header: 1 });
            
            processUploadedData(jsonData);
        } catch (error) {
            alert('Error reading file: ' + error.message);
        }
    };
    reader.readAsArrayBuffer(file);
}

function processUploadedData(data) {
    uploadedData = [];
    const preview = document.getElementById('filePreview');
    
    // Skip header row and process data
    for (let i = 1; i < data.length; i++) {
        const row = data[i];
        if (row.length >= 1 && row[0]) {
            let userId = '';
            let rating = '';
            let date = '';
            
            // Extract user ID from URL or direct input
            if (row[0].includes('codeforces.com/profile/')) {
                userId = row[0].split('/profile/')[1];
            } else {
                userId = row[0];
            }
            
            // Get existing rating and date if available
            if (row.length > 1) rating = row[1] || '';
            if (row.length > 2) date = row[2] || '';
            
            uploadedData.push({
                userId: userId,
                existingRating: rating,
                existingDate: date,
                originalUrl: row[0]
            });
        }
    }
    
    // Show preview
    preview.innerHTML = `
        <h3>File Preview (${uploadedData.length} profiles found):</h3>
        <div class="preview-list">
            ${uploadedData.slice(0, 5).map(item => 
                `<div>• ${item.userId} ${item.existingRating ? `(Rating: ${item.existingRating})` : ''}</div>`
            ).join('')}
            ${uploadedData.length > 5 ? `<div>... and ${uploadedData.length - 5} more</div>` : ''}
        </div>
    `;
    preview.classList.remove('hidden');
}

async function scrapeProfiles() {
    const method = document.querySelector('input[name="inputMethod"]:checked').value;
    let userIds = [];
    
    if (method === 'manual') {
        const userIdsText = document.getElementById('userIds').value.trim();
        userIds = userIdsText.split('\n').filter(id => id.trim() !== '').map(id => ({
            userId: id.trim(),
            existingRating: '',
            existingDate: '',
            originalUrl: ''
        }));
    } else {
        userIds = uploadedData;
    }
    
    if (userIds.length === 0) {
        alert('Please enter user IDs or upload a file');
        return;
    }

    // Show loading, hide results
    document.getElementById('loading').classList.remove('hidden');
    document.getElementById('results').classList.add('hidden');
    document.getElementById('scrapeBtn').disabled = true;
    
    const progressLog = document.getElementById('progressLog');
    progressLog.innerHTML = '<h4>Progress Log (Parallel Processing):</h4><div class="log-entries"></div>';
    
    scrapedData = [];
    
    // Process in batches for parallel execution
    const batchSize = 10; // Process 5 users simultaneously
    const batches = [];
    
    for (let i = 0; i < userIds.length; i += batchSize) {
        batches.push(userIds.slice(i, i + batchSize));
    }
    
    let completedCount = 0;
    
    for (let batchIndex = 0; batchIndex < batches.length; batchIndex++) {
        const batch = batches[batchIndex];
        const logEntries = progressLog.querySelector('.log-entries');
        
        // Add batch processing entry
        const batchEntry = document.createElement('div');
        batchEntry.className = 'log-entry batch-processing';
        batchEntry.innerHTML = `<span class="log-time">${new Date().toLocaleTimeString()}</span> 🔄 Processing batch ${batchIndex + 1}/${batches.length} (${batch.length} users)...`;
        logEntries.appendChild(batchEntry);
        logEntries.scrollTop = logEntries.scrollHeight;
        
        // Process batch in parallel
        const batchPromises = batch.map(async (userInfo, index) => {
            const processingEntry = document.createElement('div');
            processingEntry.className = 'log-entry processing';
            processingEntry.innerHTML = `<span class="log-time">${new Date().toLocaleTimeString()}</span> ⏳ Processing: ${userInfo.userId}...`;
            logEntries.appendChild(processingEntry);
            logEntries.scrollTop = logEntries.scrollHeight;
            
            try {
                // Update processing status with retry info
                processingEntry.innerHTML = `<span class="log-time">${new Date().toLocaleTimeString()}</span> ⏳ Processing: ${userInfo.userId}... (with retry)`;
                
                const data = await fetchUserData(userInfo.userId);
                // Merge with existing data
                data.existingRating = userInfo.existingRating;
                data.existingDate = userInfo.existingDate;
                data.originalUrl = userInfo.originalUrl;
                
                // Update to completed
                processingEntry.className = 'log-entry completed';
                processingEntry.innerHTML = `<span class="log-time">${new Date().toLocaleTimeString()}</span> ✅ Completed: ${userInfo.userId} (Rating: ${data.rating}, Last: ${data.lastContestDate})`;
                
                return data;
            } catch (error) {
                console.error(`Error fetching ${userInfo.userId}:`, error);
                
                let errorStatus = 'Error';
                if (error.message === 'NOT_FOUND') {
                    errorStatus = 'Not Found';
                } else if (error.message === 'BANNED') {
                    errorStatus = 'Banned';
                }
                
                const errorData = {
                    handle: userInfo.userId,
                    profileUrl: `https://codeforces.com/profile/${userInfo.userId}`,
                    rating: errorStatus,
                    maxRating: errorStatus,
                    rank: errorStatus,
                    maxRank: errorStatus,
                    contribution: errorStatus,
                    lastOnline: errorStatus,
                    lastContest: errorStatus,
                    lastContestDate: errorStatus,
                    lastContestRating: errorStatus,
                    existingRating: userInfo.existingRating,
                    existingDate: userInfo.existingDate,
                    originalUrl: userInfo.originalUrl
                };
                
                // Update to error with appropriate status
                processingEntry.className = 'log-entry error';
                if (errorStatus === 'Banned') {
                    processingEntry.className = 'log-entry banned';
                    processingEntry.innerHTML = `<span class="log-time">${new Date().toLocaleTimeString()}</span> 🚫 Banned: ${userInfo.userId}`;
                } else {
                    processingEntry.innerHTML = `<span class="log-time">${new Date().toLocaleTimeString()}</span> ❌ ${errorStatus}: ${userInfo.userId}`;
                }
                
                return errorData;
            }
        });
        
        // Wait for all users in this batch to complete
        const batchResults = await Promise.all(batchPromises);
        scrapedData.push(...batchResults);
        
        completedCount += batch.length;
        
        // Update batch completion
        batchEntry.className = 'log-entry batch-completed';
        batchEntry.innerHTML = `<span class="log-time">${new Date().toLocaleTimeString()}</span> ✅ Batch ${batchIndex + 1}/${batches.length} completed (${batch.length} users)`;
        
        // Update progress counter
        const progressCounter = document.createElement('div');
        progressCounter.className = 'progress-counter';
        progressCounter.textContent = `Progress: ${completedCount}/${userIds.length} users processed (${Math.round((completedCount/userIds.length)*100)}%)`;
        
        // Remove old progress counter and add new one
        const oldCounter = progressLog.querySelector('.progress-counter');
        if (oldCounter) oldCounter.remove();
        progressLog.appendChild(progressCounter);
        
        // Add delay between batches to respect rate limits
        if (batchIndex < batches.length - 1) {
            await sleep(1000);
        }
    }
    
    // Final completion log
    const logEntries = progressLog.querySelector('.log-entries');
    const finalEntry = document.createElement('div');
    finalEntry.className = 'log-entry final-completed';
    finalEntry.innerHTML = `<span class="log-time">${new Date().toLocaleTimeString()}</span> 🎉 All processing completed! Total: ${userIds.length} users`;
    logEntries.appendChild(finalEntry);
    logEntries.scrollTop = logEntries.scrollHeight;
    
    displayResults();
    document.getElementById('loading').classList.add('hidden');
    document.getElementById('results').classList.remove('hidden');
    document.getElementById('scrapeBtn').disabled = false;
}

// Retry utility function
async function retryApiCall(apiCall, maxRetries = 3, delay = 1000) {
    for (let attempt = 1; attempt <= maxRetries; attempt++) {
        try {
            console.log(`Attempt ${attempt}/${maxRetries} for API call`);
            const result = await apiCall();
            return result;
        } catch (error) {
            console.log(`Attempt ${attempt} failed:`, error.message);
            
            if (attempt === maxRetries) {
                console.log(`All ${maxRetries} attempts failed`);
                throw error;
            }
            
            // Wait before retrying (exponential backoff)
            const waitTime = delay * Math.pow(2, attempt - 1);
            console.log(`Waiting ${waitTime}ms before retry...`);
            await sleep(waitTime);
        }
    }
}

async function fetchUserData(handle) {
    const fetchUserInfo = async () => {
        const apiUrl = `https://codeforces.com/api/user.info?handles=${handle}`;
        const response = await fetch(apiUrl);
        const data = await response.json();
        
        if (data.status !== 'OK') {
            // Check if user not found or banned
            if (data.comment) {
                if (data.comment.includes('not found')) {
                    throw new Error('NOT_FOUND');
                } else if (data.comment.includes('banned') || data.comment.includes('disabled')) {
                    throw new Error('BANNED');
                }
            }
            throw new Error(`API_ERROR: ${data.comment || 'Unknown error'}`);
        }
        
        return data.result[0];
    };
    
    try {
        console.log(`Fetching user data for: ${handle}`);
        
        // Retry user info API call
        const user = await retryApiCall(fetchUserInfo, 3, 1000);
        
        // Fetch last contest participation with retry
        let lastContest = await retryApiCall(() => fetchLastContest(handle), 3, 1000);
        
        // If no contest data from rating API, try submissions API with retry
        if (lastContest.contestDate === 'Never' || lastContest.contestDate === 'Unknown' || lastContest.contestDate === 'Error') {
            console.log(`Trying submissions API fallback for ${handle}`);
            lastContest = await retryApiCall(() => fetchLastContestFromSubmissions(handle), 2, 1500);
        }
        
        return {
            handle: user.handle,
            profileUrl: `https://codeforces.com/profile/${user.handle}`,
            rating: user.rating || 'Unrated',
            maxRating: user.maxRating || 'N/A',
            rank: user.rank || 'Unrated',
            maxRank: user.maxRank || 'N/A',
            contribution: user.contribution || 0,
            lastOnline: user.lastOnlineTimeSeconds ? 
                new Date(user.lastOnlineTimeSeconds * 1000).toLocaleString() : 'N/A',
            lastContest: lastContest.contestName,
            lastContestDate: lastContest.contestDate,
            lastContestRating: lastContest.ratingChange
        };
    } catch (error) {
        if (error.message === 'NOT_FOUND' || error.message === 'BANNED') {
            throw error;
        }
        // Network or other errors after all retries
        console.error(`Final error for ${handle} after retries:`, error);
        throw new Error('API_ERROR');
    }
}

async function fetchLastContest(handle) {
    const fetchContestData = async () => {
        console.log(`Fetching contest data for: ${handle}`);
        const contestUrl = `https://codeforces.com/api/user.rating?handle=${handle}`;
        const response = await fetch(contestUrl);
        
        if (!response.ok) {
            throw new Error(`HTTP ${response.status}: ${response.statusText}`);
        }
        
        const data = await response.json();
        console.log(`Contest API response for ${handle}:`, data);
        
        if (data.status !== 'OK') {
            console.log(`API error for ${handle}:`, data.comment);
            throw new Error(`API Error: ${data.comment || 'Unknown error'}`);
        }
        
        if (!data.result || data.result.length === 0) {
            console.log(`No contest history for ${handle}`);
            return {
                contestName: 'No contests',
                contestDate: 'Never',
                ratingChange: 'N/A'
            };
        }
        
        // Get the most recent contest (last element in array)
        const lastContest = data.result[data.result.length - 1];
        console.log(`Last contest for ${handle}:`, lastContest);
        
        if (!lastContest.ratingUpdateTimeSeconds) {
            console.log(`No rating update time for ${handle}`);
            return {
                contestName: lastContest.contestName || 'Unknown Contest',
                contestDate: 'Unknown Date',
                ratingChange: lastContest.newRating - lastContest.oldRating
            };
        }
        
        const contestDate = new Date(lastContest.ratingUpdateTimeSeconds * 1000);
        console.log(`Contest date for ${handle}:`, contestDate);
        
        // Format date as "25-Jan" or "25-Jan-2024" if not current year
        const currentYear = new Date().getFullYear();
        const contestYear = contestDate.getFullYear();
        
        const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 
                       'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
        
        const day = contestDate.getDate().toString().padStart(2, '0');
        const month = months[contestDate.getMonth()];
        
        let formattedDate;
        if (contestYear === currentYear) {
            formattedDate = `${day}-${month}`;
        } else {
            formattedDate = `${day}-${month}-${contestYear}`;
        }
        
        const result = {
            contestName: lastContest.contestName || 'Unknown Contest',
            contestDate: formattedDate,
            ratingChange: lastContest.newRating - lastContest.oldRating
        };
        
        console.log(`Final result for ${handle}:`, result);
        return result;
    };
    
    try {
        return await fetchContestData();
    } catch (error) {
        console.error(`Error fetching contest data for ${handle}:`, error);
        return {
            contestName: 'Error fetching',
            contestDate: 'Error',
            ratingChange: 'N/A'
        };
    }
}

function displayResults() {
    const tableBody = document.getElementById('tableBody');
    const status = document.getElementById('status');
    
    tableBody.innerHTML = '';
    status.textContent = `Successfully processed ${scrapedData.length} profile(s)`;
    
    scrapedData.forEach(data => {
        const row = document.createElement('tr');
        
        // Add rating change indicator
        let ratingChange = '';
        if (data.existingRating && data.rating !== 'Error' && data.rating !== 'Not Found' && data.rating !== 'Banned' && data.rating !== 'Unrated') {
            const oldRating = parseInt(data.existingRating);
            const newRating = parseInt(data.rating);
            if (!isNaN(oldRating) && !isNaN(newRating)) {
                const change = newRating - oldRating;
                if (change > 0) {
                    ratingChange = ` <span class="rating-up">↑${change}</span>`;
                } else if (change < 0) {
                    ratingChange = ` <span class="rating-down">↓${Math.abs(change)}</span>`;
                } else {
                    ratingChange = ` <span class="rating-same">→</span>`;
                }
            }
        }
        
        row.innerHTML = `
            <td>${data.handle}</td>
            <td><a href="${data.profileUrl}" target="_blank">${data.profileUrl}</a></td>
            <td>${data.rating}${ratingChange}</td>
            <td>${data.maxRating}</td>
            <td>${data.rank}</td>
            <td>${data.maxRank}</td>
            <td>${data.contribution}</td>
            <td>${data.lastOnline}</td>
            <td>${data.lastContest || 'N/A'}</td>
            <td>${data.lastContestDate || 'Never'}</td>
            <td>${data.lastContestRating !== undefined ? (data.lastContestRating > 0 ? '+' + data.lastContestRating : data.lastContestRating) : 'N/A'}</td>
            <td>${data.existingRating || 'N/A'}</td>
            <td>${data.existingDate || 'N/A'}</td>
        `;
        tableBody.appendChild(row);
    });
}

function toggleAllColumns() {
    const selectAll = document.getElementById('selectAll');
    const columnCheckboxes = document.querySelectorAll('input[name="exportColumn"]');
    
    columnCheckboxes.forEach(checkbox => {
        checkbox.checked = selectAll.checked;
    });
}

function updateSelectAllState() {
    const columnCheckboxes = document.querySelectorAll('input[name="exportColumn"]');
    const selectAll = document.getElementById('selectAll');
    const checkedCount = Array.from(columnCheckboxes).filter(cb => cb.checked).length;
    
    if (checkedCount === 0) {
        selectAll.indeterminate = false;
        selectAll.checked = false;
    } else if (checkedCount === columnCheckboxes.length) {
        selectAll.indeterminate = false;
        selectAll.checked = true;
    } else {
        selectAll.indeterminate = true;
    }
}

// Add event listeners to column checkboxes
document.addEventListener('DOMContentLoaded', function() {
    setTimeout(() => {
        const columnCheckboxes = document.querySelectorAll('input[name="exportColumn"]');
        columnCheckboxes.forEach(checkbox => {
            checkbox.addEventListener('change', updateSelectAllState);
        });
    }, 100);
});

function exportToExcel() {
    if (scrapedData.length === 0) {
        alert('No data to export');
        return;
    }
    
    // Get selected columns
    const selectedColumns = Array.from(document.querySelectorAll('input[name="exportColumn"]:checked'))
        .map(cb => cb.value);
    
    if (selectedColumns.length === 0) {
        alert('Please select at least one column to export');
        return;
    }
    
    // Column mapping
    const columnMapping = {
        handle: { header: 'Codeforces ID', getValue: (data) => data.handle },
        profileUrl: { header: 'Profile URL', getValue: (data) => data.profileUrl },
        rating: { header: 'Current Rating', getValue: (data) => data.rating },
        maxRating: { header: 'Max Rating', getValue: (data) => data.maxRating },
        rank: { header: 'Rank', getValue: (data) => data.rank },
        maxRank: { header: 'Max Rank', getValue: (data) => data.maxRank },
        contribution: { header: 'Contribution', getValue: (data) => data.contribution },
        lastOnline: { header: 'Last Online', getValue: (data) => data.lastOnline },
        lastContest: { header: 'Last Contest', getValue: (data) => data.lastContest || 'N/A' },
        lastContestDate: { header: 'Contest Date', getValue: (data) => data.lastContestDate || 'Never' },
        lastContestRating: { header: 'Contest Rating Change', getValue: (data) => data.lastContestRating !== undefined ? data.lastContestRating : 'N/A' },
        existingRating: { header: 'Previous Rating', getValue: (data) => data.existingRating || '' },
        existingDate: { header: 'Previous Date', getValue: (data) => data.existingDate || '' },
        overallRatingChange: { header: 'Overall Rating Change', getValue: (data) => {
            if (data.existingRating && data.rating !== 'Error' && data.rating !== 'Not Found' && data.rating !== 'Unrated') {
                const oldRating = parseInt(data.existingRating);
                const newRating = parseInt(data.rating);
                if (!isNaN(oldRating) && !isNaN(newRating)) {
                    return newRating - oldRating;
                }
            }
            return '';
        }}
    };
    
    // Create CSV content with selected columns
    const headers = selectedColumns.map(col => columnMapping[col].header);
    const csvRows = [headers.join(',')];
    
    scrapedData.forEach(data => {
        const row = selectedColumns.map(col => {
            const value = columnMapping[col].getValue(data);
            // Wrap in quotes if contains comma or is a string with spaces
            if (typeof value === 'string' && (value.includes(',') || value.includes('"') || value.includes('\n'))) {
                return `"${value.replace(/"/g, '""')}"`;
            }
            return value;
        });
        csvRows.push(row.join(','));
    });
    
    const csvContent = csvRows.join('\n');
    downloadCSV(csvContent, `codeforces_selected_${new Date().toISOString().split('T')[0]}.csv`);
}

function exportAllToExcel() {
    if (scrapedData.length === 0) {
        alert('No data to export');
        return;
    }
    
    // Create CSV content with all columns
    const headers = ['Codeforces ID', 'Profile URL', 'Current Rating', 'Max Rating', 'Rank', 'Max Rank', 'Contribution', 'Last Online', 'Last Contest', 'Contest Date', 'Contest Rating Change', 'Previous Rating', 'Previous Date', 'Overall Rating Change'];
    const csvRows = [headers.join(',')];
    
    scrapedData.forEach(data => {
        let ratingChange = '';
        if (data.existingRating && data.rating !== 'Error' && data.rating !== 'Not Found' && data.rating !== 'Banned' && data.rating !== 'Unrated') {
            const oldRating = parseInt(data.existingRating);
            const newRating = parseInt(data.rating);
            if (!isNaN(oldRating) && !isNaN(newRating)) {
                ratingChange = newRating - oldRating;
            }
        }
        
        const row = [
            data.handle,
            data.profileUrl,
            data.rating,
            data.maxRating,
            data.rank,
            data.maxRank,
            data.contribution,
            `"${data.lastOnline}"`,
            `"${data.lastContest || 'N/A'}"`,
            data.lastContestDate || 'Never',
            data.lastContestRating !== undefined ? data.lastContestRating : 'N/A',
            data.existingRating || '',
            data.existingDate || '',
            ratingChange
        ];
        csvRows.push(row.join(','));
    });
    
    const csvContent = csvRows.join('\n');
    downloadCSV(csvContent, `codeforces_complete_${new Date().toISOString().split('T')[0]}.csv`);
}

function downloadCSV(csvContent, filename) {
    // Create download link
    const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
    const link = document.createElement('a');
    const url = URL.createObjectURL(blob);
    
    link.setAttribute('href', url);
    link.setAttribute('download', filename);
    link.style.visibility = 'hidden';
    
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
}

function sleep(ms) {
    return new Promise(resolve => setTimeout(resolve, ms));
}
async function fetchLastContestFromSubmissions(handle) {
    const fetchSubmissionData = async () => {
        console.log(`Fetching submissions for ${handle} as fallback`);
        const submissionsUrl = `https://codeforces.com/api/user.status?handle=${handle}&from=1&count=50`;
        const response = await fetch(submissionsUrl);
        
        if (!response.ok) {
            throw new Error(`HTTP ${response.status}: ${response.statusText}`);
        }
        
        const data = await response.json();
        
        if (data.status !== 'OK') {
            throw new Error(`API Error: ${data.comment || 'Unknown error'}`);
        }
        
        if (!data.result || data.result.length === 0) {
            return {
                contestName: 'No submissions',
                contestDate: 'Never',
                ratingChange: 'N/A'
            };
        }
        
        // Find the most recent contest submission
        const contestSubmissions = data.result.filter(submission => 
            submission.contestId && submission.creationTimeSeconds
        );
        
        if (contestSubmissions.length === 0) {
            return {
                contestName: 'No contest submissions',
                contestDate: 'Never',
                ratingChange: 'N/A'
            };
        }
        
        // Get the most recent contest submission
        const lastSubmission = contestSubmissions[0]; // API returns in descending order
        const submissionDate = new Date(lastSubmission.creationTimeSeconds * 1000);
        
        // Format date as "25-Jan" or "25-Jan-2024" if not current year
        const currentYear = new Date().getFullYear();
        const submissionYear = submissionDate.getFullYear();
        
        const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 
                       'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
        
        const day = submissionDate.getDate().toString().padStart(2, '0');
        const month = months[submissionDate.getMonth()];
        
        let formattedDate;
        if (submissionYear === currentYear) {
            formattedDate = `${day}-${month}`;
        } else {
            formattedDate = `${day}-${month}-${submissionYear}`;
        }
        
        return {
            contestName: `Contest ${lastSubmission.contestId}`,
            contestDate: formattedDate,
            ratingChange: 'Unknown'
        };
    };
    
    try {
        return await fetchSubmissionData();
    } catch (error) {
        console.error(`Error fetching submissions for ${handle}:`, error);
        return {
            contestName: 'Error fetching',
            contestDate: 'Error',
            ratingChange: 'N/A'
        };
    }
}