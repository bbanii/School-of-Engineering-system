// API Configuration
const baseURL = 'https://department-mangement-system-97wj.onrender.com';

// Register Service Worker and handle push notifications
if ('serviceWorker' in navigator && 'PushManager' in window) {
    let swRegistration = null;
    
    window.addEventListener('load', () => {
        navigator.serviceWorker.register('/sw.js')
            .then(registration => {
                console.log('ServiceWorker registration successful');
                swRegistration = registration;
                
                // Request notification permission
                if ('Notification' in window) {
                    Notification.requestPermission().then(permission => {
                        if (permission === 'granted') {
                            console.log('Notification permission granted');
                            initializePushNotifications(registration);
                        }
                    });
                }
            })
            .catch(err => {
                console.log('ServiceWorker registration failed: ', err);
            });
    });
}

// Initialize push notifications
async function initializePushNotifications(registration) {
    try {
        // Get the subscription
        const subscription = await registration.pushManager.getSubscription();
        
        if (subscription) {
            // We already have a subscription
            updateSubscriptionOnServer(subscription);
        } else {
            // Create new subscription
            const publicVapidKey = 'YOUR_PUBLIC_VAPID_KEY'; // You'll need to generate this
            
            const subscription = await registration.pushManager.subscribe({
                userVisibleOnly: true,
                applicationServerKey: urlBase64ToUint8Array(publicVapidKey)
            });
            
            updateSubscriptionOnServer(subscription);
        }
    } catch (err) {
        console.log('Failed to initialize push notifications:', err);
    }
}

// Update subscription on server
async function updateSubscriptionOnServer(subscription) {
    try {
        const token = localStorage.getItem('token');
        if (!token) throw new Error('No authentication token found');

        const response = await fetch(`${baseURL}/api/admin/notifications/subscribe`, {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json',
                'Authorization': `Bearer ${token}`
            },
            body: JSON.stringify({
                subscription: subscription
            })
        });

        if (!response.ok) {
            throw new Error('Failed to update push subscription on server');
        }

        console.log('Push subscription updated on server');
    } catch (err) {
        console.error('Error updating subscription:', err);
    }
}

// Helper function to convert VAPID key
function urlBase64ToUint8Array(base64String) {
    const padding = '='.repeat((4 - base64String.length % 4) % 4);
    const base64 = (base64String + padding)
        .replace(/\-/g, '+')
        .replace(/_/g, '/');

    const rawData = window.atob(base64);
    const outputArray = new Uint8Array(rawData.length);

    for (let i = 0; i < rawData.length; ++i) {
        outputArray[i] = rawData.charCodeAt(i);
    }
    return outputArray;
}

// Add to Home Screen Event Handler
let deferredPrompt;
window.addEventListener('beforeinstallprompt', (e) => {
    e.preventDefault();
    deferredPrompt = e;
    
    // Show install prompt when appropriate
    const installButton = document.createElement('button');
    installButton.classList.add('btn', 'btn-install');
    installButton.innerHTML = '<i class="fas fa-download"></i> Install App';
    installButton.addEventListener('click', (e) => {
        deferredPrompt.prompt();
        deferredPrompt.userChoice.then((choiceResult) => {
            if (choiceResult.outcome === 'accepted') {
                console.log('User accepted the install prompt');
            }
            deferredPrompt = null;
        });
    });
    
    // Add install button to header
    const header = document.querySelector('.header-left');
    if (header) {
        header.appendChild(installButton);
    }
});

// Initialize default state
function createDefaultState() {
    return {
        currentPath: { section: 'documents', folderId: null, subFolderId: null },
        navigationHistory: [],
        folders: { documents: [] },
        subFolders: {},
        files: {},
        students: [],
        lecturers: [],
        notifications: [],
        userProfile: null,
        originalProfileData: null,
        searchFilters: {
            status: '',
            type: '',
            dateFrom: '',
            dateTo: '',
            search: ''
        }
    };
}

// Global state and elements
let state = createDefaultState();
let elements = {};

// Setup notification type handler
function setupNotificationTypeHandler() {
    const typeSelect = document.getElementById('notification-type');
    if (typeSelect) {
        typeSelect.addEventListener('change', function() {
            const groupRecipientsGroup = document.getElementById('group-recipients-group');
            const customRecipientsGroup = document.getElementById('custom-recipients-group');
            
            // Hide both by default
            if (groupRecipientsGroup) groupRecipientsGroup.style.display = 'none';
            if (customRecipientsGroup) customRecipientsGroup.style.display = 'none';
            
            // Show relevant field based on selection
            const departmentGroup = document.getElementById('share-department-group');
            const customGroup = document.getElementById('share-custom-group');

            // Reset visibility
            if (departmentGroup) departmentGroup.classList.remove('visible');
            if (customGroup) customGroup.classList.remove('visible');

            // Show appropriate group
            if (this.value === 'department' && departmentGroup) {
                departmentGroup.classList.add('visible');
            } else if (this.value === 'custom' && customGroup) {
                customGroup.classList.add('visible');
            }
        });
    }
}

// Excel template structure
const EXCEL_TEMPLATE = {
    headers: ['Name', 'Email', 'Password', 'Department ID', 'Student ID', 'Level'],
    departmentMap: {
        'Computer Engineering': '68750627867d423524197f35',
        'Food Processing Engineering': '68750627867d423524197f36',
        'Agriculture Engineering': '68750627867d423524197f37',
        'Biomedical Engineering': '68750627867d423524197f38',
        'Materials Engineering': '68750627867d423524197f39'
    }
};

// Handle Excel file import
async function handleExcelImport(file) {
    try {
        const data = await readExcelFile(file);
        if (!data || !data.length) {
            throw new Error('No data found in Excel file');
        }

        const validationResults = validateExcelData(data);
        displayExcelPreview(data, validationResults);
        
        return { data, validationResults };
    } catch (error) {
        console.error('Error handling Excel import:', error);
        showToast(error.message || 'Error processing Excel file', 'error');
        throw error;
    }
}

// Read Excel file content
function readExcelFile(file) {
    return new Promise((resolve, reject) => {
        const reader = new FileReader();
        
        reader.onload = function(e) {
            try {
                const data = new Uint8Array(e.target.result);
                const workbook = XLSX.read(data, { type: 'array' });
                const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
                const jsonData = XLSX.utils.sheet_to_json(firstSheet, { header: 1 });
                
                // Remove empty rows and process headers
                const filteredData = jsonData.filter(row => row.some(cell => cell));
                if (filteredData.length < 2) {
                    throw new Error('Excel file must contain headers and at least one data row');
                }

                // Convert to array of objects using headers
                const headers = filteredData[0].map(h => h.trim());
                const records = filteredData.slice(1).map(row => {
                    const record = {};
                    headers.forEach((header, index) => {
                        record[header] = row[index];
                    });
                    return record;
                });

                resolve(records);
            } catch (error) {
                reject(new Error('Error reading Excel file: ' + error.message));
            }
        };

        reader.onerror = () => reject(new Error('Error reading file'));
        reader.readAsArrayBuffer(file);
    });
}

// Validate Excel data
function validateExcelData(data) {
    const errors = [];
    const validData = [];

    data.forEach((record, index) => {
        const rowErrors = [];
        const rowNum = index + 2; // +2 because data starts after header and we want 1-based row numbers

        // Validate Name
        if (!record.Name || typeof record.Name !== 'string' || !record.Name.trim()) {
            rowErrors.push('Name is required');
        }

        // Validate Email
        if (!record.Email || !record.Email.match(/.+@ug\.edu\.gh$/)) {
            rowErrors.push('Invalid email format (must end with @ug.edu.gh)');
        }

        // Validate Password
        if (!record.Password || record.Password.length < 8) {
            rowErrors.push('Password must be at least 8 characters');
        }

        // Validate Department ID
        const departmentId = record['Department ID'];
        if (!departmentId || !Object.values(EXCEL_TEMPLATE.departmentMap).includes(departmentId)) {
            rowErrors.push('Invalid Department ID');
        }

        // Validate Student ID
        if (!record['Student ID'] || !record['Student ID'].toString().trim()) {
            rowErrors.push('Student ID is required');
        }

        // Validate Level
        const level = parseInt(record.Level);
        if (!level || ![100, 200, 300, 400].includes(level)) {
            rowErrors.push('Level must be 100, 200, 300, or 400');
        }

        if (rowErrors.length > 0) {
            errors.push({ row: rowNum, errors: rowErrors });
        } else {
            validData.push(record);
        }
    });

    return { errors, validData };
}

// Display Excel data preview
function displayExcelPreview(data, validationResults) {
    const previewSection = document.querySelector('.preview-section');
    const previewTable = document.getElementById('excel-preview-table');
    const errorSummary = document.querySelector('.error-summary');
    const errorsList = document.getElementById('validation-errors');
    const submitButton = document.querySelector('#import-students-form button[type="submit"]');

    if (previewTable && previewSection) {
        // Clear existing preview
        const tbody = previewTable.querySelector('tbody');
        tbody.innerHTML = '';

        // Add preview rows
        data.forEach((record, index) => {
            const row = document.createElement('tr');
            const rowHasErrors = validationResults.errors.some(e => e.row === index + 2);
            
            if (rowHasErrors) {
                row.classList.add('error-row');
            }

            row.innerHTML = `
                <td>${record.Name || ''}</td>
                <td>${record.Email || ''}</td>
                <td>${getDepartmentName(record['Department ID']) || ''}</td>
                <td>${record['Student ID'] || ''}</td>
                <td>${record.Level || ''}</td>
                <td>${rowHasErrors ? '<span class="error-badge">Error</span>' : '<span class="valid-badge">Valid</span>'}</td>
            `;

            tbody.appendChild(row);
        });

        previewSection.style.display = 'block';
    }

    // Update error summary
    if (errorSummary && errorsList) {
        errorsList.innerHTML = '';
        
        if (validationResults.errors.length > 0) {
            validationResults.errors.forEach(error => {
                const li = document.createElement('li');
                li.innerHTML = `Row ${error.row}: ${error.errors.join(', ')}`;
                errorsList.appendChild(li);
            });
            errorSummary.style.display = 'block';
        } else {
            errorSummary.style.display = 'none';
        }
    }

    // Enable/disable submit button based on validation
    if (submitButton) {
        submitButton.disabled = validationResults.errors.length > 0;
    }
}

// Generate Excel template
function generateExcelTemplate() {
    // Create worksheet with headers
    const ws = XLSX.utils.aoa_to_sheet([EXCEL_TEMPLATE.headers]);
    
    // Add example row
    const exampleRow = [
        'John Smith',
        'john.smith@ug.edu.gh',
        'password123',
        '68750627867d423524197f35',
        'UG2023001',
        '100'
    ];
    XLSX.utils.sheet_add_aoa(ws, [exampleRow], { origin: 1 });
    
    // Create workbook and add worksheet
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Students');
    
    // Generate file and trigger download
    XLSX.writeFile(wb, 'student_import_template.xlsx');
}

// Mobile touch handling
let touchStartX = 0;
let touchStartY = 0;

// Handle touch interactions for mobile
function initializeTouchHandlers() {
    const mainContent = document.querySelector('.main-content');
    const sidebar = document.querySelector('.sidebar');

    // Touch start
    document.addEventListener('touchstart', (e) => {
        touchStartX = e.touches[0].clientX;
        touchStartY = e.touches[0].clientY;
    }, false);

    // Touch move
    document.addEventListener('touchmove', (e) => {
        if (!touchStartX || !touchStartY) {
            return;
        }

        const touchEndX = e.touches[0].clientX;
        const touchEndY = e.touches[0].clientY;

        const deltaX = touchStartX - touchEndX;
        const deltaY = touchStartY - touchEndY;

        // Horizontal swipe detection (only near edges)
        if (Math.abs(deltaX) > Math.abs(deltaY)) {
            // Near left edge - open sidebar
            if (touchStartX < 50 && deltaX < -50) {
                sidebar.classList.add('visible');
            }
            // Swipe from right - close sidebar
            else if (deltaX > 50 && sidebar.classList.contains('visible')) {
                sidebar.classList.remove('visible');
            }
        }
    }, false);

    // Touch end
    document.addEventListener('touchend', () => {
        touchStartX = 0;
        touchStartY = 0;
    }, false);

    // Handle mobile nav items
    const mobileNavItems = document.querySelectorAll('.mobile-nav-item');
    mobileNavItems.forEach(item => {
        item.addEventListener('click', (e) => {
            e.preventDefault();
            const section = item.getAttribute('data-section');
            
            // Update active states
            mobileNavItems.forEach(navItem => {
                navItem.classList.remove('active');
            });
            item.classList.add('active');

            // Change section
            if (section) {
                setActiveSection(section);
                // Close sidebar if open
                sidebar.classList.remove('visible');
            }
        });
    });

    // Add active state touch feedback
    const touchTargets = document.querySelectorAll('.btn, .nav-link, .mobile-nav-item');
    touchTargets.forEach(target => {
        target.addEventListener('touchstart', () => {
            target.style.opacity = '0.7';
        });
        
        target.addEventListener('touchend', () => {
            target.style.opacity = '1';
        });
        
        target.addEventListener('touchcancel', () => {
            target.style.opacity = '1';
        });
    });
}

// Initialize DOM elements references
function initializeElements() {
    elements = {
        sidebar: document.querySelector('.sidebar'),
        sidebarToggle: document.getElementById('sidebar-toggle'),
        navLinks: document.querySelectorAll('.nav-link'),
        contentSections: document.querySelectorAll('.content-section'),
        currentSection: document.getElementById('current-section'),
        logoutBtn: document.getElementById('logout-btn'),
        subNavBtns: document.querySelectorAll('.sub-nav-btn'),
        subSections: document.querySelectorAll('.sub-section'),
        folderModal: document.getElementById('folder-modal'),
        subfolderModal: document.getElementById('subfolder-modal'),
        confirmModal: document.getElementById('confirm-modal'),
        newFolderBtn: document.getElementById('new-folder-btn'),
        closeButtons: document.querySelectorAll('.close, .close-button'),
        folderForm: document.getElementById('folder-form'),
        receivedFields: document.getElementById('received-fields'),
        dispatchedFields: document.getElementById('dispatched-fields'),
        confirmActionBtn: document.getElementById('confirm-action'),
        confirmCancelBtn: document.getElementById('confirm-cancel'),
        profileForm: document.getElementById('profile-form'),
        resetProfileBtn: document.getElementById('reset-profile-btn'),
        avatarUploadBtn: document.getElementById('avatar-upload-btn'),
        fileSectionInput: document.getElementById('file-section'),
        folderSectionSelect: document.getElementById('folder-section'),
        parentFolderSelect: document.getElementById('parent-folder'),
        fileFolderSelect: document.getElementById('file-folder'),
        notificationsBtn: document.getElementById('notifications-btn'),
        markAllReadBtn: document.getElementById('mark-all-read-btn'),
        notificationFilters: document.querySelectorAll('.filter-btn'),
        notificationsList: document.getElementById('notifications-list'),
        toastContainer: document.getElementById('toast-container'),
        addLecturerBtn: document.getElementById('add-lecturer-btn'),
        lecturerModal: document.getElementById('lecturer-modal'),
        lecturerForm: document.getElementById('lecturer-form'),
        addStudentBtn: document.getElementById('add-student-btn'),
        studentModal: document.getElementById('student-modal'),
        studentForm: document.getElementById('student-form'),
        promoteStudentsBtn: document.getElementById('promote-students-btn'),
        shareDocumentBtn: document.getElementById('share-document-btn'),
        moveDocumentBtn: document.getElementById('move-document-btn'),
        shareDocumentModal: document.getElementById('share-document-modal'),
        shareDocumentForm: document.getElementById('share-document-form')
    };
}

// Refresh lecturers table
async function refreshLecturersTable(page = 1) {
    console.log('refreshLecturersTable called for page:', page);
    
    const tableBody = document.querySelector('#lecturers-table tbody');
    const paginationContainer = document.getElementById('lecturers-pagination');
    
    if (!tableBody) {
        console.error('Lecturers table body not found');
        return;
    }
    
    try {
        // Show loading state
        tableBody.innerHTML = '<tr><td colspan="6" class="text-center">Loading lecturers...</td></tr>';
        
        // Get filter values
        const searchTerm = document.getElementById('lecturer-search')?.value || '';
        const departmentFilter = document.getElementById('lecturer-department-filter')?.value || '';
        const statusFilter = document.getElementById('lecturer-status-filter')?.value || '';
        
        // Load lecturers with pagination and filters
        const { lecturers, pagination } = await loadLecturers({
            page,
            limit: 10,
            search: searchTerm,
            department: departmentFilter,
            status: statusFilter
        });
        
        // Clear loading state
        tableBody.innerHTML = '';
        
        if (lecturers.length === 0) {
            tableBody.innerHTML = `
                <tr>
                    <td colspan="6" class="text-center">No matching lecturers found</td>
                </tr>
            `;
            return;
        }

        // Display lecturers
        lecturers.forEach(lecturer => {
            const row = document.createElement('tr');
            const staffId = `STAFF${String(lecturer._id || lecturer.id).slice(-4)}`;
            
            // Handle department name
            let departmentName = 'Unknown Department';
            if (lecturer.department_id) {
                if (typeof lecturer.department_id === 'object' && lecturer.department_id.name) {
                    departmentName = lecturer.department_id.name;
                } else if (typeof lecturer.department_id === 'string') {
                    departmentName = getDepartmentName(lecturer.department_id);
                }
            }
            
            row.innerHTML = `
                <td class="text-center">${staffId}</td>
                <td>${lecturer.name || `${lecturer.firstName || ''} ${lecturer.lastName || ''}`.trim()}</td>
                <td><a href="mailto:${lecturer.email}" class="text-primary">${lecturer.email}</a></td>
                <td>${departmentName}</td>
                <td class="text-center">
                    <span class="badge badge-primary">Lecturer</span>
                </td>
                <td class="text-center">
                    <button class="btn btn-sm btn-outline edit-lecturer" data-id="${lecturer._id || lecturer.id}" title="Edit">
                        <i class="fas fa-edit"></i>
                    </button>
                    <button class="btn btn-sm btn-outline delete-lecturer" data-id="${lecturer._id || lecturer.id}" title="Delete">
                        <i class="fas fa-trash"></i>
                    </button>
                    <button class="btn btn-sm btn-outline view-lecturer" data-id="${lecturer._id || lecturer.id}" title="View Details">
                        <i class="fas fa-eye"></i>
                    </button>
                </td>
            `;
            tableBody.appendChild(row);
        });

        // Set up event listeners for the buttons
        setupLecturerButtons();
        
        // Render pagination
        if (paginationContainer) {
            const { current, total, count, totalRecords } = pagination;
            let paginationHTML = '<div class="pagination">';
            
            // Previous button
            if (current > 1) {
                paginationHTML += `
                    <button class="btn btn-outline" onclick="refreshLecturersTable(${current - 1})">
                        <i class="fas fa-chevron-left"></i> Previous
                    </button>`;
            }

            // Page numbers
            for (let i = 1; i <= total; i++) {
                if (i === current) {
                    paginationHTML += `<button class="btn btn-primary active">${i}</button>`;
                } else {
                    paginationHTML += `
                        <button class="btn btn-outline" onclick="refreshLecturersTable(${i})">${i}</button>`;
                }
            }

            // Next button
            if (current < total) {
                paginationHTML += `
                    <button class="btn btn-outline" onclick="refreshLecturersTable(${current + 1})">
                        Next <i class="fas fa-chevron-right"></i>
                    </button>`;
            }

            paginationHTML += '</div>';
            
            // Add pagination info
            paginationHTML += `
                <div class="pagination-info">
                    Showing ${count} of ${totalRecords} lecturers (Page ${current} of ${total})
                </div>`;

            paginationContainer.innerHTML = paginationHTML;
        }
        
    } catch (error) {
        console.error('Error in refreshLecturersTable:', error);
        tableBody.innerHTML = '<tr><td colspan="6" class="text-center text-danger">Error loading lecturers: ' + error.message + '</td></tr>';
        showToast('Failed to load lecturers: ' + error.message, 'error');
    }
}

// Load lecturers from API
async function loadLecturers(options = { page: 1, limit: 10, search: '', visibility: '' }) {
    try {
        console.log('loadLecturers function called with options:', options);
        
        const token = localStorage.getItem('token');
        if (!token) {
            throw new Error('Authentication required');
        }

        // Build URL with query parameters
        const params = new URLSearchParams({
            role: 'Lecturer',
            page: options.page.toString(),
            limit: options.limit.toString()
        });

        if (options.search) params.append('search', options.search);
        if (options.visibility) params.append('visibility', options.visibility);

        const url = `https://department-mangement-system-97wj.onrender.com/api/admin/users/search?${params.toString()}`;
        console.log('Request URL:', url);
        
        const response = await fetch(url, {
            method: 'GET',
            headers: {
                'Authorization': `Bearer ${token}`,
                'Content-Type': 'application/json'
            }
        });

        if (!response.ok) {
            const errorText = await response.text();
            console.error('API Error Response:', errorText);
            throw new Error(`Failed to fetch lecturers: ${response.status} - ${errorText}`);
        }

        const data = await response.json();
        console.log('Lecturers API response data:', data);

        // Handle different response formats with pagination
        let lecturers = [];
        let pagination = {};

        if (Array.isArray(data)) {
            lecturers = data;
        } else if (data.data?.users) {
            lecturers = data.data.users;
            pagination = data.data.pagination || {};
        } else if (data.users) {
            lecturers = data.users;
            pagination = data.pagination || {};
        } else if (data.data) {
            lecturers = Array.isArray(data.data) ? data.data : [];
            pagination = data.pagination || {};
        } else if (data.results) {
            lecturers = data.results;
            pagination = data.pagination || {};
        }

        console.log('Processed lecturers count:', lecturers.length);
        console.log('Pagination:', pagination);
        
        // Update state
        state.lecturers = lecturers;
        state.lecturersPagination = pagination;
        
        return { lecturers, pagination };
        
    } catch (error) {
        console.error('Error in loadLecturers:', error);
        showToast(error.message || 'Failed to load lecturers', 'error');
        throw error;
    }
}

// Refresh students table
async function refreshStudentsTable(page = 1) {
    console.log('refreshStudentsTable called for page:', page);
    
    const tableBody = document.querySelector('#students-table tbody');
    const paginationContainer = document.getElementById('students-pagination');
    
    if (!tableBody) {
        console.error('Students table body not found');
        return;
    }
    
    try {
        // Show loading state
        tableBody.innerHTML = '<tr><td colspan="6" class="text-center">Loading students...</td></tr>';
        
        // Get filter values
        const searchTerm = document.getElementById('student-search')?.value || '';
        const departmentFilter = document.getElementById('department-filter')?.value || '';
        const levelFilter = document.getElementById('level-filter')?.value || '';
        const statusFilter = document.getElementById('status-filter')?.value || '';
        
        // Load students with pagination and filters
        const { students, pagination } = await loadStudents({
            page,
            limit: 10,
            search: searchTerm,
            department: departmentFilter,
            level: levelFilter,
            status: statusFilter
        });
        
        // Clear loading state
        tableBody.innerHTML = '';
        
        if (students.length === 0) {
            tableBody.innerHTML = `
                <tr>
                    <td colspan="6" class="text-center">No matching students found</td>
                </tr>
            `;
            return;
        }

        // Display students
        students.forEach(student => {
            const row = document.createElement('tr');
            
            // Handle department name
            let departmentName = 'Unknown Department';
            if (student.department_id) {
                if (typeof student.department_id === 'object' && student.department_id.name) {
                    departmentName = student.department_id.name;
                } else if (typeof student.department_id === 'string') {
                    departmentName = getDepartmentName(student.department_id);
                }
            }
            
            // Create appropriate badges for level and status
            let levelBadge;
            let statusBadge;
            
            if (student.status === 'Graduated') {
                levelBadge = `<span class="level-badge level-graduated"><i class="fas fa-graduation-cap"></i> Graduated</span>`;
                statusBadge = `<span class="status-graduated">Graduated ${student.graduationYear}</span>`;
            } else {
                levelBadge = `<span class="level-badge level-${student.level}">${student.level}</span>`;
                statusBadge = `<span class="status-active">Active</span>`;
            }
            
            row.innerHTML = `
                <td class="text-center">${student.studentId || student.student_id || '-'}</td>
                <td>${student.name || `${student.firstName || ''} ${student.lastName || ''}`.trim()}</td>
                <td><a href="mailto:${student.email}" class="text-primary">${student.email}</a></td>
                <td>${departmentName}</td>
                <td class="text-center">${levelBadge}</td>
                <td class="text-center">${statusBadge}</td>
            `;
            tableBody.appendChild(row);
        });
        
        // Render pagination
        if (paginationContainer) {
            const { current, total, count, totalRecords } = pagination;
            let paginationHTML = '<div class="pagination">';
            
            // Previous button
            if (current > 1) {
                paginationHTML += `
                    <button class="btn btn-outline" onclick="refreshStudentsTable(${current - 1})">
                        <i class="fas fa-chevron-left"></i> Previous
                    </button>`;
            }

            // Page numbers
            for (let i = 1; i <= total; i++) {
                if (i === current) {
                    paginationHTML += `<button class="btn btn-primary active">${i}</button>`;
                } else {
                    paginationHTML += `
                        <button class="btn btn-outline" onclick="refreshStudentsTable(${i})">${i}</button>`;
                }
            }

            // Next button
            if (current < total) {
                paginationHTML += `
                    <button class="btn btn-outline" onclick="refreshStudentsTable(${current + 1})">
                        Next <i class="fas fa-chevron-right"></i>
                    </button>`;
            }

            paginationHTML += '</div>';
            
            // Add pagination info
            paginationHTML += `
                <div class="pagination-info">
                    Showing ${count} of ${totalRecords} students (Page ${current} of ${total})
                </div>`;

            paginationContainer.innerHTML = paginationHTML;
        }
        
    } catch (error) {
        console.error('Error in refreshStudentsTable:', error);
        tableBody.innerHTML = '<tr><td colspan="6" class="text-center text-danger">Error loading students: ' + error.message + '</td></tr>';
        showToast('Failed to load students: ' + error.message, 'error');
    }
}

// Load students from API
async function loadStudents(options = { page: 1, limit: 10, search: '', visibility: '' }) {
    try {
        console.log('loadStudents function called with options:', options);
        
        const token = localStorage.getItem('token');
        if (!token) {
            throw new Error('Authentication required');
        }

        // Build URL with query parameters
        const params = new URLSearchParams({
            role: 'Student',
            page: options.page.toString(),
            limit: options.limit.toString()
        });

        if (options.search) params.append('search', options.search);
        if (options.visibility) params.append('visibility', options.visibility);

        const url = `https://department-mangement-system-97wj.onrender.com/api/admin/users/search?${params.toString()}`;
        console.log('Request URL:', url);
        
        const response = await fetch(url, {
            method: 'GET',
            headers: {
                'Authorization': `Bearer ${token}`,
                'Content-Type': 'application/json'
            }
        });

        if (!response.ok) {
            const errorText = await response.text();
            console.error('API Error Response:', errorText);
            throw new Error(`Failed to fetch students: ${response.status} - ${errorText}`);
        }

        const data = await response.json();
        console.log('Students API response data:', data);

        // Handle different response formats with pagination
        let students = [];
        let pagination = {};

        if (Array.isArray(data)) {
            students = data;
        } else if (data.data?.users) {
            students = data.data.users;
            pagination = data.data.pagination || {};
        } else if (data.users) {
            students = data.users;
            pagination = data.pagination || {};
        } else if (data.data) {
            students = Array.isArray(data.data) ? data.data : [];
            pagination = data.pagination || {};
        } else if (data.results) {
            students = data.results;
            pagination = data.pagination || {};
        }

        console.log('Processed students count:', students.length);
        console.log('Pagination:', pagination);
        
        // Update state
        state.students = students;
        state.studentsPagination = pagination;
        
        return { students, pagination };
        
    } catch (error) {
        console.error('Error in loadStudents:', error);
        showToast(error.message || 'Failed to load students', 'error');
        throw error;
    }
}

// Send notification to specific recipients
async function sendAdminNotification({ recipients, title, message, type, priority }) {
    try {
        const token = localStorage.getItem('token');
        if (!token) throw new Error('Authentication required');
        
        console.log('Sending notification to specific recipients:', { recipients, title, message, type, priority });
        
        const response = await fetch('https://department-mangement-system-97wj.onrender.com/api/admin/notifications/', {
            method: 'POST',
            headers: {
                'Authorization': `Bearer ${token}`,
                'Content-Type': 'application/json'
            },
            body: JSON.stringify({ recipients, title, message, type, priority })
        });
        
        const data = await response.json();
        console.log('Notification API response:', data);
        
        if (!response.ok) throw new Error(data.message || 'Failed to send notification');
        
        showToast('Notification sent successfully', 'success');
        return data;
    } catch (error) {
        console.error('Error sending notification:', error);
        showToast(error.message || 'Failed to send notification', 'error');
        throw error;
    }
}

// Send bulk notification based on criteria
async function sendAdminBulkNotification({ criteria, title, message, type, priority }) {
    try {
        const token = localStorage.getItem('token');
        if (!token) throw new Error('Authentication required');
        
        console.log('Sending bulk notification:', { criteria, title, message, type, priority });
        
        const response = await fetch('https://department-mangement-system-97wj.onrender.com/api/admin/notifications/bulk', {
            method: 'POST',
            headers: {
                'Authorization': `Bearer ${token}`,
                'Content-Type': 'application/json'
            },
            body: JSON.stringify({ criteria, title, message, type, priority })
        });
        
        const data = await response.json();
        console.log('Bulk notification API response:', data);
        
        if (!response.ok) throw new Error(data.message || 'Failed to send bulk notification');
        
        showToast('Bulk notification sent successfully', 'success');
        return data;
    } catch (error) {
        console.error('Error sending bulk notification:', error);
        showToast(error.message || 'Failed to send bulk notification', 'error');
        throw error;
    }
}

    // Helper function to get department name
    function getDepartmentName(id) {
        const departments = {
            '68750627867d423524197f35': 'Computer Engineering',
            '68750627867d423524197f36': 'Food Processing Engineering',
            '68750627867d423524197f37': 'Agriculture Engineering',
            '68750627867d423524197f38': 'Biomedical Engineering',
            '68750627867d423524197f39': 'Materials Engineering'
        };
        return departments[id] || 'Unknown Department';
    }// Helper function to get level badge
function getLevelBadge(level) {
    if (!level) return '<span class="level-badge">N/A</span>';
    
    let badgeClass = 'level-badge ';
    switch(level.toString()) {
        case '100':
            badgeClass += 'level-100';
            break;
        case '200':
            badgeClass += 'level-200';
            break;
        case '300':
            badgeClass += 'level-300';
            break;
        case '400':
            badgeClass += 'level-400';
            break;
        case '500':
        case 'Graduate':
            badgeClass += 'level-500';
            break;
        default:
            badgeClass += 'level-100';
    }
    
    return `<span class="${badgeClass}">${level}</span>`;
}

// Set up lecturer buttons
function setupLecturerButtons() {
    document.querySelectorAll('.edit-lecturer').forEach(btn => {
        btn.addEventListener('click', function() {
            const id = this.getAttribute('data-id');
            editLecturer(id);
        });
    });
    
    document.querySelectorAll('.delete-lecturer').forEach(btn => {
        btn.addEventListener('click', function() {
            const id = this.getAttribute('data-id');
            deleteLecturer(id);
        });
    });

    document.querySelectorAll('.view-lecturer').forEach(btn => {
        btn.addEventListener('click', function() {
            const id = this.getAttribute('data-id');
            viewLecturerDetails(id);
        });
    });
}

// Set up table event listeners
function setupTableEventListeners() {
    // Student table buttons
    document.querySelectorAll('.edit-student').forEach(btn => {
        btn.addEventListener('click', function() {
            const id = this.getAttribute('data-id');
            editStudent(id);
        });
    });

    document.querySelectorAll('.view-student').forEach(btn => {
        btn.addEventListener('click', function() {
            const id = this.getAttribute('data-id');
            viewStudentDetails(id);
        });
    });

    document.querySelectorAll('.delete-student').forEach(btn => {
        btn.addEventListener('click', function() {
            const id = this.getAttribute('data-id');
            deleteStudent(id);
        });
    });
}

    // Setup student search and filters
    function setupStudentFilters() {
        const searchForm = document.getElementById('student-search-form');
        const searchInput = document.getElementById('student-search');
        const departmentFilter = document.getElementById('department-filter');
        const levelFilter = document.getElementById('level-filter');
        const statusFilter = document.getElementById('status-filter');

        // Debounce function for search input
        let searchTimeout;
        
        if (searchInput) {
            searchInput.addEventListener('input', () => {
                clearTimeout(searchTimeout);
                searchTimeout = setTimeout(() => {
                    refreshStudentsTable();
                }, 300);
            });
        }

        // Add change listeners to select filters
        [departmentFilter, levelFilter, statusFilter].forEach(filter => {
            if (filter) {
                filter.addEventListener('change', () => refreshStudentsTable());
            }
        });

        // Handle form reset
        if (searchForm) {
            searchForm.addEventListener('reset', (e) => {
                setTimeout(() => {
                    refreshStudentsTable();
                }, 0);
            });
        }
    }

    // Setup document search and filters
    function setupDocumentFilters() {
        const searchForm = document.getElementById('search-documents-form');
        const searchInput = document.getElementById('document-search');
        const statusFilter = document.getElementById('document-status');

        // Debounce function for search
        let searchTimeout;
        
        if (searchInput) {
            searchInput.addEventListener('input', () => {
                clearTimeout(searchTimeout);
                searchTimeout = setTimeout(() => {
                    state.searchFilters.search = searchInput.value;
                    loadDocumentsView(1);
                }, 300);
            });
        }
        
        if (statusFilter) {
            statusFilter.addEventListener('change', () => {
                state.searchFilters.status = statusFilter.value;
                loadDocumentsView(1);
            });
        }

        // Handle form submission
        if (searchForm) {
            searchForm.addEventListener('submit', (e) => {
                e.preventDefault();
                state.searchFilters.search = searchInput?.value || '';
                state.searchFilters.status = statusFilter?.value || '';
                loadDocumentsView(1);
            });

            // Handle form reset
            searchForm.addEventListener('reset', (e) => {
                setTimeout(() => {
                    state.searchFilters = {
                        search: '',
                        status: '',
                        type: '',
                        dateFrom: '',
                        dateTo: ''
                    };
                    loadDocumentsView(1);
                }, 0);
            });
        }
    }

    // Setup lecturer search and filters
    function setupLecturerFilters() {
        const searchForm = document.getElementById('lecturer-search-form');
        const searchInput = document.getElementById('lecturer-search');
        const departmentFilter = document.getElementById('lecturer-department-filter');
        const statusFilter = document.getElementById('lecturer-status-filter');

        // Debounce function for search input
        let searchTimeout;
        
        if (searchInput) {
            searchInput.addEventListener('input', () => {
                clearTimeout(searchTimeout);
                searchTimeout = setTimeout(() => {
                    refreshLecturersTable();
                }, 300);
            });
        }

        // Add change listeners to select filters
        [departmentFilter, statusFilter].forEach(filter => {
            if (filter) {
                filter.addEventListener('change', () => refreshLecturersTable());
            }
        });

        // Handle form reset
        if (searchForm) {
            searchForm.addEventListener('reset', (e) => {
                setTimeout(() => {
                    refreshLecturersTable();
                }, 0);
            });
        }
    }

    // Initialize the dashboard
    function initDashboard() {
        try {
            // Initialize elements first if not already done
            if (!elements || Object.keys(elements).length === 0) {
                initializeElements();
            }
            
            // Initialize mobile touch handlers
            initializeTouchHandlers();
            
            // Setup notification type handler
            setupNotificationTypeHandler();

            // Setup document search and filters
            setupDocumentFilters();
            
            // Setup student and lecturer filters
            setupStudentFilters();
            setupLecturerFilters();

            // Always start with documents section, regardless of hash
            // Set initial active section first
            setActiveSection('documents');
            
            // Load initial data
            loadInitialView();
            
            // Refresh tables
            refreshStudentsTable();
            refreshLecturersTable();    } catch (error) {
        console.error('Error in initDashboard:', error);
        showToast('Error initializing dashboard. Please refresh the page.', 'error');
    }
}

// Set up all event listeners
function setupEventListeners() {
    // Excel import functionality
    const importStudentsBtn = document.getElementById('import-students-btn');
    const importStudentsModal = document.getElementById('import-students-modal');
    const importStudentsForm = document.getElementById('import-students-form');
    const excelFileInput = document.getElementById('excel-file');
    const downloadTemplateBtn = document.getElementById('download-template');

    if (importStudentsBtn && importStudentsModal) {
        importStudentsBtn.addEventListener('click', () => {
            importStudentsModal.showModal();
        });
    }

    if (downloadTemplateBtn) {
        downloadTemplateBtn.addEventListener('click', (e) => {
            e.preventDefault();
            generateExcelTemplate();
        });
    }

    if (excelFileInput) {
        excelFileInput.addEventListener('change', async (e) => {
            const file = e.target.files[0];
            if (file) {
                try {
                    await handleExcelImport(file);
                } catch (error) {
                    console.error('Error handling Excel file:', error);
                }
            }
        });
    }

    if (importStudentsForm) {
        importStudentsForm.addEventListener('submit', async (e) => {
            e.preventDefault();
            const submitBtn = importStudentsForm.querySelector('button[type="submit"]');
            const originalBtnText = submitBtn.innerHTML;
            
            try {
                submitBtn.disabled = true;
                submitBtn.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Importing...';
                
                const file = excelFileInput.files[0];
                if (!file) {
                    throw new Error('Please select an Excel file');
                }

                const { data, validationResults } = await handleExcelImport(file);
                
                if (validationResults.errors.length > 0) {
                    throw new Error('Please fix validation errors before importing');
                }

                // Process each valid record
                const importPromises = validationResults.validData.map(async (record) => {
                    try {
                        const response = await fetch('https://department-mangement-system-97wj.onrender.com/api/auth/register', {
                            method: 'POST',
                            headers: {
                                'Content-Type': 'application/json',
                                'Authorization': `Bearer ${localStorage.getItem('token')}`
                            },
                            body: JSON.stringify({
                                name: record.Name,
                                email: record.Email,
                                password: record.Password,
                                department_id: record['Department ID'],
                                studentId: record['Student ID'],
                                level: record.Level,
                                role: 'Student'
                            })
                        });

                        if (!response.ok) {
                            const error = await response.json();
                            throw new Error(error.message || `Failed to create student ${record.Name}`);
                        }

                        return record;
                    } catch (error) {
                        console.error(`Error creating student ${record.Name}:`, error);
                        throw error;
                    }
                });

                const results = await Promise.allSettled(importPromises);
                const successful = results.filter(r => r.status === 'fulfilled').length;
                const failed = results.filter(r => r.status === 'rejected').length;

                showToast(`Successfully imported ${successful} students. ${failed ? `Failed to import ${failed} students.` : ''}`, 
                         failed ? 'warning' : 'success');

                // Close modal and refresh table
                importStudentsModal.close();
                importStudentsForm.reset();
                refreshStudentsTable();

            } catch (error) {
                console.error('Error importing students:', error);
                showToast(error.message || 'Error importing students', 'error');
            } finally {
                submitBtn.disabled = false;
                submitBtn.innerHTML = originalBtnText;
            }
        });
    }

    // Mobile sidebar toggle
    const sidebarToggle = document.getElementById('sidebar-toggle');
    const sidebar = document.querySelector('.sidebar');
    
    if (sidebarToggle && sidebar) {
        sidebarToggle.addEventListener('click', function(e) {
            e.preventDefault();
            sidebar.classList.toggle('visible');
        });

        // Close sidebar when clicking outside on mobile
        document.addEventListener('click', function(e) {
            if (window.innerWidth < 992 && !e.target.closest('.sidebar') && !e.target.closest('#sidebar-toggle')) {
                sidebar.classList.remove('visible');
            }
        });
    }

    // Navigation links
    const navLinks = document.querySelectorAll('.nav-link');
    navLinks.forEach(link => {
        link.addEventListener('click', function(e) {
            e.preventDefault();
            const section = this.getAttribute('data-section');
            if (section) {
                setActiveSection(section);
            }
        });
    });

    // Sub navigation buttons - REMOVED: Now using unified documents view
    // const subNavBtns = document.querySelectorAll('.sub-nav-btn');
    // subNavBtns.forEach(btn => {
    //     btn.addEventListener('click', function() {
    //         const subsection = this.getAttribute('data-subsection');
    //         if (subsection) {
    //             setActiveSubsection(subsection);
    //         }
    //     });
    // });

    // Modals close buttons
    const closeButtons = document.querySelectorAll('.close, .close-button');
    closeButtons.forEach(btn => {
        btn.addEventListener('click', function() {
            const modal = this.closest('dialog');
            if (modal) {
                modal.close();
            }
        });
    });

    // Handle lecturer form submission
    async function handleLecturerSubmit(e) {
        try {
            if (e) e.preventDefault();
            
            const nameInput = document.getElementById('lecturer-name').value.trim();
            const email = document.getElementById('lecturer-email').value.trim();
            const password = document.getElementById('lecturer-password').value;
            const department = document.getElementById('lecturer-department').value;
            
            // Validate inputs
            if (!nameInput) {
                showToast('Please enter lecturer name', 'error');
                return;
            }
            
            if (!email.match(/.+@staff\.university\.edu$/)) {
                showToast('Please enter a valid staff email address (staff.university.edu)', 'error');
                return;
            }
            
            if (password.length < 8) {
                showToast('Password must be at least 8 characters', 'error');
                return;
            }
            
            if (!department) {
                showToast('Please select a department', 'error');
                return;
            }

            // Get the token from localStorage
            const token = localStorage.getItem('token');
            if (!token) {
                showToast('Authentication required. Please log in again.', 'error');
                window.location.href = 'login.html';
                return;
            }

            // Show loading state
            const submitBtn = document.querySelector('#lecturer-form button[type="submit"]');
            const originalBtnText = submitBtn.innerHTML;
            submitBtn.disabled = true;
            submitBtn.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Creating lecturer...';

            // Prepare request body according to API specification
            const requestBody = {
                name: nameInput,
                email: email,
                password: password,
                role: 'Lecturer',
                department_id: department
            };

            // Make API request to register lecturer
            const response = await fetch('https://department-mangement-system-97wj.onrender.com/api/auth/register', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'Authorization': `Bearer ${token}`
                },
                body: JSON.stringify(requestBody)
            });

            const data = await response.json();

            if (!response.ok) {
                throw new Error(data.message || 'Failed to create lecturer');
            }

            // Create lecturer object with response data
            const lecturer = {
                id: data.user?._id || Date.now(),
                name: data.user?.name || nameInput,
                email: data.user?.email || email,
                department_id: data.user?.department_id || department,
                role: data.user?.role || 'Lecturer',
                createdAt: data.user?.createdAt || new Date().toISOString()
            };
            
            // Add to state
            if (!state.lecturers) state.lecturers = [];
            state.lecturers.push(lecturer);
            
            // Show success message
            showToast('Lecturer account created successfully! The lecturer can now log in using their email and password.', 'success');
            
            // Close modal and reset form
            const lecturerModal = document.getElementById('lecturer-modal');
            const lecturerForm = document.getElementById('lecturer-form');
            if (lecturerModal) lecturerModal.close();
            if (lecturerForm) lecturerForm.reset();
            
            // Refresh lecturers table
            refreshLecturersTable();
            
        } catch (error) {
            console.error('Error creating lecturer:', error);
            showToast(error.message || 'Error creating lecturer. Please try again.', 'error');
        } finally {
            // Reset submit button
            const submitBtn = document.querySelector('#lecturer-form button[type="submit"]');
            submitBtn.disabled = false;
            submitBtn.innerHTML = '<i class="fas fa-save"></i> Create Lecturer';
        }
    }

    // Form submissions
    const forms = {
        'folder-form': handleFolderSubmit,
        'subfolder-form': handleSubfolderSubmit,
        // File upload functionality removed
        'lecturer-form': handleLecturerSubmit,
        'student-form': handleStudentSubmit,
        'notification-form': handleNotificationSubmit,
        'profile-form': handleProfileSubmit,
        'share-document-form': handleShareDocumentSubmit
    };

    // Add direct submit handler for subfolder form in case the event delegation setup fails
    const subfolderForm = document.getElementById('subfolder-form');
    if (subfolderForm) {
        subfolderForm.addEventListener('submit', handleSubfolderSubmit);
    }

    Object.entries(forms).forEach(([formId, handler]) => {
        const form = document.getElementById(formId);
        if (form) {
            form.addEventListener('submit', function(e) {
                e.preventDefault();
                handler.call(this, e);
            });
        }
    });

    // Button click handlers
    const buttons = {
        'add-lecturer-btn': () => document.getElementById('lecturer-modal')?.showModal(),
        'add-student-btn': () => document.getElementById('student-modal')?.showModal(),
        'new-folder-btn': () => document.getElementById('folder-modal')?.showModal(),
        // File upload functionality removed
        'send-notification-btn': () => document.getElementById('notification-modal')?.showModal(),
        'logout-btn': handleLogout,
        'promote-students-btn': promoteStudents,
        'mark-all-read-btn': markAllAsRead
    };

    Object.entries(buttons).forEach(([btnId, handler]) => {
        const btn = document.getElementById(btnId);
        if (btn) {
            btn.addEventListener('click', handler);
        }
    });

    // Listen for hash changes
    window.addEventListener('hashchange', function() {
        const section = window.location.hash.slice(1) || 'documents';
        setActiveSection(section);
    });
}

// Toast message function
function showToast(message, type = 'info') {
    const toast = document.createElement('div');
    toast.className = `toast toast-${type}`;
    toast.textContent = message;
    
    // Use toast container if available, otherwise append to body
    const container = elements.toastContainer || document.body;
    container.appendChild(toast);

    // Force reflow
    toast.offsetHeight;

    // Show toast
    toast.classList.add('show');

    // Remove after animation
    setTimeout(() => {
        toast.classList.remove('show');
        setTimeout(() => toast.remove(), 300);
    }, 3000);
}

// Cross-browser viewport height fix
function fixViewportHeight() {
    // Get the actual viewport height
    const vh = Math.max(document.documentElement.clientHeight || 0, window.innerHeight || 0) * 0.01;
    document.documentElement.style.setProperty('--vh', `${vh}px`);

    // Handle safe area insets for notched devices
    const computedStyle = getComputedStyle(document.documentElement);
    const safeAreaTop = computedStyle.getPropertyValue('--safe-area-inset-top');
    const safeAreaBottom = computedStyle.getPropertyValue('--safe-area-inset-bottom');
    
    if (!safeAreaTop || !safeAreaBottom) {
        document.documentElement.style.setProperty(
            '--safe-area-inset-top',
            'env(safe-area-inset-top, 0px)'
        );
        document.documentElement.style.setProperty(
            '--safe-area-inset-bottom',
            'env(safe-area-inset-bottom, 0px)'
        );
    }
}

// Debounced resize handler for better performance
function debounce(func, wait) {
    let timeout;
    return function executedFunction(...args) {
        const later = () => {
            clearTimeout(timeout);
            func(...args);
        };
        clearTimeout(timeout);
        timeout = setTimeout(later, wait);
    };
}

// Handle various browser events for viewport changes
const debouncedFixViewportHeight = debounce(fixViewportHeight, 250);

// Run initially
fixViewportHeight();

// Handle resize events
window.addEventListener('resize', debouncedFixViewportHeight, { passive: true });

// Handle orientation changes
if ('onorientationchange' in window) {
    window.addEventListener('orientationchange', fixViewportHeight);
} else {
    window.addEventListener('resize', debouncedFixViewportHeight, { passive: true });
}

// Handle page visibility changes
document.addEventListener('visibilitychange', fixViewportHeight);

// Handle iOS Safari dynamic toolbar
window.visualViewport?.addEventListener('resize', debouncedFixViewportHeight);

// Initialize the application
function initializeApp() {
    try {
        // Fix viewport height
        fixViewportHeight();
        
        // Create initial state
        window.state = createDefaultState();

        // Initialize elements first
        initializeElements();

        // Add direct event listener for new folder button right away
        const newFolderBtn = document.getElementById('new-folder-btn');
        const folderModal = document.getElementById('folder-modal');
        if (newFolderBtn && folderModal) {
            newFolderBtn.addEventListener('click', (e) => {
                e.preventDefault();
                folderModal.showModal();
            });
        }

        // Load saved state if available
        const savedState = localStorage.getItem('adminPanelState');
        if (savedState) {
            try {
                const parsed = JSON.parse(savedState);
                state = { ...state, ...parsed };
            } catch (e) {
                console.error('Error loading saved state:', e);
            }
        }

        // Set up core event listeners
        setupEventListeners();
        
        // Load user profile data
        loadUserProfile().catch(error => {
            // Handle profile loading errors
            console.log('Profile API error:', error.message);
        });
        
        // Initialize the dashboard (which will set active section)
        initDashboard();
        
        // Set up auto-save
        setInterval(() => {
            localStorage.setItem('adminPanelState', JSON.stringify(state));
        }, 30000);

        // Show success message
        showToast('Dashboard initialized successfully', 'success');

    } catch (error) {
        console.error('Error in initializeApp:', error);
        throw error; // Re-throw to be caught by the main error handler
    }
}

// Initialize DOM elements references
function initializeElements() {
    window.elements = {
        sidebar: document.querySelector('.sidebar'),
        sidebarToggle: document.getElementById('sidebar-toggle'),
        navLinks: document.querySelectorAll('.nav-link'),
        contentSections: document.querySelectorAll('.content-section'),
        currentSection: document.getElementById('current-section'),
        logoutBtn: document.getElementById('logout-btn'),
        subNavBtns: document.querySelectorAll('.sub-nav-btn'),
        subSections: document.querySelectorAll('.sub-section'),
        folderModal: document.getElementById('folder-modal'),
        confirmModal: document.getElementById('confirm-modal'),
        newFolderBtn: document.getElementById('new-folder-btn'),
        closeButtons: document.querySelectorAll('.close, .close-button'),
        folderForm: document.getElementById('folder-form'),
        receivedFields: document.getElementById('received-fields'),
        dispatchedFields: document.getElementById('dispatched-fields'),
        confirmActionBtn: document.getElementById('confirm-action'),
        confirmCancelBtn: document.getElementById('confirm-cancel'),
        profileForm: document.getElementById('profile-form'),
        resetProfileBtn: document.getElementById('reset-profile-btn'),
        avatarUploadBtn: document.getElementById('avatar-upload-btn'),
        fileSectionInput: document.getElementById('file-section'),
        folderSectionSelect: document.getElementById('folder-section'),
        parentFolderSelect: document.getElementById('parent-folder'),
        fileFolderSelect: document.getElementById('file-folder'),
        notificationsBtn: document.getElementById('notifications-btn'),
        markAllReadBtn: document.getElementById('mark-all-read-btn'),
        notificationFilters: document.querySelectorAll('.filter-btn'),
        notificationsList: document.getElementById('notifications-list'),
        toastContainer: document.getElementById('toast-container'),
        addLecturerBtn: document.getElementById('add-lecturer-btn'),
        lecturerModal: document.getElementById('lecturer-modal'),
        lecturerForm: document.getElementById('lecturer-form'),
        addStudentBtn: document.getElementById('add-student-btn'),
        studentModal: document.getElementById('student-modal'),
        studentForm: document.getElementById('student-form'),
        promoteStudentsBtn: document.getElementById('promote-students-btn')
    };

    // Navigation state
    const state = {
        currentPath: { section: 'pending', folderId: null, subFolderId: null },
        navigationHistory: [],
        folders: { pending: [], completed: [] },
        subFolders: {},
        files: {},
        students: [],
        lecturers: [],
        notifications: []
    };

    // Student management functions removed

    // Initialize the dashboard
    function initDashboard() {
        // Get initial section from URL hash or default to documents
        const initialSection = window.location.hash.slice(1) || 'documents';
        
        // Set up core event listeners
        setupEventListeners();
        
        // Initialize navigation
        setupNavigation();
        
        // Set initial active section
        setActiveSection(initialSection);
        
        // Save state periodically
        setInterval(function() {
            localStorage.setItem('adminPanelState', JSON.stringify(state));
        }, 30000); // Save every 30 seconds
        
        // Load initial data
        loadInitialView();
        refreshStudentsTable();
        refreshLecturersTable();
    }

    // Set up navigation system
    function setupNavigation() {
        // Handle nav links
        const navLinks = document.querySelectorAll('.nav-link');
        navLinks.forEach(link => {
            link.addEventListener('click', function(e) {
                e.preventDefault();
                const section = this.getAttribute('data-section');
                if (section) {
                    // Update URL hash which will trigger the hashchange event
                    window.location.hash = section;
                }
            });
        });

        // Listen for hash changes
        window.addEventListener('hashchange', function() {
            const section = window.location.hash.slice(1) || 'documents';
            setActiveSection(section);
        });
    }
    
    // Handle clicking on modal close buttons
    document.addEventListener('click', function(e) {
        if (e.target.closest('.close') || e.target.closest('.close-button')) {
            const modal = e.target.closest('dialog');
            if (modal) {
                e.preventDefault();
                modal.close();
            }
        }
    });

    // Set up all event listeners
    function setupEventListeners() {
        // Set up folder section change handler
        const folderSectionSelect = document.getElementById('folder-section');
        if (folderSectionSelect) {
            folderSectionSelect.addEventListener('change', updateParentFolderOptions);
        }

        // Mobile sidebar toggle
        const sidebarToggle = document.getElementById('sidebar-toggle');
        const sidebar = document.querySelector('.sidebar');
        
        if (sidebarToggle && sidebar) {
            sidebarToggle.addEventListener('click', function(e) {
                e.preventDefault();
                sidebar.classList.toggle('visible');
            });

            // Close sidebar when clicking outside on mobile
            document.addEventListener('click', function(e) {
                if (window.innerWidth < 992 && !e.target.closest('.sidebar') && !e.target.closest('#sidebar-toggle')) {
                    sidebar.classList.remove('visible');
                }
            });
        }

        // Navigation Links
        const navLinks = document.querySelectorAll('.nav-link');
        navLinks.forEach(link => {
            link.addEventListener('click', function(e) {
                e.preventDefault();
                const section = this.getAttribute('data-section');
                if (section) {
                    setActiveSection(section);
                }
            });
        });

        // Sub navigation buttons
        const subNavBtns = document.querySelectorAll('.sub-nav-btn');
        subNavBtns.forEach(btn => {
            btn.addEventListener('click', function() {
                const subsection = this.getAttribute('data-subsection');
                if (subsection) {
                    setActiveSubsection(subsection);
                }
            });
        });

        // Table event listeners removed

        // Add setupTableEventListeners to both refresh functions
        const originalRefreshStudentsTable = refreshStudentsTable;
        refreshStudentsTable = function() {
            originalRefreshStudentsTable();
            setupTableEventListeners();
        };

        const originalRefreshLecturersTable = refreshLecturersTable;
        refreshLecturersTable = function() {
            originalRefreshLecturersTable();
            setupTableEventListeners();
        };

        // Sidebar toggle
        if (elements.sidebarToggle) {
            elements.sidebarToggle.addEventListener('click', toggleSidebar);
        }
        
        // Navigation links
        elements.navLinks.forEach(link => {
            link.addEventListener('click', function(e) {
                e.preventDefault();
                const section = this.getAttribute('data-section');
                setActiveSection(section);
            });
        });
        
        // Logout button
        if (elements.logoutBtn) {
            elements.logoutBtn.addEventListener('click', function(e) {
                e.preventDefault();
                showConfirmModal(
                    'Logout Confirmation',
                    'Are you sure you want to logout?',
                    () => {
                        showToast('You have been logged out successfully', 'success');
                        setTimeout(() => {
                            window.location.href = 'login.html';
                        }, 1500);
                    }
                );
            });
        }
        
        // Sub navigation buttons
        elements.subNavBtns.forEach(btn => {
            btn.addEventListener('click', function() {
                const subsection = this.getAttribute('data-subsection');
                setActiveSubsection(subsection);
            });
        });
        
        // Modal buttons
        const newFolderBtn = document.getElementById('new-folder-btn');
        const folderModal = document.getElementById('folder-modal');
        if (newFolderBtn && folderModal) {
            newFolderBtn.addEventListener('click', () => {
                // If we're inside a folder, set it as the parent
                const parentFolderSelect = document.getElementById('parent-folder');
                if (parentFolderSelect && state.currentPath.folderId) {
                    parentFolderSelect.value = state.currentPath.folderId;
                }
                folderModal.showModal();
            });
        }
        
        // File upload functionality removed
        
        // Add Lecturer button - FIXED THIS SECTION
        if (elements.addLecturerBtn) {
            elements.addLecturerBtn.addEventListener('click', function() {
                elements.lecturerModal.showModal();
            });
        }
        
        // Lecturer form submission
        if (elements.lecturerForm) {
            elements.lecturerForm.addEventListener('submit', function(e) {
                e.preventDefault();
                handleLecturerSubmit();
            });
        }
        
        // Close modals
        elements.closeButtons.forEach(btn => {
            btn.addEventListener('click', function() {
                const dialog = this.closest('dialog');
                if (dialog) dialog.close();
            });
        });
        
        // Folder form submission
        if (elements.folderForm) {
            elements.folderForm.addEventListener('submit', handleFolderSubmit);
        }
        
        // Edit folder form submission
        const editFolderForm = document.getElementById('edit-folder-form');
        if (editFolderForm) {
            editFolderForm.addEventListener('submit', handleEditFolderSubmit);
        }
        
        // File upload event listeners removed
        
        // Confirm modal actions
        if (elements.confirmActionBtn) {
            elements.confirmActionBtn.addEventListener('click', confirmAction);
        }
        if (elements.confirmCancelBtn) {
            elements.confirmCancelBtn.addEventListener('click', () => elements.confirmModal.close());
        }
        
        // Profile form
        if (elements.profileForm) {
            elements.profileForm.addEventListener('submit', handleProfileSubmit);
        }
        if (elements.resetProfileBtn) {
            elements.resetProfileBtn.addEventListener('click', resetProfile);
        }
        
        // Change password button
        const changePasswordBtn = document.getElementById('change-password-btn');
        if (changePasswordBtn) {
            changePasswordBtn.addEventListener('click', handlePasswordChange);
        }
        
        // Edit profile button
        const editProfileBtn = document.getElementById('edit-profile-btn');
        if (editProfileBtn) {
            editProfileBtn.addEventListener('click', handleEditProfile);
        }
        
        // Avatar upload
        if (elements.avatarUploadBtn) {
            elements.avatarUploadBtn.addEventListener('click', handleAvatarUpload);
        }
        
    // Notifications
    if (elements.notificationsBtn) {
        elements.notificationsBtn.addEventListener('click', () => setActiveSection('notifications'));
    }
    if (elements.markAllReadBtn) {
        elements.markAllReadBtn.addEventListener('click', markAllAsRead);
    }

    // Send Notification Button
    const sendNotificationBtn = document.getElementById('send-notification-btn');
    if (sendNotificationBtn) {
        sendNotificationBtn.addEventListener('click', handleSendNotification);
    }
    
    // Notification Form
    const notificationForm = document.getElementById('notification-form');
    if (notificationForm) {
        notificationForm.addEventListener('submit', handleNotificationSubmit);
    }

    // Notification Type Change Handler
    function setupNotificationTypeHandler() {
        const typeSelect = document.getElementById('notification-type');
        if (typeSelect) {
            typeSelect.addEventListener('change', function() {
                const groupRecipientsGroup = document.getElementById('group-recipients-group');
                const customRecipientsGroup = document.getElementById('custom-recipients-group');
                
                // Hide both by default
                if (groupRecipientsGroup) groupRecipientsGroup.style.display = 'none';
                if (customRecipientsGroup) customRecipientsGroup.style.display = 'none';
                
                // Show relevant field based on selection
                if (this.value === 'group' && groupRecipientsGroup) {
                    groupRecipientsGroup.style.display = 'block';
                } else if (this.value === 'custom' && customRecipientsGroup) {
                    customRecipientsGroup.style.display = 'block';
                }
            });
        }
    }
    
    // Notification filters
    elements.notificationFilters.forEach(filter => {
        filter.addEventListener('click', function() {
            const filterType = this.getAttribute('data-filter');
            filterNotifications(filterType);
        });
    });        // Folder section change
        if (elements.folderSectionSelect) {
            elements.folderSectionSelect.addEventListener('change', updateParentFolderOptions);
        }
        
        // Modal close when clicking outside
        document.addEventListener('click', function(e) {
            if (e.target.tagName === 'DIALOG') {
                e.target.close();
            }
        });
        
        // STUDENT MANAGEMENT
        // Add Student button
        const addStudentBtn = document.getElementById('add-student-btn');
        const studentModal = document.getElementById('student-modal');
        const studentForm = document.getElementById('student-form');
        if (addStudentBtn && studentModal) {
            addStudentBtn.addEventListener('click', function() {
                studentModal.showModal();
            });
        }
        // Student form submission
        if (studentForm) {
            studentForm.addEventListener('submit', function(e) {
                e.preventDefault();
                handleStudentSubmit();
            });
        }
        // Promote Students button
        const promoteStudentsBtn = document.getElementById('promote-students-btn');
        if (promoteStudentsBtn) {
            promoteStudentsBtn.addEventListener('click', function() {
                promoteStudents();
            });
        }
    }

    // Handle lecturer form submission
    async function handleLecturerSubmit() {
        try {
            // Get form values
            const nameInput = document.getElementById('lecturer-name').value.trim();
            const email = document.getElementById('lecturer-email').value.trim();
            const password = document.getElementById('lecturer-password').value;
            const department = document.getElementById('lecturer-department').value;
            
            // Validate inputs
            if (!nameInput) {
                showToast('Please enter lecturer name', 'error');
                return;
            }
            
            if (!email.match(/.+@staff\.university\.edu$/)) {
                showToast('Please enter a valid staff email address (staff.university.edu)', 'error');
                return;
            }
            
            if (password.length < 8) {
                showToast('Password must be at least 8 characters', 'error');
                return;
            }
            
            if (!department) {
                showToast('Please select a department', 'error');
                return;
            }

            // Get the token from localStorage
            const token = localStorage.getItem('token');
            if (!token) {
                showToast('Authentication required. Please log in again.', 'error');
                window.location.href = 'login.html';
                return;
            }

            // Show loading state
            const submitBtn = document.querySelector('#lecturer-form button[type="submit"]');
            const originalBtnText = submitBtn.innerHTML;
            submitBtn.disabled = true;
            submitBtn.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Creating lecturer...';

            // Prepare request body according to API specification
            const requestBody = {
                name: nameInput,
                email: email,
                password: password,
                role: 'Lecturer',
                department_id: department
            };

            console.log('Sending lecturer registration request:', requestBody);

            // Make API request to register lecturer
            const response = await fetch('https://department-mangement-system-97wj.onrender.com/api/auth/register', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'Authorization': `Bearer ${token}`
                },
                body: JSON.stringify(requestBody)
            });

            const data = await response.json();

            if (!response.ok) {
                throw new Error(data.message || 'Failed to create lecturer');
            }

            // Create lecturer object with response data
            const lecturer = {
                id: data.user?._id || Date.now(),
                firstName,
                lastName,
                email,
                department: data.user?.department_id || department,
                role: 'Lecturer',
                createdAt: data.user?.createdAt || new Date().toISOString()
            };
            
            // Add to state
            if (!state.lecturers) state.lecturers = [];
            state.lecturers.push(lecturer);
            
            // Show success message
            showToast('Lecturer account created successfully! The lecturer can now log in using their email and password.', 'success');
            
            // Close modal and reset form
            elements.lecturerModal.close();
            elements.lecturerForm.reset();
            
            // Refresh lecturers table
            refreshLecturersTable();
            
        } catch (error) {
            console.error('Error creating lecturer:', error);
            showToast(error.message || 'Error creating lecturer. Please try again.', 'error');
        } finally {
            // Reset submit button
            const submitBtn = document.querySelector('#lecturer-form button[type="submit"]');
            submitBtn.disabled = false;
            submitBtn.innerHTML = 'Create Lecturer';
        }
    }

    // Refresh lecturers table
    function refreshLecturersTable() {
        const tableBody = document.querySelector('#lecturers-table tbody');
        if (!tableBody) return;
        
        tableBody.innerHTML = '';
        
        if (!state.lecturers || state.lecturers.length === 0) {
            tableBody.innerHTML = `
                <tr>
                    <td colspan="6" class="text-center">No lecturers found</td>
                </tr>
            `;
            return;
        }
        
        state.lecturers.forEach(lecturer => {
            const row = document.createElement('tr');
            const staffId = `STAFF${String(lecturer.id).padStart(4, '0')}`;
            const departmentName = getDepartmentName(lecturer.department_id || lecturer.department);
            
            row.innerHTML = `
                <td class="text-center">${staffId}</td>
                <td>${lecturer.name}</td>
                <td><a href="mailto:${lecturer.email}" class="text-primary">${lecturer.email}</a></td>
                <td>${departmentName}</td>
                <td class="text-center">
                    <span class="badge badge-primary">Lecturer</span>
                </td>
                <td class="text-center">
                    <button class="btn btn-sm btn-outline edit-lecturer" data-id="${lecturer.id}" title="Edit">
                        <i class="fas fa-edit"></i>
                    </button>
                    <button class="btn btn-sm btn-outline delete-lecturer" data-id="${lecturer.id}" title="Delete">
                        <i class="fas fa-trash"></i>
                    </button>
                    <button class="btn btn-sm btn-outline view-lecturer" data-id="${lecturer.id}" title="View Details">
                        <i class="fas fa-eye"></i>
                    </button>
                </td>
            `;
            tableBody.appendChild(row);
        });
    }
    
    // Helper function to get full department name
    function getDepartmentName(code) {
        const departments = {
            'computer': 'Computer Engineering',
            'food': 'Food Processing Engineering',
            'agriculture': 'Agriculture Engineering',
            'biomedical': 'Biomedical Engineering',
            'materials': 'Materials Engineering'
        };
        return departments[code] || code;
    }
        
        // Add event listeners to edit/delete buttons
        function setupLecturerButtons() {
            document.querySelectorAll('.edit-lecturer').forEach(btn => {
                btn.addEventListener('click', function() {
                    const id = parseInt(this.getAttribute('data-id'));
                    editLecturer(id);
                });
            });
            
            document.querySelectorAll('.delete-lecturer').forEach(btn => {
                btn.addEventListener('click', function() {
                    const id = parseInt(this.getAttribute('data-id'));
                    deleteLecturer(id);
                });
            });
        }
        setupLecturerButtons();
    }

    // Handle logout
    function handleLogout() {
        showConfirmModal(
            'Logout Confirmation',
            'Are you sure you want to logout?',
            () => {
                showToast('You have been logged out successfully', 'success');
                setTimeout(() => {
                    window.location.href = 'login.html';
                }, 1500);
            }
        );
    }

    // Edit lecturer
    async function editLecturer(id) {
        const lecturer = state.lecturers.find(l => (l.id == id || l._id == id));
        if (!lecturer) {
            showToast('Lecturer not found', 'error');
            return;
        }
        
        // Populate form
        const nameInput = document.getElementById('lecturer-name');
        const emailInput = document.getElementById('lecturer-email');
        const departmentSelect = document.getElementById('lecturer-department');
        const passwordField = document.getElementById('lecturer-password');
        
        if (nameInput) nameInput.value = lecturer.name || '';
        if (emailInput) emailInput.value = lecturer.email || '';
        if (departmentSelect) departmentSelect.value = lecturer.department_id || lecturer.department || '';
        
        // Clear password field and make it optional for editing
        if (passwordField) {
            passwordField.value = '';
            passwordField.required = false;
            passwordField.placeholder = 'Leave blank to keep current password';
        }
        
        // Set form to edit mode
        const lecturerForm = document.getElementById('lecturer-form');
        const lecturerModal = document.getElementById('lecturer-modal');
        const modalTitle = document.getElementById('lecturer-modal-title');
        const submitBtn = lecturerForm?.querySelector('button[type="submit"]');
        
        if (lecturerForm) {
            lecturerForm.dataset.editId = id;
            lecturerForm.dataset.editMode = 'true';
        }
        
        if (modalTitle) modalTitle.textContent = 'Edit Lecturer';
        if (submitBtn) submitBtn.innerHTML = '<i class="fas fa-save"></i> Update Lecturer';
        
        if (lecturerModal) lecturerModal.showModal();
    }

    // Delete lecturer
    async function deleteLecturer(id) {
        const lecturer = state.lecturers.find(l => (l.id == id || l._id == id));
        if (!lecturer) {
            showToast('Lecturer not found', 'error');
            return;
        }
        
        showConfirmModal(
            'Delete Lecturer',
            `Are you sure you want to delete lecturer "${lecturer.name}"? This action cannot be undone.`,
            async () => {
                try {
                    // In a real implementation, you'd call the API to delete
                    // For now, we'll just remove from state
                    state.lecturers = state.lecturers.filter(l => l.id != id && l._id != id);
                    showToast(`Lecturer "${lecturer.name}" deleted successfully`, 'success');
                    refreshLecturersTable();
                } catch (error) {
                    console.error('Error deleting lecturer:', error);
                    showToast('Failed to delete lecturer', 'error');
                }
            }
        );
    }

    function viewLecturerDetails(id) {
        const lecturer = state.lecturers.find(l => (l.id == id || l._id == id));
        if (!lecturer) {
            showToast('Lecturer not found', 'error');
            return;
        }
        
        // Create and show lecturer details modal
        const detailsModal = document.createElement('dialog');
        detailsModal.className = 'modal';
        detailsModal.innerHTML = `
            <div class="modal-content">
                <button class="close" aria-label="Close dialog">&times;</button>
                <div class="form-container">
                    <div class="form-header">
                        <h3>Lecturer Details</h3>
                        <p>Complete information for ${lecturer.name}</p>
                    </div>
                    <div class="details-content">
                        <div class="detail-item">
                            <label>Staff ID:</label>
                            <span>STAFF${String(lecturer._id || lecturer.id).slice(-4)}</span>
                        </div>
                        <div class="detail-item">
                            <label>Name:</label>
                            <span>${lecturer.name || 'N/A'}</span>
                        </div>
                        <div class="detail-item">
                            <label>Email:</label>
                            <span><a href="mailto:${lecturer.email}">${lecturer.email || 'N/A'}</a></span>
                        </div>
                        <div class="detail-item">
                            <label>Department:</label>
                            <span>${getDepartmentName(lecturer.department_id || lecturer.department)}</span>
                        </div>
                        <div class="detail-item">
                            <label>Role:</label>
                            <span class="badge badge-primary">Lecturer</span>
                        </div>
                        <div class="detail-item">
                            <label>Created:</label>
                            <span>${lecturer.createdAt ? new Date(lecturer.createdAt).toLocaleDateString() : 'N/A'}</span>
                        </div>
                    </div>
                    <div class="form-actions">
                        <button type="button" class="btn btn-outline close-details">Close</button>
                        <button type="button" class="btn btn-primary edit-from-details" data-id="${id}">
                            <i class="fas fa-edit"></i> Edit Lecturer
                        </button>
                    </div>
                </div>
            </div>
        `;
        
        document.body.appendChild(detailsModal);
        detailsModal.showModal();
        
        // Event listeners for the modal
        detailsModal.querySelector('.close').addEventListener('click', () => {
            detailsModal.close();
            document.body.removeChild(detailsModal);
        });
        
        detailsModal.querySelector('.close-details').addEventListener('click', () => {
            detailsModal.close();
            document.body.removeChild(detailsModal);
        });
        
        detailsModal.querySelector('.edit-from-details').addEventListener('click', () => {
            detailsModal.close();
            document.body.removeChild(detailsModal);
            editLecturer(id);
        });
    }

    // STUDENT MANAGEMENT
    // Add Student button
    const addStudentBtn = document.getElementById('add-student-btn');
    const studentModal = document.getElementById('student-modal');
    const studentForm = document.getElementById('student-form');
    if (addStudentBtn && studentModal) {
        addStudentBtn.addEventListener('click', function() {
            studentModal.showModal();
        });
    }
    // Student form submission
    if (studentForm) {
        studentForm.addEventListener('submit', function(e) {
            e.preventDefault();
            handleStudentSubmit();
        });
    }
    // Promote Students button
    const promoteStudentsBtn = document.getElementById('promote-students-btn');
    if (promoteStudentsBtn) {
        promoteStudentsBtn.addEventListener('click', function() {
            promoteStudents();
        });
    }

    async function handleStudentSubmit(e) {
        try {
            if (e) e.preventDefault();

            const name = document.getElementById('student-name').value.trim();
            const email = document.getElementById('student-email').value.trim();
            const password = document.getElementById('student-password').value;
            const department_id = document.getElementById('student-department').value;
            const studentId = document.getElementById('student-id').value.trim();
            const level = document.getElementById('student-level').value;
            
            // Validation
            if (!name) {
                showToast('Please enter student name', 'error');
                return;
            }
            
            if (!email.match(/.+@ug\.edu\.gh$/)) {
                showToast('Please enter a valid UG email address (@ug.edu.gh)', 'error');
                return;
            }
            
            if (password.length < 8) {
                showToast('Password must be at least 8 characters', 'error');
                return;
            }
            
            if (!department_id) {
                showToast('Please select a department', 'error');
                return;
            }

            if (!studentId) {
                showToast('Please enter a student ID', 'error');
                return;
            }

            if (!level) {
                showToast('Please select a level', 'error');
                return;
            }

            // Get the token from localStorage
            const token = localStorage.getItem('token');
            if (!token) {
                showToast('Authentication required. Please log in again.', 'error');
                window.location.href = 'login.html';
                return;
            }

            // Show loading state
            const submitBtn = document.querySelector('#student-form button[type="submit"]');
            const originalBtnText = submitBtn.innerHTML;
            submitBtn.disabled = true;
            submitBtn.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Creating student...';

            // Prepare request body according to API specification
            const requestBody = {
                name,
                email,
                password,
                role: 'Student',
                department_id,
                studentId,
                level
            };

            // Log the request data for debugging
            console.log('Sending student registration request:', requestBody);

            // Make API request to register student
            const response = await fetch('https://department-mangement-system-97wj.onrender.com/api/auth/register', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'Authorization': `Bearer ${token}`
                },
                body: JSON.stringify(requestBody)
            });

            const data = await response.json();

            if (!response.ok) {
                throw new Error(data.message || 'Failed to create student');
            }

            // Create student object with response data
            const student = {
                id: data.user?._id || Date.now(),
                name: data.user?.name || name,
                email: data.user?.email || email,
                department_id: data.user?.department_id || department_id,
                studentId: data.user?.studentId || studentId,
                level: data.user?.level || level,
                role: data.user?.role || 'Student',
                createdAt: data.user?.createdAt || new Date().toISOString()
            };
            
            // Add to state
            if (!state.students) state.students = [];
            state.students.push(student);
            
            // Show success message
            showToast('Student account created successfully! The student can now log in using their email and password.', 'success');
            
            // Close modal and reset form
            const studentModal = document.getElementById('student-modal');
            const studentForm = document.getElementById('student-form');
            if (studentModal) studentModal.close();
            if (studentForm) studentForm.reset();
            
            // Refresh students table
            refreshStudentsTable();
            
        } catch (error) {
            console.error('Error creating student:', error);
            showToast(error.message || 'Error creating student. Please try again.', 'error');
        } finally {
            // Reset submit button
            const submitBtn = document.querySelector('#student-form button[type="submit"]');
            submitBtn.disabled = false;
            submitBtn.innerHTML = '<i class="fas fa-save"></i> Create Student';
        }
    }

    function promoteStudents() {
        // Show confirmation dialog before promoting
        showConfirmModal(
            'Promote Students',
            'Are you sure you want to promote eligible students? This will:\n\n' +
            '• Move Level 100 students to Level 200\n' +
            '• Move Level 200 students to Level 300\n' +
            '• Move Level 300 students to Level 400\n' +
            '• Mark Level 400 students as "Final Year Completed"\n\n' +
            'Note: Level 400 students will need individual verification for graduation status.',
            () => {
                let promotionCount = {
                    '100': 0,
                    '200': 0,
                    '300': 0,
                    '400': 0
                };

                state.students.forEach(student => {
                    switch(student.level) {
                        case '100':
                            student.level = '200';
                            promotionCount['100']++;
                            break;
                        case '200':
                            student.level = '300';
                            promotionCount['200']++;
                            break;
                        case '300':
                            student.level = '400';
                            promotionCount['300']++;
                            break;
                        case '400':
                            student.level = 'Final Year Completed';
                            promotionCount['400']++;
                            break;
                    }
                });

                const totalPromoted = Object.values(promotionCount).reduce((a, b) => a + b, 0);
                
                if (totalPromoted > 0) {
                    const summary = [
                        `Total students promoted: ${totalPromoted}`,
                        `• Level 100 → 200: ${promotionCount['100']} students`,
                        `• Level 200 → 300: ${promotionCount['200']} students`,
                        `• Level 300 → 400: ${promotionCount['300']} students`,
                        `• Level 400 → Final Year Completed: ${promotionCount['400']} students`
                    ].join('\n');

                    showToast(summary, 'success', 8000); // Show for 8 seconds due to longer message
                } else {
                    showToast('No eligible students found for promotion', 'info');
                }
                
                refreshStudentsTable();
            }
        );
    }

    function refreshNotificationsList() {
        const notificationsList = document.getElementById('notifications-list');
        if (!notificationsList) return;

        // Clear current notifications
        notificationsList.innerHTML = '';

        if (state.notifications.length === 0) {
            notificationsList.innerHTML = `
                <div class="notification-item">
                    <div class="empty-state">
                        <i class="fas fa-bell-slash"></i>
                        <h3>No notifications</h3>
                        <p>When you send or receive notifications, they will appear here.</p>
                    </div>
                </div>
            `;
            return;
        }

        // Sort notifications by date (newest first)
        const sortedNotifications = [...state.notifications].sort((a, b) => 
            new Date(b.date) - new Date(a.date)
        );

        sortedNotifications.forEach(notification => {
            const notificationEl = document.createElement('div');
            notificationEl.className = `notification-item ${notification.read ? '' : 'unread'}`;
            
            const priorityClass = {
                urgent: 'text-danger',
                important: 'text-warning',
                normal: 'text-primary'
            }[notification.priority] || 'text-primary';

            const recipientsText = Array.isArray(notification.recipients) ? 
                notification.recipients.join(', ') : 
                notification.recipients;

            notificationEl.innerHTML = `
                <div class="notification-icon ${priorityClass}">
                    <i class="fas fa-${notification.priority === 'urgent' ? 'exclamation-circle' : 'bell'}"></i>
                </div>
                <div class="notification-content">
                    <h4 class="notification-title">
                        ${notification.title}
                        ${notification.priority === 'urgent' ? '<span class="badge badge-danger">Urgent</span>' : ''}
                        ${notification.priority === 'important' ? '<span class="badge badge-warning">Important</span>' : ''}
                    </h4>
                    <p class="notification-message">${notification.message}</p>
                    <div class="notification-meta">
                        <span><i class="fas fa-user"></i> From: ${notification.sender}</span>
                        <span><i class="fas fa-users"></i> To: ${recipientsText}</span>
                        <span><i class="fas fa-clock"></i> ${formatDate(notification.date)}</span>
                        ${notification.attachment ? 
                            `<span><i class="fas fa-paperclip"></i> ${notification.attachment}</span>` : 
                            ''}
                    </div>
                </div>
                <div class="notification-actions">
                    <button class="btn btn-sm btn-outline mark-read" title="${notification.read ? 'Mark as unread' : 'Mark as read'}" data-id="${notification.id}">
                        <i class="fas ${notification.read ? 'fa-envelope' : 'fa-envelope-open'}"></i>
                    </button>
                    <button class="btn btn-sm btn-outline delete-notification" title="Delete" data-id="${notification.id}">
                        <i class="fas fa-trash"></i>
                    </button>
                </div>
            `;

            // Add event listeners
            const markReadBtn = notificationEl.querySelector('.mark-read');
            if (markReadBtn) {
                markReadBtn.addEventListener('click', () => {
                    const id = parseInt(markReadBtn.getAttribute('data-id'));
                    toggleNotificationRead(id);
                });
            }

            const deleteBtn = notificationEl.querySelector('.delete-notification');
            if (deleteBtn) {
                deleteBtn.addEventListener('click', () => {
                    const id = parseInt(deleteBtn.getAttribute('data-id'));
                    deleteNotification(id);
                });
            }

            notificationsList.appendChild(notificationEl);
        });
    }

    function toggleNotificationRead(id) {
        const notification = state.notifications.find(n => n.id === id);
        if (notification) {
            notification.read = !notification.read;
            refreshNotificationsList();
            showToast(`Notification marked as ${notification.read ? 'read' : 'unread'}`, 'success');
        }
    }

    function deleteNotification(id) {
        showConfirmModal(
            'Delete Notification',
            'Are you sure you want to delete this notification?',
            () => {
                state.notifications = state.notifications.filter(n => n.id !== id);
                refreshNotificationsList();
                showToast('Notification deleted successfully', 'success');
            }
        );
    }
    
    // Helper function to generate level badge HTML
    function getLevelBadge(level) {
        let badgeClass = 'badge ';
        switch(level) {
            case '100':
                badgeClass += 'badge-primary';
                break;
            case '200':
                badgeClass += 'badge-info';
                break;
            case '300':
                badgeClass += 'badge-warning';
                break;
            case '400':
                badgeClass += 'badge-success';
                break;
            case 'Final Year Completed':
                badgeClass += 'badge-secondary';
                break;
            default:
                badgeClass += 'badge-secondary';
        }
        return `<span class="${badgeClass}">${level}</span>`;
    }

    // Show subfolder modal for a specific folder
    function showSubfolderModal(parentFolderId, parentFolderName, section) {
        const subfolderModal = document.getElementById('subfolder-modal');
        const parentFolderIdInput = document.getElementById('parent-folder-id');
        const parentFolderNameInput = document.getElementById('parent-folder-name');
        const subfolderSectionInput = document.getElementById('subfolder-section');
        const subfolderNameInput = document.getElementById('subfolder-name');

        if (subfolderModal && parentFolderIdInput && parentFolderNameInput && subfolderSectionInput) {
            // Set the parent folder information
            parentFolderIdInput.value = parentFolderId;
            parentFolderNameInput.value = parentFolderName;
            subfolderSectionInput.value = section;
            
            // Clear any previous subfolder name
            if (subfolderNameInput) {
                subfolderNameInput.value = '';
            }

            // Show the modal
            subfolderModal.showModal();
        }
    }

    // Handle main folder creation
    async function handleFolderSubmit(e) {
        e.preventDefault();
        const folderNameInput = document.getElementById('folder-name');
        const folderSectionSelect = document.getElementById('folder-section');
        
        // Get values
        const name = folderNameInput ? folderNameInput.value.trim() : '';
        const section = folderSectionSelect ? folderSectionSelect.value : 'pending';
        
        // Get submit button reference early
        const submitBtn = e.target.querySelector('button[type="submit"]');
        
        try {
            // Validate folder name
            if (!name) {
                showToast('Please enter a folder name', 'error');
                return;
            }

            // Show loading state
            if (submitBtn) {
                submitBtn.disabled = true;
                submitBtn.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Creating folder...';
            }

            // Get the token and user data from localStorage
            const token = localStorage.getItem('token');
            const userData = localStorage.getItem('userData');
            
            if (!token) {
                showToast('Authentication required. Please log in again.', 'error');
                window.location.href = 'login.html';
                return;
            }

            // Parse user data
            let user;
            try {
                user = JSON.parse(userData);
            } catch (e) {
                console.error('Error parsing user data:', e);
                showToast('Session error. Please log in again.', 'error');
                window.location.href = 'login.html';
                return;
            }

            // Basic validation for folder name
            if (!name || name.length < 1) {
                throw new Error('Folder name is required');
            }

            // Simple validation for restricted characters
            if (name.includes('/') || name.includes('\\')) {
                throw new Error('Folder name cannot contain forward or backward slashes');
            }

            // Prepare request body according to API requirements
            const requestBody = {
                name: name,
                section: section,
                status: "Pending",
                role: "Admin"
            };

            console.log('Creating folder with data:', requestBody);

            // Make API request to create folder
            const response = await fetch(`${baseURL}/api/admin/folders`, {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'Authorization': `Bearer ${token}`
                },
                body: JSON.stringify(requestBody)
            });

            const data = await response.json();
            console.log('API Response:', data);

            if (!response.ok) {
                console.error('Error creating folder:', response.status, data);
                throw new Error(data.message || 'Failed to create folder');
            }

            // Create new folder object with API response data
            const newFolder = {
                id: data.data._id,
                name: data.data.name,
                date: data.data.createdAt,
                createdBy: data.data.owner_id,
                section: section,
                status: data.data.status
            };
            
            // Add the new folder to the state
            if (!state.folders[section]) {
                state.folders[section] = [];
            }
            state.folders[section].push(newFolder);
            state.files[newFolder.id] = []; // Initialize files array for the new folder
            
            // Update folder options in file modal
            const fileFolderSelect = document.getElementById('file-folder');
            if (fileFolderSelect) {
                const option = document.createElement('option');
                option.value = data._id;
                option.textContent = name;
                fileFolderSelect.appendChild(option);
            }
            
            // Close modal and reset form
            const folderModal = document.getElementById('folder-modal');
            const folderForm = document.getElementById('folder-form');
            if (folderModal) folderModal.close();
            if (folderForm) folderForm.reset();
            
            // Show success message
            showToast(data.message || `Folder "${name}" created successfully`, 'success');
            
            // Refresh the current view
            loadFoldersView(section);
            
        } catch (error) {
            console.error('Error creating folder:', error);
            showToast(error.message || 'Error creating folder. Please try again.', 'error');
        } finally {
            // Reset submit button
            if (submitBtn) {
                submitBtn.disabled = false;
                submitBtn.innerHTML = '<i class="fas fa-folder-plus"></i> Create Folder';
            }
        }
    }

    // Handle subfolder creation
    async function handleSubfolderSubmit(e) {
        e.preventDefault();
        const subfolderNameInput = document.getElementById('subfolder-name');
        const parentFolderIdInput = document.getElementById('parent-folder-id');
        const subfolderSectionInput = document.getElementById('subfolder-section');
        
        // Get values
        const name = subfolderNameInput ? subfolderNameInput.value.trim() : '';
        const parentFolderId = parentFolderIdInput ? parentFolderIdInput.value : '';
        const section = subfolderSectionInput ? subfolderSectionInput.value : '';
        
        // Validate inputs
        if (!name) {
            showToast('Please enter a subfolder name', 'error');
            return;
        }
        
        if (!parentFolderId) {
            showToast('Parent folder not specified', 'error');
            return;
        }

        // Show loading state
        const submitBtn = e.target.querySelector('button[type="submit"]');
        if (submitBtn) {
            submitBtn.disabled = true;
            submitBtn.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Creating subfolder...';
        }

        try {
            // Get the token from localStorage
            const token = localStorage.getItem('token');
            if (!token) {
                showToast('Authentication required. Please log in again.', 'error');
                window.location.href = 'login.html';
                return;
            }

            console.log('Debug - Token:', token);  // Debug log

            // Get user data from localStorage
            const userData = localStorage.getItem('userData');
            console.log('Debug - UserData:', userData);  // Debug log
            
            let user;
            try {
                user = userData ? JSON.parse(userData) : null;
                console.log('Debug - Parsed User:', user);  // Debug log
            } catch (e) {
                console.error('Debug - Error parsing user data:', e);
            }
            
            if (!user) {
                throw new Error('User data not found. Please log in again.');
            }

            console.log('Debug - User Role:', user.role);  // Debug log
            
            if (!user.role || user.role.toLowerCase() !== 'admin') {
                throw new Error('Access denied. Admin privileges required.');
            }

            // Log the request details
            const requestHeaders = {
                'Content-Type': 'application/json',
                'Authorization': `Bearer ${token}`,
                'X-User-Role': 'Admin'  // Match the exact case from the server
            };
            console.log('Debug - Request Headers:', requestHeaders);

            // Prepare request body
            const requestBody = {
                name: name,
                parent_id: parentFolderId,
                section: section,
                role: 'Admin'  // Match the case with user role
            };
            
            console.log('Debug - Request Body:', requestBody);
            console.log('Debug - Request Headers:', requestHeaders);

            // Make API request to create subfolder
            const response = await fetch('https://department-mangement-system-97wj.onrender.com/api/admin/content/folders', {
                method: 'POST',
                headers: requestHeaders,
                body: JSON.stringify(requestBody)
            });

            console.log('Debug - Response Status:', response.status);
            console.log('Debug - Response Status Text:', response.statusText);

            const data = await response.json();
            console.log('Debug - Response Data:', data);

            if (!response.ok) {
                const errorMessage = data.message || 'Failed to create subfolder';
                console.log('Debug - Error Details:', {
                    status: response.status,
                    message: errorMessage,
                    data: data
                });

                // Check for specific error conditions
                if (response.status === 401 || response.status === 403) {
                    throw new Error(`Access denied. Server response: ${errorMessage}`);
                } else if (response.status === 400) {
                    throw new Error(`Bad request: ${errorMessage}`);
                } else {
                    throw new Error(`Server error (${response.status}): ${errorMessage}`);
                }
            }

            // Create new subfolder object
            const newSubfolder = {
                id: data.folder._id,
                name: data.folder.name,
                date: data.folder.createdAt,
                createdBy: 'Admin',
                section: section,
                parent_id: parentFolderId,
                status: data.folder.status
            };

            // Add to state
            if (!state.subFolders[parentFolderId]) {
                state.subFolders[parentFolderId] = [];
            }
            state.subFolders[parentFolderId].push(newSubfolder);
            
            // Initialize files array for new subfolder
            state.files[newSubfolder.id] = [];

            // Show success message
            showToast('Subfolder created successfully', 'success');

            // Close modal and reset form
            const subfolderModal = document.getElementById('subfolder-modal');
            const subfolderForm = document.getElementById('subfolder-form');
            if (subfolderModal) subfolderModal.close();
            if (subfolderForm) subfolderForm.reset();

            // Refresh the folder view
            loadFoldersView(section);

        } catch (error) {
            console.error('Error creating subfolder:', error);
            showToast(error.message || 'Error creating subfolder. Please try again.', 'error');
        } finally {
            // Reset submit button
            const submitBtn = e.target.querySelector('button[type="submit"]');
            if (submitBtn) {
                submitBtn.disabled = false;
                submitBtn.innerHTML = '<i class="fas fa-folder-plus"></i> Create Subfolder';
            }
        }
    }

    // File upload functions removed

    function confirmAction() {
        console.log('confirmAction called, callback:', this.confirmCallback); // Debug log
        if (this.confirmCallback) {
            console.log('Executing confirm callback'); // Debug log
            this.confirmCallback();
        }
        const confirmModal = document.getElementById('confirm-modal');
        if (confirmModal) {
            confirmModal.close();
        }
    }

    // Profile Management Functions
    async function loadUserProfile() {
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                console.log('No authentication token found');
                return null;
            }

            console.log('Loading user profile from API...');
            const response = await fetch(`${baseURL}/api/auth/profile`, {
                method: 'GET',
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                }
            });

            if (!response.ok) {
                throw new Error(`Failed to load profile: ${response.status}`);
            }

            const profileData = await response.json();
            console.log('Profile loaded successfully from API');
            populateProfileForm(profileData);
            return profileData;
        } catch (error) {
            // For any error, try to load from storage without showing error messages
            console.log('API call failed, using stored user data as fallback');
            return loadProfileFromStorage();
        }
    }

    function loadProfileFromStorage() {
        const userData = localStorage.getItem('userData');
        if (userData) {
            try {
                const fallbackData = JSON.parse(userData);
                populateProfileForm(fallbackData);
                console.log('Profile loaded from stored user data');
                return fallbackData;
            } catch (e) {
                console.error('Error parsing stored user data:', e);
            }
        }
        console.log('No stored user data available');
        return null;
    }

    function populateProfileForm(profileData) {
        if (!profileData) {
            console.log('No profile data to populate');
            return;
        }

        // Get user data from the response
        const { user } = profileData;
        if (!user) {
            console.error('No user data found in profile response');
            return;
        }

        // Extract user information
        const name = user.name || 'Administrator';
        const email = user.email || 'admin@university.edu.gh';
        const role = user.role || 'Administrator';
        const status = user.status || 'Active';
        const lastLogin = user.lastLogin ? new Date(user.lastLogin).toLocaleString() : 'Never';
        const accountCreated = user.createdAt ? new Date(user.createdAt).toLocaleString() : 'Unknown';

        // Update profile display elements
        const displayName = document.getElementById('display-name');
        const displayEmail = document.getElementById('display-email');
        const displayRole = document.getElementById('display-role');
        const displayStatus = document.getElementById('display-status');
        const displayLastLogin = document.getElementById('display-last-login');
        const displayCreated = document.getElementById('display-created');
        
        // Update profile header
        const profileDisplayName = document.getElementById('profile-display-name');
        const profileDisplayRole = document.getElementById('profile-display-role');

        // Update all profile information
        if (displayName) displayName.textContent = name;
        if (displayEmail) displayEmail.textContent = email;
        if (displayRole) displayRole.textContent = role;
        if (displayStatus) displayStatus.textContent = status;
        if (displayLastLogin) displayLastLogin.textContent = lastLogin;
        if (displayCreated) displayCreated.textContent = accountCreated;
        
        // Update header display
        if (profileDisplayName) profileDisplayName.textContent = name;
        if (profileDisplayRole) profileDisplayRole.textContent = role;

        // Store original data for comparison
        state.originalProfileData = {
            name: name,
            email: email,
            role: role
        };

        console.log('Profile display populated successfully');
    }

    async function saveProfile() {
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                showToast('Authentication required', 'error');
                return;
            }

            // Get form data
            const formData = {
                name: document.getElementById('profile-name')?.value,
                email: document.getElementById('profile-email')?.value,
                phone: document.getElementById('profile-phone')?.value,
                department: document.getElementById('profile-department')?.value
            };

            // Check if anything changed
            if (state.originalProfileData && JSON.stringify(formData) === JSON.stringify({
                name: state.originalProfileData.name,
                email: state.originalProfileData.email,
                phone: state.originalProfileData.phone,
                department: state.originalProfileData.department
            })) {
                showToast('No changes to save', 'info');
                return;
            }

            console.log('Saving profile changes...');
            const response = await fetch('/api/auth/profile', {
                method: 'PUT',
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify(formData)
            });

            if (response.status === 404) {
                // API endpoint not available, save to localStorage as fallback
                console.warn('Profile update endpoint not found. Saving to local storage.');
                const userData = localStorage.getItem('userData');
                if (userData) {
                    try {
                        const existingData = JSON.parse(userData);
                        const updatedData = { ...existingData, ...formData };
                        localStorage.setItem('userData', JSON.stringify(updatedData));
                        state.originalProfileData = { ...formData };
                        showToast('Profile updated locally (API not available)', 'warning');
                        return formData;
                    } catch (e) {
                        console.error('Error updating local user data:', e);
                        showToast('Failed to save profile changes', 'error');
                        return;
                    }
                }
            }

            if (!response.ok) {
                throw new Error(`Failed to update profile: ${response.status}`);
            }

            const updatedProfile = await response.json();
            showToast('Profile updated successfully', 'success');
            
            // Update stored data
            state.originalProfileData = { ...updatedProfile };
            
            return updatedProfile;
        } catch (error) {
            console.error('Error saving profile:', error);
            
            // Handle network errors by saving locally
            if (error.message.includes('Failed to fetch')) {
                console.log('Network error, saving profile locally');
                const formData = {
                    name: document.getElementById('profile-name')?.value,
                    email: document.getElementById('profile-email')?.value,
                    phone: document.getElementById('profile-phone')?.value,
                    department: document.getElementById('profile-department')?.value
                };
                
                const userData = localStorage.getItem('userData');
                if (userData) {
                    try {
                        const existingData = JSON.parse(userData);
                        const updatedData = { ...existingData, ...formData };
                        localStorage.setItem('userData', JSON.stringify(updatedData));
                        state.originalProfileData = { ...formData };
                        showToast('Profile saved locally (network unavailable)', 'warning');
                        return formData;
                    } catch (e) {
                        console.error('Error updating local user data:', e);
                    }
                }
            }
            
            showToast('Failed to save profile: ' + error.message, 'error');
            throw error;
        }
    }

    async function changePassword(currentPassword, newPassword) {
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            console.log('Attempting to change password...');
            const response = await fetch('/api/auth/change-password', {
                method: 'PUT',
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify({
                    currentPassword,
                    newPassword
                })
            });

            if (response.status === 404) {
                throw new Error('Password change functionality is not available at this time. Please contact your system administrator.');
            }

            if (!response.ok) {
                const errorData = await response.json().catch(() => ({}));
                throw new Error(errorData.message || `Failed to change password: ${response.status}`);
            }

            const result = await response.json();
            showToast('Password changed successfully', 'success');
            return result;
        } catch (error) {
            console.error('Error changing password:', error);
            
            if (error.message.includes('Failed to fetch')) {
                showToast('Network error: Unable to change password. Please try again later.', 'error');
            } else {
                showToast('Failed to change password: ' + error.message, 'error');
            }
            throw error;
        }
    }

    function handlePasswordChange() {
        // Create password change modal
        const passwordModal = document.createElement('dialog');
        passwordModal.className = 'modal';
        passwordModal.innerHTML = `
            <div class="modal-content">
                <button class="close" aria-label="Close dialog">&times;</button>
                <div class="form-container">
                    <div class="form-header">
                        <h3>Change Password</h3>
                        <p>Update your account password</p>
                    </div>
                    <form id="change-password-form">
                        <div class="form-group">
                            <label for="current-password">Current Password</label>
                            <input type="password" id="current-password" required>
                        </div>
                        <div class="form-group">
                            <label for="new-password">New Password</label>
                            <input type="password" id="new-password" required minlength="8">
                        </div>
                        <div class="form-group">
                            <label for="confirm-password">Confirm New Password</label>
                            <input type="password" id="confirm-password" required minlength="8">
                        </div>
                        <div class="form-actions">
                            <button type="button" class="btn btn-outline cancel-password">Cancel</button>
                            <button type="submit" class="btn btn-primary">
                                <i class="fas fa-key"></i> Change Password
                            </button>
                        </div>
                    </form>
                </div>
            </div>
        `;
        
        document.body.appendChild(passwordModal);
        passwordModal.showModal();
        
        // Event listeners for the modal
        passwordModal.querySelector('.close').addEventListener('click', () => {
            passwordModal.close();
            document.body.removeChild(passwordModal);
        });
        
        passwordModal.querySelector('.cancel-password').addEventListener('click', () => {
            passwordModal.close();
            document.body.removeChild(passwordModal);
        });
        
        passwordModal.querySelector('#change-password-form').addEventListener('submit', async (e) => {
            e.preventDefault();
            
            const currentPassword = document.getElementById('current-password').value;
            const newPassword = document.getElementById('new-password').value;
            const confirmPassword = document.getElementById('confirm-password').value;
            
            // Validate passwords match
            if (newPassword !== confirmPassword) {
                showToast('New passwords do not match', 'error');
                return;
            }
            
            // Validate password strength
            if (newPassword.length < 8) {
                showToast('New password must be at least 8 characters long', 'error');
                return;
            }
            
            try {
                await changePassword(currentPassword, newPassword);
                passwordModal.close();
                document.body.removeChild(passwordModal);
            } catch (error) {
                // Error handling is done in changePassword function
            }
        });
    }

    function handleProfileSubmit(e) {
        e.preventDefault();
        saveProfile();
    }

    function resetProfile(e) {
        e.preventDefault();
        if (elements.profileForm) {
            elements.profileForm.reset();
            // Reload original data
            if (state.originalProfileData) {
                populateProfileForm(state.originalProfileData);
            }
            showToast('Profile form reset', 'info');
        }
    }

    function handleAvatarUpload(e) {
        e.preventDefault();
        showToast('Avatar upload functionality would be implemented here', 'info');
    }

    function handleEditProfile() {
        // Create edit profile modal
        const editModal = document.createElement('dialog');
        editModal.className = 'modal';
        editModal.innerHTML = `
            <div class="modal-content">
                <button class="close" aria-label="Close dialog">&times;</button>
                <div class="form-container">
                    <div class="form-header">
                        <h3>Edit Profile</h3>
                        <p>Update your profile information</p>
                    </div>
                    <form id="edit-profile-form">
                        <div class="form-grid">
                            <div class="form-group">
                                <label for="edit-name">Full Name</label>
                                <input type="text" id="edit-name" class="form-control" required>
                            </div>
                            <div class="form-group">
                                <label for="edit-email">Email</label>
                                <input type="email" id="edit-email" class="form-control" required>
                            </div>
                            <div class="form-group">
                                <label for="edit-role">Role</label>
                                <input type="text" id="edit-role" class="form-control" readonly>
                            </div>
                        </div>
                        <div class="form-actions">
                            <button type="button" class="btn btn-outline cancel-edit">Cancel</button>
                            <button type="submit" class="btn btn-primary">
                                <i class="fas fa-save"></i> Save Changes
                            </button>
                        </div>
                    </form>
                </div>
            </div>
        `;
        
        document.body.appendChild(editModal);
        
        // Populate form with current data
        const currentData = state.originalProfileData || {};
        const editName = editModal.querySelector('#edit-name');
        const editEmail = editModal.querySelector('#edit-email');
        const editRole = editModal.querySelector('#edit-role');
        
        if (editName) editName.value = currentData.name || '';
        if (editEmail) editEmail.value = currentData.email || '';
        if (editRole) editRole.value = currentData.role || 'Administrator';
        
        // Show modal
        editModal.showModal();
        
        // Close button
        const closeBtn = editModal.querySelector('.close');
        const cancelBtn = editModal.querySelector('.cancel-edit');
        
        function closeModal() {
            editModal.close();
            document.body.removeChild(editModal);
        }
        
        closeBtn.addEventListener('click', closeModal);
        cancelBtn.addEventListener('click', closeModal);
        
        // Handle form submission
        const form = editModal.querySelector('#edit-profile-form');
        form.addEventListener('submit', async (e) => {
            e.preventDefault();
            
            try {
                const updatedData = {
                    name: editName.value,
                    email: editEmail.value,
                    role: editRole.value
                };
                
                // Update the display
                populateProfileForm(updatedData);
                
                // Update stored data
                state.originalProfileData = updatedData;
                
                showToast('Profile updated successfully', 'success');
                closeModal();
            } catch (error) {
                showToast('Failed to update profile: ' + error.message, 'error');
            }
        });
    }

    function markAllAsRead() {
        showToast('All notifications marked as read', 'success');
    }

    function filterNotifications(filterType) {
        showToast(`Filtering notifications by: ${filterType}`, 'info');
    }

    // Send Notification Button Handler
    function handleSendNotification() {
        const notificationModal = document.getElementById('notification-modal');
        const notificationType = document.getElementById('notification-type');
        const groupRecipientsGroup = document.getElementById('group-recipients-group');
        const customRecipientsGroup = document.getElementById('custom-recipients-group');

        // Reset form and hidden fields
        if (notificationType) notificationType.value = '';
        if (groupRecipientsGroup) groupRecipientsGroup.style.display = 'none';
        if (customRecipientsGroup) customRecipientsGroup.style.display = 'none';
        document.getElementById('notification-form').reset();

        // Show modal
        if (notificationModal) {
            notificationModal.showModal();
        } else {
            showToast('Error: Notification modal not found', 'error');
        }
    }

    // Notification Form Submit Handler
    async function handleNotificationSubmit(e) {
        e.preventDefault();
        
        try {
            // Get form elements
            const titleInput = document.getElementById('notification-title');
            const messageInput = document.getElementById('notification-message');
            const typeSelect = document.getElementById('notification-type');
            const prioritySelect = document.getElementById('notification-priority');
            const attachmentInput = document.getElementById('notification-attachment');

            // Get values
            const title = titleInput ? titleInput.value.trim() : '';
            const message = messageInput ? messageInput.value.trim() : '';
            const type = typeSelect ? typeSelect.value : '';
            const priority = prioritySelect ? prioritySelect.value : 'normal';
            const attachment = attachmentInput ? attachmentInput.files[0] : null;
            
            // Validation
            if (!title || !message || !type) {
                showToast('Please fill in all required fields', 'error');
                return;
            }
            
            // Show loading state
            const submitBtn = e.target.querySelector('button[type="submit"]');
            if (submitBtn) {
                submitBtn.disabled = true;
                submitBtn.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Sending...';
            }
            
            // Determine if this is a bulk notification or specific recipients
            let result;
            
            // Map notification types to valid API values
            const notificationTypes = {
                'announcement': 'announcement',
                'Student': 'announcement',
                'Lecturer': 'announcement',
                'group': 'announcement',
                'custom': 'announcement'
            };

            // Map priority values to valid API values
            const priorityMap = {
                'low': 'low',
                'medium': 'medium',
                'high': 'high'
            };

            if (type === 'announcement' || type === 'Student' || type === 'Lecturer') {
                // Use bulk notification API for general groups
                const criteria = { role: type === 'announcement' ? 'All' : type };
                result = await sendAdminBulkNotification({
                    criteria,
                    title,
                    message,
                    type: notificationTypes[type] || 'announcement',
                    priority: priorityMap[priority] || 'medium'
                });
            } else if (type === 'group') {
                // Handle group notifications as bulk with specific criteria
                const groupRecipients = document.getElementById('group-recipients');
                const groupId = groupRecipients ? groupRecipients.value : '';
                if (!groupId) {
                    showToast('Please select a group', 'error');
                    return;
                }
                
                let criteria = {};
                if (groupId.startsWith('level')) {
                    const level = groupId.replace('level', '');
                    criteria = { role: 'Student', level };
                } else {
                    criteria = { department_id: groupId };
                }
                
                result = await sendAdminBulkNotification({
                    criteria,
                    title,
                    message,
                    type: notificationTypes[type] || 'announcement',
                    priority: priorityMap[priority] || 'medium'
                });
            } else if (type === 'custom') {
                // Handle custom recipients with specific notification API
                const customRecipients = document.getElementById('custom-recipients');
                const recipientsValue = customRecipients ? customRecipients.value.trim() : '';
                if (!recipientsValue) {
                    showToast('Please enter at least one recipient email', 'error');
                    return;
                }
                const recipients = recipientsValue.split(',').map(email => email.trim());
                
                result = await sendAdminNotification({
                    recipients,
                    title,
                    message,
                    type: notificationTypes[type] || 'announcement',
                    priority: priorityMap[priority] || 'medium'
                });
            }
            
            // Update notifications display if we're on the notifications section
            const notificationsList = document.getElementById('notifications-list');
            if (notificationsList && document.getElementById('notifications-section').classList.contains('active')) {
                refreshNotificationsList();
            }
            
            // Close modal and reset form on success
            const modal = document.getElementById('notification-modal');
            if (modal) modal.close();
            
            const form = document.getElementById('notification-form');
            if (form) form.reset();
            
            // Reset any displayed recipient fields
            const groupRecipientsGroup = document.getElementById('group-recipients-group');
            const customRecipientsGroup = document.getElementById('custom-recipients-group');
            if (groupRecipientsGroup) groupRecipientsGroup.style.display = 'none';
            if (customRecipientsGroup) customRecipientsGroup.style.display = 'none';
            
        } catch (error) {
            console.error('Error in notification submit:', error);
            showToast(error.message || 'Failed to send notification', 'error');
        } finally {
            // Reset submit button
            const submitBtn = e.target.querySelector('button[type="submit"]');
            if (submitBtn) {
                submitBtn.disabled = false;
                submitBtn.innerHTML = '<i class="fas fa-paper-plane"></i> Send';
            }
        }
    }

    // Update parent folder select options when section changes
    function updateParentFolderOptions() {
        const folderSectionSelect = document.getElementById('folder-section');
        const parentFolderSelect = document.getElementById('parent-folder');
        if (!parentFolderSelect || !folderSectionSelect) return;
        
        const section = folderSectionSelect.value;
        
        // Clear existing options except the first one (None)
        while (parentFolderSelect.options.length > 1) {
            parentFolderSelect.remove(1);
        }
        
        // Get folders for the selected section
        const sectionFolders = state.folders[section] || [];
        
        // Add options for each folder
        sectionFolders.forEach(folder => {
            const option = document.createElement('option');
            option.value = folder.id;
            option.textContent = folder.name;
            parentFolderSelect.appendChild(option);
        });
    }

    // Helper function to capitalize first letter
    function capitalizeFirstLetter(string) {
        return string.charAt(0).toUpperCase() + string.slice(1);
    }

    // Core functions
    function toggleSidebar() {
        document.body.classList.toggle('sidebar-collapsed');
        
        if (window.innerWidth < 992) {
            elements.sidebar.classList.toggle('visible');
            const overlay = document.querySelector('.sidebar-overlay');
            if (overlay) overlay.classList.toggle('visible');
        }
    }

    function setActiveSection(section) {
        try {
            // Hide all sections first
            document.querySelectorAll('.content-section').forEach(s => {
                s.classList.remove('active');
                s.style.display = 'none';
            });

            // Remove active class from all nav links
            document.querySelectorAll('.nav-link').forEach(link => {
                link.classList.remove('active');
            });
            
            // Validate section
            if (!section) {
                section = 'documents'; // Default to documents if no section provided
            }
            
            // Normalize section name
            section = section.toLowerCase();

            // Remove active class from all nav links
            document.querySelectorAll('.nav-link').forEach(link => {
                link.classList.remove('active');
            });
            
            // Add active class to selected nav link
            const activeNavLink = document.querySelector(`.nav-link[data-section="${section}"]`);
            if (activeNavLink) {
                activeNavLink.classList.add('active');
            } else {
                console.error(`No nav link found for section: ${section}`);
                return;
            }
            
            // Hide all content sections
            document.querySelectorAll('.content-section').forEach(sectionEl => {
                sectionEl.classList.remove('active');
                sectionEl.style.display = 'none';
            });
            
            // Show selected content section
            const activeSection = document.getElementById(`${section}-section`);
            if (activeSection) {
                activeSection.classList.add('active');
                activeSection.style.display = 'block';
                
                // Initialize specific sections
                if (section === 'notifications') {
                    refreshNotificationsList();
                }
            } else {
                console.error(`No content section found for: ${section}`);
                return;
            }
            
            // Update current section display in header
            const currentSection = document.getElementById('current-section');
            if (currentSection && activeNavLink) {
                const navText = activeNavLink.querySelector('.nav-text');
                if (navText) {
                    currentSection.textContent = navText.textContent;
                }
            }
            
            // Close any open modals
            document.querySelectorAll('dialog[open]').forEach(dialog => {
                dialog.close();
            });
            
            // Load specific section content
            switch(section) {
                case 'documents':
                    loadInitialView();
                    break;
                case 'students':
                    console.log('Loading students section...');
                    refreshStudentsTable().catch(error => {
                        console.error('Error loading students:', error);
                        showToast('Failed to load students', 'error');
                    });
                    break;
                case 'lecturers':
                    console.log('Loading lecturers section...');
                    refreshLecturersTable().catch(error => {
                        console.error('Error loading lecturers:', error);
                        showToast('Failed to load lecturers', 'error');
                    });
                    break;
                case 'notifications':
                    // Refresh notifications list
                    const notificationsList = document.getElementById('notifications-list');
                    if (notificationsList) {
                        // Add sample notification for testing
                        notificationsList.innerHTML = '<div class="notification-item">No notifications yet</div>';
                    }
                    break;
                case 'profile':
                    // Profile is static, no need to refresh
                    break;
            }

            // Show confirmation that section changed
            showToast(`Switched to ${section} section`, 'info');
            
        } catch (error) {
            console.error('Error in setActiveSection:', error);
            showToast('Error changing sections', 'error');
        }
    }

    function setActiveDocumentsView() {
        console.log('Setting active documents view...');
        
        // Update current path
        state.currentPath.section = 'documents';
        state.currentPath.folderId = null;
        state.currentPath.subFolderId = null;
        state.navigationHistory = [];
        
        loadDocumentsView();

        // Initialize file upload handlers
        initializeFileUpload();
        
        // File upload functionality removed
        const fileSectionInput = document.getElementById('file-section');
        if (fileSectionInput) {
            fileSectionInput.value = 'documents';
        }
    }

    // New unified documents view loader with enhanced search
    window.loadDocumentsView = async function(page = 1) {
        console.log('Loading documents view with filters:', state.searchFilters);
        
        try {
            const container = document.getElementById('documents-view');
            const emptyState = document.getElementById('documents-empty');
            const searchInput = document.getElementById('document-search');
            const statusFilter = document.getElementById('document-status');
            
            if (!container) {
                console.error('Documents container not found');
                return;
            }

            // Show loading state
            container.innerHTML = '<div class="loading-state"><i class="fas fa-spinner fa-spin"></i> Loading documents...</div>';
            
            // Build query parameters
            const params = new URLSearchParams({
                page: page.toString(),
                limit: '5'  // Match API's expected limit
            });
            
            // Add search filters with proper status case
            if (state.searchFilters.search) params.append('search', state.searchFilters.search);
            if (state.searchFilters.status) {
                const statusMap = {
                    'pending': 'Pending',
                    'completed': 'Completed',
                    'Pending': 'Pending',
                    'Completed': 'Completed'
                };
                const apiStatus = statusMap[state.searchFilters.status];
                if (apiStatus) {
                    params.append('status', apiStatus);
                }
            }

            console.log('Requesting folders with params:', params.toString());

            // First get folders
            const foldersResponse = await fetch(`${baseURL}/api/admin/folders?${params}`, {
                headers: {
                    'Authorization': `Bearer ${localStorage.getItem('token')}`,
                    'Content-Type': 'application/json'
                }
            });
            
            if (!foldersResponse.ok) {
                throw new Error(`HTTP error! status: ${foldersResponse.status}`);
            }

            // Then get documents with their status
            const documentsResponse = await fetch(`${baseURL}/api/admin/documents?${params}`, {
                headers: {
                    'Authorization': `Bearer ${localStorage.getItem('token')}`,
                    'Content-Type': 'application/json'
                }
            });

            if (!documentsResponse.ok) {
                throw new Error(`HTTP error! status: ${documentsResponse.status}`);
            }

            const foldersData = await foldersResponse.json();
            const documentsData = await documentsResponse.json();
            console.log('API response:', { folders: foldersData, documents: documentsData });

            // Handle response structure with better error handling
            let folders = [];
            let documents = [];
            let pagination = {};

            // Process folders data
            if (Array.isArray(foldersData)) {
                folders = foldersData;
            } else if (foldersData.data) {
                if (Array.isArray(foldersData.data)) {
                    folders = foldersData.data;
                } else if (Array.isArray(foldersData.data.folders)) {
                    folders = foldersData.data.folders;
                }
                pagination = foldersData.data.pagination || foldersData.pagination || {};
            }

            // Process documents data
            if (Array.isArray(documentsData)) {
                documents = documentsData;
            } else if (documentsData.data) {
                if (Array.isArray(documentsData.data)) {
                    documents = documentsData.data;
                } else if (Array.isArray(documentsData.data.documents)) {
                    documents = documentsData.data.documents;
                }
            }

            console.log('Processed data:', { 
                folders: folders.length + ' folders', 
                documents: documents.length + ' documents',
                pagination 
            });

            if (folders.length === 0) {
                container.innerHTML = '';
                if (emptyState) {
                    // Update empty state message based on search
                    const hasSearch = state.searchFilters.search || state.searchFilters.status;
                    emptyState.innerHTML = hasSearch ? `
                        <i class="fas fa-search"></i>
                        <h3>No Results Found</h3>
                        <p>No documents match your search filters. Try adjusting your criteria.</p>
                    ` : `
                        <i class="fas fa-folder-open"></i>
                        <h3>No Documents</h3>
                        <p>No documents have been uploaded yet.</p>
                    `;
                    emptyState.style.display = 'block';
                }
                return;
            }

            if (emptyState) emptyState.style.display = 'none';
            
            // Render folders using the existing folder structure
            const foldersHTML = renderFoldersGrid(folders);
            const paginationHTML = renderPagination(pagination, page, (newPage) => {
                loadDocumentsView(newPage);
            });

            container.innerHTML = `
                <div class="folder-structure">
                    ${foldersHTML}
                </div>
                ${paginationHTML}
            `;

        } catch (error) {
            console.error('Error loading documents:', error);
            const container = document.getElementById('documents-view');
            if (container) {
                container.innerHTML = `
                    <div class="error-state">
                        <h3>Error Loading Documents</h3>
                        <p>Failed to load documents: ${error.message}</p>
                        <button onclick="loadDocumentsView()" class="btn btn-primary">
                            <i class="fas fa-redo"></i> Retry
                        </button>
                    </div>
                `;
            }
        }
    }

    // Render folders grid with new API structure
    function renderFoldersGrid(folders) {
        if (!Array.isArray(folders) || folders.length === 0) {
            return '<div class="empty-state"><i class="fas fa-folder-open"></i><h3>No Folders Found</h3><p>Create a new folder to get started.</p></div>';
        }

        return `
            <div class="folders-grid">
                ${folders.map(folder => `
                    <div class="folder-card" data-folder-id="${folder._id || folder.id}" data-folder-name="${folder.name}">
                        <div class="folder-header">
                            <div class="folder-icon">
                                <i class="fas fa-folder"></i>
                            </div>
                            <div class="folder-details">
                                <h4>${folder.name}</h4>
                                <small>${folder.documentCount || 0} document${folder.documentCount !== 1 ? 's' : ''}</small>
                            </div>
                        </div>
                        <div class="folder-info">
                            <div class="info-row">
                                <i class="fas fa-user"></i>
                                <span>Owner: ${folder.owner_id?.name || 'Unknown'}</span>
                            </div>
                            <div class="info-row">
                                <i class="fas fa-calendar"></i>
                                <span>Created: ${new Date(folder.createdAt).toLocaleDateString()}</span>
                            </div>
                        </div>
                        <div class="folder-actions">
                            <button class="btn btn-outline-primary" onclick="openFolder('${folder._id}', '${folder.name}')" title="Open folder">
                                <i class="fas fa-folder-open"></i> Open
                            </button>
                            <button class="btn btn-outline-secondary" onclick="showFileUploadModal('${folder._id}', '${folder.name}')" title="Upload to folder">
                                <i class="fas fa-upload"></i> Upload
                            </button>
                            <button class="btn btn-outline-secondary" onclick="editFolder('${folder._id || folder.id}')" title="Edit folder">
                                <i class="fas fa-edit"></i> Edit
                            </button>
                            <button class="btn btn-outline-danger" onclick="deleteFolder('${folder._id}')" title="Delete folder">
                                <i class="fas fa-trash"></i> Delete
                            </button>
                        </div>
                    </div>
                `).join('')}
            </div>
        `;
    }

    // Render pagination controls
    function renderPagination(pagination, currentPage, onPageChange) {
        if (!pagination || pagination.total <= 1) {
            return '';
        }

        const { current, total, count, totalRecords } = pagination;
        let paginationHTML = '<div class="pagination-container">';
        
        // Add pagination info
        paginationHTML += `
            <div class="pagination-info">
                Showing ${count} of ${totalRecords} items (Page ${current} of ${total})
            </div>
            <div class="pagination">
        `;

        // Previous button
        if (current > 1) {
            paginationHTML += `<button class="btn btn-outline" onclick="changePage(${current - 1})">Previous</button>`;
        }

        // Page numbers
        for (let i = 1; i <= total; i++) {
            if (i === current) {
                paginationHTML += `<button class="btn btn-primary active">${i}</button>`;
            } else if (i === 1 || i === total || (i >= current - 2 && i <= current + 2)) {
                paginationHTML += `<button class="btn btn-outline" onclick="changePage(${i})">${i}</button>`;
            } else if (i === current - 3 || i === current + 3) {
                paginationHTML += `<span>...</span>`;
            }
        }

        // Next button
        if (current < total) {
            paginationHTML += `<button class="btn btn-outline" onclick="changePage(${current + 1})">Next</button>`;
        }

        paginationHTML += '</div></div>';

        // Add global page change handler
        window.changePage = onPageChange;

        return paginationHTML;
    }

    // Global folder action functions
    window.openFolder = function(folderId, folderName) {
        loadDocumentsInFolder(folderId, folderName);
    };

    // Load documents inside a specific folder
    async function loadDocumentsInFolder(folderId, folderName, page = 1) {
        const container = document.getElementById('documents-view');
        if (!container) {
            console.error('Documents container not found');
            return;
        }

        try {
            // Show loading state
            container.innerHTML = '<div class="loading-state"><i class="fas fa-spinner fa-spin"></i> Loading documents...</div>';

            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            // Build query parameters
            const params = new URLSearchParams({
                page: page.toString(),
                limit: '10'
            });

            const response = await fetch(`${baseURL}/api/admin/folders/${folderId}/documents?${params}`, {
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                }
            });

            if (!response.ok) {
                throw new Error(`HTTP error! status: ${response.status}`);
            }

            const data = await response.json();
            console.log('Folder documents API response:', data);

            // Handle response structure
            const documents = data.data?.documents || data.documents || [];
            const pagination = data.data?.pagination || data.pagination || {};

            // Render folder navigation and documents
            if (documents.length === 0) {
                container.innerHTML = `
                    <div class="folder-navigation">
                        <button class="btn btn-outline-secondary back-to-folders" id="back-to-folders-btn" onclick="loadDocumentsView()">
                            <i class="fas fa-arrow-left"></i> Back to Folders
                        </button>
                        <h3><i class="fas fa-folder-open"></i> ${folderName}</h3>
                    </div>
                    <div class="empty-state">
                        <p>No documents found in this folder.</p>
                        <!-- File upload functionality removed -->
                            <i class="fas fa-plus"></i> Upload Document
                        </button>
                    </div>
                `;
                return;
            }

            // Render documents
            const documentsHTML = renderDocumentsGrid(documents);
            const paginationHTML = renderPagination(pagination, page, (newPage) => {
                loadDocumentsInFolder(folderId, folderName, newPage);
            });

            container.innerHTML = `
                <div class="folder-navigation">
                    <button class="btn btn-outline-secondary back-to-folders" id="back-to-folders-btn" onclick="loadDocumentsView()">
                        <i class="fas fa-arrow-left"></i> Back to Folders
                    </button>
                    <h3><i class="fas fa-folder-open"></i> ${folderName}</h3>
                </div>
                ${documentsHTML}
                ${paginationHTML}
            `;

        } catch (error) {
            console.error('Error loading folder documents:', error);
            container.innerHTML = `
                <div class="folder-navigation">
                    <button class="btn btn-outline-secondary back-to-folders" id="back-to-folders-btn" onclick="loadDocumentsView()">
                        <i class="fas fa-arrow-left"></i> Back to Folders
                    </button>
                    <h3><i class="fas fa-folder-open"></i> ${folderName}</h3>
                </div>
                <div class="error-state">
                    <p>Failed to load documents: ${error.message}</p>
                    <button onclick="loadDocumentsInFolder('${folderId}', '${folderName}')" class="btn btn-primary">
                        <i class="fas fa-redo"></i> Retry
                    </button>
                </div>
            `;
        }
    }

    // Render documents grid for folder contents
    function renderDocumentsGrid(documents) {
        if (!Array.isArray(documents) || documents.length === 0) {
            return '<div class="empty-state"><i class="fas fa-file"></i><h3>No Documents Found</h3><p>No documents in this folder.</p></div>';
        }

        return `
            <div class="files-grid">
                ${documents.map(doc => {
                    // Extract document data from nested structure, handle all possible structures
                    const docData = doc.document_id || doc;
                    console.log('Original Document:', doc); // Debug log
                    console.log('Processed Document Data:', docData); // Debug log
                    
                    // Ensure we have a valid document ID
                    const docId = docData._id || doc._id || docData.id || doc.id;
                    if (!docId) {
                        console.error('No document ID found for document:', doc);
                        return ''; // Skip this document if no ID found
                    }
                    
                    const fileInfo = docData.fileInfo || {};
                    const ownerInfo = docData.owner_id || {};
                    
                    const fileName = fileInfo.originalName || docData.title || docData.name || 'Unnamed Document';
                    const fileSize = fileInfo.size || docData.size || 0;
                    const uploadDate = fileInfo.uploadDate || docData.created_at || docData.createdAt || doc.createdAt;
                    const uploaderName = ownerInfo.name || docData.uploadedBy?.name || 'Unknown';
                    // Get the file URL for download
                    const downloadId = docData.file_url;
                    console.log('Document:', { docId, downloadId, fileName }); // Debug log
                    
                    // Determine the current status with better fallback handling and proper capitalization
                    let currentStatus = docData.status || doc.status || document.querySelector(`[data-document-id="${docId}"]`)?.dataset.status || 'Pending';
                    // Ensure proper capitalization
                    currentStatus = currentStatus.charAt(0).toUpperCase() + currentStatus.slice(1).toLowerCase();
                    console.log('Document ID:', docId, 'Current Status:', currentStatus); // Debug log
                    
                    return `
                    <div class="file-card ${currentStatus}" data-document-id="${docId}" data-status="${currentStatus}">
                        <div class="file-header">
                            <div class="file-icon">
                                <i class="fas ${getFileIcon(null, fileName)}"></i>
                                <span class="status-indicator ${currentStatus}">
                                    <i class="fas ${currentStatus === 'completed' ? 'fa-check-circle' : 'fa-clock'}"></i>
                                </span>
                            </div>
                            <div class="file-details">
                                <h6>${fileName}</h6>
                                <div class="file-meta">
                                    <small>Size: ${formatFileSize(fileSize)} | Type: ${getFileExtension(fileName)}</small>
                                    <span class="status-badge status-${docData.status || 'pending'}">
                                        ${docData.status ? docData.status.charAt(0).toUpperCase() + docData.status.slice(1) : 'Pending'}
                                    </span>
                                </div>
                            </div>
                        </div>
                        <div class="file-info">
                            <div class="info-row">
                                <i class="fas fa-user"></i>
                                <span>Uploaded by: ${uploaderName}</span>
                            </div>
                            <div class="info-row">
                                <i class="fas fa-calendar"></i>
                                <span>Date: ${new Date(uploadDate).toLocaleDateString()}</span>
                            </div>
                            <div class="document-actions">
                                <div class="status-group">
                                    <button class="btn ${currentStatus === 'Completed' ? 'btn-success' : 'btn-outline-primary'}" 
                                            onclick="window.updateDocumentStatus('${docId}', '${currentStatus === 'Completed' ? 'Pending' : 'Completed'}')" 
                                            data-document-id="${docId}"
                                            data-current-status="${currentStatus}"
                                            title="${currentStatus === 'Completed' ? 'Mark as Pending' : 'Mark as Completed'}">
                                        <i class="fas ${currentStatus === 'completed' ? 'fa-check-circle' : 'fa-circle'}"></i>
                                        ${currentStatus === 'completed' ? 'Completed' : 'Mark Complete'}
                                    </button>
                                </div>
                                ${downloadId ? `
                                <div class="file-actions">
                                    <button class="btn btn-outline-primary" onclick="downloadFile('${downloadId}', '${fileName}')" title="Download">
                                        <i class="fas fa-download"></i> Download
                                    </button>
                                </div>
                                ` : ''}
                            </div>
                            ${docData.description ? `
                            <div class="info-row">
                                <i class="fas fa-info-circle"></i>
                                <span>${docData.description}</span>
                            </div>
                            ` : ''}
                            <div class="info-row">
                                <i class="fas fa-eye"></i>
                                <span>Visibility: ${docData.visibility || 'private'}</span>
                            </div>
                        </div>
                        <div class="file-actions">
                            <button class="btn btn-outline-primary share-document-btn" data-id="${docId}" data-name="${fileName}" title="Share document" onclick="shareDocument('${docId}')">
                                <i class="fas fa-share-alt"></i> Share
                            </button>
                            <button class="btn btn-outline-danger" onclick="deleteDocument('${docId}')" title="Delete document">
                                <i class="fas fa-trash"></i> Delete
                            </button>
                        </div>
                    </div>
                    `;
                }).join('')}
            </div>
        `;
    }

    // Function to change document status
    window.editFolder = function(folderId) {
        if (!folderId) {
            showToast('Error: Invalid folder ID', 'error');
            return;
        }

        console.log('Editing folder with ID:', folderId);

        // Find the folder element in the DOM
        const folderCard = document.querySelector(`[data-folder-id="${folderId}"]`);
        if (!folderCard) {
            console.log('Available folder cards:', Array.from(document.querySelectorAll('.folder-card')).map(card => card.dataset.folderId));
            showToast('Error: Could not find folder in the current view', 'error');
            return;
        }

        // Show edit modal with loading state
        const editModal = document.getElementById('edit-folder-modal');
        const loadingDiv = document.createElement('div');
        loadingDiv.className = 'loading-state';
        loadingDiv.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Loading folder data...';
        
        if (editModal) {
            editModal.showModal();
            const formContainer = editModal.querySelector('.form-container');
            if (formContainer) {
                formContainer.style.display = 'none';
                editModal.querySelector('.modal-content').appendChild(loadingDiv);
            }
        }

        // Fetch and show folder data
        showEditFolderModal(folderId).catch(error => {
            if (editModal) {
                editModal.close();
            }
            showToast(error.message || 'Failed to load folder data', 'error');
        });
    };

    window.deleteFolder = function(folderId) {
        showConfirmModal(
            'Delete Folder',
            'Are you sure you want to delete this folder? This action cannot be undone.',
            () => deleteFolderById(folderId)
        );
    };

    // Document action functions
    window.shareDocument = async function(documentId) {
        if (!documentId) {
            showToast('Error: Invalid document ID', 'error');
            return;
        }

        try {
            // Get the users list for sharing
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            // Show loading state in modal
            const modal = document.getElementById('share-document-modal');
            
            if (!modal) {
                throw new Error('Share document modal not found');
            }

            const modalTitle = document.getElementById('share-document-modal-title');
            if (modalTitle) {
                modalTitle.textContent = 'Share Document';
                modalTitle.nextElementSibling.textContent = 'Share document with students and lecturers';
            }
            
            // Reset the form
            const form = document.getElementById('share-document-form');
            if (form) form.reset();

            // Store document ID in hidden field
            const documentIdField = document.getElementById('share-document-id');
            if (documentIdField) documentIdField.value = documentId;

            // Show the modal
            modal.showModal();
            
            // Focus search input
            const searchInput = document.getElementById('share-document-search');
            if (searchInput) searchInput.focus();

        } catch (error) {
            console.error('Error preparing share dialog:', error);
            showToast(error.message || 'Failed to prepare share dialog', 'error');
            if (modal) modal.close();
        }
    };

    // Handle share document form submission
    document.getElementById('share-document-form')?.addEventListener('submit', async function(e) {
        e.preventDefault();
        
        try {
            const documentId = document.getElementById('share-document-id').value;
            if (!documentId) {
                throw new Error('No document selected for sharing');
            }

            const recipientType = document.getElementById('share-recipient-type')?.value;
            if (!recipientType) {
                throw new Error('Please select a recipient type');
            }

            // Validate based on recipient type
            if (recipientType === 'department') {
                const departmentId = document.getElementById('share-department')?.value;
                if (!departmentId) {
                    throw new Error('Please select a department');
                }
            } else if (recipientType === 'custom') {
                const customRecipients = document.getElementById('share-custom-recipients')?.value.trim();
                if (!customRecipients) {
                    throw new Error('Please enter at least one email address');
                }
            }

            // Show loading state
            const submitBtn = e.target.querySelector('button[type="submit"]');
            const originalBtnText = submitBtn.innerHTML;
            submitBtn.disabled = true;
            submitBtn.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Sharing...';

            try {
                // Get the token
                const token = localStorage.getItem('token');
                if (!token) {
                    throw new Error('Authentication required');
                }

                // First, get the user IDs based on the recipient type
                let userIds = [];
                
                switch (recipientType) {
                    case 'all':
                        const allUsersResponse = await fetch('https://department-mangement-system-97wj.onrender.com/api/admin/users/search', {
                            method: 'GET',
                            headers: {
                                'Authorization': `Bearer ${token}`,
                                'Content-Type': 'application/json'
                            }
                        });
                        
                        if (!allUsersResponse.ok) {
                            throw new Error('Failed to fetch users');
                        }
                        
                        const allUsersData = await allUsersResponse.json();
                        console.log('All users response:', allUsersData);
                        
                        // Handle different response formats
                        let users = [];
                        if (Array.isArray(allUsersData)) {
                            users = allUsersData;
                        } else if (allUsersData.data?.users) {
                            users = allUsersData.data.users;
                        } else if (allUsersData.users) {
                            users = allUsersData.users;
                        } else if (allUsersData.data && Array.isArray(allUsersData.data)) {
                            users = allUsersData.data;
                        }
                        
                        userIds = users
                            .filter(user => user && (user._id || user.id))
                            .map(user => user._id || user.id);
                            
                        console.log('Found user IDs for all users:', userIds);
                        break;

                    case 'students':
                        const studentsResponse = await fetch('https://department-mangement-system-97wj.onrender.com/api/admin/users/search?role=Student', {
                            method: 'GET',
                            headers: {
                                'Authorization': `Bearer ${token}`,
                                'Content-Type': 'application/json'
                            }
                        });
                        
                        if (!studentsResponse.ok) {
                            throw new Error('Failed to fetch students');
                        }
                        
                        const studentsData = await studentsResponse.json();
                        console.log('Students response:', studentsData);
                        
                        // Handle different response formats
                        let students = [];
                        if (Array.isArray(studentsData)) {
                            students = studentsData;
                        } else if (studentsData.data?.users) {
                            students = studentsData.data.users;
                        } else if (studentsData.users) {
                            students = studentsData.users;
                        } else if (studentsData.data && Array.isArray(studentsData.data)) {
                            students = studentsData.data;
                        }
                        
                        userIds = students
                            .filter(user => user && (user._id || user.id))
                            .map(user => user._id || user.id);
                            
                        console.log('Found user IDs for students:', userIds);
                        break;

                    case 'lecturers':
                        const lecturersResponse = await fetch('https://department-mangement-system-97wj.onrender.com/api/admin/users/search?role=Lecturer', {
                            method: 'GET',
                            headers: {
                                'Authorization': `Bearer ${token}`,
                                'Content-Type': 'application/json'
                            }
                        });
                        
                        if (!lecturersResponse.ok) {
                            throw new Error('Failed to fetch lecturers');
                        }
                        
                        const lecturersData = await lecturersResponse.json();
                        console.log('Lecturers response:', lecturersData);
                        
                        // Handle different response formats
                        let lecturers = [];
                        if (Array.isArray(lecturersData)) {
                            lecturers = lecturersData;
                        } else if (lecturersData.data?.users) {
                            lecturers = lecturersData.data.users;
                        } else if (lecturersData.users) {
                            lecturers = lecturersData.users;
                        } else if (lecturersData.data && Array.isArray(lecturersData.data)) {
                            lecturers = lecturersData.data;
                        }
                        
                        userIds = lecturers
                            .filter(user => user && (user._id || user.id))
                            .map(user => user._id || user.id);
                            
                        console.log('Found user IDs for lecturers:', userIds);
                        break;

                    case 'department':
                        const departmentId = document.getElementById('share-department').value;
                        const deptUsersResponse = await fetch(`https://department-mangement-system-97wj.onrender.com/api/admin/users/search?department=${departmentId}`, {
                            method: 'GET',
                            headers: {
                                'Authorization': `Bearer ${token}`,
                                'Content-Type': 'application/json'
                            }
                        });
                        
                        if (!deptUsersResponse.ok) {
                            throw new Error('Failed to fetch department users');
                        }
                        
                        const deptUsersData = await deptUsersResponse.json();
                        console.log('Department users response:', deptUsersData);
                        
                        // Handle different response formats
                        let deptUsers = [];
                        if (Array.isArray(deptUsersData)) {
                            deptUsers = deptUsersData;
                        } else if (deptUsersData.data?.users) {
                            deptUsers = deptUsersData.data.users;
                        } else if (deptUsersData.users) {
                            deptUsers = deptUsersData.users;
                        } else if (deptUsersData.data && Array.isArray(deptUsersData.data)) {
                            deptUsers = deptUsersData.data;
                        }
                        
                        userIds = deptUsers
                            .filter(user => user && (user._id || user.id))
                            .map(user => user._id || user.id);
                            
                        console.log('Found user IDs for department:', userIds);
                        break;

                    case 'custom':
                        const emails = document.getElementById('share-custom-recipients').value
                            .split(',')
                            .map(email => email.trim())
                            .filter(email => email);
                            
                        const customUsersResponse = await fetch('https://department-mangement-system-97wj.onrender.com/api/admin/users/search', {
                            method: 'GET',
                            headers: {
                                'Authorization': `Bearer ${token}`,
                                'Content-Type': 'application/json'
                            }
                        });
                        
                        if (!customUsersResponse.ok) {
                            throw new Error('Failed to fetch users');
                        }
                        
                        const customUsersData = await customUsersResponse.json();
                        console.log('Custom users response:', customUsersData);
                        
                        // Handle different response formats
                        let customUsers = [];
                        if (Array.isArray(customUsersData)) {
                            customUsers = customUsersData;
                        } else if (customUsersData.data?.users) {
                            customUsers = customUsersData.data.users;
                        } else if (customUsersData.users) {
                            customUsers = customUsersData.users;
                        } else if (customUsersData.data && Array.isArray(customUsersData.data)) {
                            customUsers = customUsersData.data;
                        }
                        
                        userIds = customUsers
                            .filter(user => user && (user._id || user.id) && emails.includes(user.email))
                            .map(user => user._id || user.id);
                            
                        console.log('Found user IDs for custom recipients:', userIds);
                        console.log('Matching emails:', emails);
                        break;
                }

                if (!userIds || !userIds.length) {
                    console.error('No valid recipients found. User IDs:', userIds);
                    throw new Error(`No valid recipients found for ${recipientType} type`);
                }
                
                // Convert all IDs to strings
                userIds = userIds.map(id => id.toString());

                // Share the document using the new sharing API
                const response = await fetch(`https://department-mangement-system-97wj.onrender.com/api/admin/documents/${documentId}/share`, {
                    method: 'POST',
                    headers: {
                        'Authorization': `Bearer ${token}`,
                        'Content-Type': 'application/json'
                    },
                    body: JSON.stringify({
                        documentId,
                        user_ids: userIds
                    })
                });

                if (!response.ok) {
                    const errorData = await response.json();
                    throw new Error(errorData.message || 'Failed to share document');
                }

                // Close modal and show success message
                document.getElementById('share-document-modal').close();
                showToast('Document shared successfully', 'success');

            } catch (shareError) {
                console.error('Error sharing document:', shareError);
                showToast(shareError.message || 'Failed to share document', 'error');
            } finally {
                submitBtn.disabled = false;
                submitBtn.innerHTML = originalBtnText;
            }

        } catch (error) {
            console.error('Error sharing document:', error);
            showToast(error.message || 'Failed to share document', 'error');
        } finally {
            // Reset form
            e.target.reset();
            const submitBtn = e.target.querySelector('button[type="submit"]');
            if (submitBtn) {
                submitBtn.disabled = false;
                submitBtn.innerHTML = '<i class="fas fa-share-alt"></i> Share Document';
            }
        }
    });

    window.deleteDocument = function(documentId) {
        showConfirmModal(
            'Delete Document',
            'Are you sure you want to delete this document? This action cannot be undone.',
            () => deleteDocumentById(documentId)
        );
    };

    // Helper functions for file handling
    function getFileExtension(filename) {
        if (!filename || typeof filename !== 'string') return 'unknown';
        return filename.split('.').pop().toLowerCase();
    }

    function formatFileSize(bytes) {
        if (!bytes) return '0 B';
        const sizes = ['B', 'KB', 'MB', 'GB'];
        const i = Math.floor(Math.log(bytes) / Math.log(1024));
        return Math.round(bytes / Math.pow(1024, i) * 100) / 100 + ' ' + sizes[i];
    }

    // Delete folder by ID
    async function deleteFolderById(folderId) {
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            const response = await fetch(`${baseURL}/api/admin/folders/${folderId}`, {
                method: 'DELETE',
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                }
            });

            if (!response.ok) {
                const errorData = await response.json().catch(() => ({}));
                throw new Error(errorData.message || 'Failed to delete folder');
            }

            // Refresh the documents view
            loadDocumentsView(1);
            showToast('Folder deleted successfully', 'success');

        } catch (error) {
            console.error('Error deleting folder:', error);
            showToast(error.message || 'Failed to delete folder', 'error');
        }
    }

    async function deleteDocumentById(documentId) {
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required. Please log in again.');
            }

            // Show loading toast
            showToast('Deleting document...', 'info');

            const response = await fetch(`${baseURL}/api/admin/documents/${documentId}`, {
                method: 'DELETE',
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                }
            });

            // Parse the response JSON
            const data = await response.json().catch(() => ({}));

            if (response.status === 404) {
                throw new Error('Document not found. It may have been already deleted.');
            }

            if (!response.ok) {
                throw new Error(data.message || 'Failed to delete document');
            }

            // Show success message
            showToast(data.message || 'Document deleted successfully', 'success');

            // If we're in a folder view, refresh just that folder
            if (state.currentView === 'files' && state.currentFolderId) {
                await loadFilesView(state.currentPath.section, state.currentFolderId);
            } else {
                // Otherwise refresh the documents view
                await loadDocumentsView(1);
            }

        } catch (error) {
            console.error('Error deleting document:', error);
            showToast(error.message || 'Failed to delete document', 'error');
        }
    }

    function loadInitialView() {
        console.log('Loading initial view...');
        
        // Show documents section
        const documentsSection = document.getElementById('documents-section');
        if (documentsSection) {
            console.log('Found documents section, making it visible');
            documentsSection.style.display = 'block';
            documentsSection.classList.add('active');
        } else {
            console.error('Documents section not found!');
        }
        
        // Set documents as active view
        setActiveDocumentsView();
    }

    async function loadFoldersView(section, page = 1, search = '') {
        if (!section) return;
        
        console.log('Loading folders for section:', section, { page, search });
        
        // Get the container element by ID
        const container = document.getElementById('documents-folders');
        console.log('Looking for documents-folders container');
        
        // Keep track of the actual container we found
        const actualContainer = container;
        console.log('Found container:', actualContainer);
        
        const emptyState = document.getElementById(`${section}-empty`);
        console.log('Empty state element found:', emptyState);
        
        if (!actualContainer) {
            console.error(`Container element not found for section: ${section}`);
            showToast('Error: Could not find the folder container', 'error');
            return;
        }
        
        // Make sure container is visible
        actualContainer.style.display = 'block';
        actualContainer.style.minHeight = '200px';
        actualContainer.style.backgroundColor = '#f5f5f5';
        actualContainer.style.padding = '20px';
        actualContainer.style.borderRadius = '5px';
        
        container.innerHTML = '';
        
        try {
            // Get the token from localStorage
            const token = localStorage.getItem('token');
            if (!token) {
                showToast('Authentication required. Please log in again.', 'error');
                window.location.href = 'login.html';
                return;
            }

            // Show loading state
            container.innerHTML = '<div class="loading"><i class="fas fa-spinner fa-spin"></i> Loading folders...</div>';

            // Build query parameters
            const params = new URLSearchParams();
            params.append('page', page.toString());
            params.append('limit', '5');
            if (search) params.append('search', search);
            
            // Map the status to the correct API values
            if (status) {
                const statusMap = {
                    'pending': 'Pending',
                    'completed': 'Completed',
                    'Pending': 'Pending',
                    'Completed': 'Completed'
                };
                const apiStatus = statusMap[status];
                if (apiStatus) {
                    params.append('status', apiStatus);
                }
            }

            // Fetch folders from API with search and pagination
            const url = `${baseURL}/api/admin/folders?${params.toString()}`;
            console.log('Request URL:', url);

            const response = await fetch(url, {
                method: 'GET',
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                }
            });

            console.log('API Response status:', response.status);
            
            if (!response.ok) {
                const errorText = await response.text();
                console.error('API Error Response:', errorText);
                throw new Error(`Failed to fetch folders: ${response.status} - ${errorText}`);
            }

            const result = await response.json();
            console.log('Folders API response:', result);
            
            if (!result.success) {
                throw new Error(result.message || 'Failed to fetch folders');
            }

            // Clear loading state
            actualContainer.innerHTML = '';
            
            // Add breadcrumb
            actualContainer.appendChild(createBreadcrumb());
            
            // Back button functionality removed

            // Get folders from the response
            let folders = [];
            let pagination = null;
            
            if (result.data) {
                if (Array.isArray(result.data)) {
                    // Handle case where data is directly an array
                    folders = result.data;
                    pagination = result.pagination;
                } else if (Array.isArray(result.data.folders)) {
                    // Handle case where folders are nested in data.folders
                    folders = result.data.folders;
                    pagination = result.data.pagination;
                } else if (Array.isArray(result.data)) {
                    folders = result.data;
                } else {
                    console.warn('Unexpected folders response format:', result.data);
                }
            }

            console.log('Processing', folders.length, 'folders');

            // Store folders in state
            if (!state.folders) {
                state.folders = {};
            }
            state.folders[section] = folders;

            // Show empty state if no folders
            if (emptyState) {
                emptyState.style.display = (folders.length === 0 && !state.currentPath.folderId) ? 'block' : 'none';
            }
            
            // Create folders grid
            const foldersGrid = document.createElement('div');
            foldersGrid.className = 'folders-grid';
            foldersGrid.style.display = 'grid';
            foldersGrid.style.gridTemplateColumns = 'repeat(auto-fill, minmax(300px, 1fr))';
            foldersGrid.style.gap = '20px';
            foldersGrid.style.marginTop = '20px';

            // Display folders
            folders.forEach(folder => {
                if (folder) {
                    const folderElement = createFolderElement(folder, section);
                    if (folderElement) {
                        foldersGrid.appendChild(folderElement);
                    }
                }
            });
            
            actualContainer.appendChild(foldersGrid);

            // Add pagination if available
            if (pagination && pagination.total > 1) {
                const paginationElement = createPaginationElement(pagination, (newPage) => {
                    loadFoldersView(section, newPage, search);
                });
                actualContainer.appendChild(paginationElement);
            }

            console.log(`Successfully loaded ${folders.length} folders for section: ${section}`);

        } catch (error) {
            console.error('Error loading folders:', error);
            
            // Clear loading state
            if (actualContainer) {
                actualContainer.innerHTML = '';
            }
            
            // Show error message
            showToast('Failed to load folders: ' + error.message, 'error');
            
            // Show empty state on error
            if (emptyState) {
                emptyState.style.display = 'block';
                emptyState.innerHTML = `
                    <div class="empty-state">
                        <i class="fas fa-exclamation-triangle"></i>
                        <h3>Error Loading Folders</h3>
                        <p>${error.message}</p>
                        <button onclick="loadFoldersView('${section}')" class="btn btn-primary">
                            <i class="fas fa-retry"></i> Try Again
                        </button>
                    </div>
                `;
            }
        }

        updateParentFolderOptions();
        updateFileFolderOptions();
    }

    async function getFolderDocuments(folderId, page = 1, limit = 20) {
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            const response = await fetch(`${baseURL}/api/admin/folders/${folderId}/documents?page=${page}&limit=${limit}`, {
                method: 'GET',
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                }
            });

            if (!response.ok) {
                const errorData = await response.json().catch(() => ({}));
                throw new Error(errorData.message || 'Failed to load folder documents');
            }

            const data = await response.json();
            
            if (!data.success) {
                throw new Error(data.message || 'Failed to load folder documents');
            }

            return {
                folder: data.data.folder,
                documents: data.data.documents || [],
                pagination: data.data.pagination || {}
            };

        } catch (error) {
            console.error('Error fetching folder documents:', error);
            throw error;
        }
    }

    async function refreshCurrentView() {
        if (state.currentView === 'files' && state.currentFolderId && state.currentPath?.section) {
            await loadFilesView(state.currentPath.section, state.currentFolderId);
        } else if (state.currentPath?.section) {
            await loadFoldersView(state.currentPath.section);
        }
    }

    async function showEditFolderModal(folderId) {
        const editModal = document.getElementById('edit-folder-modal');
        const formContainer = editModal?.querySelector('.form-container');
        const loadingDiv = editModal?.querySelector('.loading-state');

        try {
            // Fetch the folder data
            const folder = await fetchFolderById(folderId);
            
            const editFolderIdInput = document.getElementById('edit-folder-id');
            const editFolderNameInput = document.getElementById('edit-folder-name');
            
            if (!editModal || !editFolderIdInput || !editFolderNameInput) {
                throw new Error('Could not find edit folder form elements');
            }

            // Remove loading state if it exists
            if (loadingDiv) {
                loadingDiv.remove();
            }

            // Show the form
            if (formContainer) {
                formContainer.style.display = '';
            }

            // Populate form with current folder data
            editFolderIdInput.value = folder._id;
            editFolderNameInput.value = folder.name;

        } catch (error) {
            // Remove loading state if it exists
            if (loadingDiv) {
                loadingDiv.remove();
            }
            
            console.error('Error in showEditFolderModal:', error);
            throw error; // Re-throw to be handled by the caller
        }
    }

    // Fetch single folder by ID
    async function fetchFolderById(folderId) {
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            console.log('Fetching folder details:', { folderId });

            // First make the API request
            const url = `${baseURL}/api/admin/folders/${folderId}`;
            console.log('Fetching from API:', url);

            const response = await fetch(url, {
                method: 'GET',
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                }
            });

            if (!response.ok) {
                if (response.status === 404) {
                    // If API call fails, try to get folder from current view as fallback
                    const folderCard = document.querySelector(`[data-folder-id="${folderId}"]`);
                    if (folderCard) {
                        const folderName = folderCard.getAttribute('data-folder-name');
                        const statusBadge = folderCard.querySelector('.badge');
                        const status = statusBadge ? statusBadge.textContent : 'Pending';
                        
                        console.log('Using local folder data as fallback:', { folderId, folderName, status });
                        
                        return {
                            _id: folderId,
                            name: folderName,
                            status: status
                        };
                    }
                }
                const errorData = await response.json().catch(() => ({}));
                throw new Error(errorData.message || `Failed to fetch folder: ${response.status}`);
            }

            if (!response.ok) {
                const errorData = await response.json().catch(() => ({}));
                if (response.status === 404) {
                    throw new Error('Folder not found');
                }
                throw new Error(errorData.message || `Failed to fetch folder: ${response.status}`);
            }

            const result = await response.json();
            
            if (!result.success || !result.data) {
                throw new Error('Invalid server response');
            }

            return result.data;
        } catch (error) {
            console.error('Error in fetchFolderById:', error);
            throw error;
        }
    }

    async function updateFolder(folderId, folderData) {
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            const response = await fetch(`${baseURL}/api/admin/folders/${folderId}`, {
                method: 'PUT',
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify(folderData)
            });

            if (!response.ok) {
                const errorData = await response.json().catch(() => ({}));
                throw new Error(errorData.message || 'Failed to update folder');
            }

            const data = await response.json();
            
            if (!data.success) {
                throw new Error(data.message || 'Failed to update folder');
            }

            // Refresh the current view
            await loadFoldersView(state.currentPath.section);
            showToast('Folder updated successfully', 'success');
            
            return data.data;

        } catch (error) {
            console.error('Error updating folder:', error);
            showToast(error.message || 'Failed to update folder', 'error');
            throw error;
        }
    }

    // Helper function to create pagination element
    function createPaginationElement(pagination, onPageChange) {
        const paginationDiv = document.createElement('div');
        paginationDiv.className = 'pagination-container';
        paginationDiv.style.marginTop = '20px';
        paginationDiv.style.textAlign = 'center';

        let paginationHTML = '<div class="pagination">';
        
        // Previous button
        if (pagination.current > 1) {
            paginationHTML += `<button class="pagination-btn" onclick="(${onPageChange})(${pagination.current - 1})">
                <i class="fas fa-chevron-left"></i> Previous
            </button>`;
        }

        // Page numbers
        const maxVisiblePages = 5;
        let startPage = Math.max(1, pagination.current - Math.floor(maxVisiblePages / 2));
        let endPage = Math.min(pagination.total, startPage + maxVisiblePages - 1);

        if (endPage - startPage + 1 < maxVisiblePages) {
            startPage = Math.max(1, endPage - maxVisiblePages + 1);
        }

        for (let i = startPage; i <= endPage; i++) {
            const isActive = i === pagination.current;
            paginationHTML += `<button class="pagination-btn ${isActive ? 'active' : ''}" 
                onclick="(${onPageChange})(${i})">${i}</button>`;
        }

        // Next button
        if (pagination.current < pagination.total) {
            paginationHTML += `<button class="pagination-btn" onclick="(${onPageChange})(${pagination.current + 1})">
                Next <i class="fas fa-chevron-right"></i>
            </button>`;
        }

        paginationHTML += '</div>';
        
        // Add pagination info
        paginationHTML += `<div class="pagination-info">
            Showing ${pagination.count} of ${pagination.totalRecords} folders (Page ${pagination.current} of ${pagination.total})
        </div>`;

        paginationDiv.innerHTML = paginationHTML;
        return paginationDiv;
    }

    function createBreadcrumb() {
        const breadcrumb = document.createElement('div');
        breadcrumb.className = 'breadcrumb-nav';
        
        let breadcrumbHTML = `<span class="breadcrumb-item">${capitalizeFirstLetter(state.currentPath.section)}</span>`;
        
        if (state.currentPath.folderId) {
            const folder = state.folders[state.currentPath.section].find(f => f.id === state.currentPath.folderId);
            if (folder) {
                breadcrumbHTML += ` <i class="fas fa-chevron-right"></i> <span class="breadcrumb-item">${folder.name}</span>`;
            }
        }
        
        if (state.currentPath.subFolderId) {
            const subfolder = state.subFolders[state.currentPath.folderId]?.find(f => f.id === state.currentPath.subFolderId);
            if (subfolder) {
                breadcrumbHTML += ` <i class="fas fa-chevron-right"></i> <span class="breadcrumb-item">${subfolder.name}</span>`;
            }
        }
        
        breadcrumb.innerHTML = breadcrumbHTML;
        return breadcrumb;
    }

    async function loadFilesView(section, folderId, page = 1) {
        const container = document.getElementById(`${section}-folders`);
        if (!container) return;
        
        // Clear the container
        container.innerHTML = '';
        
        // Create header section for navigation
        const headerSection = document.createElement('div');
        headerSection.className = 'folder-view-header';
        
        // Back button removed
        
        // Add breadcrumb
        headerSection.appendChild(createBreadcrumb());
        
        // Add header section to container
        container.appendChild(headerSection);

        try {
            // Show loading state
            const loadingDiv = document.createElement('div');
            loadingDiv.className = 'loading-state';
            loadingDiv.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Loading documents...';
            container.appendChild(loadingDiv);

            // Update current state
            state.currentView = 'files';
            state.currentFolderId = folderId;

            // Fetch documents from the API using helper function
            const result = await getFolderDocuments(folderId, { page, limit: 20 });
            console.log('API Result:', result); // Debug log
            
            // Handle the nested data structure from API response
            const responseData = result.data || result;
            const folderInfo = responseData.folder || {};
            let documents = responseData.documents || [];
            const pagination = responseData.pagination || {};

            // Ensure documents is always an array
            if (!Array.isArray(documents)) {
                console.warn('Documents is not an array:', documents);
                documents = [];
            }

            console.log('Parsed data:', { folderInfo, documents, pagination }); // Debug log

            // Remove loading state
            container.removeChild(loadingDiv);

            // Display folder information if available
            if (folderInfo && folderInfo.name) {
                const folderInfoDiv = document.createElement('div');
                folderInfoDiv.className = 'folder-info-header';
                folderInfoDiv.innerHTML = `
                    <div class="folder-details">
                        <h4><i class="fas fa-folder"></i> ${folderInfo.name}</h4>

                        <small>Created: ${formatDate(folderInfo.createdAt)}</small>
                    </div>
                `;
                container.appendChild(folderInfoDiv);
            }

            // Create action buttons container
            const actionsContainer = document.createElement('div');
            actionsContainer.className = 'section-actions mb-3';
            
            // Add upload file button
            // Upload functionality removed
            container.appendChild(actionsContainer);
            
            // Show empty state or documents
            if (documents.length === 0) {
                container.appendChild(createEmptyState('No documents found.'));
            } else {
                const filesGrid = document.createElement('div');
                filesGrid.className = 'files-grid';
                
                documents.forEach(doc => {
                    filesGrid.appendChild(createFileElement(doc, section));
                });
                
                container.appendChild(filesGrid);

                // Add pagination if needed
                if (pagination.total > 1) {
                    const paginationElement = createPaginationElement(pagination, (newPage) => {
                        loadFilesView(section, folderId, newPage);
                    });
                    container.appendChild(paginationElement);
                }
            }

        } catch (error) {
            console.error('Error loading documents:', error);
            
            // Remove loading state if it exists
            const loadingDiv = container.querySelector('.loading-state');
            if (loadingDiv) {
                container.removeChild(loadingDiv);
            }
            
            // Show error state
            const errorDiv = document.createElement('div');
            errorDiv.className = 'error-state';
            errorDiv.innerHTML = `
                <i class="fas fa-exclamation-triangle"></i>
                <p>Failed to load documents</p>
                <button onclick="loadFilesView('${section}', '${folderId}', ${page})" class="btn btn-primary">
                    <i class="fas fa-retry"></i> Retry
                </button>
            `;
            container.appendChild(errorDiv);
            
            showNotification('Failed to load documents', 'error');
        }
    }

    function createFolderElement(folder, section) {
        console.log('Creating folder element for folder:', folder);
        
        const folderEl = document.createElement('div');
        folderEl.className = 'folder';
        folderEl.setAttribute('data-id', folder._id);
        folderEl.style.cursor = 'pointer';
        
        // Add debug class to make folders visible
        folderEl.style.border = '1px solid #ccc';
        folderEl.style.padding = '15px';
        folderEl.style.margin = '10px';
        folderEl.style.backgroundColor = '#fff';
        folderEl.style.borderRadius = '5px';
        folderEl.style.boxShadow = '0 2px 4px rgba(0,0,0,0.1)';
        
        // Handle potential missing values
        const fileCount = state.files[folder._id]?.length || 0;
        let createdDate = 'Unknown date';
        try {
            if (folder.createdAt) {
                createdDate = new Date(folder.createdAt).toLocaleDateString('en-US', {
                    year: 'numeric',
                    month: 'short',
                    day: 'numeric',
                    hour: '2-digit',
                    minute: '2-digit'
                });
            }
        } catch (e) {
            console.error('Error formatting date:', e);
        }
        
        // Ensure we have owner information
        const ownerName = folder.owner_id?.name || 'Unknown';
        const ownerEmail = folder.owner_id?.email || 'No email';
        
        // Create the HTML with explicit styles for debugging
        folderEl.innerHTML = 
            '<div class="folder-header" style="margin-bottom: 10px;">' +
                '<div class="folder-title" style="display: flex; align-items: center; margin-bottom: 10px;">' +
                    '<i class="fas fa-folder folder-icon" style="color: #ffd700; font-size: 24px; margin-right: 10px;"></i>' +
                    '<span class="folder-name" style="font-size: 16px; font-weight: bold;">' + (folder.name || 'Unnamed Folder') + '</span>' +

                '</div>' +
                '<span class="file-count" style="color: #666;">' + fileCount + ' ' + (fileCount === 1 ? 'file' : 'files') + '</span>' +
            '</div>' +
            '<div class="folder-info" style="font-size: 14px; color: #666;">' +
                '<div class="info-row" style="margin-bottom: 5px;">' +
                    '<i class="fas fa-calendar" style="width: 20px;"></i>' +
                    '<small>Created: ' + createdDate + '</small>' +
                '</div>' +
                '<div class="info-row" style="margin-bottom: 5px;">' +
                    '<i class="fas fa-user" style="width: 20px;"></i>' +
                    '<small>Owner: ' + ownerName + '</small>' +
                '</div>' +
                '<div class="info-row" style="margin-bottom: 5px;">' +
                    '<i class="fas fa-envelope" style="width: 20px;"></i>' +
                    '<small>' + ownerEmail + '</small>' +
                '</div>' +
            '</div>' +
            '<div class="folder-actions" style="margin-top: 15px;">' +
                '<button class="btn btn-sm btn-outline-primary" style="margin-right: 5px;" title="Open folder">' +
                    '<i class="fas fa-folder-open"></i>' +
                '</button>' +
                '<button class="btn btn-sm btn-outline-secondary edit-folder-btn" style="margin-right: 5px;" title="Edit folder" data-folder-id="' + folder._id + '">' +
                    '<i class="fas fa-edit"></i>' +
                '</button>' +
                '<button class="btn btn-sm btn-outline-danger" title="Delete folder" data-folder-id="' + folder._id + '">' +
                    '<i class="fas fa-trash"></i>' +
                '</button>' +
            '</div>';
        
        // Add click event to open folder and show files
        const openFolderBtn = folderEl.querySelector('.btn-outline-primary');
        if (openFolderBtn) {
            openFolderBtn.addEventListener('click', function(e) {
                e.stopPropagation();
                state.navigationHistory.push({ ...state.currentPath });
                state.currentPath.folderId = folder._id;
                loadFilesView(section, folder._id);
            });
        }
        
        // Add delete event
        const deleteBtn = folderEl.querySelector('.btn-outline-danger[data-folder-id]');
        console.log('Delete button found:', deleteBtn); // Debug log
        if (deleteBtn) {
            deleteBtn.addEventListener('click', function(e) {
                console.log('Delete button clicked for folder:', folder._id); // Debug log
                e.stopPropagation();
                showConfirmModal(
                    'Delete Folder',
                    'Are you sure you want to delete "' + folder.name + '"?\n\n' +
                    'Owner: ' + (folder.owner_id?.name || 'Unknown') + '\n' +
                    'Created: ' + new Date(folder.createdAt).toLocaleDateString(),
                    () => {
                        console.log('Confirm callback triggered for folder:', folder._id); // Debug log
                        deleteFolder(folder._id);
                    }
                );
            });
        }

        // Add edit event
        const editBtn = folderEl.querySelector('.edit-folder-btn');
        if (editBtn) {
            editBtn.addEventListener('click', function(e) {
                e.stopPropagation();
                showEditFolderModal(folder);
            });
        }
        
        // Add hover effect
        folderEl.addEventListener('mouseover', function() {
            this.classList.add('folder-hover');
        });
        
        folderEl.addEventListener('mouseout', function() {
            this.classList.remove('folder-hover');
        });

        // Add create subfolder event
        const createSubfolderBtn = folderEl.querySelector('.create-subfolder');
        if (createSubfolderBtn) {
            createSubfolderBtn.addEventListener('click', function(e) {
                e.stopPropagation(); // Prevent folder from opening
                const parentId = this.getAttribute('data-folder-id');
                const parentName = this.getAttribute('data-folder-name');
                showSubfolderModal(parentId, parentName, section);
            });
        }
        
        return folderEl;
    }

    function createSubfolderElement(subfolder, section, parentFolderId) {
        const subfolderEl = document.createElement('div');
        subfolderEl.className = 'folder subfolder';
        subfolderEl.style.cursor = 'pointer';
        
        const fileCount = state.files[subfolder.id]?.length || 0;
        
        subfolderEl.innerHTML = `
            <div class="folder-header">
                <div>
                    <i class="fas fa-folder folder-icon"></i>
                    <span class="folder-name">${subfolder.name}</span>
                </div>
                <span class="file-count">${fileCount} ${fileCount === 1 ? 'file' : 'files'}</span>
            </div>
            <div class="folder-info">
                <small>Created: ${formatDate(subfolder.date)}</small>
            </div>
            <div class="folder-actions">
                <button class="btn btn-sm btn-outline" title="Open subfolder">
                    <i class="fas fa-folder-open"></i>
                </button>
                <button class="btn btn-sm btn-outline" title="Delete subfolder" data-subfolder-id="${subfolder.id}">
                    <i class="fas fa-trash"></i>
                </button>
            </div>
        `;
        
        // Add click event to open subfolder
        subfolderEl.addEventListener('click', function(e) {
            if (!e.target.closest('.folder-actions')) {
                state.currentPath.subFolderId = subfolder.id;
                loadFoldersView(section);
            }
        });
        
        // Add delete event
        const deleteBtn = subfolderEl.querySelector('[data-subfolder-id]');
        if (deleteBtn) {
            deleteBtn.addEventListener('click', function(e) {
                e.stopPropagation();
                showConfirmModal(
                    'Delete Subfolder',
                    `Are you sure you want to delete "${subfolder.name}" and all its files?`,
                    () => deleteSubfolder(parentFolderId, subfolder.id)
                );
            });
        }
        
        return subfolderEl;
    }

    function createFileElement(documentRecord, section) {
        const fileEl = document.createElement('div');
        fileEl.className = 'file-card';
        
        // Extract document data from the nested structure
        const docData = documentRecord.document_id || documentRecord;
        const fileInfo = docData.fileInfo || {};
        const owner = docData.owner_id || {};
        
        // Use document title or original filename
        const fileName = docData.title || fileInfo.originalName || 'Unknown File';
        const fileSize = fileInfo.size ? formatFileSize(fileInfo.size) : 'Unknown size';
        const uploadDate = fileInfo.uploadDate || docData.created_at || docData.createdAt;
        const currentStatus = docData.status || 'pending';
        const nextStatus = currentStatus === 'pending' ? 'completed' : 'pending';
        const statusBadgeClass = currentStatus === 'pending' ? 'badge-pending' : 'badge-completed';
        
        const fileIcon = getFileIcon(docData.file_url, fileName);
        
        fileEl.innerHTML = `
            <div class="file-header">
                <i class="fas ${fileIcon}"></i>
                <div>
                    <h6>${fileName}</h6>
                    <span class="badge ${statusBadgeClass}">${currentStatus}</span>
                </div>
            </div>
            <div class="file-info">
                <small>Size: ${fileSize}</small>
                <small>Owner: ${owner.name || 'Unknown'}</small>
                <small>Uploaded: ${formatDate(uploadDate)}</small>
                <small>Visibility: ${docData.visibility || 'private'}</small>
            </div>
            <div class="file-actions">
                <button class="btn btn-sm btn-outline" title="Download" data-action="download" data-file-id="${docData._id}">
                    <i class="fas fa-download"></i>
                </button>
                <button class="btn btn-sm btn-outline-primary" title="Update Status to ${nextStatus}" data-action="update-status" data-file-id="${docData._id}" data-target-status="${nextStatus}">
                    <i class="fas fa-sync-alt"></i> ${nextStatus === 'completed' ? 'Complete' : 'Pending'}
                </button>
                <button class="btn btn-sm btn-outline-danger" title="Delete" data-action="delete" data-file-id="${docData._id}">
                    <i class="fas fa-trash"></i>
                </button>
            </div>
        `;
        
        // Add action events
        fileEl.querySelectorAll('[data-action]').forEach(btn => {
            btn.addEventListener('click', function(e) {
                e.stopPropagation();
                const action = this.getAttribute('data-action');
                const fileId = this.getAttribute('data-file-id');
                const targetStatus = this.getAttribute('data-target-status');
                handleFileAction(action, fileId, docData, targetStatus);
            });
        });
        
        return fileEl;
    }

    function handleFileAction(action, fileId, file, targetStatus) {
        switch (action) {
            case 'download':
                showToast(`Downloading ${file.name || file.title || 'file'}...`, 'info');
                break;
            case 'update-status':
                showConfirmModal(
                    'Update File Status',
                    `Update "${file.name || file.title || 'file'}" status to ${targetStatus}?`,
                    () => updateFileStatus(fileId, targetStatus)
                );
                break;
            case 'delete':
                showConfirmModal(
                    'Delete File',
                    `Delete "${file.name || file.title || 'file'}"? This cannot be undone.`,
                    () => deleteFile(fileId)
                );
                break;
        }
    }

    async function updateFileStatus(fileId, newStatus) {
        try {
            console.log(`Updating file ${fileId} status to ${newStatus}`);
            
            const response = await fetch(`${baseURL}/api/documents/${fileId}/status`, {
                method: 'PUT',
                headers: {
                    'Authorization': `Bearer ${localStorage.getItem('token')}`,
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify({ status: newStatus })
            });

            if (!response.ok) {
                throw new Error(`HTTP error! status: ${response.status}`);
            }

            const result = await response.json();
            console.log('File status update result:', result);
            
            showToast(`File status updated to ${newStatus}`, 'success');
            
            // Reload the documents view to reflect changes
            loadDocumentsView();
            
        } catch (error) {
            console.error('Error updating file status:', error);
            showToast(`Error updating file status: ${error.message}`, 'error');
        }
    }

    function moveFile(fileId, targetSection) {
        // Find and move file (simulated)
        let foundFile = null;
        for (const folderId in state.files) {
            const fileIndex = state.files[folderId].findIndex(f => f.id === fileId);
            if (fileIndex !== -1) {
                foundFile = state.files[folderId][fileIndex];
                state.files[folderId].splice(fileIndex, 1);
                break;
            }
        }
        
        if (foundFile) {
            showToast(`File moved to ${targetSection} section!`, 'success');
            loadFoldersView(state.currentPath.section);
        } else {
            showToast('File not found', 'error');
        }
    }

    async function deleteFile(fileId) {
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            const response = await fetch(`${baseURL}/api/admin/documents/${fileId}`, {
                method: 'DELETE',
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                }
            });

            if (!response.ok) {
                const errorData = await response.json().catch(() => ({}));
                throw new Error(errorData.message || 'Failed to delete document');
            }

            // Refresh the current view
            await refreshCurrentView();
            
            showToast('Document deleted successfully', 'success');

        } catch (error) {
            console.error('Error deleting document:', error);
            showToast(error.message || 'Failed to delete document', 'error');
        }
    }

    async function createFolder() {
        if (!elements.folderSectionSelect || !elements.parentFolderSelect) return;
        
        const section = elements.folderSectionSelect.value;
        const nameInput = document.getElementById('folder-name');
        if (!nameInput) return;
        
        const name = nameInput.value.trim();
        
        if (!name) {
            showToast('Please enter a folder name', 'error');
            return;
        }

        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            console.log('Creating folder via API:', { name });

            const url = 'https://department-mangement-system-97wj.onrender.com/api/admin/folders';
            console.log('Request URL:', url);

            const response = await fetch(url, {
                method: 'POST',
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify({
                    name: name
                })
            });

            console.log('Create folder response status:', response.status);
            console.log('Create folder response ok:', response.ok);

            if (!response.ok) {
                const errorText = await response.text();
                console.error('API Error Response:', errorText);
                
                try {
                    const errorData = JSON.parse(errorText);
                    if (errorData.errors && Array.isArray(errorData.errors)) {
                        const errorMessages = errorData.errors.map(err => err.msg).join(', ');
                        throw new Error(errorMessages);
                    } else {
                        throw new Error(errorData.message || `Failed to create folder: ${response.status}`);
                    }
                } catch (parseError) {
                    throw new Error(`Failed to create folder: ${response.status} - ${errorText}`);
                }
            }

            const result = await response.json();
            console.log('Create folder response data:', result);

            if (result.success) {
                showToast(result.message || 'Folder created successfully', 'success');
                
                // Add to local state
                if (!state.folders) {
                    state.folders = [];
                }
                state.folders.push(result.data);
                
                // Refresh folder display
                await loadFolders();
                
                // Clear form
                nameInput.value = '';
                
                // Close modal if it exists
                const modal = document.getElementById('folder-modal');
                if (modal && modal.close) {
                    modal.close();
                }
            } else {
                throw new Error(result.message || 'Failed to create folder');
            }

        } catch (error) {
            console.error('Error creating folder:', error);
            showToast(error.message || 'Failed to create folder', 'error');
        }
    }

    // Initialize file upload functionality
    function initializeFileUpload() {
        const fileForm = document.getElementById('file-form');
        const fileUploadInput = document.getElementById('file-upload');
        const fileTitleInput = document.getElementById('file-title');
        
        if (fileForm && fileUploadInput) {
            fileUploadInput.addEventListener('change', (e) => {
                const file = e.target.files[0];
                if (file && !fileTitleInput.value) {
                    // Set default title from filename without extension
                    fileTitleInput.value = file.name.replace(/\.[^/.]+$/, "");
                }
            });

            fileForm.addEventListener('submit', handleFileUpload);
        }
    }

    // Show file upload modal for a specific folder
    window.showFileUploadModal = function(folderId, folderName) {
        const fileModal = document.getElementById('file-modal');
        const uploadFolderIdInput = document.getElementById('upload-folder-id');
        const selectedFolderName = document.getElementById('selected-folder-name');
        const fileForm = document.getElementById('file-form');
        
        if (fileModal && uploadFolderIdInput && selectedFolderName) {
            uploadFolderIdInput.value = folderId;
            selectedFolderName.textContent = folderName;
            fileForm.reset();
            fileModal.showModal();
        }
    };

    // Handle file upload
    async function handleFileUpload(e) {
        e.preventDefault();

        const fileModal = document.getElementById('file-modal');
        const fileUpload = document.getElementById('file-upload');
        const fileTitle = document.getElementById('file-title');
        const fileVisibility = document.getElementById('file-visibility');
        const folderId = document.getElementById('upload-folder-id').value;
        
        if (!fileUpload.files.length) {
            showToast('Please select a file to upload', 'error');
            return;
        }

        const file = fileUpload.files[0];
        const formData = new FormData();
        formData.append('file', file);
        formData.append('title', fileTitle.value);
        formData.append('visibility', fileVisibility.value);
        formData.append('folder_id', folderId);
        formData.append('status', 'pending');

        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            // Show loading state
            const submitBtn = e.target.querySelector('button[type="submit"]');
            const originalBtnText = submitBtn.innerHTML;
            submitBtn.disabled = true;
            submitBtn.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Uploading...';

            const response = await fetch(`${baseURL}/api/admin/documents`, {
                method: 'POST',
                headers: {
                    'Authorization': `Bearer ${token}`
                },
                body: formData
            });

            const result = await response.json();

            if (!response.ok) {
                throw new Error(result.message || 'Failed to upload document');
            }

            if (result.success) {
                showToast(result.message || 'Document uploaded successfully', 'success');
                fileModal.close();

                // Refresh the current folder view
                if (state.currentPath.folderId === folderId) {
                    loadFilesView(state.currentPath.section, folderId);
                }
            } else {
                throw new Error(result.message || 'Failed to upload document');
            }

        } catch (error) {
            console.error('Error uploading file:', error);
            showToast(error.message || 'Failed to upload document', 'error');
        } finally {
            // Reset loading state
            const submitBtn = e.target.querySelector('button[type="submit"]');
            submitBtn.disabled = false;
            submitBtn.innerHTML = '<i class="fas fa-upload"></i> Upload Document';
        }
    }

    function createFolderLocally(name, section) {
        const newFolder = {
            id: Date.now(),
            name: name,
            date: new Date().toISOString().split('T')[0],
            parentId: null
        };
        
        if (!state.folders[section]) state.folders[section] = [];
        state.folders[section].push(newFolder);
        state.files[newFolder.id] = [];
        
        // Update UI
        updateParentFolderOptions();
        loadFoldersView(section);
        
        // Close modal and reset form
        elements.folderModal?.close();
        if (elements.folderForm) elements.folderForm.reset();
        showToast(`Folder "${name}" created successfully`, 'success');
    }

    // Comprehensive Folder Management API Functions
    async function getFolders(options = {}) {
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            const {
                page = 1,
                limit = 10,
                search = ''
            } = options;

            const params = new URLSearchParams({
                page: page.toString(),
                limit: limit.toString()
            });

            if (search) params.append('search', search);

            console.log('Fetching folders:', { page, limit, search });

            const response = await fetch(`${baseURL}/api/admin/folders?${params.toString()}`, {
                method: 'GET',
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                }
            });

            if (!response.ok) {
                const errorData = await response.json().catch(() => ({}));
                throw new Error(errorData.message || `Failed to fetch folders: ${response.status}`);
            }

            const result = await response.json();
            return result;

        } catch (error) {
            console.error('Error fetching folders:', error);
            throw error;
        }
    }

    async function updateFolder(folderId, updateData) {
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            console.log('Updating folder:', { folderId, updateData });
            
            // Make sure status is capitalized to match API requirements
            const status = updateData.status.charAt(0).toUpperCase() + updateData.status.slice(1);

            const response = await fetch(`${baseURL}/api/admin/folders/${folderId}`, {
                method: 'PUT',
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify({
                    name: updateData.name,
                    status: status
                })
            });

            if (!response.ok) {
                const errorData = await response.json().catch(() => ({}));
                if (response.status === 404) {
                    throw new Error('Folder not found');
                }
                throw new Error(errorData.message || `Failed to update folder: ${response.status}`);
            }

            const result = await response.json();
            
            if (result.success) {
                showToast(result.message || `Folder updated successfully`, 'success');
                // Update local state
                updateFolderLocally(folderId, result.data);
            }

            return result;

        } catch (error) {
            console.error('Error updating folder:', error);
            
            if (error.message.includes('Failed to fetch')) {
                showToast('Network error: Unable to update folder. Please try again later.', 'error');
            } else {
                showToast('Failed to update folder: ' + error.message, 'error');
            }
            throw error;
        }
    }

    async function getFolderDocuments(folderId, options = {}) {
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            const { page = 1, limit = 10 } = options;

            const params = new URLSearchParams({
                page: page.toString(),
                limit: limit.toString()
            });

            console.log('Fetching folder documents:', { folderId, page, limit });

            const response = await fetch(`${baseURL}/api/admin/folders/${folderId}/documents?${params.toString()}`, {
                method: 'GET',
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                }
            });

            if (!response.ok) {
                const errorData = await response.json().catch(() => ({}));
                throw new Error(errorData.message || `Failed to fetch folder documents: ${response.status}`);
            }

            const result = await response.json();
            return result;

        } catch (error) {
            console.error('Error fetching folder documents:', error);
            throw error;
        }
    }

    // Helper functions for local operations
    function updateFolderLocally(folderId, updateData) {
        for (const section in state.folders) {
            const folders = state.folders[section];
            const folderIndex = folders.findIndex(f => f.id === folderId || f.id.toString() === folderId.toString());
            if (folderIndex !== -1) {
                folders[folderIndex] = { ...folders[folderIndex], ...updateData };
                loadFoldersView(section);
                break;
            }
        }
    }

    async function deleteFolder(folderId) {
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            console.log('Deleting folder:', folderId);

            const response = await fetch(`${baseURL}/api/admin/folders/${folderId}`, {
                method: 'DELETE',
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                }
            });

            if (!response.ok) {
                const errorData = await response.json().catch(() => ({}));
                throw new Error(errorData.message || `Failed to delete folder: ${response.status}`);
            }

            const result = await response.json();
            console.log('Delete folder response:', result);

            if (result.success) {
                showToast(result.message || 'Folder deleted successfully', 'success');
                // Refresh the current view
                await loadFoldersView(state.currentPath.section);
            } else {
                throw new Error(result.message || 'Failed to delete folder');
            }

        } catch (error) {
            console.error('Error deleting folder:', error);
            showToast(error.message || 'Failed to delete folder', 'error');
        }
    }

    async function deleteSubfolder(parentFolderId, subfolderId) {
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            const response = await fetch(`${baseURL}/api/admin/folders/${subfolderId}`, {
                method: 'DELETE',
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                }
            });

            if (!response.ok) {
                const errorData = await response.json().catch(() => ({}));
                throw new Error(errorData.message || 'Failed to delete subfolder');
            }

            // Refresh the current view
            await loadFoldersView(state.currentPath.section);
            showToast('Subfolder deleted successfully', 'success');

        } catch (error) {
            console.error('Error deleting subfolder:', error);
            showToast(error.message || 'Failed to delete subfolder', 'error');
        }
    }

    async function handleEditFolderSubmit(e) {
        e.preventDefault();
        
        const editFolderIdInput = document.getElementById('edit-folder-id');
        const editFolderNameInput = document.getElementById('edit-folder-name');
        const editModal = document.getElementById('edit-folder-modal');
        
        const folderId = editFolderIdInput.value.trim();
        const name = editFolderNameInput.value.trim();
        
        if (!name) {
            showToast('Please enter a folder name', 'error');
            return;
        }
        
        if (!folderId) {
            showToast('Invalid folder ID', 'error');
            return;
        }
        
        try {
            // Prepare update data
            const updateData = {
                name: name
            };
            
            // Call update function
            const result = await updateFolder(folderId, updateData);
            
            // Close modal and reset form if update was successful
            if (result.success && editModal) {
                editModal.close();
                e.target.reset();
            }
            
        } catch (error) {
            console.error('Error updating folder:', error);
            // Error is already handled in updateFolder function
        }
    }

    // Upload file function removed

    function showConfirmModal(title, message, confirmCallback) {
        console.log('showConfirmModal called:', { title, message }); // Debug log
        const confirmModalTitle = document.getElementById('confirm-modal-title');
        const confirmMessage = document.getElementById('confirm-message');
        const confirmModal = document.getElementById('confirm-modal');
        const confirmActionBtn = document.getElementById('confirm-action');
        
        if (confirmModalTitle) confirmModalTitle.textContent = title;
        if (confirmMessage) confirmMessage.textContent = message;
        if (confirmActionBtn) {
            console.log('Setting confirm callback'); // Debug log
            confirmActionBtn.confirmCallback = confirmCallback;
            
            // Ensure the event listener is attached
            confirmActionBtn.onclick = function() {
                console.log('Confirm button clicked directly'); // Debug log
                if (this.confirmCallback) {
                    this.confirmCallback();
                }
                if (confirmModal) {
                    confirmModal.close();
                }
            };
        } else {
            console.log('confirmActionBtn not found'); // Debug log
        }
        if (confirmModal) {
            console.log('Opening confirm modal'); // Debug log
            confirmModal.showModal();
        } else {
            console.log('confirmModal not found'); // Debug log
        }
    }

    function showToast(message, type = 'info', duration = 5000) {
        if (!elements.toastContainer) return;
        
        const toast = document.createElement('div');
        toast.className = `toast toast-${type}`;
        
        // Convert newlines to <br> tags for HTML display
        const formattedMessage = message.replace(/\n/g, '<br>');
        
        toast.innerHTML = `
            <div class="toast-icon">
                <i class="fas ${getToastIcon(type)}"></i>
            </div>
            <div class="toast-message">${formattedMessage}</div>
            <button class="toast-close">
                <i class="fas fa-times"></i>
            </button>
        `;
        
        const closeBtn = toast.querySelector('.toast-close');
        if (closeBtn) {
            closeBtn.addEventListener('click', () => toast.remove());
        }
        setTimeout(() => toast.remove(), duration);
        elements.toastContainer.appendChild(toast);
    }

    // Helper functions
    function getFileIcon(fileType, fileName) {
        if (!fileName || typeof fileName !== 'string') {
            return 'fa-file'; // Default icon for unknown file types
        }
        
        const extension = fileName.split('.').pop().toLowerCase();
        const iconMap = {
            pdf: 'fa-file-pdf',
            doc: 'fa-file-word', docx: 'fa-file-word',
            xls: 'fa-file-excel', xlsx: 'fa-file-excel',
            ppt: 'fa-file-powerpoint', pptx: 'fa-file-powerpoint',
            jpg: 'fa-file-image', jpeg: 'fa-file-image', png: 'fa-file-image', gif: 'fa-file-image',
            txt: 'fa-file-alt',
            zip: 'fa-file-archive', rar: 'fa-file-archive'
        };
        return iconMap[extension] || 'fa-file';
    }

    function getToastIcon(type) {
        const icons = {
            success: 'fa-check-circle',
            error: 'fa-exclamation-circle',
            warning: 'fa-exclamation-triangle',
            info: 'fa-info-circle'
        };
        return icons[type] || 'fa-info-circle';
    }

    function formatDate(dateString) {
        try {
            return new Date(dateString).toLocaleDateString(undefined, {
                year: 'numeric', 
                month: 'short', 
                day: 'numeric'
            });
        } catch (e) {
            return dateString;
        }
    }

    function formatFileSize(bytes) {
        if (typeof bytes !== 'number') return 'Unknown size';
        if (bytes === 0) return '0 Bytes';
        const k = 1024;
        const sizes = ['Bytes', 'KB', 'MB', 'GB'];
        const i = Math.floor(Math.log(bytes) / Math.log(k));
        return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + ' ' + sizes[i];
    }

    function capitalizeFirstLetter(string) {
        return string.charAt(0).toUpperCase() + string.slice(1);
    }

    function createEmptyState(message) {
        const emptyMessage = document.createElement('div');
        emptyMessage.className = 'empty-state';
        emptyMessage.innerHTML = `<p>${message}</p>`;
        return emptyMessage;
    }

    function updateParentFolderOptions() {
        if (!elements.folderSectionSelect || !elements.parentFolderSelect) return;
        
        const section = elements.folderSectionSelect.value;
        const folders = state.folders[section] || [];
        
        elements.parentFolderSelect.innerHTML = '<option value="">None (Main Folder)</option>';
        folders.forEach(folder => {
            const option = document.createElement('option');
            option.value = folder.id;
            option.textContent = folder.name;
            elements.parentFolderSelect.appendChild(option);
        });
    }

    function updateFileFolderOptions() {
        const fileFolderSelect = document.getElementById('file-folder');
        if (!fileFolderSelect) {
            console.error('File folder select element not found');
            return;
        }
        
        const section = state.currentPath.section;
        const folders = state.folders[section] || [];
        
        // Clear existing options
        fileFolderSelect.innerHTML = '<option value="">Select a folder</option>';
        
        // Add new options
        folders.forEach(folder => {
            console.log('Adding folder option:', folder); // Debug log
            const option = document.createElement('option');
            option.value = folder._id;  // Using the MongoDB _id
            option.textContent = `${folder.name} (${folder.owner_id.name})`;  // Show folder name and owner
            fileFolderSelect.appendChild(option);
        });
        
        // If we're in a specific folder context, select it
        if (state.currentPath.folderId) {
            fileFolderSelect.value = state.currentPath.folderId;
        }
    }

    // Document Search and Filter Functions
    function setupDocumentSearchAndFilter() {
        const searchForm = document.getElementById('search-documents-form');
        const searchInput = document.getElementById('document-search');
        const statusFilter = document.getElementById('document-status');
        
        if (!searchForm) {
            console.log('Search form not found');
            return;
        }
        
        // Search form submission
        searchForm.addEventListener('submit', function(e) {
            e.preventDefault();
            performDocumentSearch();
        });
        
        // Real-time filtering as user types (with debounce)
        let searchTimeout;
        
        function debounceSearch() {
            clearTimeout(searchTimeout);
            searchTimeout = setTimeout(() => {
                performDocumentSearch();
            }, 500);
        }
        
        if (searchInput) {
            searchInput.addEventListener('input', debounceSearch);
        }
        if (statusFilter) {
            statusFilter.addEventListener('change', performDocumentSearch);
        }
        
        function performDocumentSearch() {
            // Update search filters in state
            state.searchFilters = {
                search: searchInput?.value || '',
                status: statusFilter?.value || ''
            };
            
            console.log('Performing search with filters:', state.searchFilters);
            
            // Reload documents view with filters
            loadDocumentsView(1);
        }

        // Clear timeout when switching sections
        document.querySelectorAll('.nav-link').forEach(link => {
            link.addEventListener('click', () => {
                if (searchTimeout) {
                    clearTimeout(searchTimeout);
                }
            });
        });
    }

    // Student Promotion Functions
    async function setupPromotionHandler() {
        const promoteBtn = document.getElementById('promote-students-btn');
        const promoteModal = document.getElementById('promote-modal');
        const executePromotionBtn = document.getElementById('execute-promotion-btn');
        const resultsModal = document.getElementById('promotion-results-modal');

        if (!promoteBtn || !promoteModal || !executePromotionBtn || !resultsModal) {
            console.error('Promotion elements not found');
            return;
        }

        promoteBtn.addEventListener('click', async function() {
            try {
                // Show loading state
                const previewContent = document.getElementById('promotion-preview-content');
                previewContent.innerHTML = `
                    <div class="loading-state">
                        <i class="fas fa-spinner fa-spin"></i>
                        <p>Loading promotion preview...</p>
                    </div>
                `;

                // Show the modal
                promoteModal.showModal();

                // Fetch preview data
                const response = await fetch(`${baseURL}/api/admin/students/preview`, {
                    headers: {
                        'Authorization': `Bearer ${localStorage.getItem('token')}`,
                        'Content-Type': 'application/json'
                    }
                });

                if (!response.ok) {
                    throw new Error(`HTTP error! status: ${response.status}`);
                }

                const data = await response.json();
                console.log('Preview data:', data);

                // Render preview data
                previewContent.innerHTML = `
                    <div class="promotion-summary">
                        <div class="promotion-stat">
                            <i class="fas fa-users"></i>
                            <span>Total Active Students: ${data.summary.totalActiveStudents}</span>
                        </div>
                        <div class="promotion-stat">
                            <i class="fas fa-arrow-up"></i>
                            <span>Students to Promote: ${data.summary.studentsToPromote}</span>
                        </div>
                        <div class="promotion-stat">
                            <i class="fas fa-graduation-cap"></i>
                            <span>Students to Graduate: ${data.summary.studentsToGraduate}</span>
                        </div>
                    </div>

                    <div class="promotion-breakdown">
                        <h4>Level Breakdown</h4>
                        <div class="level-breakdown">
                            ${data.summary.levelBreakdown.map(level => `
                                <div class="level-card">
                                    <h4>
                                        <i class="fas fa-layer-group"></i>
                                        Level ${level.level}
                                    </h4>
                                    <div class="level-stat">
                                        <span>Students: ${level.count}</span>
                                        <span class="action-tag ${level.action.toLowerCase()}">
                                            ${level.action}
                                        </span>
                                    </div>
                                </div>
                            `).join('')}
                        </div>
                    </div>
                `;

            } catch (error) {
                console.error('Error loading promotion preview:', error);
                previewContent.innerHTML = `
                    <div class="error-state">
                        <i class="fas fa-exclamation-circle"></i>
                        <h3>Error Loading Preview</h3>
                        <p>${error.message}</p>
                        <button onclick="document.getElementById('promote-modal').close()" class="btn btn-primary">
                            Close
                        </button>
                    </div>
                `;
            }
        });

        executePromotionBtn.addEventListener('click', async function() {
            try {
                // Show loading state
                executePromotionBtn.disabled = true;
                executePromotionBtn.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Processing...';

                // Execute promotion
                const response = await fetch(`${baseURL}/api/admin/students/promote`, {
                    method: 'POST',
                    headers: {
                        'Authorization': `Bearer ${localStorage.getItem('token')}`,
                        'Content-Type': 'application/json'
                    },
                    body: JSON.stringify({
                        academic_year: new Date().getFullYear().toString()
                    })
                });

                if (!response.ok) {
                    throw new Error(`HTTP error! status: ${response.status}`);
                }

                const data = await response.json();
                console.log('Promotion results:', data);

                // Close preview modal and show results
                promoteModal.close();

                // Show results
                const resultsContent = document.getElementById('promotion-results-content');
                resultsContent.innerHTML = `
                    <div class="results-summary">
                        <h4>Promotion Complete</h4>
                        <p>Academic Year: ${data.summary.academicYear}</p>
                        <ul>
                            <li>Total Students Processed: ${data.summary.totalProcessed}</li>
                            <li>Successfully Promoted: ${data.summary.totalPromoted}</li>
                            <li>Graduated: ${data.summary.totalGraduated}</li>
                            <li>Errors: ${data.summary.totalErrors}</li>
                        </ul>
                    </div>
                    ${data.results.errors.length > 0 ? `
                        <div class="error-list">
                            <h4>Errors</h4>
                            ${data.results.errors.map(error => `
                                <div class="error-item">
                                    <strong>${error.studentId}</strong>: ${error.message}
                                </div>
                            `).join('')}
                        </div>
                    ` : ''}
                `;

                resultsModal.showModal();

                // Refresh student list to show updated levels
                loadStudentsData();

            } catch (error) {
                console.error('Error executing promotion:', error);
                showToast('Error executing promotion: ' + error.message, 'error');
            } finally {
                // Reset button state
                executePromotionBtn.disabled = false;
                executePromotionBtn.innerHTML = '<i class="fas fa-graduation-cap"></i> Execute Promotion';
            }
        });
    }

    // Document Sharing Functions
    function setupShareDocumentHandler() {
        const shareDocumentBtn = document.getElementById('share-document-btn');
        const shareDocumentModal = document.getElementById('share-document-modal');
        const shareDocumentForm = document.getElementById('share-document-form');
        const shareRecipientType = document.getElementById('share-recipient-type');
        
        // Share Document Button Handler
        if (shareDocumentBtn && shareDocumentModal) {
            shareDocumentBtn.addEventListener('click', function() {
                loadAvailableDocuments();
                loadAvailableFolders();
                shareDocumentModal.showModal();
            });
        }
        
        // Move Document Handler Setup
        setupMoveDocumentHandler();
        
        // Recipient Type Change Handler
        if (shareRecipientType) {
            shareRecipientType.addEventListener('change', function() {
                const departmentGroup = document.getElementById('share-department-group');
                const levelGroup = document.getElementById('share-level-group');
                const customGroup = document.getElementById('share-custom-group');
                
                // Hide all conditional groups
                if (departmentGroup) departmentGroup.style.display = 'none';
                if (levelGroup) levelGroup.style.display = 'none';
                if (customGroup) customGroup.style.display = 'none';
                
                // Show relevant group based on selection
                if (this.value === 'department' && departmentGroup) {
                    departmentGroup.style.display = 'block';
                } else if (this.value === 'level' && levelGroup) {
                    levelGroup.style.display = 'block';
                } else if (this.value === 'custom' && customGroup) {
                    customGroup.style.display = 'block';
                }
            });
        }
        
        // Form submission handler
        if (shareDocumentForm) {
            shareDocumentForm.addEventListener('submit', handleShareDocumentSubmit);
        }
    }

    // Load available documents for sharing
    function loadAvailableDocuments() {
        const searchInput = document.getElementById('share-document-search');
        const hiddenInput = document.getElementById('share-document-select');
        const resultsContainer = document.getElementById('share-document-results');
        
        if (!searchInput || !hiddenInput || !resultsContainer) return;
        
        let allDocuments = [];
        let selectedDocument = null;
        let highlightedIndex = -1;
        
        // Collect all documents from all folders
        Object.keys(state.files).forEach(folderId => {
            const folderFiles = state.files[folderId] || [];
            folderFiles.forEach(file => {
                allDocuments.push({
                    id: file.id,
                    name: file.name,
                    size: file.size,
                    folderId: folderId,
                    folderName: getFolderName(folderId),
                    uploadDate: file.uploadDate
                });
            });
        });
        
        // Search and filter documents
        async function searchDocuments(query) {
            if (!query.trim()) {
                return [];
            }
            
            try {
                const response = await fetch(`${baseURL}/api/admin/documents/search?query=${encodeURIComponent(query)}&limit=10`, {
                    method: 'GET',
                    headers: {
                        'Authorization': `Bearer ${token}`,
                        'Content-Type': 'application/json'
                    }
                });

                if (!response.ok) {
                    throw new Error('Failed to search documents');
                }

                const data = await response.json();
                return data.documents || [];
            } catch (error) {
                console.error('Error searching documents:', error);
                showNotification('Error searching documents', 'error');
                return [];
            }
        }
        
        // Display search results
        function displayResults(results) {
            resultsContainer.innerHTML = '';
            highlightedIndex = -1;
            
            if (results.length === 0) {
                if (searchInput.value.trim()) {
                    resultsContainer.innerHTML = '<div class="no-results">No documents found</div>';
                    resultsContainer.classList.add('show');
                } else {
                    resultsContainer.classList.remove('show');
                }
                return;
            }
            
            results.forEach((doc, index) => {
                const item = document.createElement('div');
                item.className = 'search-result-item';
                item.dataset.index = index;
                item.dataset.documentId = doc.id;
                item.dataset.folderId = doc.folderId;
                
                // Format upload date
                const uploadDate = doc.uploadDate ? new Date(doc.uploadDate).toLocaleDateString() : 'Unknown date';
                
                item.innerHTML = `
                    <div class="search-result-name">${doc.name}</div>
                    <div class="search-result-meta">${doc.size} • ${doc.folderName} • ${uploadDate}</div>
                `;
                
                // Click handler
                item.addEventListener('click', () => selectDocument(doc, item));
                
                resultsContainer.appendChild(item);
            });
            
            resultsContainer.classList.add('show');
        }
        
        // Select a document
        function selectDocument(doc, element) {
            selectedDocument = doc;
            // Clear the search input to show it's been selected
            searchInput.value = '';
            // Store the document ID
            hiddenInput.value = doc.id;
            // Hide the results
            resultsContainer.classList.remove('show');
            
            // Show selected document name in a more appropriate way
            const searchContainer = searchInput.closest('.search-input-container');
            let selectedLabel = searchContainer.querySelector('.selected-document');
            if (!selectedLabel) {
                selectedLabel = document.createElement('div');
                selectedLabel.className = 'selected-document';
                searchContainer.appendChild(selectedLabel);
            }
            selectedLabel.innerHTML = `Selected: <strong>${doc.name}</strong> <button type="button" class="clear-selection">&times;</button>`;
            
            // Add event listener to clear button
            selectedLabel.querySelector('.clear-selection').addEventListener('click', (e) => {
                e.preventDefault();
                selectedDocument = null;
                hiddenInput.value = '';
                selectedLabel.remove();
                searchInput.value = '';
                searchInput.focus();
            });

            // Mark as selected in results list
            document.querySelectorAll('.search-result-item').forEach(item => {
                item.classList.remove('selected');
            });
            if (element) {
                element.classList.add('selected');
            }
        }
        
        // Highlight navigation
        function highlightResult(direction) {
            const items = resultsContainer.querySelectorAll('.search-result-item');
            if (items.length === 0) return;
            
            // Remove current highlight
            if (highlightedIndex >= 0 && highlightedIndex < items.length) {
                items[highlightedIndex].classList.remove('highlighted');
            }
            
            // Update index
            if (direction === 'down') {
                highlightedIndex = (highlightedIndex + 1) % items.length;
            } else if (direction === 'up') {
                highlightedIndex = highlightedIndex <= 0 ? items.length - 1 : highlightedIndex - 1;
            }
            
            // Add new highlight
            if (highlightedIndex >= 0 && highlightedIndex < items.length) {
                items[highlightedIndex].classList.add('highlighted');
                items[highlightedIndex].scrollIntoView({ block: 'nearest' });
            }
        }
        
        // Select highlighted result
        function selectHighlighted() {
            const items = resultsContainer.querySelectorAll('.search-result-item');
            if (highlightedIndex >= 0 && highlightedIndex < items.length) {
                const item = items[highlightedIndex];
                const docId = item.dataset.documentId;
                const doc = allDocuments.find(d => d.id == docId);
                if (doc) {
                    selectDocument(doc, item);
                }
            }
        }
        
        // Input event handler
        searchInput.addEventListener('input', function() {
            const query = this.value;
            if (!query.trim()) {
                hiddenInput.value = '';
                selectedDocument = null;
                resultsContainer.classList.remove('show');
                return;
            }
            
            const results = searchDocuments(query);
            displayResults(results);
        });
        
        // Keyboard navigation
        searchInput.addEventListener('keydown', function(e) {
            const isResultsVisible = resultsContainer.classList.contains('show');
            
            if (!isResultsVisible) return;
            
            switch (e.key) {
                case 'ArrowDown':
                    e.preventDefault();
                    highlightResult('down');
                    break;
                case 'ArrowUp':
                    e.preventDefault();
                    highlightResult('up');
                    break;
                case 'Enter':
                    e.preventDefault();
                    selectHighlighted();
                    break;
                case 'Escape':
                    e.preventDefault();
                    resultsContainer.classList.remove('show');
                    this.blur();
                    break;
            }
        });
        
        // Hide results when clicking outside
        document.addEventListener('click', function(e) {
            if (!e.target.closest('.search-input-container')) {
                resultsContainer.classList.remove('show');
            }
        });
        
        // Focus handler to show results if there's a query
        searchInput.addEventListener('focus', function() {
            if (this.value.trim()) {
                const results = searchDocuments(this.value);
                displayResults(results);
            }
        });
        
        // Clear selection if input is manually cleared
        searchInput.addEventListener('blur', function() {
            // Small delay to allow for click events on results
            setTimeout(() => {
                if (!this.value.trim()) {
                    hiddenInput.value = '';
                    selectedDocument = null;
                }
            }, 150);
        });
    }
    
    // Helper function to get folder name by ID
    function getFolderName(folderId) {
        // Search in both pending and completed folders
        for (const section of ['pending', 'completed']) {
            const sectionFolders = state.folders[section] || [];
            const folder = sectionFolders.find(f => f.id == folderId);
            if (folder) {
                return `${folder.name} (${section})`;
            }
        }
        return 'Unknown Folder';
    }

    // Load available folders for sharing
    function loadAvailableFolders() {
        const folderSelect = document.getElementById('share-folder-select');
        if (!folderSelect) return;
        
        // Clear existing options except the first one
        while (folderSelect.options.length > 1) {
            folderSelect.remove(1);
        }
        
        // Add folders from both sections
        ['pending', 'completed'].forEach(section => {
            const sectionFolders = state.folders[section] || [];
            sectionFolders.forEach(folder => {
                const option = document.createElement('option');
                option.value = folder.id;
                option.textContent = `${folder.name} (${section})`;
                folderSelect.appendChild(option);
            });
        });
    }

    // Handle document sharing form submission
    async function handleShareDocumentSubmit(e) {
        e.preventDefault();
        
        try {
            // Get form values
            const documentId = document.getElementById('share-document-select').value;
            const documentSearch = document.getElementById('share-document-search').value;
            const recipientType = document.getElementById('share-recipient-type').value;
            
            // Basic validation
            if (!documentId || !documentSearch.trim()) {
                showToast('Please search for and select a document to share', 'error');
                return;
            }
            
            if (!recipientType) {
                showToast('Please select recipient type', 'error');
                return;
            }
            
            // Show loading state
            const submitBtn = e.target.querySelector('button[type="submit"]');
            if (submitBtn) {
                submitBtn.disabled = true;
                submitBtn.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Sharing...';
            }
            
            let userIds = [];
            
            // Get recipients based on type
            switch (recipientType) {
                case 'all':
                    const allUsers = await getAllUsers();
                    userIds = allUsers.map(user => user._id);
                    break;
                
                case 'students':
                    const students = await getStudents();
                    userIds = students.map(student => student._id);
                    break;
                
                case 'lecturers':
                    const lecturers = await getLecturers();
                    userIds = lecturers.map(lecturer => lecturer._id);
                    break;
                
                case 'department':
                    const departmentId = document.getElementById('share-department').value;
                    if (!departmentId) {
                        showToast('Please select a department', 'error');
                        return;
                    }
                    const deptUsers = await getUsersByDepartment(departmentId);
                    userIds = deptUsers.map(user => user._id);
                    break;
                
                case 'custom':
                    const customRecipients = document.getElementById('share-custom-recipients').value;
                    if (!customRecipients) {
                        showToast('Please enter recipient emails', 'error');
                        return;
                    }
                    const emails = customRecipients.split(',').map(email => email.trim());
                    const customUsers = await getUsersByEmails(emails);
                    userIds = customUsers.map(user => user._id);
                    break;
            }
            
            // Share document with selected users
            await shareDocumentWithUsers(documentId, userIds);
            
            // Close modal and reset form
            const modal = document.getElementById('share-document-modal');
            if (modal) modal.close();
            if (e.target) e.target.reset();
            
        } catch (error) {
            showToast(error.message || 'Failed to share document', 'error');
        } finally {
            // Reset submit button
            const submitBtn = e.target.querySelector('button[type="submit"]');
            if (submitBtn) {
                submitBtn.disabled = false;
                submitBtn.innerHTML = '<i class="fas fa-share-alt"></i> Share Document';
            }
        }
    }

    // Function to get users by role (for sharing documents)
    async function getUsersByRole(role) {
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            console.log('Getting users by role:', role);

            // Use the same API endpoint as the lecturer section
            const url = `https://department-mangement-system-97wj.onrender.com/api/admin/users/search?role=${role}`;
            console.log('Request URL:', url);

            const response = await fetch(url, {
                method: 'GET',
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                }
            });

            if (!response.ok) {
                const errorText = await response.text();
                console.error('API Error Response:', errorText);
                throw new Error(`Failed to fetch ${role}s: ${response.status} - ${errorText}`);
            }

            const data = await response.json();
            console.log(`${role}s API response data:`, data);

            // Handle different response formats (same as loadLecturers function)
            let users = [];
            if (Array.isArray(data)) {
                users = data;
            } else if (data.success && data.data && data.data.users && Array.isArray(data.data.users)) {
                users = data.data.users;
            } else if (data.data && data.data.users && Array.isArray(data.data.users)) {
                users = data.data.users;
            } else if (data.users && Array.isArray(data.users)) {
                users = data.users;
            } else if (data.data && Array.isArray(data.data)) {
                users = data.data;
            } else if (data.results && Array.isArray(data.results)) {
                users = data.results;
            } else {
                console.warn('Unexpected response format:', data);
                users = [];
            }

            console.log(`Found ${users.length} ${role}s:`, users);

            return {
                success: true,
                data: { users: users }
            };
        } catch (error) {
            console.error('Error getting users by role:', error);
            throw error;
        }
    }

    // Function to get users by department
    async function getUsersByDepartment(departmentId) {
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            console.log('Getting users by department:', departmentId);

            // Use the same API base URL with department filter
            const url = `https://department-mangement-system-97wj.onrender.com/api/admin/users/search?department_id=${departmentId}`;
            console.log('Request URL:', url);

            const response = await fetch(url, {
                method: 'GET',
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                }
            });

            if (!response.ok) {
                const errorText = await response.text();
                console.error('API Error Response:', errorText);
                throw new Error(`Failed to fetch department users: ${response.status} - ${errorText}`);
            }

            const data = await response.json();
            console.log('Department users API response data:', data);

            // Handle different response formats (same as loadLecturers function)
            let users = [];
            if (Array.isArray(data)) {
                users = data;
            } else if (data.success && data.data && data.data.users && Array.isArray(data.data.users)) {
                users = data.data.users;
            } else if (data.data && data.data.users && Array.isArray(data.data.users)) {
                users = data.data.users;
            } else if (data.users && Array.isArray(data.users)) {
                users = data.users;
            } else if (data.data && Array.isArray(data.data)) {
                users = data.data;
            } else if (data.results && Array.isArray(data.results)) {
                users = data.results;
            } else {
                console.warn('Unexpected response format:', data);
                users = [];
            }

            console.log(`Found ${users.length} users in department:`, users);

            return {
                success: true,
                data: { users: users }
            };
        } catch (error) {
            console.error('Error getting users by department:', error);
            throw error;
        }
    }

    // Function to get users by level
    async function getUsersByLevel(level) {
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            console.log('Getting users by level:', level);

            // Use the same API base URL with level filter
            const url = `https://department-mangement-system-97wj.onrender.com/api/admin/users/search?level=${level}`;
            console.log('Request URL:', url);

            const response = await fetch(url, {
                method: 'GET',
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                }
            });

            if (!response.ok) {
                const errorText = await response.text();
                console.error('API Error Response:', errorText);
                throw new Error(`Failed to fetch level users: ${response.status} - ${errorText}`);
            }

            const data = await response.json();
            console.log('Level users API response data:', data);

            // Handle different response formats (same as loadLecturers function)
            let users = [];
            if (Array.isArray(data)) {
                users = data;
            } else if (data.success && data.data && data.data.users && Array.isArray(data.data.users)) {
                users = data.data.users;
            } else if (data.data && data.data.users && Array.isArray(data.data.users)) {
                users = data.data.users;
            } else if (data.users && Array.isArray(data.users)) {
                users = data.users;
            } else if (data.data && Array.isArray(data.data)) {
                users = data.data;
            } else if (data.results && Array.isArray(data.results)) {
                users = data.results;
            } else {
                console.warn('Unexpected response format:', data);
                users = [];
            }

            console.log(`Found ${users.length} users at level ${level}:`, users);

            return {
                success: true,
                data: { users: users }
            };
        } catch (error) {
            console.error('Error getting users by level:', error);
            throw error;
        }
    }

    // Function to get all users
    async function getAllUsers() {
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            console.log('Getting all users');

            // Use the same API base URL but without role filter to get all users
            const url = 'https://department-mangement-system-97wj.onrender.com/api/admin/users/search';
            console.log('Request URL:', url);

            const response = await fetch(url, {
                method: 'GET',
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                }
            });

            if (!response.ok) {
                const errorText = await response.text();
                console.error('API Error Response:', errorText);
                throw new Error(`Failed to fetch all users: ${response.status} - ${errorText}`);
            }

            const data = await response.json();
            console.log('All users API response data:', data);

            // Handle different response formats (same as loadLecturers function)
            let users = [];
            if (Array.isArray(data)) {
                users = data;
            } else if (data.success && data.data && data.data.users && Array.isArray(data.data.users)) {
                users = data.data.users;
            } else if (data.data && data.data.users && Array.isArray(data.data.users)) {
                users = data.data.users;
            } else if (data.users && Array.isArray(data.users)) {
                users = data.users;
            } else if (data.data && Array.isArray(data.data)) {
                users = data.data;
            } else if (data.results && Array.isArray(data.results)) {
                users = data.results;
            } else {
                console.warn('Unexpected response format:', data);
                users = [];
            }

            console.log(`Found ${users.length} total users:`, users);

            return {
                success: true,
                data: { users: users }
            };
        } catch (error) {
            console.error('Error getting all users:', error);
            throw error;
        }
    }

    // Share document API call
    async function shareDocument(shareData) {
        console.log('=== shareDocument function called ===');
        console.log('shareData received:', shareData);
        
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }
            
            console.log('Sharing document with data:', shareData);
            
            // Get document details
            const document = findDocumentById(shareData.documentId);
            if (!document) {
                throw new Error('Document not found');
            }
            
            // Collect user IDs based on recipient type
            // Fetch actual users from the API instead of using hardcoded IDs
            let userIds = [];
            
            if (shareData.recipientType === 'custom') {
                // For custom recipients, convert emails to user IDs
                // In production, you would look up user IDs by email
                const emails = shareData.recipients || [];
                userIds = emails.map((email, index) => `60d0fe4f5311236168a109c${(index + 12).toString(16)}`);
            } else {
                // Fetch actual users based on recipient type
                console.log('Fetching users for recipient type:', shareData.recipientType);
                
                try {
                    let usersResult;
                    
                    switch (shareData.recipientType) {
                        case 'all':
                            usersResult = await getAllUsers();
                            break;
                        case 'role':
                            if (shareData.role === 'Lecturer') {
                                usersResult = await getUsersByRole('Lecturer');
                            } else if (shareData.role === 'Student') {
                                usersResult = await getUsersByRole('Student');
                            }
                            break;
                        case 'department':
                            usersResult = await getUsersByDepartment(shareData.departmentId);
                            break;
                        case 'level':
                            usersResult = await getUsersByLevel(shareData.level);
                            break;
                        default:
                            throw new Error('Invalid recipient type');
                    }
                    
                    if (usersResult && usersResult.success && usersResult.data && usersResult.data.users) {
                        userIds = usersResult.data.users.map(user => user._id);
                        console.log(`Found ${userIds.length} users for sharing:`, userIds);
                    } else {
                        throw new Error('No users found for the specified criteria');
                    }
                    
                } catch (fetchError) {
                    console.error('Error fetching users:', fetchError);
                    showToast('Error fetching users: ' + fetchError.message, 'error');
                    throw fetchError;
                }
            }
            
            if (userIds.length === 0) {
                throw new Error('No recipients specified for sharing');
            }
            
            // Use the proper document sharing API
            const result = await shareDocumentWithUsers(shareData.documentId, userIds);
            
            // Update state to track shared documents
            if (!state.sharedDocuments) {
                state.sharedDocuments = [];
            }
            state.sharedDocuments.push({
                documentId: shareData.documentId,
                recipients: userIds,
                sharedAt: new Date().toISOString(),
                document: document
            });
            
            showToast(`Document "${document.name}" shared successfully`, 'success');
            
            return result;
            
        } catch (error) {
            console.error('Error sharing document:', error);
            throw error;
        }
    }

    // Helper function to find document by ID
    function findDocumentById(documentId) {
        for (const folderId in state.files) {
            const folderFiles = state.files[folderId] || [];
            const document = folderFiles.find(file => file.id == documentId);
            if (document) {
                return document;
            }
        }
        return null;
    }

    // Move Document Functions
    function setupMoveDocumentHandler() {
        const moveDocumentBtn = document.getElementById('move-document-btn');
        
        if (moveDocumentBtn) {
            moveDocumentBtn.addEventListener('click', function() {
                showMoveDocumentModal();
            });
        }
    }

    function showMoveDocumentModal() {
        // Create move document modal
        const moveModal = document.createElement('dialog');
        moveModal.className = 'modal';
        moveModal.id = 'move-document-modal';
        moveModal.innerHTML = `
            <div class="modal-content">
                <button class="close" aria-label="Close dialog">&times;</button>
                <div class="form-container">
                    <div class="form-header">
                        <h3>Move Document</h3>
                        <p>Select a document and destination folder</p>
                    </div>
                    <form id="move-document-form">
                        <div class="form-group">
                            <label for="move-document-select">Select Document:</label>
                            <select id="move-document-select" class="form-control" required>
                                <option value="">-- Select a document --</option>
                            </select>
                        </div>
                        
                        <div class="form-group">
                            <label for="move-destination-folder">Destination Folder:</label>
                            <select id="move-destination-folder" class="form-control" required>
                                <option value="">-- Select destination folder --</option>
                            </select>
                        </div>
                        
                        <div class="form-actions">
                            <button type="button" class="btn btn-outline cancel-move">Cancel</button>
                            <button type="submit" class="btn btn-primary">
                                <i class="fas fa-arrows-alt"></i> Move Document
                            </button>
                        </div>
                    </form>
                </div>
            </div>
        `;
        
        document.body.appendChild(moveModal);
        
        // Load available documents and folders
        loadMoveDocuments();
        loadDestinationFolders();
        
        // Debug: Log current state
        console.log('Current state.folders:', state.folders);
        console.log('Current state.files:', state.files);
        
        // Show modal
        moveModal.showModal();
        
        // Close button
        const closeBtn = moveModal.querySelector('.close');
        const cancelBtn = moveModal.querySelector('.cancel-move');
        
        function closeModal() {
            moveModal.close();
            document.body.removeChild(moveModal);
        }
        
        closeBtn.addEventListener('click', closeModal);
        cancelBtn.addEventListener('click', closeModal);
        
        // Handle form submission
        const form = moveModal.querySelector('#move-document-form');
        form.addEventListener('submit', async (e) => {
            e.preventDefault();
            
            const documentId = document.getElementById('move-document-select').value;
            const folderId = document.getElementById('move-destination-folder').value;
            
            try {
                await moveDocument(documentId, folderId);
                closeModal();
                
                // Refresh the documents view
                if (typeof refreshDocuments === 'function') {
                    refreshDocuments();
                }
            } catch (error) {
                console.error('Error moving document:', error);
            }
        });
    }

    function loadMoveDocuments() {
        const select = document.getElementById('move-document-select');
        if (!select) return;
        
        // Clear existing options
        select.innerHTML = '<option value="">-- Select a document --</option>';
        
        // Load documents from all folders
        for (const folderId in state.files) {
            const folderFiles = state.files[folderId] || [];
            
            // Find folder name by searching through sections
            let folderName = 'Unknown Folder';
            for (const section in state.folders) {
                const sectionFolders = state.folders[section] || [];
                const folder = sectionFolders.find(f => f.id == folderId);
                if (folder) {
                    folderName = folder.name;
                    break;
                }
            }
            
            folderFiles.forEach(file => {
                if (file.type !== 'folder') {
                    const option = document.createElement('option');
                    option.value = file.id;
                    option.textContent = `${file.name} (in ${folderName})`;
                    select.appendChild(option);
                }
            });
        }
        
        console.log('Loaded documents for move:', select.options.length - 1, 'documents available');
    }

    function loadDestinationFolders() {
        const select = document.getElementById('move-destination-folder');
        if (!select) return;
        
        // Clear existing options
        select.innerHTML = '<option value="">-- Select destination folder --</option>';
        
        // Load available folders from both pending and completed sections
        let folderCount = 0;
        for (const section in state.folders) {
            const sectionFolders = state.folders[section] || [];
            sectionFolders.forEach(folder => {
                if (folder && folder.id) {
                    const option = document.createElement('option');
                    option.value = folder.id;
                    option.textContent = `${folder.name} (${section})`;
                    select.appendChild(option);
                    folderCount++;
                }
            });
        }
        
        // If no folders found, add some default options or helpful message
        if (folderCount === 0) {
            console.warn('No folders found in state.folders:', state.folders);
            const helpOption = document.createElement('option');
            helpOption.value = '';
            helpOption.textContent = '-- No folders available. Create a folder first --';
            helpOption.disabled = true;
            select.appendChild(helpOption);
        }
        
        console.log('Loaded destination folders:', folderCount, 'folders available');
    }

    async function moveDocument(documentId, folderId) {
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            console.log('Moving document:', { documentId, folderId });

            const response = await fetch(`${baseURL}/api/admin/documents/${documentId}/move`, {
                method: 'POST',
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify({
                    folder_id: folderId
                })
            });

            if (response.status === 404) {
                throw new Error('Move document functionality is not available at this time. Please contact your system administrator.');
            }

            if (!response.ok) {
                const errorData = await response.json().catch(() => ({}));
                throw new Error(errorData.message || `Failed to move document: ${response.status}`);
            }

            const result = await response.json();
            
            if (result.success) {
                const documentName = findDocumentById(documentId)?.name || 'Document';
                const folderName = state.folders[folderId]?.name || 'Unknown Folder';
                showToast(`"${documentName}" moved to "${folderName}" successfully`, 'success');
            } else {
                throw new Error(result.message || 'Failed to move document');
            }

            return result;
        } catch (error) {
            console.error('Error moving document:', error);
            
            if (error.message.includes('Failed to fetch')) {
                showToast('Network error: Unable to move document. Please try again later.', 'error');
            } else {
                showToast('Failed to move document: ' + error.message, 'error');
            }
            throw error;
        }
    }

    // Enhanced Document Sharing with User IDs
    // Get all users
    async function getAllUsers() {
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            const response = await fetch(`${baseURL}/api/admin/users/search`, {
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                }
            });

            if (!response.ok) {
                throw new Error('Failed to fetch users');
            }

            const data = await response.json();
            return data.data?.users || data.users || [];
        } catch (error) {
            console.error('Error getting users:', error);
            throw error;
        }
    }

    // Get students
    async function getStudents() {
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            const response = await fetch(`${baseURL}/api/admin/users/search?role=Student`, {
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                }
            });

            if (!response.ok) {
                throw new Error('Failed to fetch students');
            }

            const data = await response.json();
            return data.data?.users || data.users || [];
        } catch (error) {
            console.error('Error getting students:', error);
            throw error;
        }
    }

    // Get lecturers
    async function getLecturers() {
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            const response = await fetch(`${baseURL}/api/admin/users/search?role=Lecturer`, {
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                }
            });

            if (!response.ok) {
                throw new Error('Failed to fetch lecturers');
            }

            const data = await response.json();
            return data.data?.users || data.users || [];
        } catch (error) {
            console.error('Error getting lecturers:', error);
            throw error;
        }
    }

    // Get users by department
    async function getUsersByDepartment(departmentId) {
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            const response = await fetch(`${baseURL}/api/admin/users/search?department_id=${departmentId}`, {
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                }
            });

            if (!response.ok) {
                throw new Error('Failed to fetch department users');
            }

            const data = await response.json();
            return data.data?.users || data.users || [];
        } catch (error) {
            console.error('Error getting department users:', error);
            throw error;
        }
    }

    // Get students by level
    async function getStudentsByLevel(level) {
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            const response = await fetch(`${baseURL}/api/admin/users/search?role=Student&level=${level}`, {
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                }
            });

            if (!response.ok) {
                throw new Error('Failed to fetch level students');
            }

            const data = await response.json();
            return data.data?.users || data.users || [];
        } catch (error) {
            console.error('Error getting level students:', error);
            throw error;
        }
    }

    // Get users by emails
    async function getUsersByEmails(emails) {
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            // Get all users and filter by email
            const users = await getAllUsers();
            return users.filter(user => emails.includes(user.email));
        } catch (error) {
            console.error('Error getting users by email:', error);
            throw error;
        }
    }

    // Share document with users - Simplified version that only sends user_ids array
    async function shareDocumentWithUsers(documentId, userIds) {
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            if (!Array.isArray(userIds) || userIds.length === 0) {
                throw new Error('No recipients specified');
            }

            const response = await fetch(`${baseURL}/api/admin/documents/${documentId}/share`, {
                method: 'POST',
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify({
                    user_ids: userIds
                })
            });

            if (!response.ok) {
                throw new Error('Failed to share document');
            }

            const result = await response.json();
            showToast('Document shared successfully', 'success');
            return result;
        } catch (error) {
            showToast(error.message || 'Failed to share document', 'error');
            throw error;
        }
    }

    // Function to get document shares
    async function getDocumentShares(documentId) {
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            console.log('Getting document shares:', { documentId });

            // Use the full API URL consistent with other API calls
            const url = `https://department-mangement-system-97wj.onrender.com/api/admin/documents/${documentId}/shares`;
            console.log('Request URL:', url);

            const response = await fetch(url, {
                method: 'GET',
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                }
            });

            if (response.status === 404) {
                throw new Error('Document shares functionality is not available at this time.');
            }

            if (!response.ok) {
                const errorData = await response.json().catch(() => ({}));
                throw new Error(errorData.message || `Failed to get document shares: ${response.status}`);
            }

            const result = await response.json();
            return result;
        } catch (error) {
            console.error('Error getting document shares:', error);
            throw error;
        }
    }

    // Function to remove document share
    async function removeDocumentShare(documentId, shareId) {
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            console.log('Removing document share:', { documentId, shareId });

            // Use the full API URL consistent with other API calls
            const url = `https://department-mangement-system-97wj.onrender.com/api/admin/documents/${documentId}/shares/${shareId}`;
            console.log('Request URL:', url);

            const response = await fetch(url, {
                method: 'DELETE',
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                }
            });

            if (response.status === 404) {
                throw new Error('Remove document share functionality is not available at this time.');
            }

            if (!response.ok) {
                const errorData = await response.json().catch(() => ({}));
                throw new Error(errorData.message || `Failed to remove document share: ${response.status}`);
            }

            const result = await response.json();
            
            if (result.success) {
                showToast('Document share removed successfully', 'success');
            }

            return result;
        } catch (error) {
            console.error('Error removing document share:', error);
            
            if (error.message.includes('Failed to fetch')) {
                showToast('Network error: Unable to remove document share. Please try again later.', 'error');
            } else {
                showToast('Failed to remove document share: ' + error.message, 'error');
            }
            throw error;
        }
    }

    // Function to get files shared with the current user
    async function getSharedFiles(page = 1, limit = 10) {
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            console.log('Getting shared files:', { page, limit });

            // Use the full API URL consistent with other API calls
            const url = `https://department-mangement-system-97wj.onrender.com/api/files/shared?page=${page}&limit=${limit}`;
            console.log('Request URL:', url);

            const response = await fetch(url, {
                method: 'GET',
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                }
            });

            if (response.status === 404) {
                throw new Error('Shared files functionality is not available at this time.');
            }

            if (!response.ok) {
                const errorData = await response.json().catch(() => ({}));
                throw new Error(errorData.message || `Failed to get shared files: ${response.status}`);
            }

            const result = await response.json();
            return result;
        } catch (error) {
            console.error('Error getting shared files:', error);
            throw error;
        }
    }

    // Document Management API Functions
    async function getAdminDocuments(options = {}) {
        try {
            const token = localStorage.getItem('token');
            if (!token) {
                throw new Error('Authentication required');
            }

            const {
                page = 1,
                limit = 10,
                search = '',
                visibility = ''
            } = options;

            const params = new URLSearchParams({
                page: page.toString(),
                limit: limit.toString()
            });

            if (search) params.append('search', search);
            if (visibility) params.append('visibility', visibility);

            console.log('Fetching admin documents:', { page, limit, search, visibility });

            const response = await fetch(`${baseURL}/api/admin/documents?${params.toString()}`, {
                method: 'GET',
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                }
            });

            if (!response.ok) {
                const errorData = await response.json().catch(() => ({}));
                throw new Error(errorData.message || `Failed to fetch documents: ${response.status}`);
            }

            const result = await response.json();
            return result;

        } catch (error) {
            console.error('Error fetching admin documents:', error);
            throw error;
        }
    }

// Main initialization point
document.addEventListener('DOMContentLoaded', () => {
    try {
        // Check authentication first
        const token = localStorage.getItem('token');
        const userData = localStorage.getItem('userData');
        
        if (!token || !userData) {
            console.log('Debug - Missing auth:', { token: !!token, userData: !!userData });
            window.location.href = 'login.html';
            return;
        }

        let user;
        try {
            user = JSON.parse(userData);
            console.log('Debug - User data on load:', user);
            
            if (!user.role || !['admin', 'Admin'].includes(user.role)) {
                console.log('Debug - Invalid role:', user.role);
                window.location.href = 'login.html';
                return;
            }
        } catch (e) {
            console.error('Debug - Error parsing user data on load:', e);
            window.location.href = 'login.html';
            return;
        }
        
        // Initialize the application
        initializeApp();
        
        // Set up all event handlers
        setupNotificationTypeHandler();
        setupShareDocumentHandler();
        setupDocumentSearchAndFilter();
        setupPromotionHandler();

        // File Download Function
        window.downloadFile = async function(fileId, fileName) {
            try {
                const token = localStorage.getItem('token');
                if (!token) {
                    throw new Error('Authentication required. Please log in again.');
                }

                // Show loading toast
                showToast('Preparing download...', 'info');

                // Make the download request
                if (!fileId) {
                    throw new Error('No file URL provided');
                }

                console.log('Attempting to download file with ID:', fileId); // Debug log
                const apiUrl = `https://department-mangement-system-97wj.onrender.com/api/files/download/${fileId}`;
                console.log('Download URL:', apiUrl); // Debug log

                const response = await fetch(apiUrl, {
                    headers: {
                        'Authorization': `Bearer ${token}`
                    }
                });

                if (!response.ok) {
                    const errorData = await response.json();
                    throw new Error(errorData.message || 'Failed to download file');
                }

                // Get the file content
                const blob = await response.blob();
                
                // Create a download link
                const blobUrl = window.URL.createObjectURL(blob);
                const link = document.createElement('a');
                link.href = blobUrl;
                link.download = fileName;
                
                // Append to document, click and cleanup
                document.body.appendChild(link);
                link.click();
                document.body.removeChild(link);
                window.URL.revokeObjectURL(downloadUrl);

                showToast('Download started successfully', 'success');
            } catch (error) {
                console.error('Error downloading file:', error);
                showToast(`Failed to download file: ${error.message}`, 'error');
            }
        };
        
        // Show initial state loaded message
        showToast('Dashboard initialized successfully', 'success');
    } catch (error) {
        console.error('Error initializing dashboard:', error);
        showToast('Error initializing dashboard. Please refresh the page.', 'error');
    }
});