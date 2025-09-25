// Global variable to store the currently selected document
let selectedDocument = null;

// Function to fetch document details from API
async function fetchDocumentDetails(documentId) {
    try {
        const token = localStorage.getItem('token');
        if (!token) {
            throw new Error('Authentication required');
        }

        const response = await fetch(`https://department-mangement-system-97wj.onrender.com/api/admin/documents/${documentId}`, {
            method: 'GET',
            headers: {
                'Authorization': `Bearer ${token}`,
                'Content-Type': 'application/json'
            }
        });

        if (!response.ok) {
            const data = await response.json();
            throw new Error(data.message || 'Failed to fetch document details');
        }

        const data = await response.json();
        return data.document || data; // Handle different API response formats
    } catch (error) {
        console.error('Error fetching document details:', error);
        showToast(error.message || 'Failed to fetch document details', 'error');
        throw error;
    }
}

// Function to display selected document info
function updateSelectedDocumentDisplay() {
    const selectedDocInfo = document.getElementById('selected-document-info');
    const selectedDocName = document.getElementById('selected-document-name');
    const selectedDocId = document.getElementById('share-document-id');
    
    if (selectedDocument) {
        selectedDocName.textContent = selectedDocument.name || selectedDocument.title;
        selectedDocId.value = selectedDocument._id || selectedDocument.id;
        selectedDocInfo.classList.add('has-document');
    } else {
        selectedDocName.textContent = 'No document selected';
        selectedDocId.value = '';
        selectedDocInfo.classList.remove('has-document');
    }
}

// Function to set selected document
function setSelectedDocument(document) {
    try {
        selectedDocument = document;
        updateSelectedDocumentDisplay();
    } catch (error) {
        console.error('Error setting selected document:', error);
        showToast('Failed to set document details', 'error');
        clearSelectedDocument();
    }
}

// Function to clear selected document
function clearSelectedDocument() {
    selectedDocument = null;
    updateSelectedDocumentDisplay();
    
    const selectedDocInfo = document.getElementById('selected-document-info');
    if (selectedDocInfo) {
        selectedDocInfo.classList.remove('loading');
    }
}
async function handleShareDocumentSubmit(e) {
    try {
        e.preventDefault();

        // Get the document ID from the hidden input
        const documentId = document.getElementById('share-document-id').value;
        console.log('Document ID from form:', documentId);
        
        if (!documentId) {
            showToast('No document selected for sharing', 'error');
            return;
        }
        
        // Get document details from selectedDocument global
        if (!selectedDocument || !selectedDocument._id) {
            showToast('No document selected for sharing. Please select a document first.', 'error');
            return;
        }
        
        // Ensure we're using the correct document ID
        if (documentId !== (selectedDocument._id || selectedDocument.id)) {
            console.warn('Document ID mismatch:', {
                formId: documentId,
                selectedDocId: selectedDocument._id || selectedDocument.id
            });
        }

        // Get and validate recipient type
        const recipientType = document.getElementById('share-recipient-type').value;
        if (!recipientType) {
            showToast('Please select recipient type', 'error');
            return;
        }

        // Show loading state
        const submitBtn = document.querySelector('#share-document-form button[type="submit"]');
        submitBtn.disabled = true;
        submitBtn.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Sharing document...';

        // Initialize arrays for collecting user data
        let userIds = [];
        let departmentId = null;
        
        // Get token for API requests
        const token = localStorage.getItem('token');
        if (!token) {
            showToast('Authentication required', 'error');
            return;
        }

        // Get base URL for API requests
        const baseApiUrl = 'https://department-mangement-system-97wj.onrender.com/api/admin/users/search';

        // Build appropriate API URL based on recipient type
        let apiUrl = baseApiUrl;
        switch (recipientType) {
            case 'all':
                // Fetch all users
                try {
                    const usersResponse = await fetch('https://department-mangement-system-97wj.onrender.com/api/admin/users/search', {
                        method: 'GET',
                        headers: {
                            'Authorization': `Bearer ${token}`,
                            'Content-Type': 'application/json'
                        }
                    });
                    
                    if (!usersResponse.ok) {
                        throw new Error('Failed to fetch users');
                    }
                    
                    const usersData = await usersResponse.json();
                    console.log('All users API response:', usersData);
                    let allUsers = [];
                    if (Array.isArray(usersData)) {
                        allUsers = usersData;
                    } else if (usersData.data?.users) {
                        allUsers = usersData.data.users;
                    } else if (usersData.users) {
                        allUsers = usersData.users;
                    } else if (usersData.data && Array.isArray(usersData.data)) {
                        allUsers = usersData.data;
                    }

                    if (allUsers.length === 0) {
                        throw new Error('No users found in the system');
                    }
                    userIds = allUsers
                        .filter(user => user && (user._id || user.id))
                        .map(user => user._id ? user._id.toString() : user.id.toString());
                    console.log(`Found ${userIds.length} total user IDs to share with:`, userIds);
                } catch (error) {
                    showToast(error.message || 'Failed to fetch users', 'error');
                    return;
                }
                break;

            case 'students':
                // Fetch all students
                try {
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
                    console.log('Students API response:', studentsData);
                    let allStudents = [];
                    if (Array.isArray(studentsData)) {
                        allStudents = studentsData;
                    } else if (studentsData.data?.users) {
                        allStudents = studentsData.data.users;
                    } else if (studentsData.users) {
                        allStudents = studentsData.users;
                    } else if (studentsData.data && Array.isArray(studentsData.data)) {
                        allStudents = studentsData.data;
                    }

                    if (allStudents.length === 0) {
                        throw new Error('No students found in the system');
                    }
                    userIds = allStudents
                        .filter(student => student && (student._id || student.id))
                        .map(student => student._id ? student._id.toString() : student.id.toString());
                    console.log(`Found ${userIds.length} student IDs to share with:`, userIds);
                } catch (error) {
                    showToast(error.message || 'Failed to fetch students', 'error');
                    return;
                }
                break;

            case 'lecturers':
                // Fetch all lecturers
                try {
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
                    console.log('Lecturers API response:', lecturersData);
                    let allLecturers = [];
                    if (Array.isArray(lecturersData)) {
                        allLecturers = lecturersData;
                    } else if (lecturersData.data?.users) {
                        allLecturers = lecturersData.data.users;
                    } else if (lecturersData.users) {
                        allLecturers = lecturersData.users;
                    } else if (lecturersData.data && Array.isArray(lecturersData.data)) {
                        allLecturers = lecturersData.data;
                    }

                    if (allLecturers.length === 0) {
                        throw new Error('No lecturers found in the system');
                    }
                    userIds = allLecturers
                        .filter(lecturer => lecturer && (lecturer._id || lecturer.id))
                        .map(lecturer => lecturer._id ? lecturer._id.toString() : lecturer.id.toString());
                    console.log(`Found ${userIds.length} lecturer IDs to share with:`, userIds);
                } catch (error) {
                    showToast(error.message || 'Failed to fetch lecturers', 'error');
                    return;
                }
                break;

            case 'department':
                departmentId = document.getElementById('share-department').value;
                if (!departmentId) {
                    showToast('Please select a department', 'error');
                    return;
                }
                // Fetch users from the selected department
                try {
                    const deptResponse = await fetch(`https://department-mangement-system-97wj.onrender.com/api/admin/users/search?department=${departmentId}`, {
                        method: 'GET',
                        headers: {
                            'Authorization': `Bearer ${token}`,
                            'Content-Type': 'application/json'
                        }
                    });
                    
                    if (!deptResponse.ok) {
                        throw new Error('Failed to fetch department users');
                    }
                    
                    const deptData = await deptResponse.json();
                    console.log('Department users API response:', deptData);
                    let deptUsers = [];
                    if (Array.isArray(deptData)) {
                        deptUsers = deptData;
                    } else if (deptData.data?.users) {
                        deptUsers = deptData.data.users;
                    } else if (deptData.users) {
                        deptUsers = deptData.users;
                    } else if (deptData.data && Array.isArray(deptData.data)) {
                        deptUsers = deptData.data;
                    }

                    if (deptUsers.length === 0) {
                        throw new Error('No users found in the selected department');
                    }
                    userIds = deptUsers
                        .filter(user => user && (user._id || user.id))
                        .map(user => user._id ? user._id.toString() : user.id.toString());
                    console.log(`Found ${userIds.length} department user IDs to share with:`, userIds);
                } catch (error) {
                    showToast(error.message || 'Failed to fetch department users', 'error');
                    return;
                }
                break;

            case 'custom':
                const customEmails = document.getElementById('share-custom-recipients').value.trim();
                if (!customEmails) {
                    showToast('Please enter recipient email addresses', 'error');
                    return;
                }
                
                const emailList = customEmails.split(',').map(email => email.trim());
                // Basic email validation
                const invalidEmails = emailList.filter(email => !email.match(/^[^\s@]+@[^\s@]+\.[^\s@]+$/));
                if (invalidEmails.length > 0) {
                    showToast(`Invalid email(s): ${invalidEmails.join(', ')}`, 'error');
                    return;
                }

                // Fetch users for these email addresses
                try {
                    const customUsersResponse = await fetch(baseApiUrl, {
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
                        .filter(user => emailList.includes(user.email))
                        .map(user => user._id || user.id);

                    if (userIds.length === 0) {
                        throw new Error('No matching users found for the provided email addresses');
                    }

                    console.log(`Found ${userIds.length} custom user IDs to share with:`, userIds);
                } catch (error) {
                    showToast(error.message || 'Failed to process custom recipients', 'error');
                    return;
                }
                break;
        }

        // Update loading state for document fetch
        const shareButton = document.querySelector('#share-document-form button[type="submit"]');
        shareButton.disabled = true;
        shareButton.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Sharing document...';

        // First, validate that we have user IDs
        if (!userIds || userIds.length === 0) {
            throw new Error('No valid recipients found to share with');
        }

        // Log the final list of user IDs
        console.log('Final list of user IDs for sharing:', userIds);

        // Use the document details we already have from selectedDocument
        const documentDetails = {
            name: selectedDocument.name || selectedDocument.title,
            type: selectedDocument.type || selectedDocument.fileType,
            size: selectedDocument.size,
            path: selectedDocument.path || selectedDocument.filePath
        };
        
        console.log('Using document details:', documentDetails);

            // Ensure we have a valid array of user IDs and they are strings
        if (!Array.isArray(userIds) || userIds.length === 0) {
            throw new Error('No valid recipients selected');
        }

        // Convert all IDs to strings and remove any null/undefined values
        const validUserIds = userIds
            .filter(id => id)  // Remove any null/undefined/empty values
            .map(id => id.toString());  // Ensure all IDs are strings

        if (validUserIds.length === 0) {
            throw new Error('No valid user IDs found after validation');
        }

        console.log('Validated user IDs:', validUserIds);

        // Prepare the final request body
        const shareRequestBody = {
            documentId,
            user_ids: validUserIds,
            documentDetails: {
                name: documentDetails.name || documentDetails.title,
                type: documentDetails.type || documentDetails.fileType,
                size: documentDetails.size,
                path: documentDetails.path || documentDetails.filePath
            }
        };

        console.log('Final share request body:', JSON.stringify(shareRequestBody, null, 2));        // Make the sharing API request
        const shareResponse = await fetch(`https://department-mangement-system-97wj.onrender.com/api/admin/documents/${documentId}/share`, {
            method: 'POST',
            headers: {
                'Authorization': `Bearer ${token}`,
                'Content-Type': 'application/json'
            },
            body: JSON.stringify(shareRequestBody)
        });

        const shareData = await shareResponse.json();

        if (!shareResponse.ok) {
            throw new Error(shareData.message || 'Failed to share document');
        }

        // Show success message with recipient details
        let successMessage = 'Document shared successfully with ';
        switch (recipientType) {
            case 'all':
                successMessage += 'all users';
                break;
            case 'students':
                successMessage += 'all students';
                break;
            case 'lecturers':
                successMessage += 'all lecturers';
                break;
            case 'department':
                successMessage += `the ${getDepartmentName(departmentId)} department`;
                break;
            case 'custom':
                successMessage += `${recipients.length} recipient(s)`;
                break;
        }
        showToast(successMessage, 'success');

        // Close modal and reset form
        const shareModal = document.getElementById('share-document-modal');
        if (shareModal) {
            shareModal.close();
            // Reset form fields
            const recipientTypeSelect = document.getElementById('share-recipient-type');
            if (recipientTypeSelect) recipientTypeSelect.value = '';
            
            const departmentSelect = document.getElementById('share-department');
            if (departmentSelect) departmentSelect.value = '';
            
            const customRecipients = document.getElementById('share-custom-recipients');
            if (customRecipients) customRecipients.value = '';
            
            // Hide conditional fields
            const departmentGroup = document.getElementById('share-department-group');
            const customGroup = document.getElementById('share-custom-group');
            if (departmentGroup) departmentGroup.style.display = 'none';
            if (customGroup) customGroup.style.display = 'none';
        }

        // Clear selected document
        clearSelectedDocument();

    } catch (error) {
        console.error('Error sharing document:', error);
        showToast(error.message || 'Failed to share document', 'error');
    } finally {
        // Reset submit button
        const submitBtn = document.querySelector('#share-document-form button[type="submit"]');
        if (submitBtn) {
            submitBtn.disabled = false;
            submitBtn.innerHTML = '<i class="fas fa-share-alt"></i> Share Document';
        }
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
}

// Handle recipient type change
function handleRecipientTypeChange(e) {
    const recipientType = e.target.value;
    const departmentGroup = document.getElementById('share-department-group');
    const customGroup = document.getElementById('share-custom-group');

    // Hide all groups first
    if (departmentGroup) departmentGroup.style.display = 'none';
    if (customGroup) customGroup.style.display = 'none';

    // Show relevant group based on selection
    if (recipientType === 'department' && departmentGroup) {
        departmentGroup.style.display = 'block';
    } else if (recipientType === 'custom' && customGroup) {
        customGroup.style.display = 'block';
    }
}

// Initialize share document functionality
function initializeDocumentSharing() {
    // Set up event listeners
    const shareForm = document.getElementById('share-document-form');
    if (shareForm) {
        shareForm.addEventListener('submit', handleShareDocumentSubmit);
    }

    const recipientTypeSelect = document.getElementById('share-recipient-type');
    if (recipientTypeSelect) {
        recipientTypeSelect.addEventListener('change', handleRecipientTypeChange);
    }

    // Initialize selected document display
    updateSelectedDocumentDisplay();
}

// Export the functions we need to use in other files
window.setSelectedDocument = setSelectedDocument;
window.clearSelectedDocument = clearSelectedDocument;
window.initializeDocumentSharing = initializeDocumentSharing;
