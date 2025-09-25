// Function to handle document sharing
async function handleDocumentShare(documentId, recipientType) {
    const token = localStorage.getItem('token');
    if (!token) {
        throw new Error('Authentication required');
    }

    console.log(`Starting document share process for document ${documentId} with recipient type ${recipientType}`);

    try {
        let recipientUserIds = [];

        // Build API URL based on recipient type
        let apiUrl = 'https://department-mangement-system-97wj.onrender.com/api/admin/users/search';
        
        switch (recipientType) {
            case 'students':
                apiUrl += '?role=Student';
                break;
            case 'lecturers':
                apiUrl += '?role=Lecturer';
                break;
            case 'department':
                const departmentId = document.getElementById('share-department').value;
                if (!departmentId) {
                    throw new Error('Please select a department');
                }
                apiUrl += `?department=${departmentId}`;
                break;
            case 'custom':
                const customEmails = document.getElementById('share-custom-recipients').value.trim();
                if (!customEmails) {
                    throw new Error('Please enter recipient email addresses');
                }
                const emailList = customEmails.split(',').map(email => email.trim());
                const invalidEmails = emailList.filter(email => !email.match(/^[^\s@]+@[^\s@]+\.[^\s@]+$/));
                if (invalidEmails.length > 0) {
                    throw new Error(`Invalid email(s): ${invalidEmails.join(', ')}`);
                }
                // We'll filter all users by these emails later
                break;
        }

        // Fetch users
        const response = await fetch(apiUrl, {
            method: 'GET',
            headers: {
                'Authorization': `Bearer ${token}`,
                'Content-Type': 'application/json'
            }
        });

        if (!response.ok) {
            throw new Error('Failed to fetch users');
        }

        const data = await response.json();
        console.log('Users API response:', data);

        console.log('Users API response:', data);

        // Extract and process users
        let users = [];
        if (Array.isArray(data)) {
            users = data;
        } else if (data.data?.users) {
            users = data.data.users;
        } else if (data.users) {
            users = data.users;
        } else if (data.data && Array.isArray(data.data)) {
            users = data.data;
        }

        console.log('Extracted users:', users);

        if (recipientType === 'custom') {
            const emailList = document.getElementById('share-custom-recipients').value
                .split(',')
                .map(email => email.trim());
            users = users.filter(user => emailList.includes(user.email));
        }

        if (users.length === 0) {
            throw new Error('No matching recipients found');
        }

        // Extract and validate user IDs
        recipientUserIds = users
            .filter(user => user && (user._id || user.id))
            .map(user => {
                const id = user._id || user.id;
                return typeof id === 'string' ? id : id.toString();
            });

        console.log('Extracted user IDs:', recipientUserIds);

        if (recipientUserIds.length === 0) {
            throw new Error('No valid user IDs found');
        }

        // Fetch document details
        const documentResponse = await fetch(`https://department-mangement-system-97wj.onrender.com/api/admin/documents/${documentId}`, {
            method: 'GET',
            headers: {
                'Authorization': `Bearer ${token}`,
                'Content-Type': 'application/json'
            }
        });

        if (!documentResponse.ok) {
            throw new Error('Failed to fetch document details');
        }

        const documentData = await documentResponse.json();
        const documentDetails = documentData.document || documentData;

            // Validate and prepare user IDs
            if (!Array.isArray(recipientUserIds) || recipientUserIds.length === 0) {
                throw new Error('No valid recipient user IDs found');
            }

            // Ensure all IDs are strings and remove any invalid values
            const validUserIds = recipientUserIds
                .filter(id => id) // Remove null/undefined/empty values
                .map(id => id.toString()); // Convert to strings

            if (validUserIds.length === 0) {
                throw new Error('No valid recipient user IDs found after validation');
            }

            console.log('Sending request with user IDs:', validUserIds);

            // Prepare request body
            const requestBody = {
                user_ids: validUserIds.map(id => ({ user: id })), // Format each user ID as an object
                document_id: documentId // Include document ID separately
            };

            console.log('Prepared request body:', JSON.stringify(requestBody, null, 2));

            console.log('Full request body:', requestBody);

            // Send share request
            console.log('Sending share request with body:', JSON.stringify(requestBody, null, 2));
            
            // First, validate the request body format
            if (!Array.isArray(requestBody.user_ids) || requestBody.user_ids.length === 0) {
                throw new Error('user_ids must be a non-empty array');
            }

            if (!requestBody.document_id) {
                throw new Error('document_id is required');
            }
            
            const shareResponse = await fetch(`https://department-mangement-system-97wj.onrender.com/api/admin/documents/${documentId}/share`, {
                method: 'POST',
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify({
                    users: requestBody.user_ids, // Change key to 'users'
                    document_id: requestBody.document_id
                })
            });

            const responseData = await shareResponse.json();
            console.log('Share API Response:', responseData);

            if (!shareResponse.ok) {
                if (responseData.errors && Array.isArray(responseData.errors)) {
                    const errorMessage = responseData.errors.map(err => `${err.msg} (${err.path})`).join(', ');
                    throw new Error(`Validation failed: ${errorMessage}`);
                }
                throw new Error(responseData.message || 'Failed to share document');
            }

            return {
                success: true,
                message: `Document shared successfully with ${requestBody.user_ids.length} recipient(s)`,
                data: responseData
            };

    } catch (error) {
        console.error('Error in handleDocumentShare:', error);
        return {
            success: false,
            message: error.message || 'Failed to share document'
        };
    }
}

// Export the function
window.handleDocumentShare = handleDocumentShare;
