/**
 * Updates the status of a document a        // Get current document data from the card
        const currentTitle = documentCard.querySelector('.file-details h6')?.textContent || '';
        const currentDescription = documentCard.querySelector('.info-row:nth-child(3) span')?.textContent || '';
        
        // Prepare request body with all required fields
        const requestBody = {
            status: newStatus.charAt(0).toUpperCase() + newStatus.slice(1), // Capitalize status
            title: currentTitle,
            description: currentDescription
        };

        // Log the request details for debugging
        console.log('Request URL:', `https://department-mangement-system-97wj.onrender.com/api/admin/documents/${documentId}`);
        console.log('Request body:', requestBody);
        console.log('Token exists:', !!token);

        // Use the admin documents endpoint with PUT as shown in the example
        const response = await fetch(`https://department-mangement-system-97wj.onrender.com/api/admin/documents/${documentId}`, {I updates
 * @param {string} documentId - The ID of the document to update
 * @param {string} newStatus - The new status to set (pending, in-progress, completed, rejected)
 */
window.updateDocumentStatus = async function(documentId, newStatus) {
    console.log('Updating document status:', { documentId, newStatus }); // Debug log
    
    if (!documentId) {
        showToast('Document ID is required', 'error');
        return;
    }

    try {
        // Get authentication token
        const token = localStorage.getItem('token');
        if (!token) {
            showToast('Authentication required. Please log in again.', 'error');
            setTimeout(() => window.location.href = 'login.html', 1000);
            return;
        }

        // Find the document card
        const documentCard = document.querySelector(`[data-document-id="${documentId}"]`);
        if (!documentCard) {
            showToast('Document card not found in the page', 'error');
            return;
        }
        
        const statusDropdown = documentCard.querySelector('.status-dropdown');

        // Show loading state on the button
        const statusButton = documentCard.querySelector('.btn[onclick*="updateDocumentStatus"]');
        if (statusButton) {
            const originalHTML = statusButton.innerHTML;
            statusButton.disabled = true;
            statusButton.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Updating...';
        }

        // Show loading toast
        showToast(`Updating document status to ${newStatus}...`, 'info');

        // Prepare request body with properly capitalized status
        const capitalizedStatus = newStatus.charAt(0).toUpperCase() + newStatus.slice(1);
        const requestBody = {
            status: capitalizedStatus
        };

        // Log the request details for debugging
        console.log('Request URL:', `https://department-mangement-system-97wj.onrender.com/api/admin/documents/${documentId}`);
        console.log('Request body:', requestBody);
        console.log('Token exists:', !!token);

        // Use the admin documents endpoint
        const response = await fetch(`https://department-mangement-system-97wj.onrender.com/api/admin/documents/${documentId}`, {
            method: 'PUT',
            headers: {
                'Authorization': `Bearer ${token}`,
                'Content-Type': 'application/json'
            },
            body: JSON.stringify(requestBody)
        });

        const data = await response.json();
        console.log('Response status:', response.status);
        console.log('Server response:', data);

        if (!response.ok) {
            throw new Error(data.message || `Error: ${response.status}`);
        }

        if (!data.success) {
            throw new Error(data.message || 'Failed to update document');
        }

        // Update UI on success
        documentCard.className = `file-card ${newStatus}`;
        documentCard.dataset.status = newStatus;  // Store status in data attribute

        // Update status indicator
        const statusIndicator = documentCard.querySelector('.status-indicator');
        if (statusIndicator) {
            statusIndicator.className = `status-indicator ${newStatus}`;
            let iconClass = '';
            switch (newStatus) {
                case 'completed':
                    iconClass = 'fa-check-circle';
                    break;
                case 'in-progress':
                    iconClass = 'fa-spinner fa-spin';
                    break;
                case 'rejected':
                    iconClass = 'fa-times-circle';
                    break;
                default:
                    iconClass = 'fa-clock';
            }
            statusIndicator.innerHTML = `<i class="fas ${iconClass}"></i>`;
        }

        // Update status badge
        const statusBadge = documentCard.querySelector('.status-badge');
        if (statusBadge) {
            statusBadge.className = `status-badge status-${newStatus}`;
            const displayStatus = newStatus.split('-').map(word => 
                word.charAt(0).toUpperCase() + word.slice(1)
            ).join(' ');
            statusBadge.textContent = displayStatus;
        }
        
        // Update status dropdown if it exists
        if (statusDropdown) {
            statusDropdown.value = newStatus;
        }

        // Update button state
        if (statusButton) {
            statusButton.disabled = false;
            statusButton.className = `btn ${newStatus === 'completed' ? 'btn-success' : 'btn-outline-warning'}`;
            statusButton.innerHTML = `
                <i class="fas ${newStatus === 'completed' ? 'fa-check-circle' : 'fa-clock'}"></i>
                ${newStatus === 'completed' ? 'Completed' : 'Mark Complete'}
            `;
            statusButton.title = `${newStatus === 'completed' ? 'Mark as Pending' : 'Mark as Completed'}`;
            statusButton.setAttribute('onclick', `updateDocumentStatus('${documentId}', '${newStatus === 'completed' ? 'pending' : 'completed'}')`);
        }

        // Show success message
        showToast(`Document status updated to ${newStatus}`, 'success');

    } catch (error) {
        console.error('Error updating document:', error);
        
        // Reset UI state if needed
        const documentCard = document.querySelector(`[data-document-id="${documentId}"]`);
        if (documentCard) {
            const statusButton = documentCard.querySelector('.btn[onclick*="updateDocumentStatus"]');
            if (statusButton) {
                statusButton.disabled = false;
                statusButton.className = `btn ${newStatus === 'completed' ? 'btn-success' : 'btn-outline-warning'}`;
                statusButton.innerHTML = `
                    <i class="fas ${newStatus === 'completed' ? 'fa-check-circle' : 'fa-clock'}"></i>
                    ${newStatus === 'completed' ? 'Completed' : 'Mark Complete'}
                `;
            }
        }

        // Show error message
        showToast(`Failed to update document status: ${error.message}`, 'error');
    }
};