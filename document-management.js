// Document management functionality
document.addEventListener('DOMContentLoaded', function() {
    let shareModalInitialized = false;

    // Initialize document sharing functionality
    if (typeof initializeDocumentSharing === 'function') {
        initializeDocumentSharing();
    }

    // Add click handlers for share buttons
    document.addEventListener('click', async function(e) {
        const shareBtn = e.target.closest('.share-document-btn');
        if (!shareBtn) return;

        console.log('Share button clicked:', shareBtn);
        const documentId = shareBtn.getAttribute('data-id');
        const documentName = shareBtn.getAttribute('data-name');
        console.log('Document info:', { id: documentId, name: documentName });

        try {
            // Check authentication
            const token = localStorage.getItem('token');
            if (!token) {
                showToast('Authentication required', 'error');
                return;
            }

            // Get modal elements once
            const shareModal = document.getElementById('share-document-modal');
            const selectedDocInfo = document.getElementById('selected-document-info');
            const selectedDocName = document.getElementById('selected-document-name');
            const selectedDocId = document.getElementById('share-document-id');

            console.log('Found elements:', {
                modal: shareModal ? 'yes' : 'no',
                info: selectedDocInfo ? 'yes' : 'no',
                name: selectedDocName ? 'yes' : 'no',
                id: selectedDocId ? 'yes' : 'no'
            });

            if (!shareModal || !selectedDocInfo || !selectedDocName || !selectedDocId) {
                showToast('Error: Share dialog elements not found', 'error');
                return;
            }

            // Update the share modal content
            selectedDocName.textContent = documentName || 'Selected Document';
            selectedDocId.value = documentId;
            selectedDocInfo.classList.remove('loading');
            selectedDocInfo.classList.add('has-document');

            // Set up recipient type handler if not already done
            if (!shareModalInitialized) {
                const recipientTypeSelect = document.getElementById('share-recipient-type');
                if (recipientTypeSelect) {
                    recipientTypeSelect.addEventListener('change', function(e) {
                        const departmentGroup = document.getElementById('share-department-group');
                        const customGroup = document.getElementById('share-custom-group');
                        
                        // Hide both groups first
                        if (departmentGroup) departmentGroup.style.display = 'none';
                        if (customGroup) customGroup.style.display = 'none';

                        // Show relevant group based on selection
                        if (e.target.value === 'department' && departmentGroup) {
                            departmentGroup.style.display = 'block';
                        } else if (e.target.value === 'custom' && customGroup) {
                            customGroup.style.display = 'block';
                        }
                    });
                }
                shareModalInitialized = true;
            }

            // Reset form fields
            const recipientTypeSelect = document.getElementById('share-recipient-type');
            if (recipientTypeSelect) {
                recipientTypeSelect.value = '';
            }

            const departmentGroup = document.getElementById('share-department-group');
            const customGroup = document.getElementById('share-custom-group');
            if (departmentGroup) departmentGroup.style.display = 'none';
            if (customGroup) customGroup.style.display = 'none';

            // Show the modal
            shareModal.showModal();
            console.log('Share modal opened successfully for document:', documentId);
            
        } catch (error) {
            console.error('Error in share document:', error);
            showToast(error.message || 'Failed to open share dialog', 'error');

            // Remove loading state on error
            const selectedDocInfo = document.getElementById('selected-document-info');
            if (selectedDocInfo) {
                selectedDocInfo.classList.remove('loading');
            }
        }
    });

    // Add close handlers for share modal
    const shareModal = document.getElementById('share-document-modal');
    if (shareModal) {
        shareModal.addEventListener('close', function() {
            const selectedDocInfo = document.getElementById('selected-document-info');
            const selectedDocName = document.getElementById('selected-document-name');
            const selectedDocId = document.getElementById('share-document-id');
            
            // Reset the form
            if (selectedDocInfo) selectedDocInfo.classList.remove('has-document');
            if (selectedDocName) selectedDocName.textContent = 'No document selected';
            if (selectedDocId) selectedDocId.value = '';
            
            const recipientTypeSelect = document.getElementById('share-recipient-type');
            if (recipientTypeSelect) recipientTypeSelect.value = '';
            
            const departmentGroup = document.getElementById('share-department-group');
            const customGroup = document.getElementById('share-custom-group');
            if (departmentGroup) departmentGroup.style.display = 'none';
            if (customGroup) customGroup.style.display = 'none';

            // Clear selected document when modal closes
            if (typeof clearSelectedDocument === 'function') {
                clearSelectedDocument();
            }
        });
    }
});
