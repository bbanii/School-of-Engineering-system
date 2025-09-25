// Load folders from API and display them
async function loadFolders() {
    try {
        const token = localStorage.getItem('token');
        if (!token) {
            throw new Error('Authentication required');
        }

        console.log('Loading folders...');
        
        // Show loading state
        const foldersContainer = document.getElementById('documents-folders');
        if (foldersContainer) {
            foldersContainer.innerHTML = '<div class="loading-spinner">Loading folders...</div>';
        }

        // Fetch folders from API
        const response = await fetch('https://department-mangement-system-97wj.onrender.com/api/admin/folders', {
            method: 'GET',
            headers: {
                'Authorization': `Bearer ${token}`,
                'Content-Type': 'application/json'
            }
        });

        if (!response.ok) {
            const errorText = await response.text();
            console.error('API Error Response:', errorText);
            throw new Error(`Failed to fetch folders: ${response.status}`);
        }

        const data = await response.json();
        console.log('Folders API response:', data);

        // Process the folders data based on different possible response formats
        let folders = [];
        if (Array.isArray(data)) {
            folders = data;
        } else if (data.data && Array.isArray(data.data)) {
            folders = data.data;
        } else if (data.folders && Array.isArray(data.folders)) {
            folders = data.folders;
        } else if (data.data && data.data.folders && Array.isArray(data.data.folders)) {
            folders = data.data.folders;
        } else {
            console.warn('Unexpected folders data format:', data);
            folders = [];
        }

        // Make sure we have an array before filtering
        if (!Array.isArray(folders)) {
            console.error('Folders data is not an array:', folders);
            folders = [];
        }
        
        console.log('Processed folders:', folders);
        
        // Update state - store all folders in the 'documents' section
        state.folders = {
            documents: folders // Store all folders regardless of status
        };

        // Display folders
        displayFolders();

    } catch (error) {
        console.error('Error loading folders:', error);
        const foldersContainer = document.getElementById('documents-folders');
        if (foldersContainer) {
            foldersContainer.innerHTML = `
                <div class="error-state">
                    <i class="fas fa-exclamation-circle"></i>
                    <p>Error loading folders: ${error.message}</p>
                    <button onclick="loadFolders()" class="btn btn-outline">
                        <i class="fas fa-sync"></i> Retry
                    </button>
                </div>
            `;
        }
        showToast(error.message || 'Failed to load folders', 'error');
    }
}

// Display folders in the UI
function displayFolders() {
    const foldersContainer = document.getElementById('documents-folders');
    if (!foldersContainer) return;

    // Clear the container
    foldersContainer.innerHTML = '';

    // Get folders from state
    const folders = state.folders.documents || [];

    if (folders.length === 0) {
        // Show empty state
        foldersContainer.innerHTML = `
            <div class="empty-state">
                <i class="fas fa-folder-open"></i>
                <h3>No Folders Found</h3>
                <p>Click the "New Folder" button to create your first folder.</p>
            </div>
        `;
        return;
    }

    // Create folders grid
    const foldersGrid = document.createElement('div');
    foldersGrid.className = 'folders-grid';

    folders.forEach(folder => {
        const folderElement = createFolderElement(folder);
        foldersGrid.appendChild(folderElement);
    });

    foldersContainer.appendChild(foldersGrid);
}

// Create a folder element
function createFolderElement(folder) {
    const folderDiv = document.createElement('div');
    folderDiv.className = 'folder-item';
    folderDiv.setAttribute('data-id', folder._id);

    const statusClass = folder.status === 'completed' ? 'completed' : 'pending';
    const subfolderCount = folder.subfolders ? folder.subfolders.length : 0;
    const fileCount = folder.files ? folder.files.length : 0;

    folderDiv.innerHTML = `
        <div class="folder-icon ${statusClass}">
            <i class="fas fa-folder"></i>
        </div>
        <div class="folder-info">
            <h4 class="folder-name" title="${folder.name}">${folder.name}</h4>
            <p class="folder-meta">
                <span class="subfolder-count">
                    <i class="fas fa-folder-tree"></i> ${subfolderCount} subfolder${subfolderCount !== 1 ? 's' : ''}
                </span>
                <span class="file-count">
                    <i class="fas fa-file"></i> ${fileCount} file${fileCount !== 1 ? 's' : ''}
                </span>
            </p>
        </div>
        <div class="folder-actions">
            <button class="btn btn-icon edit-folder" title="Edit Folder" data-id="${folder._id}">
                <i class="fas fa-edit"></i>
            </button>
            <button class="btn btn-icon new-subfolder" title="Create Subfolder" data-id="${folder._id}">
                <i class="fas fa-folder-plus"></i>
            </button>
            <button class="btn btn-icon delete-folder" title="Delete Folder" data-id="${folder._id}">
                <i class="fas fa-trash"></i>
            </button>
        </div>
    `;

    // Add click handlers
    folderDiv.querySelector('.edit-folder').addEventListener('click', (e) => {
        e.stopPropagation();
        editFolder(folder._id);
    });

    folderDiv.querySelector('.new-subfolder').addEventListener('click', (e) => {
        e.stopPropagation();
        createSubfolder(folder._id);
    });

    folderDiv.querySelector('.delete-folder').addEventListener('click', (e) => {
        e.stopPropagation();
        deleteFolder(folder._id);
    });

    // Add folder click handler for opening
    folderDiv.addEventListener('click', () => openFolder(folder._id));

    return folderDiv;
}

// Handle folder deletion
async function deleteFolder(folderId) {
    try {
        showConfirmModal(
            'Delete Folder',
            'Are you sure you want to delete this folder and all its contents? This action cannot be undone.',
            async () => {
                const token = localStorage.getItem('token');
                if (!token) throw new Error('Authentication required');

                const response = await fetch(`https://department-mangement-system-97wj.onrender.com/api/admin/folders/${folderId}`, {
                    method: 'DELETE',
                    headers: {
                        'Authorization': `Bearer ${token}`,
                        'Content-Type': 'application/json'
                    }
                });

                if (!response.ok) {
                    const errorData = await response.json();
                    throw new Error(errorData.message || 'Failed to delete folder');
                }

                // Update state and UI
                await loadFolders();
                showToast('Folder deleted successfully', 'success');
            }
        );
    } catch (error) {
        console.error('Error deleting folder:', error);
        showToast(error.message || 'Failed to delete folder', 'error');
    }
}

// Handle folder form submission
async function handleFolderSubmit(e) {
    try {
        e.preventDefault();

        const token = localStorage.getItem('token');
        if (!token) throw new Error('Authentication required');

        const name = document.getElementById('folder-name').value.trim();
        const section = document.getElementById('folder-section').value;

        if (!name) {
            showToast('Please enter a folder name', 'error');
            return;
        }

        const response = await fetch('https://department-mangement-system-97wj.onrender.com/api/admin/folders', {
            method: 'POST',
            headers: {
                'Authorization': `Bearer ${token}`,
                'Content-Type': 'application/json'
            },
            body: JSON.stringify({
                name,
                section: 'documents',
                status: 'Pending'  // Set default status as Pending
            })
        });

        const data = await response.json();
        if (!response.ok) {
            throw new Error(data.message || 'Failed to create folder');
        }

        // Close modal and reset form
        const modal = document.getElementById('folder-modal');
        if (modal) modal.close();
        e.target.reset();

        // Reload folders and show success message
        await loadFolders();
        showToast('Folder created successfully', 'success');

    } catch (error) {
        console.error('Error creating folder:', error);
        showToast(error.message || 'Failed to create folder', 'error');
    }
}

// Load initial view (call this after login or page load)
async function loadInitialView() {
    try {
        await loadFolders();
        // You can add more initialization here if needed
    } catch (error) {
        console.error('Error loading initial view:', error);
        showToast('Error initializing view', 'error');
    }
}

// Make functions available globally
window.loadFolders = loadFolders;
window.handleFolderSubmit = handleFolderSubmit;
window.loadInitialView = loadInitialView;
