document.addEventListener('DOMContentLoaded', () => {
    const form = document.getElementById('convertForm');
    const dropzone = document.getElementById('dropzone');
    const fileInput = document.getElementById('fileInput');
    const dropzoneContent = document.querySelector('.dropzone-content');
    const previewArea = document.getElementById('previewArea');
    const imagePreview = document.getElementById('imagePreview');
    const fileName = document.getElementById('fileName');
    const fileSize = document.getElementById('fileSize');
    const btnRemove = document.getElementById('btnRemove');
    
    const marginInput = document.getElementById('marginInput');
    const marginDisplay = document.getElementById('marginDisplay');
    
    const aspectToggle = document.getElementById('aspectToggle');
    const aspectInput = document.getElementById('aspectInput');
    
    const btnSubmit = document.getElementById('btnSubmit');
    const btnSpinner = document.getElementById('btnSpinner');

    let selectedFile = null;

    // --- Margin Slider Real-time Value ---
    marginInput.addEventListener('input', (e) => {
        const val = parseFloat(e.target.value).toFixed(1);
        marginDisplay.textContent = `${val} cm`;
    });

    // --- Aspect Ratio Toggle Sync ---
    // If Toggle is CHECKED -> We stretch the image (preserve_aspect = false)
    // If Toggle is UNCHECKED -> We preserve the ratio (preserve_aspect = true)
    function syncAspectInput() {
        aspectInput.value = aspectToggle.checked ? "false" : "true";
    }
    aspectToggle.addEventListener('change', syncAspectInput);
    syncAspectInput(); // initial run

    // --- Drag and Drop File Handlers ---
    ['dragenter', 'dragover'].forEach(eventName => {
        dropzone.addEventListener(eventName, (e) => {
            e.preventDefault();
            e.stopPropagation();
            dropzone.classList.add('dragover');
        }, false);
    });

    ['dragleave', 'drop'].forEach(eventName => {
        dropzone.addEventListener(eventName, (e) => {
            e.preventDefault();
            e.stopPropagation();
            dropzone.classList.remove('dragover');
        }, false);
    });

    dropzone.addEventListener('drop', (e) => {
        const dt = e.dataTransfer;
        const files = dt.files;
        if (files.length > 0) {
            handleFile(files[0]);
        }
    });

    fileInput.addEventListener('change', (e) => {
        if (e.target.files.length > 0) {
            handleFile(e.target.files[0]);
        }
    });

    function handleFile(file) {
        if (!file.name.toLowerCase().endsWith('.png')) {
            alert('Apenas arquivos de imagem PNG (.png) são suportados!');
            return;
        }

        selectedFile = file;
        fileName.textContent = file.name;
        
        // Format size
        const sizeKB = (file.size / 1024).toFixed(1);
        if (sizeKB > 1024) {
            fileSize.textContent = `${(sizeKB / 1024).toFixed(2)} MB`;
        } else {
            fileSize.textContent = `${sizeKB} KB`;
        }

        // Show image preview
        const reader = new FileReader();
        reader.onload = (e) => {
            imagePreview.src = e.target.result;
            
            // Adjust layouts
            dropzoneContent.style.display = 'none';
            previewArea.style.display = 'flex';
            btnSubmit.disabled = false;
        };
        reader.readAsDataURL(file);
    }

    // --- Remove File Button ---
    btnRemove.addEventListener('click', (e) => {
        e.stopPropagation(); // Avoid triggering file selection
        resetFile();
    });

    function resetFile() {
        selectedFile = null;
        fileInput.value = '';
        imagePreview.src = '#';
        previewArea.style.display = 'none';
        dropzoneContent.style.display = 'flex';
        btnSubmit.disabled = true;
    }

    // --- Form AJAX Submission ---
    form.addEventListener('submit', async (e) => {
        e.preventDefault();
        if (!selectedFile) return;

        // Set Loading State
        btnSubmit.disabled = true;
        btnSubmit.classList.add('loading');

        const formData = new FormData();
        formData.append('image', selectedFile);
        formData.append('margin', marginInput.value);
        formData.append('aspect', aspectInput.value);

        try {
            const response = await fetch('/convert', {
                method: 'POST',
                body: formData
            });

            if (!response.ok) {
                const errData = await response.json();
                throw new Error(errData.error || 'Erro na conversão.');
            }

            // Extract file download
            const blob = await response.blob();
            
            // Try to extract download filename
            let downloadName = `${selectedFile.name.split('.').slice(0,-1).join('.')}_lado_a_lado.docx`;
            const contentDisposition = response.headers.get('Content-Disposition');
            if (contentDisposition) {
                const nameMatch = contentDisposition.match(/filename="?([^"]+)"?/);
                if (nameMatch && nameMatch[1]) {
                    downloadName = nameMatch[1];
                }
            }

            // Create temporary link to trigger download
            const downloadUrl = window.URL.createObjectURL(blob);
            const a = document.createElement('a');
            a.href = downloadUrl;
            a.download = downloadName;
            document.body.appendChild(a);
            a.click();
            document.body.removeChild(a);
            window.URL.revokeObjectURL(downloadUrl);

        } catch (error) {
            console.error(error);
            alert(`Falha: ${error.message}`);
        } finally {
            // Restore button state
            btnSubmit.classList.remove('loading');
            btnSubmit.disabled = false;
        }
    });
});
