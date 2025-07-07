document.addEventListener('DOMContentLoaded', function() {
    // File upload hover effects
    const fileUploadContainers = document.querySelectorAll('.file-upload-container');

    fileUploadContainers.forEach(container => {
        container.addEventListener('dragover', function(e) {
            e.preventDefault();
            this.classList.add('file-hover');
        });

        container.addEventListener('dragleave', function() {
            this.classList.remove('file-hover');
        });

        container.addEventListener('drop', function(e) {
            e.preventDefault();
            this.classList.remove('file-hover');
        });
    });

    // Tooltip initialization
    const tooltipTriggerList = [].slice.call(document.querySelectorAll('[data-bs-toggle="tooltip"]'));
    tooltipTriggerList.map(function (tooltipTriggerEl) {
        return new bootstrap.Tooltip(tooltipTriggerEl);
    });

    // Alert timeout
    const alerts = document.querySelectorAll('.alert');
    alerts.forEach(alert => {
        setTimeout(() => {
            alert.classList.add('fade');
            setTimeout(() => {
                alert.remove();
            }, 500);
        }, 5000);
    });

    // File input display
    const fileInputs = document.querySelectorAll('.file-upload-input');
    fileInputs.forEach(input => {
        input.addEventListener('change', function() {
            const fileName = this.files[0] ? this.files[0].name : 'No file chosen';
            const label = this.nextElementSibling;
            label.textContent = fileName;

            if (this.files.length > 1) {
                label.textContent = `${this.files.length} files selected`;
            }
        });
    });

    // Multiple file upload display
    const multiFileInputs = document.querySelectorAll('.multi-file-upload-input');
    multiFileInputs.forEach(input => {
        input.addEventListener('change', function() {
            const label = this.nextElementSibling;
            if (this.files.length > 0) {
                label.textContent = `${this.files.length} files selected`;
            } else {
                label.textContent = 'Choose files';
            }
        });
    });
});
