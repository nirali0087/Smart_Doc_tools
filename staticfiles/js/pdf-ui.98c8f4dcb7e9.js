// PDF Processing UI Functions
class PDFUI {
    static initProgressBar(containerId) {
        const container = document.getElementById(containerId);
        if (!container) return;

        const progressHtml = `
            <div class="progress mt-3">
                <div class="progress-bar" role="progressbar" style="width: 0%"></div>
            </div>
            <p class="text-center mt-2">Processing your file...</p>
        `;
        container.innerHTML = progressHtml;

        return container.querySelector('.progress-bar');
    }

    static updateProgressBar(progressBar, percentage) {
        if (!progressBar) return;
        progressBar.style.width = `${percentage}%`;
        progressBar.setAttribute('aria-valuenow', percentage);
    }

    static showDownloadButton(containerId, fileName) {
        const container = document.getElementById(containerId);
        if (!container) return;

        container.innerHTML = `
            <div class="alert alert-success fade-in">
                <i class="fas fa-check-circle me-2"></i>
                Your file is ready!
            </div>
            <a href="#" class="btn btn-success btn-lg pulse download-btn">
                <i class="fas fa-download me-2"></i>
                Download ${fileName}
            </a>
        `;
    }

    static initFilePreview(inputId, previewId) {
        const input = document.getElementById(inputId);
        const preview = document.getElementById(previewId);

        if (!input || !preview) return;

        input.addEventListener('change', function() {
            if (this.files && this.files[0]) {
                const reader = new FileReader();

                reader.onload = function(e) {
                    preview.innerHTML = `
                        <div class="card">
                            <div class="card-body">
                                <h5 class="card-title">${input.files[0].name}</h5>
                                <p class="card-text">${(input.files[0].size / 1024).toFixed(2)} KB</p>
                                <embed src="${e.target.result}" width="100%" height="300px" type="application/pdf">
                            </div>
                        </div>
                    `;
                }

                reader.readAsDataURL(this.files[0]);
            }
        });
    }
}

// Initialize when document is ready
document.addEventListener('DOMContentLoaded', function() {
    // Initialize file preview for single PDF tools
    PDFUI.initFilePreview('pdf_file', 'pdf-preview');

    // Initialize file preview for merge PDF tool
    PDFUI.initFilePreview('pdf_files', 'pdf-preview-merge');
});