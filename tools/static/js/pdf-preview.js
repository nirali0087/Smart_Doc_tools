// Initialize PDF preview for all converters
document.addEventListener('DOMContentLoaded', function() {
    const pdfInputs = document.querySelectorAll('input[type="file"][accept=".pdf"]');

    pdfInputs.forEach(input => {
        const previewDiv = input.closest('.mb-3').querySelector('.preview-area') ||
                          input.closest('.mb-3').nextElementSibling;

        input.addEventListener('change', function() {
            if (this.files && this.files[0]) {
                const reader = new FileReader();

                reader.onload = function(e) {
                    previewDiv.innerHTML = `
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
            } else if (previewDiv) {
                previewDiv.innerHTML = '';
            }
        });
    });
});