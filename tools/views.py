from django.shortcuts import render, redirect, HttpResponse
from django.contrib import messages
from django.http import FileResponse, JsonResponse, HttpResponseNotAllowed
from django.conf import settings
import io
from io import BytesIO
import re
import os
import uuid
from PyPDF2 import PdfMerger, PdfReader, PdfWriter
from pptx import Presentation
from pptx.util import Inches
import img2pdf
from docx2pdf import convert as docx2pdf_convert
import comtypes.client
import tabula
import pandas as pd
from zipfile import ZipFile
import pythoncom
import shutil
import win32com.client
from pdf2docx import Converter
from pdf2image import convert_from_path
from PIL import Image
from django.views.decorators.csrf import csrf_exempt
from django.core.files.storage import FileSystemStorage
from django.core.files.storage import default_storage
import tempfile
import fitz
import base64
from xhtml2pdf import pisa
import pytesseract
import pyttsx3
import PyPDF2
from datetime import datetime
import pythoncom

POPPLER_PATH = r"C:\poppler-24.08.0\Library\bin"
# TESSERACT_CMD = r"C:\Program Files\Tesseract-OCR"

def handle_uploaded_file(file, subfolder=''):
    filename = f"{uuid.uuid4().hex}_{file.name}"
    filepath = os.path.join(settings.MEDIA_ROOT, subfolder, filename)
    os.makedirs(os.path.dirname(filepath), exist_ok=True)
    with open(filepath, 'wb+') as destination:
        for chunk in file.chunks():
            destination.write(chunk)
    return filepath


def home(request):
    return render(request, 'tools/home.html')

def merge_pdfs(request):
    if request.method == 'POST':
        pdf_files = request.FILES.getlist('pdf_files')

        if len(pdf_files) < 2:
            messages.error(request, 'Please upload at least 2 PDF files to merge.')
            return redirect('tools:merge')

        merger = PdfMerger()

        for pdf_file in pdf_files:
            try:
                merger.append(pdf_file)
            except Exception as e:
                messages.error(request, f'Error processing {pdf_file.name}: {str(e)}')
                return redirect('tools:merge')
        merger = PdfMerger()

        output_buffer = BytesIO()
        merger.write(output_buffer)
        merger.close()

        # Check if this is a preview request
        if 'preview' in request.POST:
            # Convert PDF to base64 for embedding in iframe
            pdf_data = output_buffer.getvalue()
            base64_pdf = base64.b64encode(pdf_data).decode('utf-8')
            pdf_url = f"data:application/pdf;base64,{base64_pdf}"

            return HttpResponse(f"""
                <script>
                    window.parent.postMessage({{
                        type: 'pdf-preview',
                        url: '{pdf_url}'
                    }}, '*');
                </script>
            """)

        # Normal merge request
        response = HttpResponse(content_type='application/pdf')
        response['Content-Disposition'] = 'attachment; filename="merged.pdf"'
        response.write(output_buffer.getvalue())
        return response

    return render(request, 'tools/merge.html')


def split_pdf(request):
    if request.method == 'POST':
        pdf_file = request.FILES.get('pdf_file')
        page_ranges = request.POST.get('page_ranges', '')

        if not pdf_file or not page_ranges:
            messages.error(request, 'Please provide both a PDF file and page ranges.')
            return redirect('split')

        try:
            reader = PdfReader(pdf_file)
            total_pages = len(reader.pages)

            # Process page ranges (e.g., "1-3,5,7-9")
            ranges = []
            for part in page_ranges.split(','):
                if '-' in part:
                    start, end = map(int, part.split('-'))
                    ranges.extend(range(start, end + 1))
                else:
                    ranges.append(int(part))

            # Validate ranges
            if any(page < 1 or page > total_pages for page in ranges):
                messages.error(request, f'Page numbers must be between 1 and {total_pages}.')
                return redirect('split')

            writer = PdfWriter()
            for page_num in ranges:
                writer.add_page(reader.pages[page_num - 1])

            output_buffer = BytesIO()
            writer.write(output_buffer)

            response = HttpResponse(content_type='application/pdf')
            response['Content-Disposition'] = 'attachment; filename="split.pdf"'
            response.write(output_buffer.getvalue())
            return response

        except Exception as e:
            messages.error(request, f'Error processing PDF: {str(e)}')
            return redirect('split')

    return render(request, 'tools/split.html')


def compress_pdf(request):
    if request.method == 'POST':
        pdf_file = request.FILES.get('pdf_file')
        if not pdf_file:
            messages.error(request, 'Please upload a PDF file.')
            return redirect('compress')

        try:
            reader = PdfReader(pdf_file)
            writer = PdfWriter()

            for page in reader.pages:
                page.compress_content_streams()  # This reduces PDF size
                writer.add_page(page)

            output_buffer = BytesIO()
            writer.write(output_buffer)

            response = HttpResponse(content_type='application/pdf')
            response['Content-Disposition'] = 'attachment; filename="compressed.pdf"'
            response.write(output_buffer.getvalue())
            return response

        except Exception as e:
            messages.error(request, f'Error compressing PDF: {str(e)}')
            return redirect('compress')

    return render(request, 'tools/compress.html')


def word_to_pdf(request):
    if request.method == 'POST':
        word_file = request.FILES.get('word_file')
        if not word_file:
            messages.error(request, 'Please upload a Word file.')
            return redirect('tools:word_to_pdf')  # Note the app namespace

        try:
            # Initialize COM
            pythoncom.CoInitialize()

            # Save the Word file temporarily
            temp_dir = os.path.join(settings.MEDIA_ROOT, 'temp')
            os.makedirs(temp_dir, exist_ok=True)
            word_path = os.path.join(temp_dir, f"{uuid.uuid4().hex}.docx")

            with open(word_path, 'wb+') as destination:
                for chunk in word_file.chunks():
                    destination.write(chunk)

            # Convert using Word COM interface
            output_path = word_path.replace('.docx', '.pdf')
            word = win32com.client.Dispatch("Word.Application")
            doc = word.Documents.Open(word_path)
            doc.SaveAs(output_path, FileFormat=17)  # 17 = PDF format
            doc.Close()
            word.Quit()

            # Read the converted PDF
            with open(output_path, 'rb') as f:
                pdf_data = f.read()

            # Clean up
            os.remove(word_path)
            os.remove(output_path)
            pythoncom.CoUninitialize()

            # Send the PDF to user
            response = HttpResponse(pdf_data, content_type='application/pdf')
            response['Content-Disposition'] = 'attachment; filename="converted.pdf"'
            return response

        except Exception as e:
            pythoncom.CoUninitialize()
            messages.error(request, f'Conversion failed: {str(e)}')
            return redirect('tools:word_to_pdf')

    return render(request, 'tools/word_to_pdf.html')


def excel_to_pdf(request):
    if request.method == 'POST':
        excel_file = request.FILES.get('excel_file')
        if not excel_file:
            messages.error(request, 'Please upload an Excel file.')
            return redirect('excel_to_pdf')

        try:
            # Initialize COM for Excel conversion
            pythoncom.CoInitialize()
            excel = comtypes.client.CreateObject("Excel.Application")
            excel.Visible = False

            # Save the Excel file temporarily
            excel_path = handle_uploaded_file(excel_file, 'temp')
            output_path = excel_path + '.pdf'

            # Open and convert the Excel file
            workbook = excel.Workbooks.Open(excel_path)
            workbook.ExportAsFixedFormat(0, output_path)  # 0 = PDF

            # Read the converted PDF
            with open(output_path, 'rb') as f:
                pdf_data = f.read()

            # Clean up
            workbook.Close(False)
            excel.Quit()
            os.remove(excel_path)
            os.remove(output_path)
            pythoncom.CoUninitialize()

            # Send the PDF to user
            response = HttpResponse(pdf_data, content_type='application/pdf')
            response['Content-Disposition'] = 'attachment; filename="converted.pdf"'
            return response

        except Exception as e:
            messages.error(request, f'Conversion failed: {str(e)}')
            return redirect('excel_to_pdf')

    return render(request, 'tools/excel_to_pdf.html')


def handle_uploaded_file(f, subfolder):
    # Create media directory if it doesn't exist
    media_path = os.path.join(settings.MEDIA_ROOT, subfolder)
    os.makedirs(media_path, exist_ok=True)

    # Generate a safe filename
    filename = f"{os.urandom(8).hex()}_{f.name}"
    filepath = os.path.join(media_path, filename)

    # Write the file
    with open(filepath, 'wb+') as destination:
        for chunk in f.chunks():
            destination.write(chunk)

    return filepath

def image_to_pdf(request):
    if request.method == 'POST':
        image_files = request.FILES.getlist('image_files')
        if not image_files:
            messages.error(request, 'Please upload at least one image.')
            return redirect('tools:image_to_pdf')  # Make sure this matches your URL namespace

        try:
            # Save images temporarily
            image_paths = []
            for img_file in image_files:
                try:
                    img_path = handle_uploaded_file(img_file, 'temp')
                    image_paths.append(img_path)
                except Exception as e:
                    messages.error(request, f'Error uploading {img_file.name}: {str(e)}')
                    # Clean up any successfully uploaded files
                    for path in image_paths:
                        try:
                            os.remove(path)
                        except:
                            pass
                    return redirect('tools:image_to_pdf')

            # Convert images to PDF
            try:
                pdf_bytes = img2pdf.convert(image_paths)

                # Clean up
                for img_path in image_paths:
                    try:
                        os.remove(img_path)
                    except:
                        pass

                # Send the PDF to user
                response = HttpResponse(pdf_bytes, content_type='application/pdf')
                response['Content-Disposition'] = 'attachment; filename="converted.pdf"'
                return response

            except Exception as e:
                # Clean up if PDF conversion fails
                for img_path in image_paths:
                    try:
                        os.remove(img_path)
                    except:
                        pass
                messages.error(request, f'PDF conversion failed: {str(e)}')
                return redirect('tools:image_to_pdf')

        except Exception as e:
            messages.error(request, f'Error: {str(e)}')
            return redirect('tools:image_to_pdf')

    return render(request, 'tools/image_to_pdf.html')

def pdf_to_word(request):
    if request.method == 'POST':
        pdf_file = request.FILES.get('pdf_file')
        output_format = request.POST.get('output_format', 'docx')

        if not pdf_file:
            messages.error(request, 'Please upload a PDF file.')
            return redirect('tools:pdf_to_word')

        try:
            # Option 1: Free method using pdf2docx (basic conversion)
            if output_format == 'docx':
                # Save PDF to temp file
                pdf_path = os.path.join(settings.MEDIA_ROOT, 'temp', f"{uuid.uuid4().hex}.pdf")
                with open(pdf_path, 'wb+') as f:
                    for chunk in pdf_file.chunks():
                        f.write(chunk)

                # Convert to Word
                docx_path = pdf_path.replace('.pdf', '.docx')
                cv = Converter(pdf_path)
                cv.convert(docx_path, start=0, end=None)
                cv.close()

                # Read the converted file
                with open(docx_path, 'rb') as f:
                    docx_data = f.read()

                # Clean up
                os.remove(pdf_path)
                os.remove(docx_path)

                # Send to user
                response = HttpResponse(docx_data,
                                        content_type='application/vnd.openxmlformats-officedocument.wordprocessingml.document')
                response['Content-Disposition'] = 'attachment; filename="converted.docx"'
                return response


            # Option 2: COM method (requires MS Word, better formatting)
            elif output_format == 'doc':
                pythoncom.CoInitialize()
                word = win32com.client.Dispatch("Word.Application")
                word.Visible = False

                # Save PDF to temp file
                pdf_path = os.path.join(settings.MEDIA_ROOT, 'temp', f"{uuid.uuid4().hex}.pdf")
                with open(pdf_path, 'wb+') as f:
                    for chunk in pdf_file.chunks():
                        f.write(chunk)

                # Open PDF in Word (Word must be able to open PDFs)
                doc = word.Documents.Open(pdf_path)
                doc_path = pdf_path.replace('.pdf', '.doc')
                doc.SaveAs(doc_path, FileFormat=0)  # 0 = Word 97-2003 format
                doc.Close()
                word.Quit()
                pythoncom.CoUninitialize()

                # Read the converted file
                with open(doc_path, 'rb') as f:
                    doc_data = f.read()

                # Clean up
                os.remove(pdf_path)
                os.remove(doc_path)

                response = HttpResponse(doc_data, content_type='application/msword')
                response['Content-Disposition'] = 'attachment; filename="converted.doc"'
                return response

        except Exception as e:
            messages.error(request, f'Conversion failed: {str(e)}')
            return redirect('tools:pdf_to_word')

    return render(request, 'tools/pdf_to_word.html')

def pdf_to_excel(request):
    if request.method == 'POST':
        pdf_file = request.FILES.get('pdf_file')
        output_format = request.POST.get('excel_format', 'xlsx')
        detect_tables = request.POST.get('detect_tables', 'off') == 'on'

        if not pdf_file:
            messages.error(request, 'Please upload a PDF file.')
            return redirect('tools:pdf_to_excel')

        try:
            # Read PDF content
            pdf_content = pdf_file.read()

            if detect_tables:
                # Extract tables using tabula
                tables = tabula.read_pdf(BytesIO(pdf_content), pages='all', multiple_tables=True)

                if not tables:
                    messages.warning(request, 'No tables detected in the PDF.')
                    return redirect('tools:pdf_to_excel')

                # Create Excel file with multiple sheets
                excel_buffer = BytesIO()
                with pd.ExcelWriter(excel_buffer, engine='openpyxl') as writer:
                    for i, table in enumerate(tables, 1):
                        table.to_excel(writer, sheet_name=f'Table_{i}', index=False)

                content_type = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
                filename = 'tables.xlsx'
            else:
                # Extract all text as single sheet
                dfs = tabula.read_pdf(BytesIO(pdf_content), pages='all')
                excel_buffer = BytesIO()

                if output_format == 'xlsx':
                    with pd.ExcelWriter(excel_buffer, engine='openpyxl') as writer:
                        pd.concat(dfs).to_excel(writer, index=False)
                    content_type = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
                    filename = 'converted.xlsx'
                elif output_format == 'csv':
                    csv_data = pd.concat(dfs).to_csv(index=False)
                    response = HttpResponse(csv_data, content_type='text/csv')
                    response['Content-Disposition'] = 'attachment; filename="converted.csv"'
                    return response

            excel_buffer.seek(0)
            response = HttpResponse(excel_buffer, content_type=content_type)
            response['Content-Disposition'] = f'attachment; filename="{filename}"'
            return response

        except Exception as e:
            messages.error(request, f'Conversion failed: {str(e)}')
            return redirect('tools:pdf_to_excel')

    return render(request, 'tools/pdf_to_excel.html')


def pdf_to_images(request):
    if request.method == 'GET':
        return render(request, 'tools/pdf_to_images.html')

    elif request.method == 'POST':
        # Check if file was uploaded
        if not request.FILES.get('pdf_file'):
            return JsonResponse({'error': 'No PDF file uploaded'}, status=400)

        output_dir = None
        try:
            # Get form parameters
            image_format = request.POST.get('image_format', 'png')
            dpi = int(request.POST.get('dpi', 200))

            # Create unique directory for this conversion
            conversion_id = uuid.uuid4().hex
            output_dir = os.path.join(settings.MEDIA_ROOT, 'pdf_images', conversion_id)
            os.makedirs(output_dir, exist_ok=True)

            # Save uploaded PDF
            pdf_path = os.path.join(output_dir, 'input.pdf')
            with open(pdf_path, 'wb+') as f:
                for chunk in request.FILES['pdf_file'].chunks():
                    f.write(chunk)

            # Convert PDF to images
            images = convert_from_path(
                pdf_path,
                dpi=dpi,
                output_folder=output_dir,
                fmt=image_format,
                paths_only=True,
                poppler_path=getattr(settings, 'POPPLER_PATH', None)
            )

            if not images:
                return JsonResponse({'error': 'No images were generated from the PDF'}, status=500)

            if len(images) == 1:
                # Single image response
                image_file_path = images[0]
                with open(image_file_path, 'rb') as f:
                    image_data = f.read()

                response = HttpResponse(image_data, content_type=f'image/{image_format}')
                filename = f"converted_image.{image_format}"
                response['Content-Disposition'] = f'attachment; filename="{filename}"'
                return response
            else:
                # Multiple images - create zip
                memory_zip = BytesIO()
                with ZipFile(memory_zip, 'w') as zipf:
                    for img_path in images:
                        arcname = os.path.basename(img_path)
                        zipf.write(img_path, arcname)

                memory_zip.seek(0)
                response = HttpResponse(memory_zip.getvalue(), content_type='application/zip')
                response['Content-Disposition'] = 'attachment; filename="converted_images.zip"'
                return response

        except Exception as e:
            return JsonResponse({'error': f'Conversion failed: {str(e)}'}, status=500)
        finally:
            # Clean up temporary files
            if output_dir and os.path.exists(output_dir):
                try:
                    shutil.rmtree(output_dir)
                except Exception as e:
                    print(f"Error cleaning up temporary files: {str(e)}")

    else:
        return HttpResponseNotAllowed(['GET', 'POST'])


from django.http import HttpResponse, JsonResponse
from django.shortcuts import render
from pptx import Presentation
from pptx.util import Inches
import fitz  # PyMuPDF
from io import BytesIO

def pdf_to_powerpoint(request):
    if request.method == 'GET':
        return render(request, 'tools/pdf_to_powerpoint.html')

    if request.method == 'POST':
        if 'pdf_file' not in request.FILES:
            return JsonResponse({'error': 'No PDF file uploaded'}, status=400)

        try:
            pdf_file = request.FILES['pdf_file']
            pdf_bytes = pdf_file.read()

            doc = fitz.open(stream=pdf_bytes, filetype="pdf")
            if doc.page_count == 0:
                return JsonResponse({'error': 'PDF has no pages'}, status=400)

            prs = Presentation()
            prs.slide_width = Inches(10)
            prs.slide_height = Inches(7.5)

            for page_num in range(doc.page_count):
                page = doc.load_page(page_num)
                pix = page.get_pixmap(dpi=150)

                img_buffer = BytesIO()
                img_buffer.write(pix.tobytes("png"))
                img_buffer.seek(0)

                slide = prs.slides.add_slide(prs.slide_layouts[6])
                slide.shapes.add_picture(
                    img_buffer,
                    Inches(0),
                    Inches(0),
                    width=prs.slide_width,
                    height=prs.slide_height
                )

            ppt_buffer = BytesIO()
            prs.save(ppt_buffer)
            ppt_buffer.seek(0)

            response = HttpResponse(
                ppt_buffer.getvalue(),
                content_type='application/vnd.openxmlformats-officedocument.presentationml.presentation'
            )
            response['Content-Disposition'] = 'attachment; filename="converted.pptx"'
            return response

        except Exception as e:
            return JsonResponse({'error': f'Conversion failed: {str(e)}'}, status=500)

    return JsonResponse({'error': 'Method not allowed'}, status=405)




def powerpoint_to_pdf(request):
    if request.method == 'POST':
        ppt_file = request.FILES.get('ppt_file')
        if not ppt_file:
            messages.error(request, 'Please upload a PowerPoint file.')
            return redirect('tools:powerpoint_to_pdf')

        try:
            import pythoncom
            import win32com.client
            pythoncom.CoInitialize()

            temp_dir = os.path.join(settings.MEDIA_ROOT, 'temp')
            os.makedirs(temp_dir, exist_ok=True)

            ext = os.path.splitext(ppt_file.name)[1]
            ppt_path = os.path.join(temp_dir, f"{uuid.uuid4().hex}{ext}")

            with open(ppt_path, 'wb+') as destination:
                for chunk in ppt_file.chunks():
                    destination.write(chunk)

            output_path = ppt_path.replace(ext, '.pdf')
            powerpoint = win32com.client.Dispatch("PowerPoint.Application")
            # Do NOT set powerpoint.Visible

            presentation = powerpoint.Presentations.Open(ppt_path, WithWindow=False)
            presentation.SaveAs(output_path, 32)
            presentation.Close()
            powerpoint.Quit()

            with open(output_path, 'rb') as f:
                pdf_data = f.read()

            response = HttpResponse(pdf_data, content_type='application/pdf')
            response['Content-Disposition'] = 'attachment; filename="converted.pdf"'
            return response

        except Exception as e:
            messages.error(request, f'Conversion failed: {str(e)}')
            return redirect('tools:powerpoint_to_pdf')

        finally:
            try:
                pythoncom.CoUninitialize()
            except:
                pass

            # Optional cleanup
            for path in [ppt_path, output_path]:
                if os.path.exists(path):
                    os.remove(path)

    return render(request, 'tools/powerpoint_to_pdf.html')



def edit_pdf(request):
    if request.method == 'POST':
        uploaded_file = request.FILES.get('pdf_file')
        if not uploaded_file:
            return JsonResponse({'error': 'No file uploaded'}, status=400)

        try:
            # Generate unique filename
            file_id = str(uuid.uuid4())
            original_filename = uploaded_file.name
            file_ext = os.path.splitext(original_filename)[1].lower()

            if file_ext != '.pdf':
                return JsonResponse({'error': 'Only PDF files are allowed'}, status=400)

            new_filename = f"{file_id}{file_ext}"

            # Save original PDF
            original_path = os.path.join(settings.MEDIA_ROOT, 'pdf_editor', 'originals', new_filename)
            os.makedirs(os.path.dirname(original_path), exist_ok=True)

            with open(original_path, 'wb+') as destination:
                for chunk in uploaded_file.chunks():
                    destination.write(chunk)

            # Generate preview images using PyMuPDF
            preview_dir = os.path.join(settings.MEDIA_ROOT, 'pdf_editor', 'previews', file_id)
            os.makedirs(preview_dir, exist_ok=True)

            # Get page count and generate previews
            doc = fitz.open(original_path)
            page_count = doc.page_count
            preview_urls = []

            for i in range(page_count):
                page = doc.load_page(i)
                pix = page.get_pixmap(matrix=fitz.Matrix(1, 1))
                img = Image.frombytes("RGB",[pix.width, pix.height], pix.samples)

                preview_filename = f"page_{i+1}.jpg"
                preview_path = os.path.join(preview_dir, preview_filename)
                img.save(preview_path, "JPEG", quality=90)

                preview_url = os.path.join(settings.MEDIA_URL, 'pdf_editor', 'previews', file_id, preview_filename)
                preview_urls.append(preview_url)

            doc.close()

            return JsonResponse({
                'success': True,
                'file_id': file_id,
                'original_filename': original_filename,
                'previews': preview_urls,
                'page_count': page_count
            })
        except Exception as e:
            return JsonResponse({'error': str(e)}, status=500)

    return render(request, 'tools/edit_pdf.html')

@csrf_exempt
def save_pdf(request):
    if request.method == 'POST':
        try:
            # Get the uploaded file data
            pdf_file = request.FILES.get('pdf_file')
            if not pdf_file:
                return JsonResponse({'error': 'No file provided'}, status=400)

            # Generate unique filename
            file_id = str(uuid.uuid4())
            edited_filename = f"edited_{file_id}.pdf"
            edited_path = os.path.join(settings.MEDIA_ROOT, 'pdf_editor', 'edited', edited_filename)
            os.makedirs(os.path.dirname(edited_path), exist_ok=True)

            # Save the edited PDF
            with open(edited_path, 'wb+') as destination:
                for chunk in pdf_file.chunks():
                    destination.write(chunk)

            return JsonResponse({
                'success': True,
                'download_url': os.path.join(settings.MEDIA_URL, 'pdf_editor', 'edited', edited_filename),
                'filename': edited_filename
            })

        except Exception as e:
            return JsonResponse({'error': str(e)}, status=500)

    return JsonResponse({'error': 'Invalid request method'}, status=405)

def download_pdf(request, filename):
    file_path = os.path.join(settings.MEDIA_ROOT, 'pdf_editor', 'edited', filename)
    if os.path.exists(file_path):
        with open(file_path, 'rb') as fh:
            response = HttpResponse(fh.read(), content_type="application/pdf")
            response['Content-Disposition'] = f'attachment; filename={filename}'
            return response
    return HttpResponse("File not found", status=404)

def protect_pdf(request):
    if request.method == 'POST':
        uploaded_file = request.FILES.get('pdf_file')
        password = request.POST.get('password')
        if not uploaded_file or not password:
            return JsonResponse({'error': 'PDF file and password required'}, status=400)

        file_id = str(uuid.uuid4())
        protected_filename = f"protected_{file_id}.pdf"
        output_path = os.path.join(settings.MEDIA_ROOT, 'conversions', protected_filename)
        os.makedirs(os.path.dirname(output_path), exist_ok=True)

        try:
            from PyPDF2 import PdfReader, PdfWriter

            # Save temp file
            temp_path = os.path.join(tempfile.gettempdir(), uploaded_file.name)
            with open(temp_path, 'wb+') as f:
                for chunk in uploaded_file.chunks():
                    f.write(chunk)

            # Encrypt PDF
            reader = PdfReader(temp_path)
            writer = PdfWriter()

            for page in reader.pages:
                writer.add_page(page)

            writer.encrypt(password)

            with open(output_path, 'wb') as f:
                writer.write(f)

            os.remove(temp_path)

            return JsonResponse({
                'success': True,
                'download_url': os.path.join(settings.MEDIA_URL, 'conversions', protected_filename),
                'filename': protected_filename
            })
        except Exception as e:
            return JsonResponse({'error': str(e)}, status=500)

    return render(request, 'tools/protect_pdf.html')


def unlock_pdf(request):
    if request.method == 'POST':
        # Get uploaded file and password
        uploaded_file = request.FILES.get('pdf_file')
        password = request.POST.get('password')

        if not uploaded_file:
            return JsonResponse({'error': 'No PDF file uploaded'}, status=400)
        if not password:
            return JsonResponse({'error': 'Password is required'}, status=400)

        try:
            # Create a temporary file
            with tempfile.NamedTemporaryFile(delete=False, suffix='.pdf') as tmp_file:
                for chunk in uploaded_file.chunks():
                    tmp_file.write(chunk)
                tmp_path = tmp_file.name

            # Try to decrypt PDF
            reader = PdfReader(tmp_path)

            if not reader.is_encrypted:
                os.unlink(tmp_path)
                return JsonResponse({'error': 'This PDF is not password protected'}, status=400)

            if not reader.decrypt(password):
                os.unlink(tmp_path)
                return JsonResponse({'error': 'Incorrect password'}, status=403)

            # Create unlocked PDF in memory
            output = BytesIO()
            writer = PdfWriter()

            for page in reader.pages:
                writer.add_page(page)

            writer.write(output)
            output.seek(0)

            # Clean up
            os.unlink(tmp_path)

            # Return the file for download
            response = FileResponse(output, content_type='application/pdf')
            response['Content-Disposition'] = 'attachment; filename="unlocked.pdf"'
            return response

        except Exception as e:
            if 'tmp_path' in locals() and os.path.exists(tmp_path):
                os.unlink(tmp_path)
            return JsonResponse({'error': str(e)}, status=500)

    return render(request, 'tools/unlock_pdf.html')


def extract_text(request):
    if request.method == 'POST':
        # Check if files were uploaded
        if 'pdf_file' not in request.FILES:
            messages.error(request, 'Please upload a PDF file.')
            return redirect('tools:extract_text')

        pdf_file = request.FILES['pdf_file']

        # Validate file extension
        if not pdf_file.name.lower().endswith('.pdf'):
            messages.error(request, 'Please upload a valid PDF file.')
            return redirect('tools:extract_text')

        try:
            # Create PDF reader object
            pdf_reader = PdfReader(pdf_file)

            # Extract text from all pages
            text = ""
            for page in pdf_reader.pages:
                page_text = page.extract_text()
                if page_text:  # Only add if text was extracted
                    text += page_text + "\n\n"

            # Clean up the extracted text
            text = clean_extracted_text(text)

            # Check if any text was extracted
            if not text.strip():
                messages.warning(request, 'No text could be extracted from the PDF.')
                return redirect('tools:extract_text')

            # Prepare response based on user choice
            if 'download' in request.POST:
                response = HttpResponse(text, content_type='text/plain')
                response['Content-Disposition'] = f'attachment; filename="{pdf_file.name}_extracted.txt"'
                return response
            else:
                # For preview, pass the text to template
                context = {
                    'extracted_text': text,
                    'filename': pdf_file.name,
                    'page_count': len(pdf_reader.pages),
                    'char_count': len(text),
                    'word_count': len(text.split())
                }
                return render(request, 'tools/extract_text.html', context)

        except Exception as e:
            messages.error(request, f'Error processing PDF: {str(e)}')
            return redirect('tools:extract_text')

    return render(request, 'tools/extract_text.html')


def clean_extracted_text(text):
    """Clean and format the extracted text"""
    # Remove excessive whitespace and newlines
    text = re.sub(r'\n{3,}', '\n\n', text)
    text = re.sub(r'[ \t]{2,}', ' ', text)

    # Fix common OCR/PDF extraction artifacts
    text = re.sub(r'-\n', '', text)  # Remove hyphenated line breaks
    text = re.sub(r'\uf0b7', '•', text)  # Replace bullet characters

    # Standardize quotes and dashes
    text = text.replace('“', '"').replace('”', '"')
    text = text.replace('‘', "'").replace('’', "'")
    text = text.replace('–', '-').replace('—', '-')

    return text.strip()


# views.py

from io import BytesIO
import os
from django.core.files.storage import FileSystemStorage
from django.http import FileResponse
from django.shortcuts import render
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter
from reportlab.lib.colors import Color
from PyPDF2 import PdfReader, PdfWriter


def watermark_pdf(request):
    if request.method == 'POST':
        uploaded_pdf = request.FILES.get('pdf_file')
        if not uploaded_pdf:
            return render(request, 'tools/watermark_pdf.html', {
                'error': 'Please upload a PDF file.'
            })

        fs = FileSystemStorage()
        filename = fs.save(uploaded_pdf.name, uploaded_pdf)
        pdf_path = fs.path(filename)

        output_pdf = BytesIO()
        watermark_type = request.POST.get('watermark_type', 'text')
        opacity = float(request.POST.get('opacity', 0.3))
        rotation = int(request.POST.get('rotation', 0))
        position_x = int(request.POST.get('position_x', 100))
        position_y = int(request.POST.get('position_y', 500))

        try:
            if watermark_type == 'text':
                # Text watermark
                text = request.POST.get('watermark_text', 'CONFIDENTIAL')
                font_size = int(request.POST.get('text_font_size', 40))
                color_hex = request.POST.get('text_color', '#000000')

                # Convert hex color to RGB with opacity
                color = Color(
                    int(color_hex[1:3], 16) / 255,
                    int(color_hex[3:5], 16) / 255,
                    int(color_hex[5:7], 16) / 255,
                    alpha=opacity
                )

                packet = BytesIO()
                c = canvas.Canvas(packet, pagesize=letter)
                c.setFont("Cambria", font_size)
                c.setFillColor(color)

                # Apply rotation (now handles negative degrees)
                c.translate(position_x, position_y)

                # Normalize rotation to be between 0-360 degrees
                rotation_normalized = rotation % 360

                # Apply the rotation (works for both positive and negative)
                c.rotate(rotation_normalized)
                c.drawString(0, 0, text)
                c.rotate(-rotation_normalized)

                c.translate(-position_x, -position_y)

                c.save()

            else:
                # Image watermark
                image_file = request.FILES.get('image_file')
                if not image_file:
                    return render(request, 'tools/watermark_pdf.html', {
                        'error': 'Please select an image file for watermark.'
                    })

                image_path = fs.save(image_file.name, image_file)
                image_full_path = fs.path(image_path)
                width = int(request.POST.get('image_width', 200))
                height = int(request.POST.get('image_height', 100))

                packet = BytesIO()
                c = canvas.Canvas(packet, pagesize=letter)

                # Apply rotation and position
                c.translate(position_x, position_y)
                c.rotate(rotation)
                c.drawImage(image_full_path, 0, 0, width=width, height=height, mask='auto')
                c.rotate(-rotation)
                c.translate(-position_x, -position_y)

                c.save()
                fs.delete(image_path)

            # Apply watermark to all pages
            packet.seek(0)
            watermark = PdfReader(packet).pages[0]
            reader = PdfReader(pdf_path)
            writer = PdfWriter()

            for page in reader.pages:
                page.merge_page(watermark)
                writer.add_page(page)

            writer.write(output_pdf)
            output_pdf.seek(0)

            # Clean up
            fs.delete(filename)

            return FileResponse(
                output_pdf,
                as_attachment=True,
                filename=f"watermarked_{'text' if watermark_type == 'text' else 'image'}.pdf"
            )

        except Exception as e:
            return render(request, 'tools/watermark_pdf.html', {
                'error': f'Error processing PDF: {str(e)}'
            })

    return render(request, 'tools/watermark_pdf.html')

def remove_watermark(request):
    if request.method == 'POST':
        uploaded_pdf = request.FILES.get('pdf_file')
        if not uploaded_pdf:
            return render(request, 'tools/remove_watermark.html', {
                'error': 'Please upload a PDF file.'
            })

        fs = FileSystemStorage()
        filename = fs.save(uploaded_pdf.name, uploaded_pdf)
        pdf_path = fs.path(filename)

        try:
            doc = fitz.open(pdf_path)
            output_pdf = BytesIO()

            removal_mode = request.POST.get('removal_mode', 'automatic')
            sensitivity = float(request.POST.get('sensitivity', '0.3'))
            target_text = request.POST.get('target_text', '').lower()
            detected_text = request.POST.get('detected_text', '').lower()
            detected_opacity = float(request.POST.get('detected_opacity', '1'))

            # Use detected text if available in manual mode
            if removal_mode == 'manual' and detected_text:
                target_text = detected_text
                sensitivity = min(sensitivity, detected_opacity)  # Use the more sensitive value

            for page in doc:
                # First pass: find all text spans that match our criteria
                spans_to_remove = []
                blocks = page.get_text("dict")["blocks"]

                for block in blocks:
                    if "lines" in block:
                        for line in block["lines"]:
                            for span in line["spans"]:
                                span_text = span["text"].strip().lower()
                                opacity = float(span.get("opacity", 1))

                                # Check if this span should be removed
                                if (opacity < sensitivity or
                                        (target_text and target_text in span_text) or
                                        (detected_text and detected_text in span_text)):
                                    spans_to_remove.append(fitz.Rect(span["bbox"]))

                # Second pass: create redaction annotations
                for rect in spans_to_remove:
                    page.add_redact_annot(rect, fill=(1, 1, 1))  # Fill with white

                # Remove watermark-like annotations
                if page.annots():
                    for annot in page.annots():
                        if is_watermark_annotation(annot, sensitivity, target_text):
                            page.delete_annot(annot)

                # Apply all redactions and clean up
                page.apply_redactions()
                page.clean_contents()

            # Save and return modified PDF
            doc.save(output_pdf)
            doc.close()
            fs.delete(filename)

            output_pdf.seek(0)
            return FileResponse(output_pdf, as_attachment=True, filename="watermark_removed.pdf")

        except Exception as e:
            if 'doc' in locals():
                doc.close()
            if 'filename' in locals():
                fs.delete(filename)
            return render(request, 'tools/remove_watermark.html', {
                'error': f'Error processing PDF: {str(e)}'
            })

    return render(request, 'tools/remove_watermark.html')


def is_watermark_annotation(annot, sensitivity, target_text):
    """Detects common watermark annotations by opacity, position, or content."""
    try:
        info = annot.info
        text = info.get('content', '').lower()

        # Check if annotation matches target text
        if target_text and target_text in text:
            return True

        # Check annotation type
        if annot.type[1] in ['Text', 'Watermark', 'Stamp']:
            return True

        # Check opacity
        if 'opacity' in info and float(info['opacity']) < sensitivity:
            return True

        # Check if it's a large annotation covering most of the page
        rect = annot.rect
        page = annot.parent
        if (rect.width > page.rect.width * 0.7 or
                rect.height > page.rect.height * 0.7):
            return True

        # Check if it's diagonal text (common for watermarks)
        if 'text' in info and (info.get('rotation', 0) % 90 != 0):
            return True

    except:
        return False
    return False


SUPPORTED_FORMATS = {
    'JPEG': ('jpg', 'jpeg'),
    'PNG': ('png',),
    'GIF': ('gif',),
    'BMP': ('bmp',),
    'TIFF': ('tif', 'tiff'),
    'WEBP': ('webp',),
}

def image_converter(request):
    if request.method == 'POST' and request.FILES.get('image'):
        try:
            # Get uploaded file and target format
            uploaded_file = request.FILES['image']
            target_format = request.POST.get('format', 'PNG').upper()

            # Validate target format
            if target_format not in SUPPORTED_FORMATS:
                return render(request, 'tools/converter.html', {
                    'error': 'Unsupported target format',
                    'supported_formats': SUPPORTED_FORMATS.keys()
                })

            # Open the image using Pillow
            img = Image.open(uploaded_file)

            # Convert RGBA to RGB for formats that don't support transparency
            if img.mode in ('RGBA', 'LA') and target_format in ('JPEG', 'BMP'):
                background = Image.new('RGB', img.size, (255, 255, 255))
                background.paste(img, mask=img.split()[-1])  # Paste using alpha channel as mask
                img = background

            # Prepare the output
            output = BytesIO()
            img.save(output, format=target_format)
            output.seek(0)

            # Get the appropriate file extension
            ext = SUPPORTED_FORMATS[target_format][0]
            filename = os.path.splitext(uploaded_file.name)[0] + f'.{ext}'

            # Return the converted image as a download
            response = FileResponse(output, as_attachment=True, filename=filename)
            return response

        except Exception as e:
            return render(request, 'tools/converter.html', {
                'error': f'Error during conversion: {str(e)}',
                'supported_formats': SUPPORTED_FORMATS.keys()
            })

    # GET request - show the form
    return render(request, 'tools/converter.html', {
        'supported_formats': SUPPORTED_FORMATS.keys()
    })

def html_to_pdf(request):
    if request.method == 'POST':
        try:
            # Get HTML content from form
            html_content = request.POST.get('html_content', '')
            filename = request.POST.get('filename', 'document') + '.pdf'

            # Validate input
            if not html_content.strip():
                return render(request, 'tools/html_to_pdf.html', {
                    'error': 'Please enter HTML content to convert'
                })

            # Create PDF
            result = BytesIO()
            pdf = pisa.CreatePDF(BytesIO(html_content.encode("UTF-8")), result)

            if pdf.err:
                return render(request, 'tools/html_to_pdf.html', {
                    'error': 'Error during PDF generation'
                })

            # Return PDF as download
            result.seek(0)
            response = HttpResponse(result, content_type='application/pdf')
            response['Content-Disposition'] = f'attachment; filename="{filename}"'
            return response

        except Exception as e:
            return render(request, 'tools/html_to_pdf.html', {
                'error': f'Error during conversion: {str(e)}'
            })

    # GET request - show the form
    return render(request, 'tools/html_to_pdf.html')


def url_to_pdf(request):
    if request.method == 'POST':
        try:
            from urllib.request import urlopen
            from django.core.validators import URLValidator
            from django.core.exceptions import ValidationError

            # Get URL from form
            url = request.POST.get('url', '')
            filename = request.POST.get('filename', 'webpage') + '.pdf'

            # Validate URL
            validator = URLValidator()
            try:
                validator(url)
            except ValidationError:
                return render(request, 'tools/html_to_pdf.html', {
                    'error': 'Please enter a valid URL',
                    'active_tab': 'url'
                })

            # Fetch HTML content from URL
            html = urlopen(url).read().decode('utf-8')


            # Create PDF
            result = BytesIO()
            pdf = pisa.CreatePDF(BytesIO(html.encode("UTF-8")), result)

            if pdf.err:
                return render(request, 'tools/html_to_pdf.html', {
                    'error': 'Error during PDF generation',
                    'active_tab': 'url'
                })

            # Return PDF as download
            result.seek(0)
            response = HttpResponse(result, content_type='application/pdf')
            response['Content-Disposition'] = f'attachment; filename="{filename}"'
            return response

        except Exception as e:
            return render(request, 'tools/html_to_pdf.html', {
                'error': f'Error during conversion: {str(e)}',
                'active_tab': 'url'
            })

    # GET request - should not reach here directly
    return redirect('tools/html_to_pdf.html')


from django.shortcuts import render
from django.http import JsonResponse, HttpResponse
import pandas as pd
import xmltodict
import json
import yaml
from markdown import markdown
import pythoncom
from docx import Document
import tempfile
import os


def converter_tool(request):
    if request.method == 'POST' and request.FILES.get('file'):
        uploaded_file = request.FILES['file']
        target_format = request.POST.get('target_format')

        try:
            # Get file extension
            file_name = uploaded_file.name
            source_ext = file_name.split('.')[-1].lower()

            # Initialize variables
            output_content = None
            output_filename = file_name.rsplit('.', 1)[0] + '.' + target_format
            content_type = f'application/{target_format}'
            is_binary = False

            # Handle different file types appropriately
            if source_ext in ['xlsx', 'xls', 'pdf']:
                # Binary file handling
                file_content = uploaded_file.read()  # Read as bytes
                is_binary = True
            else:
                # Text file handling
                try:
                    file_content = uploaded_file.read().decode('utf-8')
                except UnicodeDecodeError:
                    file_content = uploaded_file.read().decode('latin-1')

            # Conversion logic
            # XML conversions

            if source_ext == 'xml':
                try:
                    # Ensure XML is properly formatted with a single root
                    file_content = file_content.strip()

                    # Fix 1: Wrap in <root> if no XML declaration or root exists
                    if not file_content.startswith('<?xml') and not re.match(r'^<[^>]+>.*</[^>]+>$', file_content,
                                                                             re.DOTALL):
                        file_content = f'<root>{file_content}</root>'

                    # Fix 2: Parse XML with error recovery
                    try:
                        data_dict = xmltodict.parse(file_content, force_list=('item',))  # Handle repeated elements
                    except Exception as e:
                        return JsonResponse({
                            'error': 'Invalid XML',
                            'details': str(e),
                            'solution': 'Ensure your XML has one root element and valid syntax.'
                        }, status=400)

                    # Fix 3: Handle conversion to target formats
                    if target_format == 'json':
                        output_content = json.dumps(data_dict, indent=4)
                    elif target_format == 'csv':
                        # Normalize data (handle both single and nested structures)
                        if 'root' in data_dict:
                            records = data_dict['root']
                            if not isinstance(records, list):  # Single record -> wrap in list
                                records = [records]
                        else:
                            records = [data_dict]  # Rare case where root was auto-added

                        try:
                            df = pd.json_normalize(records)
                            output_content = df.to_csv(index=False)
                        except Exception as e:
                            return JsonResponse({
                                'error': 'CSV conversion failed',
                                'details': str(e)
                            }, status=400)
                    elif target_format == 'yaml':
                        output_content = yaml.dump(data_dict)

                except Exception as e:
                    return JsonResponse({
                        'error': 'XML processing failed',
                        'details': str(e)
                    }, status=500)

            # JSON conversions
            elif source_ext == 'json':
                data = json.loads(file_content)
                if target_format == 'xml':
                    output_content = xmltodict.unparse(data, pretty=True)
                elif target_format == 'csv':
                    if isinstance(data, list):
                        df = pd.DataFrame(data)
                    else:
                        df = pd.json_normalize(data)
                    output_content = df.to_csv(index=False)
                elif target_format == 'yaml':
                    output_content = yaml.dump(data)

            # CSV conversions
            # In the converter_tool function, update the CSV conversion section:

            elif source_ext == 'csv':
                try:
                    # Handle both file upload and direct string content
                    if isinstance(file_content, bytes):
                        file_content = file_content.decode('utf-8')

                    # Create a file-like object from the string content
                    from io import StringIO
                    csv_data = StringIO(file_content)

                    df = pd.read_csv(csv_data)

                    if target_format == 'json':
                        output_content = df.to_json(orient='records', indent=4)
                    elif target_format in ['xls', 'xlsx']:
                        output = io.BytesIO()
                        if target_format == 'xls':
                            writer = pd.ExcelWriter(output, engine='xlwt')
                        else:
                            writer = pd.ExcelWriter(output, engine='openpyxl')

                        df.to_excel(writer, index=False)
                        writer.save()
                        output_content = output.getvalue()
                        is_binary = True
                        content_type = 'application/vnd.ms-excel' if target_format == 'xls' else 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'

                except Exception as e:
                    return JsonResponse({'error': f'CSV processing error: {str(e)}'}, status=400)

            # Excel conversions
            elif source_ext in ['xlsx', 'xls']:
                df = pd.read_excel(uploaded_file)
                if target_format == 'csv':
                    output_content = df.to_csv(index=False)
                elif target_format == 'pdf':
                    # Placeholder for PDF conversion
                    output_content = "PDF conversion would be implemented here"
                    content_type = 'application/pdf'
                    is_binary = True

            # Markdown conversions
            elif source_ext == 'md':
                if target_format == 'html':
                    output_content = markdown(file_content)
                    content_type = 'text/html'
                elif target_format == 'pdf':
                    output_content = "PDF conversion would be implemented here"
                    content_type = 'application/pdf'
                    is_binary = True
                elif target_format == 'docx':
                    pythoncom.CoInitialize()
                    doc = Document()
                    doc.add_paragraph(file_content)
                    temp_file = tempfile.NamedTemporaryFile(delete=False, suffix='.docx')
                    doc.save(temp_file.name)
                    temp_file.close()

                    with open(temp_file.name, 'rb') as f:
                        response = HttpResponse(f.read(),
                                                content_type='application/vnd.openxmlformats-officedocument.wordprocessingml.document')

                    response['Content-Disposition'] = f'attachment; filename="{output_filename}"'
                    os.unlink(temp_file.name)
                    return response

            # Prepare response
            if is_binary:
                response = HttpResponse(output_content, content_type=content_type)
            else:
                response = HttpResponse(output_content, content_type=content_type)

            response['Content-Disposition'] = f'attachment; filename="{output_filename}"'
            return response

        except Exception as e:
            return JsonResponse({'error': str(e)}, status=400)

    return render(request, 'tools/converter_tool.html')


def get_conversion_options(request):
    source_ext = request.GET.get('source_ext', '').lower()

    conversion_map = {
        'xml': ['json', 'csv', 'yaml'],
        'json': ['xml', 'csv', 'yaml'],
        'csv': ['json', 'xls', 'xlsx'],
        'xlsx': ['csv', 'pdf'],
        'xls': ['csv', 'pdf'],
        'md': ['html', 'pdf', 'docx'],
    }

    options = conversion_map.get(source_ext, [])
    return JsonResponse({'options': options})

# Path to tesseract executable
pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

@csrf_exempt
def ocr_pdf(request):
    if request.method == 'GET':
        return render(request, 'tools/ocr_pdf.html')

    elif request.method == 'POST':
        if 'pdf_file' not in request.FILES:
            return JsonResponse({'error': 'No PDF file provided'}, status=400)

        pdf_file = request.FILES['pdf_file']

        try:
            with tempfile.TemporaryDirectory(prefix='ocr_') as temp_dir:
                # Save uploaded PDF temporarily
                input_pdf_path = os.path.join(temp_dir, 'input.pdf')
                with open(input_pdf_path, 'wb+') as f:
                    for chunk in pdf_file.chunks():
                        f.write(chunk)

                # Convert PDF pages to images
                try:
                    images = convert_from_path(
                        input_pdf_path,
                        dpi=300,
                        poppler_path=getattr(settings, 'POPPLER_PATH', None),
                        output_folder=temp_dir,
                        fmt='jpeg'
                    )
                except Exception as e:
                    return JsonResponse({'error': f'Failed to convert PDF to images: {str(e)}'}, status=500)

                pdf_writer = PdfWriter()

                for i, image in enumerate(images):
                    try:
                        ocr_pdf_bytes = pytesseract.image_to_pdf_or_hocr(
                            image,
                            extension='pdf',
                            lang='eng',
                            config='--psm 6'
                        )

                        ocr_pdf_path = os.path.join(temp_dir, f'ocr_page_{i}.pdf')
                        with open(ocr_pdf_path, 'wb') as f:
                            f.write(ocr_pdf_bytes)

                        with open(ocr_pdf_path, 'rb') as f:
                            reader = PdfReader(f)
                            pdf_writer.add_page(reader.pages[0])

                    except Exception as e:
                        return JsonResponse({'error': f'OCR failed on page {i+1}: {str(e)}'}, status=500)

                # Save the final searchable PDF
                # After processing all pages and adding to pdf_writer...

                # Create output in memory
                # from io import BytesIO
                output_stream = BytesIO()
                pdf_writer.write(output_stream)
                output_stream.seek(0)

                output_filename = f'ocr_output_{uuid.uuid4().hex[:8]}.pdf'

                return FileResponse(
                    output_stream,
                    as_attachment=True,
                    filename=output_filename,
                    content_type='application/pdf'
                )


        except Exception as e:
            return JsonResponse({'error': f'Unexpected error: {str(e)}'}, status=500)


def pdf_to_audio(request):
    audio_file = None
    message = None

    if request.method == 'POST' and 'pdf_file' in request.FILES:
        pdf_file = request.FILES['pdf_file']

        # Validate file extension
        if not pdf_file.name.lower().endswith('.pdf'):
            message = "Please upload a PDF file."
            return render(request, 'tools/pdf_to_audio.html', {'message': message})

        try:
            # Initialize COM for this thread (Windows only)
            pythoncom.CoInitialize()

            # Create media directory if it doesn't exist
            media_dir = os.path.join(settings.MEDIA_ROOT, 'pdf_audio')
            os.makedirs(media_dir, exist_ok=True)

            # Save uploaded PDF temporarily
            pdf_path = os.path.join(media_dir, pdf_file.name)
            with open(pdf_path, 'wb+') as destination:
                for chunk in pdf_file.chunks():
                    destination.write(chunk)

            # Extract text from PDF
            pdf_reader = PyPDF2.PdfReader(pdf_path)
            text = ""
            for page in pdf_reader.pages:
                text += page.extract_text()

            if not text.strip():
                message = "No readable text found in the PDF."
                return render(request, 'tools/pdf_to_audio.html', {'message': message})

            # Generate audio from text
            try:
                engine = pyttsx3.init()

                # Set properties (optional)
                engine.setProperty('rate', 150)  # Speed of speech
                engine.setProperty('volume', 0.9)  # Volume level

                # Generate unique filename for audio
                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                audio_filename = f"audio_{timestamp}.mp3"
                audio_path = os.path.join(media_dir, audio_filename)

                # Save to file
                engine.save_to_file(text, audio_path)
                engine.runAndWait()

                # Create relative URL for the audio file
                audio_file = os.path.join(settings.MEDIA_URL, 'pdf_audio', audio_filename)

            except Exception as e:
                message = f"Audio generation failed: {str(e)}"
                return render(request, 'tools/pdf_to_audio.html', {'message': message})
            finally:
                # Clean up COM initialization
                pythoncom.CoUninitialize()

            # Clean up temporary PDF file
            os.remove(pdf_path)

            message = "PDF successfully converted to audio!"

        except Exception as e:
            message = f"An error occurred: {str(e)}"

    return render(request, 'tools/pdf_to_audio.html', {
        'audio_file': audio_file,
        'message': message
    })


from django.shortcuts import render, redirect
from django.conf import settings
from django.core.files.storage import FileSystemStorage
from PIL import Image
import os
from io import BytesIO
from django.http import HttpResponse
import math
from datetime import datetime


def compress_image(request):
    compressed_image = None
    message = None
    original_size = None
    compressed_size = None

    if request.method == 'POST':
        image_file = request.FILES.get('image_file')
        target_size_unit = request.POST.get('size_unit', 'KB')
        target_size_value = float(request.POST.get('target_size', 100))

        if not image_file:
            message = "Please select an image file."
            return render(request, 'tools/compress_image.html', {'message': message})

        try:
            # Validate image file
            if not image_file.name.lower().endswith(('.png', '.jpg', '.jpeg', '.webp')):
                message = "Unsupported image format. Please upload PNG, JPG, or JPEG."
                return render(request, 'tools/compress_image.html', {'message': message})

            # Create media directory if it doesn't exist
            media_dir = os.path.join(settings.MEDIA_ROOT, 'compressed_images')
            os.makedirs(media_dir, exist_ok=True)

            # Save original image temporarily
            original_path = os.path.join(media_dir, image_file.name)
            with open(original_path, 'wb+') as destination:
                for chunk in image_file.chunks():
                    destination.write(chunk)

            original_size = os.path.getsize(original_path) / 1024  # Size in KB

            # Convert target size to KB
            if target_size_unit == 'MB':
                target_size_kb = target_size_value * 1024
            else:
                target_size_kb = target_size_value

            # Open image
            img = Image.open(original_path)

            # Determine quality for JPEG or compression level for PNG
            if image_file.name.lower().endswith(('.jpg', '.jpeg')):
                # For JPEG - adjust quality (1-100)
                quality = 90  # Start with 90% quality
                output_format = 'JPEG'
            else:
                # For PNG - adjust optimization
                quality = 90
                output_format = 'PNG'

            # Binary search to find optimal compression
            low = 1
            high = 100
            compressed_path = None

            for _ in range(20):  # Max 20 iterations
                mid = (low + high) // 2
                quality = mid

                # Compress to memory first to check size
                buffer = BytesIO()

                if output_format == 'JPEG':
                    img.save(buffer, format=output_format, quality=quality, optimize=True)
                else:
                    img.save(buffer, format=output_format, optimize=True, quality=quality)

                buffer_size_kb = len(buffer.getvalue()) / 1024

                if abs(buffer_size_kb - target_size_kb) < target_size_kb * 0.1:  # Within 10% of target
                    break
                elif buffer_size_kb > target_size_kb:
                    high = mid - 1  # Need more compression
                else:
                    low = mid + 1  # Can use higher quality

            # Save final compressed image
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            compressed_filename = f"compressed_{timestamp}{os.path.splitext(image_file.name)[1]}"
            compressed_path = os.path.join(media_dir, compressed_filename)

            with open(compressed_path, 'wb') as f:
                f.write(buffer.getvalue())

            compressed_size = os.path.getsize(compressed_path) / 1024  # Size in KB

            # Create relative URL for the compressed image
            compressed_image = os.path.join(settings.MEDIA_URL, 'compressed_images', compressed_filename)
            message = "Image successfully compressed!"

            # Clean up original file
            os.remove(original_path)

        except Exception as e:
            message = f"An error occurred: {str(e)}"
            if 'original_path' in locals() and os.path.exists(original_path):
                os.remove(original_path)
            if 'compressed_path' in locals() and os.path.exists(compressed_path):
                os.remove(compressed_path)

    return render(request, 'tools/compress_image.html', {
        'compressed_image': compressed_image,
        'message': message,
        'original_size': original_size,
        'compressed_size': compressed_size
    })


from django.shortcuts import render
from django.conf import settings
import os
from PIL import Image
from io import BytesIO
from datetime import datetime
import math


def compress_image(request):
    compressed_image = None
    message = None
    original_size = None
    compressed_size = None
    reduction_percent = None

    if request.method == 'POST' and 'image_file' in request.FILES:
        image_file = request.FILES['image_file']
        target_size_unit = request.POST.get('size_unit', 'KB')

        try:
            target_size_value = float(request.POST.get('target_size', 100))
            if target_size_value <= 0:
                raise ValueError("Size must be positive")
        except ValueError:
            message = "Please enter a valid positive number for target size."
            return render(request, 'tools/compress_image.html', {'message': message})

        try:
            # Validate image file
            if not image_file.name.lower().endswith(('.png', '.jpg', '.jpeg', '.webp')):
                message = "Unsupported image format. Please upload PNG, JPG, or JPEG."
                return render(request, 'tools/compress_image.html', {'message': message})

            # Create media directory
            media_dir = os.path.join(settings.MEDIA_ROOT, 'compressed_images')
            os.makedirs(media_dir, exist_ok=True)

            # Save original image temporarily
            original_path = os.path.join(media_dir, f"original_{image_file.name}")
            with open(original_path, 'wb+') as destination:
                for chunk in image_file.chunks():
                    destination.write(chunk)

            original_size = os.path.getsize(original_path)  # Size in bytes

            # Convert target size to bytes
            target_size_bytes = target_size_value * (1024 if target_size_unit == 'KB' else 1024 * 1024)

            # Open image
            img = Image.open(original_path)

            # Determine output format
            output_format = 'JPEG' if image_file.name.lower().endswith(('.jpg', '.jpeg')) else 'PNG'

            # Calculate target quality (1-100)
            quality = 90  # Start with 90% quality
            min_quality = 5
            max_quality = 95

            # Binary search for optimal quality
            for _ in range(10):  # Max iterations
                buffer = BytesIO()

                if output_format == 'JPEG':
                    img.save(buffer, format=output_format, quality=quality, optimize=True)
                else:
                    img.save(buffer, format=output_format, optimize=True)

                current_size = buffer.tell()  # Get size in bytes

                # If we're within 5% of target or quality bounds reached
                if (abs(current_size - target_size_bytes) < target_size_bytes * 0.05 or
                        quality <= min_quality or quality >= max_quality):
                    break

                # Adjust quality
                if current_size > target_size_bytes:
                    max_quality = quality - 1
                    quality = (quality + min_quality) // 2
                else:
                    min_quality = quality + 1
                    quality = (quality + max_quality) // 2

            # Save final compressed image
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            compressed_filename = f"compressed_{timestamp}{os.path.splitext(image_file.name)[1]}"
            compressed_path = os.path.join(media_dir, compressed_filename)

            with open(compressed_path, 'wb') as f:
                f.write(buffer.getvalue())

            compressed_size = os.path.getsize(compressed_path)
            reduction_percent = ((original_size - compressed_size) / original_size * 100) if original_size else 0

            compressed_image = os.path.join(settings.MEDIA_URL, 'compressed_images', compressed_filename)
            message = "Image successfully compressed!"

            # Clean up
            os.remove(original_path)

        except Exception as e:
            message = f"An error occurred: {str(e)}"
            if 'original_path' in locals() and os.path.exists(original_path):
                os.remove(original_path)
            if 'compressed_path' in locals() and os.path.exists(compressed_path):
                os.remove(compressed_path)

    return render(request, 'tools/compress_image.html', {
        'compressed_image': compressed_image,
        'message': message,
        'original_size': original_size / 1024 if original_size else None,  # Convert to KB
        'compressed_size': compressed_size / 1024 if compressed_size else None,  # Convert to KB
        'reduction_percent': reduction_percent
    })