from django.shortcuts import render, redirect, HttpResponse
from django.contrib import messages
from django.http import FileResponse, JsonResponse, HttpResponseNotAllowed
from django.conf import settings
import io
import re
import uuid
from PyPDF2 import PdfMerger, PdfReader, PdfWriter
from pptx import Presentation
from pptx.util import Inches
import img2pdf
import comtypes.client
import tabula
import pandas as pd
from zipfile import ZipFile
import shutil
import win32com.client
from pdf2docx import Converter
from pdf2image import convert_from_path
from PIL import Image
from django.views.decorators.csrf import csrf_exempt
import fitz
import base64
from xhtml2pdf import pisa
import pytesseract
import pyttsx3
import PyPDF2
from datetime import datetime
import pythoncom
import xmltodict
import json
import yaml
from markdown import markdown
from docx import Document
import tempfile
from io import BytesIO
import os
from django.core.files.storage import FileSystemStorage
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter
from reportlab.lib.colors import Color

# Configure paths (ensure these are correct for your system)
POPPLER_PATH = r"C:\poppler-24.08.0\Library\bin"
pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

def handle_uploaded_file(file, subfolder=''):
    """Helper function to handle file uploads"""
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

        output_buffer = BytesIO()
        merger.write(output_buffer)
        merger.close()

        # Check if this is a preview request
        if 'preview' in request.POST:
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
            return redirect('tools:split')

        try:
            reader = PdfReader(pdf_file)
            total_pages = len(reader.pages)

            # Process page ranges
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
                return redirect('tools:split')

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
            return redirect('tools:split')

    return render(request, 'tools/split.html')

def compress_pdf(request):
    if request.method == 'POST':
        pdf_file = request.FILES.get('pdf_files')  # Correct input name

        if not pdf_file:
            messages.error(request, 'Please upload a PDF file.')
            return redirect('tools:compress')

        try:
            # Compression level handling
            compression_level = request.POST.get('compression_level', 'medium')
            dpi_map = {'low': 150, 'medium': 100, 'high': 72}
            dpi = dpi_map.get(compression_level, 100)

            # Open uploaded PDF
            doc = fitz.open(stream=pdf_file.read(), filetype="pdf")

            # Clean and compress the PDF
            for page in doc:
                # Remove unused objects, compress content streams
                page.clean_contents()
            doc.save("temp_compressed.pdf", garbage=4, deflate=True, clean=True)

            # Read and send compressed file
            with open("temp_compressed.pdf", "rb") as f:
                response = HttpResponse(f.read(), content_type='application/pdf')
                response['Content-Disposition'] = 'attachment; filename="compressed.pdf"'
                return response

        except Exception as e:
            messages.error(request, f'Error compressing PDF: {str(e)}')
            return redirect('tools:compress')

    return render(request, 'tools/compress.html')

def word_to_pdf(request):
    if request.method == 'POST':
        word_file = request.FILES.get('word_file')
        if not word_file:
            messages.error(request, 'Please upload a Word file.')
            return redirect('tools:word_to_pdf')

        try:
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
            return redirect('tools:excel_to_pdf')

        try:
            pythoncom.CoInitialize()
            excel = win32com.client.Dispatch("Excel.Application")
            excel.Visible = False

            # Save the Excel file temporarily
            temp_dir = os.path.join(settings.MEDIA_ROOT, 'temp')
            os.makedirs(temp_dir, exist_ok=True)
            excel_path = os.path.join(temp_dir, f"{uuid.uuid4().hex}.xlsx")

            with open(excel_path, 'wb+') as destination:
                for chunk in excel_file.chunks():
                    destination.write(chunk)

            # Convert to PDF
            output_path = excel_path.replace('.xlsx', '.pdf')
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

            response = HttpResponse(pdf_data, content_type='application/pdf')
            response['Content-Disposition'] = 'attachment; filename="converted.pdf"'
            return response

        except Exception as e:
            messages.error(request, f'Conversion failed: {str(e)}')
            return redirect('tools:excel_to_pdf')

    return render(request, 'tools/excel_to_pdf.html')

def image_to_pdf(request):
    if request.method == 'POST':
        image_files = request.FILES.getlist('image_files')
        if not image_files:
            messages.error(request, 'Please upload at least one image.')
            return redirect('tools:image_to_pdf')

        try:
            # Save images temporarily
            image_paths = []
            for img_file in image_files:
                try:
                    img_path = handle_uploaded_file(img_file, 'temp')
                    image_paths.append(img_path)
                except Exception as e:
                    messages.error(request, f'Error uploading {img_file.name}: {str(e)}')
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
            # Save PDF to temp file
            pdf_path = os.path.join(settings.MEDIA_ROOT, 'temp', f"{uuid.uuid4().hex}.pdf")
            with open(pdf_path, 'wb+') as f:
                for chunk in pdf_file.chunks():
                    f.write(chunk)

            if output_format == 'docx':
                # Convert to Word using pdf2docx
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

            elif output_format == 'doc':
                pythoncom.CoInitialize()
                word = win32com.client.Dispatch("Word.Application")
                word.Visible = False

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
                poppler_path=POPPLER_PATH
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

    return HttpResponseNotAllowed(['GET', 'POST'])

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
            presentation = powerpoint.Presentations.Open(ppt_path, WithWindow=False)
            presentation.SaveAs(output_path, 32)  # 32 = PDF format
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

            # Cleanup
            for path in [ppt_path, output_path]:
                if os.path.exists(path):
                    try:
                        os.remove(path)
                    except:
                        pass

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

            # Generate preview images
            preview_dir = os.path.join(settings.MEDIA_ROOT, 'pdf_editor', 'previews', file_id)
            os.makedirs(preview_dir, exist_ok=True)

            doc = fitz.open(original_path)
            page_count = doc.page_count
            preview_urls = []

            for i in range(page_count):
                page = doc.load_page(i)
                pix = page.get_pixmap(matrix=fitz.Matrix(1, 1))
                img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)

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
            pdf_file = request.FILES.get('pdf_file')
            if not pdf_file:
                return JsonResponse({'error': 'No file provided'}, status=400)

            file_id = str(uuid.uuid4())
            edited_filename = f"edited_{file_id}.pdf"
            edited_path = os.path.join(settings.MEDIA_ROOT, 'pdf_editor', 'edited', edited_filename)
            os.makedirs(os.path.dirname(edited_path), exist_ok=True)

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
        if 'pdf_file' not in request.FILES:
            messages.error(request, 'Please upload a PDF file.')
            return redirect('tools:extract_text')

        pdf_file = request.FILES['pdf_file']

        if not pdf_file.name.lower().endswith('.pdf'):
            messages.error(request, 'Please upload a valid PDF file.')
            return redirect('tools:extract_text')

        try:
            pdf_reader = PdfReader(pdf_file)
            text = ""
            for page in pdf_reader.pages:
                page_text = page.extract_text()
                if page_text:
                    text += page_text + "\n\n"

            text = clean_extracted_text(text)

            if not text.strip():
                messages.warning(request, 'No text could be extracted from the PDF.')
                return redirect('tools:extract_text')

            if 'download' in request.POST:
                response = HttpResponse(text, content_type='text/plain')
                response['Content-Disposition'] = f'attachment; filename="{pdf_file.name}_extracted.txt"'
                return response
            else:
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
    text = re.sub(r'\n{3,}', '\n\n', text)
    text = re.sub(r'[ \t]{2,}', ' ', text)
    text = re.sub(r'-\n', '', text)
    text = re.sub(r'\uf0b7', '•', text)
    text = text.replace('“', '"').replace('”', '"')
    text = text.replace('‘', "'").replace('’', "'")
    text = text.replace('–', '-').replace('—', '-')
    return text.strip()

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
                text = request.POST.get('watermark_text', 'CONFIDENTIAL')
                font_size = int(request.POST.get('text_font_size', 40))
                color_hex = request.POST.get('text_color', '#000000')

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

                c.translate(position_x, position_y)
                rotation_normalized = rotation % 360
                c.rotate(rotation_normalized)
                c.drawString(0, 0, text)
                c.rotate(-rotation_normalized)
                c.translate(-position_x, -position_y)

                c.save()

            else:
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

            if removal_mode == 'manual' and detected_text:
                target_text = detected_text
                sensitivity = min(sensitivity, detected_opacity)

            for page in doc:
                spans_to_remove = []
                blocks = page.get_text("dict")["blocks"]

                for block in blocks:
                    if "lines" in block:
                        for line in block["lines"]:
                            for span in line["spans"]:
                                span_text = span["text"].strip().lower()
                                opacity = float(span.get("opacity", 1))

                                if (opacity < sensitivity or
                                        (target_text and target_text in span_text) or
                                        (detected_text and detected_text in span_text)):
                                    spans_to_remove.append(fitz.Rect(span["bbox"]))

                for rect in spans_to_remove:
                    page.add_redact_annot(rect, fill=(1, 1, 1))

                if page.annots():
                    for annot in page.annots():
                        if is_watermark_annotation(annot, sensitivity, target_text):
                            page.delete_annot(annot)

                page.apply_redactions()
                page.clean_contents()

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
    try:
        info = annot.info
        text = info.get('content', '').lower()

        if target_text and target_text in text:
            return True

        if annot.type[1] in ['Text', 'Watermark', 'Stamp']:
            return True

        if 'opacity' in info and float(info['opacity']) < sensitivity:
            return True

        rect = annot.rect
        page = annot.parent
        if (rect.width > page.rect.width * 0.7 or
                rect.height > page.rect.height * 0.7):
            return True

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
            uploaded_file = request.FILES['image']
            target_format = request.POST.get('format', 'PNG').upper()

            if target_format not in SUPPORTED_FORMATS:
                return render(request, 'tools/converter.html', {
                    'error': 'Unsupported target format',
                    'supported_formats': SUPPORTED_FORMATS.keys()
                })

            img = Image.open(uploaded_file)

            if img.mode in ('RGBA', 'LA') and target_format in ('JPEG', 'BMP'):
                background = Image.new('RGB', img.size, (255, 255, 255))
                background.paste(img, mask=img.split()[-1])
                img = background

            output = BytesIO()
            img.save(output, format=target_format)
            output.seek(0)

            ext = SUPPORTED_FORMATS[target_format][0]
            filename = os.path.splitext(uploaded_file.name)[0] + f'.{ext}'

            response = FileResponse(output, as_attachment=True, filename=filename)
            return response

        except Exception as e:
            return render(request, 'tools/converter.html', {
                'error': f'Error during conversion: {str(e)}',
                'supported_formats': SUPPORTED_FORMATS.keys()
            })

    return render(request, 'tools/converter.html', {
        'supported_formats': SUPPORTED_FORMATS.keys()
    })

def html_to_pdf(request):
    if request.method == 'POST':
        try:
            html_content = request.POST.get('html_content', '')
            filename = request.POST.get('filename', 'document') + '.pdf'

            if not html_content.strip():
                return render(request, 'tools/html_to_pdf.html', {
                    'error': 'Please enter HTML content to convert'
                })

            result = BytesIO()
            pdf = pisa.CreatePDF(BytesIO(html_content.encode("UTF-8")), result)

            if pdf.err:
                return render(request, 'tools/html_to_pdf.html', {
                    'error': 'Error during PDF generation'
                })

            result.seek(0)
            response = HttpResponse(result, content_type='application/pdf')
            response['Content-Disposition'] = f'attachment; filename="{filename}"'
            return response

        except Exception as e:
            return render(request, 'tools/html_to_pdf.html', {
                'error': f'Error during conversion: {str(e)}'
            })

    return render(request, 'tools/html_to_pdf.html')

def url_to_pdf(request):
    if request.method == 'POST':
        try:
            from urllib.request import urlopen
            from django.core.validators import URLValidator
            from django.core.exceptions import ValidationError

            url = request.POST.get('url', '')
            filename = request.POST.get('filename', 'webpage') + '.pdf'

            validator = URLValidator()
            try:
                validator(url)
            except ValidationError:
                return render(request, 'tools/html_to_pdf.html', {
                    'error': 'Please enter a valid URL',
                    'active_tab': 'url'
                })

            html = urlopen(url).read().decode('utf-8')

            result = BytesIO()
            pdf = pisa.CreatePDF(BytesIO(html.encode("UTF-8")), result)

            if pdf.err:
                return render(request, 'tools/html_to_pdf.html', {
                    'error': 'Error during PDF generation',
                    'active_tab': 'url'
                })

            result.seek(0)
            response = HttpResponse(result, content_type='application/pdf')
            response['Content-Disposition'] = f'attachment; filename="{filename}"'
            return response

        except Exception as e:
            return render(request, 'tools/html_to_pdf.html', {
                'error': f'Error during conversion: {str(e)}',
                'active_tab': 'url'
            })

    return redirect('tools:html_to_pdf')

def converter_tool(request):
    if request.method == 'POST' and request.FILES.get('file'):
        uploaded_file = request.FILES['file']
        target_format = request.POST.get('target_format')

        try:
            file_name = uploaded_file.name
            source_ext = file_name.split('.')[-1].lower()

            output_content = None
            output_filename = file_name.rsplit('.', 1)[0] + '.' + target_format
            content_type = f'application/{target_format}'
            is_binary = False

            if source_ext in ['xlsx', 'xls', 'pdf']:
                file_content = uploaded_file.read()
                is_binary = True
            else:
                try:
                    file_content = uploaded_file.read().decode('utf-8')
                except UnicodeDecodeError:
                    file_content = uploaded_file.read().decode('latin-1')

            if source_ext == 'xml':
                try:
                    file_content = file_content.strip()

                    if not file_content.startswith('<?xml') and not re.match(r'^<[^>]+>.*</[^>]+>$', file_content,
                                                                             re.DOTALL):
                        file_content = f'<root>{file_content}</root>'

                    try:
                        data_dict = xmltodict.parse(file_content, force_list=('item',))
                    except Exception as e:
                        return JsonResponse({
                            'error': 'Invalid XML',
                            'details': str(e),
                            'solution': 'Ensure your XML has one root element and valid syntax.'
                        }, status=400)

                    if target_format == 'json':
                        output_content = json.dumps(data_dict, indent=4)
                    elif target_format == 'csv':
                        if 'root' in data_dict:
                            records = data_dict['root']
                            if not isinstance(records, list):
                                records = [records]
                        else:
                            records = [data_dict]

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

            elif source_ext == 'csv':
                try:
                    if isinstance(file_content, bytes):
                        file_content = file_content.decode('utf-8')

                    from io import StringIO
                    csv_data = StringIO(file_content)

                    df = pd.read_csv(csv_data)

                    if target_format == 'json':
                        output_content = df.to_json(orient='records', indent=4)
                    elif target_format in ['xls', 'xlsx']:
                        output = BytesIO()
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

            elif source_ext in ['xlsx', 'xls']:
                df = pd.read_excel(uploaded_file)
                if target_format == 'csv':
                    output_content = df.to_csv(index=False)
                elif target_format == 'pdf':
                    output_content = "PDF conversion would be implemented here"
                    content_type = 'application/pdf'
                    is_binary = True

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
                input_pdf_path = os.path.join(temp_dir, 'input.pdf')
                with open(input_pdf_path, 'wb+') as f:
                    for chunk in pdf_file.chunks():
                        f.write(chunk)

                try:
                    images = convert_from_path(
                        input_pdf_path,
                        dpi=300,
                        poppler_path=POPPLER_PATH,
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

        if not pdf_file.name.lower().endswith('.pdf'):
            message = "Please upload a PDF file."
            return render(request, 'tools/pdf_to_audio.html', {'message': message})

        try:
            pythoncom.CoInitialize()

            media_dir = os.path.join(settings.MEDIA_ROOT, 'pdf_audio')
            os.makedirs(media_dir, exist_ok=True)

            pdf_path = os.path.join(media_dir, pdf_file.name)
            with open(pdf_path, 'wb+') as destination:
                for chunk in pdf_file.chunks():
                    destination.write(chunk)

            pdf_reader = PyPDF2.PdfReader(pdf_path)
            text = ""
            for page in pdf_reader.pages:
                text += page.extract_text()

            if not text.strip():
                message = "No readable text found in the PDF."
                return render(request, 'tools/pdf_to_audio.html', {'message': message})

            try:
                engine = pyttsx3.init()

                engine.setProperty('rate', 150)
                engine.setProperty('volume', 0.9)

                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                audio_filename = f"audio_{timestamp}.mp3"
                audio_path = os.path.join(media_dir, audio_filename)

                engine.save_to_file(text, audio_path)
                engine.runAndWait()

                audio_file = os.path.join(settings.MEDIA_URL, 'pdf_audio', audio_filename)

            except Exception as e:
                message = f"Audio generation failed: {str(e)}"
                return render(request, 'tools/pdf_to_audio.html', {'message': message})
            finally:
                pythoncom.CoUninitialize()

            os.remove(pdf_path)
            message = "PDF successfully converted to audio!"

        except Exception as e:
            message = f"An error occurred: {str(e)}"

    return render(request, 'tools/pdf_to_audio.html', {
        'audio_file': audio_file,
        'message': message
    })