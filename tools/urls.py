from django.urls import path
from . import views
from django.conf import settings
from django.conf.urls.static import static

app_name = 'tools'

urlpatterns = [
    path('', views.home, name='home'),
    path('merge/', views.merge_pdfs, name='merge'),
    path('split/', views.split_pdf, name='split'),
    path('compress/', views.compress_pdf, name='compress'),
    path('word-to-pdf/', views.word_to_pdf, name='word_to_pdf'),
    path('excel-to-pdf/', views.excel_to_pdf, name='excel_to_pdf'),
    path('image-to-pdf/', views.image_to_pdf, name='image_to_pdf'),
    path('pdf-to-word/', views.pdf_to_word, name='pdf_to_word'),
    path('pdf-to-excel/', views.pdf_to_excel, name='pdf_to_excel'),
    path('pdf-to-images/', views.pdf_to_images, name='pdf_to_images'),
    # path('pdf-to-images/', views.pdf_to_images_view, name='pdf_to_images_view'),
    path('powerpoint-to-pdf/', views.powerpoint_to_pdf, name='powerpoint_to_pdf'),
    path('pdf-to-powerpoint/', views.pdf_to_powerpoint, name='pdf_to_powerpoint'),
    path('edit-pdf/', views.edit_pdf, name='edit_pdf'),
    path('save-pdf/', views.save_pdf, name='save_pdf'),  # This was missing
    path('download-pdf/<str:filename>/', views.download_pdf, name='download_pdf'),
    path('protect-pdf/', views.protect_pdf, name='protect_pdf'),
    path('unlock-pdf/', views.unlock_pdf, name='unlock_pdf'),
    path('watermark-pdf/', views.watermark_pdf, name='watermark_pdf'),
    path('remove-watermark/', views.remove_watermark, name='remove_watermark'),
    path('extract-text/', views.extract_text, name='extract_text'),
    path('convert/', views.image_converter, name='image_converter'),
    path('html-to-pdf/', views.html_to_pdf, name='html_to_pdf'),
    path('url-to-pdf/', views.url_to_pdf, name='url_to_pdf'),
    path('converter/', views.converter_tool, name='converter-tool'),
    path('get-conversion-options/', views.get_conversion_options, name='get-conversion-options'),
    path('ocr-pdf/', views.ocr_pdf, name='ocr_pdf'),
    path('pdf-to-audio/', views.pdf_to_audio, name='pdf_to_audio'),
    # path('compress-image/', views.compress_image, name='compress_image'),

] + static(settings.MEDIA_URL, document_root=settings.MEDIA_ROOT)