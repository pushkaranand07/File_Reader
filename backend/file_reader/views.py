from rest_framework.views import APIView
from rest_framework.response import Response
from rest_framework import status
from django.utils import timezone
from .models import Vendor, UploadedFile, ProductRecord, ColumnMapping
from .serializers import FileUploadSerializer, ProductRecordSerializer, UploadedFileListSerializer
from .processors.excel_processor import ExcelProcessor
from .processors.pdf_processor import PDFProcessor
from .utils import detect_file_type_from_content, standardize_record_format
from ai_engine.column_mapper import AIColumnMapper
from ai_engine.extractor import AIExtractor
from ai_engine.trainer import AITrainer


from rest_framework.decorators import api_view
from rest_framework.response import Response
from rest_framework.reverse import reverse

@api_view(['GET'])
def api_root(request, format=None):
    """
    Welcome to the Vendor File Reader API.
    Available endpoints:
    """
    return Response({
        'status': 'Online',
        'message': 'Welcome to the KKD Studio Vendor File Reader API',
        'endpoints': {
            'upload': reverse('upload-file', request=request, format=format),
            'list-sheets': reverse('list-sheets', request=request, format=format),
            'records': reverse('product-records', request=request, format=format),
            'uploads': reverse('uploaded-files', request=request, format=format),
            'status': reverse('api-status', request=request, format=format),
            'admin': request.build_absolute_uri('/admin/'),
        }
    })


class StatusView(APIView):
    """
    GET /api/status/
    Quick health check endpoint for the frontend.
    """
    def get(self, request):
        from .models import ProductRecord, UploadedFile, Vendor
        return Response({
            'status': 'online',
            'version': '1.0.0',
            'stats': {
                'total_vendors': Vendor.objects.count(),
                'total_uploads': UploadedFile.objects.count(),
                'total_records': ProductRecord.objects.count(),
            }
        })


class ListSheetsView(APIView):
    """
    POST /api/list-sheets/
    Given an Excel file, returns the list of sheet names.
    """
    def post(self, request):
        file = request.FILES.get('file')
        if not file:
            return Response({'error': 'No file provided'}, status=status.HTTP_400_BAD_REQUEST)
        content = file.read()
        try:
            from openpyxl import load_workbook
            import io
            wb = load_workbook(io.BytesIO(content), read_only=True)
            return Response({'sheets': wb.sheetnames})
        except Exception as e:
            return Response({'error': str(e)}, status=status.HTTP_500_INTERNAL_SERVER_ERROR)


class UploadFileView(APIView):
    """
    POST /api/upload/
    Main file processing endpoint.
    """
    def post(self, request):
        serializer = FileUploadSerializer(data=request.data)
        if not serializer.is_valid():
            return Response(serializer.errors, status=status.HTTP_400_BAD_REQUEST)

        vendor_name = serializer.validated_data['vendor_name']
        file_obj = request.FILES['file']
        sheet_name = serializer.validated_data.get('sheet_name')
        columns = serializer.validated_data.get('columns')

        # Get or create vendor
        vendor, _ = Vendor.objects.get_or_create(name=vendor_name)

        # Save uploaded file record and preserve the original file
        content = file_obj.read()
        file_type = detect_file_type_from_content(content, file_obj.name)
        file_obj.seek(0)

        uploaded_file = UploadedFile.objects.create(
            vendor=vendor,
            original_filename=file_obj.name,
            file=file_obj,
            file_type=file_type,
            file_size=len(content),
            status='processing',
            sheet_name=sheet_name,
        )

        try:
            # Process the file
            if file_type == 'excel':
                processor = ExcelProcessor()
                result = processor.process_single_excel_file(content, file.name, vendor_name, columns, sheet_name)
            elif file_type == 'pdf':
                processor = PDFProcessor()
                result = processor.process_pdf(content, vendor_name=vendor_name)
                # Flatten tables into a single data list
                all_data = []
                for table in result.get('tables', []):
                    all_data.extend(table.get('data', []))
                result['data'] = all_data
            elif file_type == 'csv':
                result = self._process_csv(content, file.name, columns)
            else:
                raise ValueError(f"Unsupported file type: {file.name}")

            # AI Intelligence: Extract Metadata
            metadata = {}
            try:
                extractor = AIExtractor()
                raw_text = ""
                if file_type == 'pdf':
                    if hasattr(processor, 'extract_text_with_pymupdf'):
                        raw_text = processor.extract_text_with_pymupdf(content)
                    else:
                        print("Warning: pymupdf not available, PDF metadata extraction skipped.")
                metadata = extractor.extract_metadata(raw_text)
                if metadata.get('gst_number'):
                    vendor.gst_number = metadata['gst_number']
                    vendor.save()
            except Exception as meta_err:
                print(f"[WARNING] Metadata extraction failed: {meta_err}")
                metadata = {}

            # AI Intelligence: Column Mapping
            ai_mappings = []
            mapping_data = result.get('column_mapping') or result.get('column_mappings')
            try:
                mapper = AIColumnMapper()
                if mapping_data:
                    ai_mappings = mapper.predict_and_save(mapping_data, uploaded_file)
            except Exception as ai_err:
                print(f"[WARNING] AI column mapper failed: {ai_err}")
                ai_mappings = []

            # Save product records to database
            records_saved = self._save_records(result.get('data', []), uploaded_file, vendor)

            # Update file status
            uploaded_file.status = 'completed'
            uploaded_file.total_records_extracted = records_saved
            uploaded_file.processed_at = timezone.now()
            uploaded_file.save()

            return Response({
                'success': True,
                'file_id': str(uploaded_file.id),
                'vendor': vendor_name,
                'file_type': file_type,
                'total_records': records_saved,
                'metadata': metadata,
                'ai_mappings': ai_mappings,
                'data': result.get('data', []),
            })

        except Exception as e:
            uploaded_file.status = 'failed'
            uploaded_file.error_message = str(e)
            uploaded_file.save()
            return Response({'error': str(e)}, status=status.HTTP_500_INTERNAL_SERVER_ERROR)

    def _save_records(self, data, uploaded_file, vendor):
        count = 0
        for i, row in enumerate(data):
            standardized = standardize_record_format(row)
            ProductRecord.objects.create(
                uploaded_file=uploaded_file,
                vendor=vendor,
                sheet_name=uploaded_file.sheet_name,
                serial_number=standardized.get('serial_number'),
                floor=standardized.get('floor'),
                zone=standardized.get('zone'),
                description=standardized.get('description'),
                specification=standardized.get('specification'),
                brand=standardized.get('brand'),
                unit=standardized.get('unit'),
                quantity=standardized.get('quantity', 0) or 0,
                rate=standardized.get('rate', 0) or 0,
                total=standardized.get('total', 0) or 0,
                raw_data=row,
                row_index=i,
            )
            count += 1
        return count

    def _process_csv(self, content, filename, columns):
        import pandas as pd
        import io
        df = pd.read_csv(io.BytesIO(content))
        if columns:
            df = df[[c for c in columns if c in df.columns]]
        return {'data': df.fillna('').to_dict(orient='records'), 'column_mapping': {}}


class ProductRecordListView(APIView):
    """
    GET /api/records/?vendor=VendorName
    Query stored records from DB.
    """
    def get(self, request):
        vendor_name = request.query_params.get('vendor')
        queryset = ProductRecord.objects.select_related('vendor', 'uploaded_file')
        if vendor_name:
            queryset = queryset.filter(vendor__name__icontains=vendor_name)
        serializer = ProductRecordSerializer(queryset[:500], many=True)
        return Response(serializer.data)


class UploadedFileListView(APIView):
    """
    GET /api/uploads/
    Returns all uploaded files with vendor info and record counts.
    """
    def get(self, request):
        vendor_name = request.query_params.get('vendor')
        queryset = UploadedFile.objects.select_related('vendor').order_by('-uploaded_at')
        if vendor_name:
            queryset = queryset.filter(vendor__name__icontains=vendor_name)
        serializer = UploadedFileListSerializer(queryset[:100], many=True)
        return Response(serializer.data)


class FileRecordsView(APIView):
    """
    GET /api/uploads/<file_id>/records/
    Returns all product records for a specific uploaded file.
    """
    def get(self, request, file_id):
        try:
            uploaded_file = UploadedFile.objects.get(id=file_id)
        except UploadedFile.DoesNotExist:
            return Response({'error': 'File not found'}, status=status.HTTP_404_NOT_FOUND)
        records = ProductRecord.objects.filter(uploaded_file=uploaded_file).order_by('row_index')
        serializer = ProductRecordSerializer(records, many=True)
        return Response({
            'file_id': str(file_id),
            'vendor': uploaded_file.vendor.name,
            'filename': uploaded_file.original_filename,
            'status': uploaded_file.status,
            'total_records': uploaded_file.total_records_extracted,
            'uploaded_at': uploaded_file.uploaded_at,
            'data': serializer.data,
        })


class TrainMappingView(APIView):
    """
    POST /api/train/
    Receives a correction: { "raw_col": "...", "correct_field": "..." }
    """
    def post(self, request):
        raw_col = request.data.get('raw_col')
        correct_field = request.data.get('correct_field')
        
        if not raw_col or not correct_field:
            return Response({'error': 'Missing raw_col or correct_field'}, status=400)
            
        trainer = AITrainer()
        result = trainer.record_correction(raw_col, correct_field)
        return Response(result)
