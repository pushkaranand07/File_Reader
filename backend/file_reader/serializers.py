from rest_framework import serializers
from .models import Vendor, UploadedFile, ProductRecord, ColumnMapping

class VendorSerializer(serializers.ModelSerializer):
    class Meta:
        model = Vendor
        fields = '__all__'

class ProductRecordSerializer(serializers.ModelSerializer):
    vendor_name = serializers.CharField(source='vendor.name', read_only=True)
    class Meta:
        model = ProductRecord
        fields = '__all__'

class UploadedFileSerializer(serializers.ModelSerializer):
    records = ProductRecordSerializer(many=True, read_only=True)
    class Meta:
        model = UploadedFile
        fields = '__all__'

class UploadedFileListSerializer(serializers.ModelSerializer):
    vendor_name = serializers.CharField(source='vendor.name', read_only=True)
    vendor_gst = serializers.CharField(source='vendor.gst_number', read_only=True, default=None)
    record_count = serializers.SerializerMethodField()

    class Meta:
        model = UploadedFile
        fields = [
            'id', 'vendor_name', 'vendor_gst', 'original_filename',
            'file_type', 'file_size', 'status', 'sheet_name',
            'total_records_extracted', 'record_count',
            'uploaded_at', 'processed_at', 'error_message',
        ]

    def get_record_count(self, obj):
        return obj.records.count()

class FileUploadSerializer(serializers.Serializer):
    vendor_name = serializers.CharField(max_length=255)
    file = serializers.FileField()
    sheet_name = serializers.CharField(required=False, allow_null=True)
    columns = serializers.ListField(child=serializers.CharField(), required=False)
