from django.db import models
import uuid


class Vendor(models.Model):
    """
    Represents a vendor/supplier who uploads files.
    """
    id = models.UUIDField(primary_key=True, default=uuid.uuid4, editable=False)
    name = models.CharField(max_length=255, unique=True)
    phone = models.CharField(max_length=50, blank=True, null=True)
    email = models.EmailField(blank=True, null=True)
    address = models.TextField(blank=True, null=True)
    gst_number = models.CharField(max_length=50, blank=True, null=True)
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        db_table = 'vendors'

    def __str__(self):
        return self.name


class UploadedFile(models.Model):
    """
    Tracks every file uploaded by a vendor.
    """
    FILE_TYPE_CHOICES = [
        ('excel', 'Excel'),
        ('pdf', 'PDF'),
        ('csv', 'CSV'),
    ]
    STATUS_CHOICES = [
        ('pending', 'Pending'),
        ('processing', 'Processing'),
        ('completed', 'Completed'),
        ('failed', 'Failed'),
    ]

    id = models.UUIDField(primary_key=True, default=uuid.uuid4, editable=False)
    vendor = models.ForeignKey(Vendor, on_delete=models.CASCADE, related_name='uploaded_files')
    original_filename = models.CharField(max_length=500)
    file = models.FileField(upload_to='uploads/%Y/%m/%d/')
    file_type = models.CharField(max_length=10, choices=FILE_TYPE_CHOICES)
    file_size = models.BigIntegerField(default=0)  # in bytes
    status = models.CharField(max_length=20, choices=STATUS_CHOICES, default='pending')
    error_message = models.TextField(blank=True, null=True)
    sheet_name = models.CharField(max_length=255, blank=True, null=True)
    total_records_extracted = models.IntegerField(default=0)
    uploaded_at = models.DateTimeField(auto_now_add=True)
    processed_at = models.DateTimeField(blank=True, null=True)

    class Meta:
        db_table = 'uploaded_files'
        ordering = ['-uploaded_at']

    def __str__(self):
        return f"{self.vendor.name} - {self.original_filename}"


class SheetInfo(models.Model):
    """
    For Excel files with multiple sheets — tracks each sheet.
    """
    uploaded_file = models.ForeignKey(UploadedFile, on_delete=models.CASCADE, related_name='sheets')
    sheet_name = models.CharField(max_length=255)
    sheet_index = models.IntegerField(default=0)
    vendor_name_detected = models.CharField(max_length=255, blank=True, null=True)
    total_rows = models.IntegerField(default=0)
    is_processed = models.BooleanField(default=False)

    class Meta:
        db_table = 'sheet_info'

    def __str__(self):
        return f"{self.uploaded_file.original_filename} → {self.sheet_name}"


class ColumnMapping(models.Model):
    """
    Stores how vendor's raw column names map to standard field names.
    This is how the AI learns — we save every mapping decision.
    """
    uploaded_file = models.ForeignKey(UploadedFile, on_delete=models.CASCADE, related_name='column_mappings')
    raw_column_name = models.CharField(max_length=255)   # e.g. "Sr. No.", "Qty.", "Unit Price"
    standard_field = models.CharField(max_length=100)    # e.g. "serial_number", "quantity", "rate"
    confidence_score = models.FloatField(default=0.0)    # AI confidence (0.0 to 1.0)
    was_corrected_by_user = models.BooleanField(default=False)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        db_table = 'column_mappings'

    def __str__(self):
        return f"'{self.raw_column_name}' → '{self.standard_field}' ({self.confidence_score:.0%})"


class ProductRecord(models.Model):
    """
    One row of extracted product/item data from a file.
    This is the main data table — every product line item lives here.
    """
    id = models.UUIDField(primary_key=True, default=uuid.uuid4, editable=False)
    uploaded_file = models.ForeignKey(UploadedFile, on_delete=models.CASCADE, related_name='records')
    vendor = models.ForeignKey(Vendor, on_delete=models.CASCADE, related_name='product_records')
    sheet_name = models.CharField(max_length=255, blank=True, null=True)

    # Standard Fields (matching your standardize_record_format function)
    serial_number = models.CharField(max_length=100, blank=True, null=True)
    floor = models.CharField(max_length=100, blank=True, null=True)
    zone = models.CharField(max_length=100, blank=True, null=True)
    description = models.TextField(blank=True, null=True)
    specification = models.TextField(blank=True, null=True)
    brand = models.CharField(max_length=255, blank=True, null=True)
    unit = models.CharField(max_length=50, blank=True, null=True)
    quantity = models.DecimalField(max_digits=15, decimal_places=4, default=0)
    rate = models.DecimalField(max_digits=15, decimal_places=4, default=0)
    total = models.DecimalField(max_digits=15, decimal_places=4, default=0)

    # Extra data that doesn't fit standard fields
    raw_data = models.JSONField(default=dict, blank=True)

    # AI-generated fields
    ai_category = models.CharField(max_length=255, blank=True, null=True)
    ai_confidence = models.FloatField(default=0.0)

    row_index = models.IntegerField(default=0)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        db_table = 'product_records'
        ordering = ['row_index']

    def __str__(self):
        return f"{self.vendor.name} | {self.description or 'No Description'} | qty={self.quantity}"


class ProductImage(models.Model):
    """
    Images embedded inside Excel/PDF files, linked to a product record.
    """
    product_record = models.ForeignKey(ProductRecord, on_delete=models.CASCADE, related_name='images')
    image = models.ImageField(upload_to='product_images/%Y/%m/%d/')
    image_base64 = models.TextField(blank=True, null=True)  # For small images stored inline
    extracted_text = models.TextField(blank=True, null=True)  # OCR output
    row_index = models.IntegerField(default=0)
    column_index = models.IntegerField(default=0)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        db_table = 'product_images'


class AITrainingData(models.Model):
    """
    Gold-standard training examples for the AI column mapper.
    Every confirmed mapping (especially user-corrected ones) feeds into this.
    """
    raw_column_name = models.CharField(max_length=255)
    standard_field = models.CharField(max_length=100)
    context_headers = models.JSONField(default=list)  # Surrounding column names for context
    source = models.CharField(max_length=50, default='auto')  # 'auto' or 'user_corrected'
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        db_table = 'ai_training_data'

    def __str__(self):
        return f"[{self.source}] '{self.raw_column_name}' → '{self.standard_field}'"
