from django.contrib import admin
from .models import Vendor, UploadedFile, ProductRecord, ColumnMapping, AITrainingData, SheetInfo, ProductImage

admin.site.register(Vendor)
admin.site.register(UploadedFile)
admin.site.register(ProductRecord)
admin.site.register(ColumnMapping)
admin.site.register(AITrainingData)
admin.site.register(SheetInfo)
admin.site.register(ProductImage)
