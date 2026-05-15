from django.urls import path
from . import views

urlpatterns = [
    path('', views.StatusView.as_view(), name='api-index'),
    path('status/', views.StatusView.as_view(), name='api-status'),
    path('list-sheets/', views.ListSheetsView.as_view(), name='list-sheets'),
    path('upload/', views.UploadFileView.as_view(), name='upload-file'),
    path('uploads/', views.UploadedFileListView.as_view(), name='uploaded-files'),
    path('uploads/<uuid:file_id>/records/', views.FileRecordsView.as_view(), name='file-records'),
    path('records/', views.ProductRecordListView.as_view(), name='product-records'),
    path('train/', views.TrainMappingView.as_view(), name='train-mapping'),
]
