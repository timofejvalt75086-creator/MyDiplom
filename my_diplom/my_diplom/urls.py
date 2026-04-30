"""
URL configuration for my_diplom project.

The `urlpatterns` list routes URLs to views. For more information please see:
    https://docs.djangoproject.com/en/5.2/topics/http/urls/
Examples:
Function views
    1. Add an import:  from my_app import views
    2. Add a URL to urlpatterns:  path('', views.home, name='home')
Class-based views
    1. Add an import:  from other_app.views import Home
    2. Add a URL to urlpatterns:  path('', Home.as_view(), name='home')
Including another URLconf
    1. Import the include() function: from django.urls import include, path
    2. Add a URL to urlpatterns:  path('blog/', include('blog.urls'))
"""
from django.contrib import admin
from django.urls import path
from my_app import views
from my_app.type_document.Prescription import download_prescription_word
from my_app.type_document.InspectionReport import download_inspection_report_word
from my_app.type_document.Notification import download_notification_word
from my_app.type_document.Memo import download_memo_word
from my_app.views import index_page, appeal_list, violation_list, create_document, create_task


urlpatterns = [
    path('admin/', admin.site.urls),
    path('', views.login_view, name='login'),
    path('dashboard/', index_page, name = 'home'),
    path('appeals/', appeal_list, name='appeal_list'),
    path('appeals/<int:appeal_id>/delete/', views.delete_appeal, name='delete_appeal'),
    path('violations/', violation_list, name = 'violation_list'),
    path('violations/<int:violation_id>/delete/', views.delete_violation, name='delete_violation'),
    path('violations/<int:violation_id>/create-prescription/', views.create_prescription_from_violation, name='create_prescription_from_violation'),
    path('violations/<int:violation_id>/create-memo/', views.create_memo_from_violation, name='create_memo_from_violation'),
    path('violations/<int:violation_id>/create-notification/', views.create_notification_from_violation, name='create_notification_from_violation'),
    path('violations/<int:violation_id>/create-inspection-report/', views.create_inspection_report_from_violation, name='create_inspection_report_from_violation'),
    path('tiles/<int:z>/<int:x>/<int:y>.png', views.proxy_tile, name='proxy_tile'),
    path('documents/', create_document, name = 'create_document'),
    path('documents/<int:document_id>/delete/', views.delete_document, name='delete_document'),
    path('tasks/', views.create_task, name='tasks'),
    path('tasks/<int:task_id>/update-status/', views.update_task_status, name='update_task_status'),
    path('tasks/<int:task_id>/delete/', views.delete_task, name='delete_task'),
    path('appeals/<int:appeal_id>/update-status/', views.update_appeal_status, name='update_appeal_status'),
    path('violations/<int:violation_id>/update-status/', views.update_violation_status, name='update_violation_status'),
    path('documents/<int:document_id>/update-status/', views.update_document_status, name='update_document_status'),
    path('documents/<int:doc_id>/download/word/', download_prescription_word, name='download_prescription_word'),
    path('documents/<int:doc_id>/download/act/word/', download_inspection_report_word, name='download_inspection_report_word'),
    path('documents/<int:doc_id>/download/notification/word/', download_notification_word, name='download_notification_word'),
    path('documents/<int:doc_id>/download/memo/word/', download_memo_word, name='download_memo_word'),
    
]
