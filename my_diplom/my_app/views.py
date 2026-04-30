from django.shortcuts import render, redirect
from django.contrib.auth import authenticate, login
from django.contrib.auth.decorators import login_required
from .models import Appeal, violation, document, Task
from .forms import AppealForm, ViolationForm, DocumentForm, TaskForm
from django.http import HttpResponse
from django.shortcuts import get_object_or_404
from django.http import JsonResponse
from django.views.decorators.csrf import csrf_exempt
from django.views.decorators.http import require_http_methods
from django.urls import reverse
import json
import requests
from django.contrib import messages

def login_view(request):
    if request.method == 'POST':
        username = request.POST.get('username')
        password = request.POST.get('password')
        user = authenticate(request, username=username, password=password)
        if user is not None:
            login(request, user)
            return redirect('home')  
        else:
            return render(request, 'login.html', {'error': 'Неверный логин или пароль'})
    return render(request, 'login.html')


@login_required
@require_http_methods(["POST"])
def update_appeal_status(request, appeal_id):
    try:
        appeal = Appeal.objects.get(id=appeal_id)
        data = json.loads(request.body)
        new_status = data.get('status')

        if new_status in dict(Appeal.STATUS_CHOICES):
            appeal.status = new_status
            appeal.save()
            return JsonResponse({'success': True, 'status_display': appeal.get_status_display()})
        else:
            return JsonResponse({'success': False, 'error': 'Недопустимый статус'}, status=400)
    except Appeal.DoesNotExist:
        return JsonResponse({'success': False, 'error': 'Обращение не найдено'}, status=404)
    except Exception as e:
        return JsonResponse({'success': False, 'error': str(e)}, status=500)

@login_required
def index_page(request):
    # Получаем последние 3 обращения, отсортированные по дате создания (самые новые сверху)
    recent_appeals = Appeal.objects.order_by('-created_at')[:3]
    recent_violation = violation.objects.order_by('-created_at')[:3]
    total_appeals = Appeal.objects.count()
    total_violation = violation.objects.count()
    total_document = document.objects.count()
    total_task = Task.objects.count()
    return render(request, 'module1.html', {
    'recent_appeals': recent_appeals,
    'total_appeals': total_appeals,
    'recent_violation': recent_violation,
    'total_violation': total_violation,
    'total_document': total_document,
    'total_task': total_task
})
    
@login_required
def appeal_list(request):
    if request.method == 'POST':
        form = AppealForm(request.POST)
        if form.is_valid():
            appeal = form.save()
            return redirect(f'{reverse("appeal_list")}#new-{appeal.id}')
    else:
        form = AppealForm()

    appeals = Appeal.objects.all()
    return render(request, 'module2.html', {'form': form, 'appeals': appeals})


@login_required
def create_memo_from_violation(request, violation_id):
    """Создаёт служебную записку на основе нарушения"""
    violation_obj = get_object_or_404(violation, id=violation_id)
    
    memo = document(
        document_type='memo',
        address=violation_obj.address,
        recipient='Руководителю Инспекции',  
        inspector=violation_obj.inspector,
        violation=violation_obj,  
    )
    memo.save()
    
    messages.success(
        request, 
        f'Служебная записка {memo.number} создана на основе нарушения №{violation_obj.id}'
    )
    
    return redirect(f'{reverse("create_document")}#new-{memo.id}')

@login_required
def create_notification_from_violation(request, violation_id):
    """Создаёт уведомление для УК на основе нарушения"""
    violation_obj = get_object_or_404(violation, id=violation_id)
    
    # Создаём документ-уведомление
    notification = document(
        document_type='notification',
        address=violation_obj.address,
        recipient=violation_obj.management_company or 'Управляющая организация',
        inspector=violation_obj.inspector or 'Ivanov',
        violation=violation_obj,  
    )
    notification.save()
    
    messages.success(
        request, 
        f'Уведомление {notification.number} создано для УК по адресу {violation_obj.address}'
    )
    
    return redirect(f'{reverse("create_document")}#new-{notification.id}')

@login_required
@require_http_methods(["POST"])
def update_violation_status(request, violation_id):
    try:
        Violation = violation.objects.get(id=violation_id)
        data = json.loads(request.body)
        new_status = data.get('status_violation')

        if new_status in dict(violation.status_choices):
            Violation.status_violation = new_status
            Violation.save()
            return JsonResponse({'success': True, 'status_display': Violation.get_status_violation_display()})
        else:
            return JsonResponse({'success': False, 'error': 'Недопустимый статус'}, status=400)
    except violation.DoesNotExist:
        return JsonResponse({'success': False, 'error': 'Обращение не найдено'}, status=404)
    except Exception as e:
        return JsonResponse({'success': False, 'error': str(e)}, status=500)   


def get_coordinates(address):
    try:
        url = f"https://nominatim.openstreetmap.org/search?q={address}&format=json&limit=1"
        headers = {'User-Agent': 'MyDiplomApp/1.0 (agent322qwer@gmail.com)'}
        response = requests.get(url, headers=headers)
        response.raise_for_status()  
        data = response.json()

        if data:  
            lat = float(data[0]['lat'])
            lon = float(data[0]['lon'])
            return lat, lon
    except Exception as e:
        print("Ошибка геокодирования:", e)
    return None, None

def proxy_tile(request, z, x, y):
    url = f"https://tile.openstreetmap.org/{z}/{x}/{y}.png"
    headers = {'User-Agent': 'MyDiplomApp/1.0 (agent322qwer@gmail.com)'}
    response = requests.get(url, headers=headers)
    return HttpResponse(response.content, content_type='image/png')

@login_required
def violation_list(request):
    if request.method == 'POST':
        form = ViolationForm(request.POST)
        if form.is_valid():
            violation_obj = form.save(commit=False)
            
            if violation_obj.appeal:
                violation_obj.applicant_name = violation_obj.appeal.full_name
                violation_obj.application_date = violation_obj.appeal.created_at
            
            if request.POST.get('latitude') and request.POST.get('longitude'):
                violation_obj.latitude = float(request.POST.get('latitude'))
                violation_obj.longitude = float(request.POST.get('longitude'))
            
            violation_obj.save()
            messages.success(request, 'Нарушение успешно добавлено!')
            return redirect(f'{reverse("violation_list")}#new-{violation_obj.id}')
    else:
        form = ViolationForm()
    
    violations = violation.objects.all()
    
    violations_geo = []
    for v in violations:
        if v.latitude is not None and v.longitude is not None:
            violations_geo.append({
                'id': v.id,
                'address': v.address,
                'type': v.type_of_violation,
                'lat': v.latitude,
                'lng': v.longitude,
                })
    appeals = Appeal.objects.all()
    return render(request, 'module3.html', {
        'violations': violations,
        'violations_geo': violations_geo,
        'form': form,
        'appeals': appeals,  
    })

@login_required
def create_prescription_from_violation(request, violation_id):
    """Создает предписание на основе нарушения"""
    violation_obj = get_object_or_404(violation, id=violation_id)
    
    prescription = document(
        document_type='prescription',
        address=violation_obj.address,  
        recipient=violation_obj.management_company,  
        inspector=violation_obj.inspector,  
        violation=violation_obj,  
    )
    prescription.save()
    
    messages.success(request, f'Предписание {prescription.number} создано на основе нарушения №{violation_obj.id}')
    
    return redirect(f'{reverse("create_document")}#new-{prescription.id}')

@login_required
def create_inspection_report_from_violation(request, violation_id):
    """Создает акт проверки на основе нарушения"""
    violation_obj = get_object_or_404(violation, id=violation_id)
    
    inspection_report = document(
        document_type='inspection_report',
        address=violation_obj.address,
        recipient=violation_obj.management_company,
        inspector=violation_obj.inspector,
        violation=violation_obj,  
    )
    inspection_report.save()
    
    messages.success(request, f'Акт проверки {inspection_report.number} создан!')
    return redirect(f'{reverse("create_document")}#new-{inspection_report.id}')

@login_required
@require_http_methods(["POST"])
def update_document_status(request, document_id):
    try:
        Document = document.objects.get(id=document_id)
        data = json.loads(request.body)
        new_status = data.get('status_document')

        if new_status in dict(document.document_status_choices):
            Document.status_document = new_status
            Document.save()
            return JsonResponse({'success': True, 'status_display': Document.get_status_document_display()})
        else:
            return JsonResponse({'success': False, 'error': 'Недопустимый статус'}, status=400)
    except document.DoesNotExist:
        return JsonResponse({'success': False, 'error': 'Документ не найден'}, status=404)
    except Exception as e:
        return JsonResponse({'success': False, 'error': str(e)}, status=500)  

@login_required
def create_document(request):
    if request.method == "POST":
        form = DocumentForm(request.POST)
        print("POST данные:", request.POST)  
        print("Форма валидна?", form.is_valid())
        if not form.is_valid():
            print("Ошибки формы:", form.errors)
        if form.is_valid():
            doc = form.save()
            return redirect(f'{reverse("create_document")}#new-{doc.id}')
    else:
        form = DocumentForm()
    documents = document.objects.all()
    return render(request, 'module4.html', {'form': form, 'documents': documents})

@login_required
def create_task(request):
    if request.method == "POST":
        print("POST данные:", request.POST)
        form = TaskForm(request.POST)
        if not form.is_valid():
            print("Ошибки формы:", form.errors)
        if form.is_valid():
            task = form.save()
            return redirect(f'{reverse("tasks")}#new-{task.id}')
    else:
        form = TaskForm()
    tasks = Task.objects.all()
    return render(request, 'module5.html',  {'form': form, 'tasks': tasks})

@login_required
@require_http_methods(["POST"])
def update_task_status(request, task_id):
    task = get_object_or_404(Task, id=task_id)
    data = json.loads(request.body)
    new_status = data.get('status')

    if new_status in dict(Task.STATUS_CHOICES):
        task.status = new_status
        task.save()
        return JsonResponse({'success': True, 'status_display': task.get_status_display()})
    return JsonResponse({'success': False, 'error': 'Недопустимый статус'}, status=400)


@login_required
@require_http_methods(["POST"])
def delete_appeal(request, appeal_id):
    appeal = get_object_or_404(Appeal, id=appeal_id)
    appeal.delete()
    if request.headers.get('X-Requested-With') == 'XMLHttpRequest':
        return JsonResponse({'success': True, 'message': 'Обращение удалено'})
    return redirect('appeal_list')

@login_required
@require_http_methods(["POST"])
def delete_violation(request, violation_id):
    violation_obj = get_object_or_404(violation, id=violation_id)
    violation_obj.delete()
    if request.headers.get('X-Requested-With') == 'XMLHttpRequest':
        return JsonResponse({'success': True, 'message': 'Нарушение удалено'})
    return redirect('violation_list')

@login_required
@require_http_methods(["POST"])
def delete_document(request, document_id):
    document_obj = get_object_or_404(document, id=document_id)
    document_obj.delete()
    if request.headers.get('X-Requested-With') == 'XMLHttpRequest':
        return JsonResponse({'success': True, 'message': 'Документ удален'})
    return redirect('create_document')


@login_required
@require_http_methods(["POST"])
def delete_task(request, task_id):
    task = get_object_or_404(Task, id=task_id)
    task.delete()
    
    if request.headers.get('X-Requested-With') == 'XMLHttpRequest':
        return JsonResponse({'success': True, 'message': 'Задача удалена'})
    
    return redirect('tasks')




