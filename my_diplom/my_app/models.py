from django.db import models
from django.utils import timezone

class Appeal(models.Model):
    STATUS_CHOICES = [
        ('in_progress', 'В обработке'),
        ('reviewed', 'Рассмотрено'),
        ('sent_for_check', 'Направлено в проверку'),
    ]
    full_name = models.CharField('ФИО заявителя', max_length=255)
    address = models.TextField('Адрес')
    phone = models.CharField('Номер телефона', max_length=20, blank=True, null=True)
    management_company = models.CharField('Управляющая компания', max_length=255, blank=True, null=True)
    content = models.TextField('Суть обращения')
    created_at = models.DateTimeField('Дата создания', auto_now_add=True)
    status = models.CharField(
        'Статус',
        max_length=20,
        choices=STATUS_CHOICES,
        default='in_progress'
    )
    def __str__(self):
        return self.full_name
    
class violation(models.Model):
    address = models.TextField('Адрес')
    latitude = models.FloatField('Широта', null=True, blank=True)   
    longitude = models.FloatField('Долгота', null=True, blank=True)  
    management_company = models.TextField('Управляющая компания')
    type_of_violation = models.TextField('Тип нарушения')
    created_at = models.DateTimeField('Дата создания', auto_now_add=True)
    INSPECTOR_CHOICES = [
        ('', 'Выберите инспектора'),
        ('Ivanov', 'Иванов И.И.'),
        ('Petrov', 'Петров П.П.') 
    ]
    status_choices = [
        ('in_progress', 'В обработке'),
        ('unresolved', 'Не устранено'),
        ('resolved', 'Устранено'),
    ]
    inspector = models.CharField(
        'Инспектор',
        max_length=20,
        choices = INSPECTOR_CHOICES,
        default=''
    )
    
    status_violation = models.CharField(
        'Статус',
        max_length=20,
        choices=status_choices,
        default='in_progress'
    )
    
    appeal = models.ForeignKey(
        'Appeal', 
        on_delete=models.SET_NULL, 
        null=True, 
        blank=True,
        verbose_name='Обращение'
    )
    
    applicant_name = models.CharField(
        'Заявитель', 
        max_length=255, 
        blank=True
    )
    application_date = models.DateTimeField(
        'Дата заявления', 
        null=True, 
        blank=True
    )
    
    def save(self, *args, **kwargs):
        # Автоматически заполняем поля заявителя из обращения
        if self.appeal:
            self.applicant_name = self.appeal.full_name
            self.application_date = self.appeal.created_at
        super().save(*args, **kwargs)
    
    def __str__(self):
        if self.inspector:
            return f"{self.type_of_violation} ({self.get_inspector_display()})"
        return self.type_of_violation
    
class document(models.Model):
    document_choises = [
        ('', 'Выберите тип документа'),
        ('prescription', 'Предписание'),
        ('inspection_report', 'Акт проверки'),
        ('notification', 'Уведомление'),
        ('memo', 'Служебная записка')
    ]
    document_type = models.CharField(
        'Тип документа',
        max_length=20,
        choices = document_choises,
        default=''
    )
    INSPECTOR_CHOICES = [
        ('', 'Выберите инспектора'),
        ('Ivanov', 'Иванов И.И.'),
        ('Petrov', 'Петров П.П.'),
    ]
    inspector = models.CharField(
    'Инспектор',
    max_length=100,
    choices=INSPECTOR_CHOICES,  
    blank=True,
    default=''
    )
    number = models.CharField('Номер документа', max_length=50, unique=True, blank=True)
    violation = models.ForeignKey('violation', on_delete=models.CASCADE, null=True, blank=True)
    address = models.TextField('Адрес')
    management_company = models.CharField('Управляющая компания', max_length=255, blank=True, null=True)
    recipient = models.CharField('Адресат', max_length=255, blank=True)
    deadline = models.DateField('Срок устранения', null=True, blank=True)
    created_at = models.DateTimeField('Дата создания', auto_now_add=True)
    
    document_status_choices = [
        ('in_progress', 'В работе'),
        ('ready', 'Готов'),
        ('signed', 'Подписан'),
    ]
    
    status_document = models.CharField(
        'Статус',
        max_length=20,
        choices=document_status_choices,
        default='in_progress'
    )

    def save(self, *args, **kwargs):
        now = timezone.now()

        if not self.number:
            last_doc = document.objects.order_by('-id').first()
            
            counter = 1
            if last_doc and last_doc.number:
                try:
                    counter = int(last_doc.number.split('-')[-1]) + 1
                except (ValueError, IndexError):
                    counter = 1
            
            self.number = f"ДОК-{counter:03d}"

        super().save(*args, **kwargs)
        
        
class Task(models.Model):
    PRIORITY_CHOICES = [
        ('low', 'Низкий'),
        ('medium', 'Средний'),
        ('high', 'Высокий'),
    ]
    STATUS_CHOICES = [
        ('todo', 'В работе'),
        ('in_progress', 'Выполняется'),
        ('done', 'Выполнено'),
        ('overdue', 'Просрочено'),
    ]
    
    ASSIGNED_CHOICES = [
        ('', 'Выберите исполнителя'),
        ('Ivanov', 'Иванов И.И.'),
        ('Petrov', 'Петров П.П.'),
    ]

    assigned_to = models.CharField(
        'Исполнитель',
        max_length=20,
        choices= ASSIGNED_CHOICES,
        default=''
    )
    
    title = models.CharField('Заголовок задачи', max_length=255)
    description = models.TextField('Описание', blank=True)
    priority = models.CharField('Приоритет', max_length=10, choices=PRIORITY_CHOICES, default='medium')
    due_date = models.DateField('Срок выполнения', null=True, blank=True)
    status = models.CharField('Статус', max_length=20, choices=STATUS_CHOICES, default='todo')
    created_at = models.DateTimeField('Дата создания', auto_now_add=True)
    updated_at = models.DateTimeField('Обновлено', auto_now=True)
    
    def __str__(self):
        return f"{self.title} ({self.get_status_display()})"

    def is_overdue(self):
        if self.due_date and self.status != 'done':
            return timezone.now().date() > self.due_date
        return False

    def save(self, *args, **kwargs):
        if self.is_overdue():
            self.status = 'overdue'
        super().save(*args, **kwargs)
    