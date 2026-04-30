from django import forms
from .models import Appeal, violation, document, Task
class AppealForm(forms.ModelForm):
    class Meta:
        model = Appeal
        fields = ['full_name', 'address', 'phone', 'management_company', 'content']
        
class ViolationForm(forms.ModelForm):
    class Meta:
        model = violation
        fields = ['address', 'management_company', 'type_of_violation', 'inspector', 'appeal']
        widgets = {
            'appeal': forms.Select(attrs={'class': 'form-control'}),
        }
        
class DocumentForm(forms.ModelForm):
    class Meta:
        model = document
        fields = ['document_type', 'inspector', 'address', 'management_company']
        
class TaskForm(forms.ModelForm):
    class Meta:
        model = Task
        fields = ['title', 'description', 'assigned_to', 'priority', 'due_date']
        widgets = {
            'description': forms.Textarea(attrs={'rows': 3}),
            'due_date': forms.DateInput(attrs={'type': 'date'}),
        }
