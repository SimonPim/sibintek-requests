from django.shortcuts import render, redirect, get_object_or_404
from django.contrib.auth.decorators import login_required
from django.contrib.auth import logout as django_logout, authenticate, login
from django.contrib import messages
from django.db.models import Q
from django.http import HttpResponse
from .models import Zayavki, Servisy, StatusZayavki, Ispolnitel
import openpyxl
from openpyxl import Workbook
from datetime import datetime
import io
import os

from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, KeepTogether
from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT
from reportlab.lib import colors
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

def custom_login(request):
    if request.user.is_authenticated:
        return redirect('requests_list')
    if request.method == 'POST':
        username = request.POST.get('username')
        password = request.POST.get('password')
        user = authenticate(request, username=username, password=password)
        if user is not None:
            login(request, user)
            return redirect('requests_list')
        else:
            return render(request, 'core/login.html', {'error': True})
    return render(request, 'core/login.html', {'error': False})

@login_required(login_url='/login/')
def requests_list(request):
    queryset = Zayavki.objects.select_related('servis', 'status', 'ispolnitel', 'ispolnitel__user').all()
    
    search_query = request.GET.get('search', '')
    if search_query:
        queryset = queryset.filter(Q(naimenovanie__icontains=search_query) | Q(opisanie_problem__icontains=search_query))
    
    status_filter = request.GET.get('status', '')
    if status_filter:
        queryset = queryset.filter(status_id=status_filter)
    
    executor_filter = request.GET.get('executor', '')
    if executor_filter:
        queryset = queryset.filter(ispolnitel_id=executor_filter)

    priority_filter = request.GET.get('priority', '')
    if priority_filter:
        queryset = queryset.filter(priority=priority_filter)
    
    statusy = StatusZayavki.objects.all()
    ispolniteli = Ispolnitel.objects.filter(aktiven_ili_net=True)
    is_manager = request.user.groups.filter(name='Менеджеры').exists()
    
    context = {
        'zayavki': queryset, 
        'statusy': statusy, 
        'ispolniteli': ispolniteli,
        'search_query': search_query, 
        'status_filter': status_filter, 
        'executor_filter': executor_filter,
        'priority_filter': priority_filter,
        'is_manager': is_manager,
    }
    return render(request, 'core/requests_list.html', context)

@login_required(login_url='/login/')
def my_requests(request):
    try:
        profile = Ispolnitel.objects.get(user=request.user, aktiven_ili_net=True)
    except Ispolnitel.DoesNotExist:
        return render(request, 'core/my_requests.html', {'zayavki': [], 'profile': None})
    
    queryset = Zayavki.objects.filter(ispolnitel=profile).select_related('servis', 'status', 'ispolnitel', 'ispolnitel__user').order_by('-data_sozdaniya_zayavki')
    search_query = request.GET.get('search', '')
    if search_query:
        queryset = queryset.filter(Q(naimenovanie__icontains=search_query) | Q(opisanie_problem__icontains=search_query))
    status_filter = request.GET.get('status', '')
    if status_filter:
        queryset = queryset.filter(status_id=status_filter)
    
    statusy = StatusZayavki.objects.all()
    is_manager = request.user.groups.filter(name='Менеджеры').exists()
    context = {'zayavki': queryset, 'profile': profile, 'statusy': statusy, 'search_query': search_query, 'status_filter': status_filter, 'is_manager': is_manager}
    return render(request, 'core/my_requests.html', context)

@login_required(login_url='/login/')
def statistics_view(request):
    total = Zayavki.objects.count()
    new_count = Zayavki.objects.filter(status__status="Новая").count()
    work_count = Zayavki.objects.filter(status__status="В работе").count()
    done_count = Zayavki.objects.filter(status__status="Выполнена").count()
    closed_count = Zayavki.objects.filter(status__status="Закрыта").count()
    return render(request, 'core/stats.html', {'total': total, 'new_count': new_count, 'work_count': work_count, 'done_count': done_count, 'closed_count': closed_count})

@login_required(login_url='/login/')
def create_request(request):
    if request.method == 'POST':
        Zayavki.objects.create(
            naimenovanie=request.POST.get('naimenovanie'),
            opisanie_problem=request.POST.get('opisanie_problem'),
            servis_id=request.POST.get('servis') or None,
            status_id=request.POST.get('status'),
            ispolnitel_id=request.POST.get('ispolnitel') or None,
            srok_zayavki=request.POST.get('srok_zayavki') or None,
            priority=request.POST.get('priority', 'medium')
        )
        messages.success(request, "Заявка успешно создана!")
        return redirect('requests_list')
    context = {'servisy': Servisy.objects.all(), 'statusy': StatusZayavki.objects.all(), 'ispolniteli': Ispolnitel.objects.filter(aktiven_ili_net=True)}
    return render(request, 'core/create_request.html', context)

@login_required(login_url='/login/')
def edit_request(request, id):
    zayavka = get_object_or_404(Zayavki, id=id)
    is_manager = request.user.groups.filter(name='Менеджеры').exists()
    is_admin = request.user.is_superuser
    is_executor_assigned = (zayavka.ispolnitel and zayavka.ispolnitel.user == request.user)
    if not (is_manager or is_admin or is_executor_assigned): 
        return redirect('requests_list')
    if request.method == 'POST':
        zayavka.naimenovanie = request.POST.get('naimenovanie')
        zayavka.opisanie_problem = request.POST.get('opisanie_problem')
        zayavka.servis_id = request.POST.get('servis') or None
        zayavka.status_id = request.POST.get('status')
        zayavka.ispolnitel_id = request.POST.get('ispolnitel') or None
        zayavka.srok_zayavki = request.POST.get('srok_zayavki') or None
        zayavka.priority = request.POST.get('priority', 'medium')
        zayavka.save()
        messages.success(request, "Изменения сохранены.")
        return redirect('requests_list')
    context = {'zayavka': zayavka, 'servisy': Servisy.objects.all(), 'statusy': StatusZayavki.objects.all(), 'ispolniteli': Ispolnitel.objects.filter(aktiven_ili_net=True)}
    return render(request, 'core/edit_request.html', context)

@login_required(login_url='/login/')
def delete_request(request, id):
    """Удаление заявки (только для менеджеров/админов)"""
    if not (request.user.groups.filter(name='Менеджеры').exists() or request.user.is_superuser):
        messages.error(request, "У вас нет прав на удаление.")
        return redirect('requests_list')
    zayavka = get_object_or_404(Zayavki, id=id)
    zayavka.delete()
    messages.success(request, "Заявка удалена.")
    return redirect('requests_list')

@login_required(login_url='/login/')
def export_to_excel(request):
    if not (request.user.is_superuser or request.user.groups.filter(name='Менеджеры').exists()): 
        return redirect('requests_list')
    queryset = Zayavki.objects.select_related('servis', 'status', 'ispolnitel', 'ispolnitel__user').all()
    wb = Workbook()
    ws = wb.active
    ws.title = "Заявки"
    ws.append(['ID', 'Название', 'Сервис', 'Статус', 'Приоритет', 'Исполнитель', 'Дата создания', 'Описание'])
    for z in queryset:
        priority_display = dict(Zayavki.PRIORITY_CHOICES).get(z.priority, z.priority)
        ws.append([
            z.id, 
            z.naimenovanie, 
            z.servis.naimenovanie if z.servis else '', 
            z.status.status if z.status else '', 
            priority_display,
            f"{z.ispolnitel.familia}" if z.ispolnitel else '', 
            z.data_sozdaniya_zayavki.strftime('%d.%m.%Y'), 
            z.opisanie_problem
        ])
    response = HttpResponse(content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    response['Content-Disposition'] = f'attachment; filename="zayavki_{datetime.now().strftime("%Y%m%d")}.xlsx"'
    wb.save(response)
    return response

@login_required(login_url='/login/')
def export_to_pdf(request, id):
    """Экспорт заявки в PDF"""
    zayavka = get_object_or_404(Zayavki, id=id)
    
    # Путь к шрифту Arial для кириллицы
    font_path = os.path.join(os.path.dirname(__file__), 'arial.ttf')
    try: 
        pdfmetrics.registerFont(TTFont('RusFont', font_path))
        font_name = 'RusFont'
    except: 
        font_name = 'Helvetica' 
    
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4, rightMargin=2*cm, leftMargin=2*cm, topMargin=2*cm, bottomMargin=2*cm)
    styles = getSampleStyleSheet()
    
    style_title = ParagraphStyle(name='Title', parent=styles['Title'], fontName=font_name, fontSize=16, alignment=TA_CENTER, spaceAfter=10)
    style_normal = ParagraphStyle(name='Normal', parent=styles['Normal'], fontName=font_name, fontSize=10, leading=12)
    
    story = [Paragraph(f"ЗАЯВКА N{zayavka.id}", style_title), Spacer(0.5*cm, 0.5*cm)]
    
    priority_display = dict(Zayavki.PRIORITY_CHOICES).get(zayavka.priority, zayavka.priority)
    
    data = [
        ["Название:", zayavka.naimenovanie], 
        ["Статус:", zayavka.status.status if zayavka.status else "-"], 
        ["Приоритет:", priority_display], 
        ["Описание:", zayavka.opisanie_problem]
    ]
    t = Table(data, colWidths=[3*cm, 12*cm])
    t.setStyle(TableStyle([
        ('FONTNAME',(0,0),(-1,-1),font_name), 
        ('GRID',(0,0),(-1,-1),0.5,colors.grey)
    ]))
    story.append(t)
    doc.build(story)
    buffer.seek(0)
    
    response = HttpResponse(buffer, content_type='application/pdf')
    response['Content-Disposition'] = f'attachment; filename="zayavka_{zayavka.id}.pdf"'
    return response


def logout_view(request):
    """Выход из системы"""
    django_logout(request)
    return redirect('/')