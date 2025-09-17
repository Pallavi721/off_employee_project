#render combines template(HTML file) and data and return a Http response
from django.shortcuts import render
from django.http import HttpResponse
from .models import Employee, Role, Department
from datetime import datetime
from django.db.models import Q
import openpyxl
from openpyxl import Workbook

# Create your views here.
def index(request) :
    return render(request, 'index.html')


def all_emp(request) :
    emps = Employee.objects.all()   # emps is a queryset(It contains all rows from the Employee table or how Django talks to the database and gets data.)
    context = {
        'emps' : emps
    }
    print(context)
    return render(request, 'view_all_emp.html', context)


def add_emp(request) :
    if request.method == 'POST' :
        first_name = request.POST['first_name']
        last_name = request.POST['last_name']
        dept = int(request.POST['dept'])
        salary = int(request.POST['salary'])
        bonus = int(request.POST['bonus'])
        role = int(request.POST['role'])
        phone = int(request.POST['phone'])
        new_emp = Employee(first_name=first_name, last_name=last_name,dept_id=dept, salary=salary, bonus=bonus, role_id=role, phone=phone, hire_date=datetime.now() )
        new_emp.save()
        return HttpResponse("Employee added successfully") 
    elif request.method == 'GET':
        return render(request, 'add_emp.html')
    else:
        return HttpResponse("An exception has raised!!")

def remove_emp(request, emp_id = 0) :
    if emp_id :
        try :
            emp_to_be_removed = Employee.objects.get(id=emp_id)
            emp_to_be_removed.delete()
            return HttpResponse('Employee removed successfully')
        except:
            return HttpResponse('Enter valid employee Id to remove')
    emps = Employee.objects.all()
    context = {
        'emps' : emps
    }
    return render(request, 'remove_emp.html', context)

def filter_emp(request) :
    if request.method=='POST' :
        name = request.POST['name']
        dept = request.POST['dept']
        role = request.POST['role']
        emps = Employee.objects.all()
        if name:
            emps = emps.filter(Q(first_name__icontains = name) | Q(last_name__icontains = name))    #__icontains is used for incase sensitive means no problem of case sensitive
        if dept:
            emps = emps.filter(dept__name__icontains = dept)    #Go through the ForeignKey dept on Employee
        if role:
            emps = emps.filter(role__name__icontains = role)
        context = {
            'emps' : emps
        }
        return render(request, 'view_all_emp.html', context)
    elif request.method=='GET' :
        return render(request, 'filter_emp.html')
    else:
        return HttpResponse('Something went wrong!!')


# To convert all employee details into EXCEL sheet

def export_employees_excel(request):
    wb = Workbook()  # create a new workbook(i.e.,entire Excel file — the .xlsx file you open or create.)
    ws = wb.active
    ws.title = "Employees"

    # Add header row
    ws.append(['ID', 'FirstName', 'LastName', 'Department', 'Salry', 'Bonus', 'Role' , 'Phone', 'HireDate'])  # adjust fields

    # Add employee data rows
    for emp in Employee.objects.all():
        ws.append([emp.id, emp.first_name, emp.last_name, str(emp.dept), emp.salary, emp.bonus, str(emp.role), emp.phone, emp.hire_date])

    # Create HTTP response with correct Excel MIME type
    response = HttpResponse(
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        # content_type tells the browser what kind of file or data is being sent in the HTTP response.
    )
    response['Content-Disposition'] = 'attachment; filename=employees.xlsx'
    # An HTTP header that tells the browser how to handle the content.
    # attachment; → Means: “download this file instead of displaying it in the browser.”
    # filename=employees.xlsx → Tells the browser: “when saving the file, name it employees.xlsx.”

    wb.save(response)
    return response

