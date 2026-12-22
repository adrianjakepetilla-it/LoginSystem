
import os
import logging
import json
import urllib.parse
import urllib.request
import csv
import io

from datetime import datetime, date

from django.utils import timezone
from django.conf import settings

from django.shortcuts import render, redirect, get_object_or_404
from django.contrib.auth import authenticate, login, logout
from django.contrib.auth.decorators import login_required
from django.contrib.auth.forms import UserCreationForm
from django.contrib.auth.models import User
from django.contrib import messages

from django.db import transaction

from django.http import HttpResponse

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font

from .models import AttendanceUpload, AttendanceRecord


logger = logging.getLogger(__name__)


# =====================================================
# USER REGISTRATION
# =====================================================

def register_view(request):

    if request.user.is_authenticated:
        return redirect('dashboard')

    if request.method == 'POST':

        form = UserCreationForm(request.POST)

        if form.is_valid():
            form.save()

            messages.success(
                request,
                'Registration successful! You can now log in.'
            )

            return redirect('login')

        else:
            messages.error(
                request,
                'Registration failed. Please check the errors below.'
            )

    else:
        form = UserCreationForm()

    return render(
        request,
        'accounts/register.html',
        {'form': form}
    )



# =====================================================
# USER LOGIN WITH GOOGLE reCAPTCHA
# =====================================================

def login_view(request):

    if request.user.is_authenticated:
        return redirect('dashboard')

    if request.method == 'POST':

        username = request.POST.get('username', '').strip()
        password = request.POST.get('password', '')
        captcha_response = request.POST.get('g-recaptcha-response', '')

        # STEP 1: Confirm that the user completed the CAPTCHA.
        if not captcha_response:
            messages.error(
                request,
                'Please complete the reCAPTCHA verification.'
            )
            return render(request, 'accounts/login.html')

        # STEP 2: Read the Secret Key from Django settings.
        secret_key = getattr(settings, 'RECAPTCHA_SECRET_KEY', '')

        if not secret_key:
            logger.error('Google reCAPTCHA Secret Key is not configured.')
            messages.error(
                request,
                'CAPTCHA configuration is missing. Please contact the administrator.'
            )
            return render(request, 'accounts/login.html')

        # STEP 3: Verify the CAPTCHA response with Google.
        try:
            data = urllib.parse.urlencode({
                'secret': secret_key,
                'response': captcha_response
            }).encode('utf-8')

            req = urllib.request.Request(
                'https://www.google.com/recaptcha/api/siteverify',
                data=data
            )

            with urllib.request.urlopen(req, timeout=10) as response:
                result = json.loads(response.read().decode('utf-8'))

            if not result.get('success'):
                error_codes = result.get('error-codes', [])
                logger.warning(
                    'Google reCAPTCHA verification failed. Error codes: %s',
                    error_codes
                )
                messages.error(
                    request,
                    'CAPTCHA verification failed. Please try again.'
                )
                return render(request, 'accounts/login.html')

        except (urllib.error.URLError, TimeoutError, json.JSONDecodeError) as error:
            logger.exception('Unable to contact or read the Google reCAPTCHA response: %s', error)
            messages.error(
                request,
                'Unable to verify CAPTCHA. Please check your internet connection and try again.'
            )
            return render(request, 'accounts/login.html')

        except Exception:
            logger.exception('Unexpected error during Google reCAPTCHA verification.')
            messages.error(
                request,
                'Unable to verify CAPTCHA. Please try again.'
            )
            return render(request, 'accounts/login.html')

        # STEP 4: Authenticate the user only after CAPTCHA succeeds.
        user = authenticate(
            request,
            username=username,
            password=password
        )

        if user is not None:
            login(request, user)
            return redirect('dashboard')

        messages.error(
            request,
            'Invalid username or password.'
        )

    return render(request, 'accounts/login.html')

# =====================================================
# CLINIC DASHBOARD
# =====================================================

@login_required
def dashboard(request):

    return render(request, 'accounts/dashboard.html')


# =====================================================
# REGISTERED USERS
# =====================================================

@login_required
def user_list(request):

    users = User.objects.all().order_by('-date_joined')

    return render(
        request,
        'accounts/user_list.html',
        {'users': users}
    )


# =====================================================
# USER LOGOUT
# =====================================================

@login_required
def logout_view(request):

    if request.method == 'POST':

        logout(request)

        messages.success(
            request,
            'You have successfully logged out.'
        )

        return redirect('login')

    return redirect('dashboard')



# =====================================================
# ATTENDANCE HELPER FUNCTIONS
# =====================================================

def clean_attendance_value(value):

    if value is None:
        return ''

    # Convert numeric employee IDs such as 131.0 to 131
    if isinstance(value, float) and value.is_integer():
        return str(int(value))

    return str(value).strip()


def parse_attendance_datetime(raw_time):

    if isinstance(raw_time, datetime):
        return raw_time

    if isinstance(raw_time, date):
        return datetime.combine(raw_time, datetime.min.time())

    time_text = str(raw_time).strip()

    supported_formats = [
        '%m/%d/%Y %H:%M:%S',
        '%m/%d/%Y %H:%M',
        '%Y-%m-%d %H:%M:%S',
        '%Y-%m-%d %H:%M',
        '%m/%d/%Y %I:%M:%S %p',
        '%m/%d/%Y %I:%M %p',
    ]

    for date_format in supported_formats:

        try:
            return datetime.strptime(time_text, date_format)

        except ValueError:
            continue

    # Try ISO date/time format
    try:
        return datetime.fromisoformat(time_text)

    except ValueError:
        raise ValueError(
            f'Invalid attendance date/time: {time_text}'
        )




# =====================================================
# ATTENDANCE UPLOAD AND ORGANIZER
# =====================================================

@login_required
def attendance_upload(request):

    if request.method == 'POST':

        uploaded_file = request.FILES.get('attendance_file')

        if not uploaded_file:
            messages.error(request, 'Please select an attendance file.')
            return redirect('attendance_upload')

        filename = uploaded_file.name.lower()

        # -----------------------------------------
        # GET SELECTED DATE RANGE
        # -----------------------------------------

        from_date = request.POST.get('from_date')
        to_date = request.POST.get('to_date')

        if not from_date or not to_date:
            messages.error(request, 'Please select both From Date and To Date.')
            return redirect('attendance_upload')

        try:
            selected_from = date.fromisoformat(from_date)
            selected_to = date.fromisoformat(to_date)

        except ValueError:
            messages.error(request, 'Invalid date selection.')
            return redirect('attendance_upload')

        if selected_from > selected_to:
            messages.error(request, 'From Date cannot be later than To Date.')
            return redirect('attendance_upload')

        # -----------------------------------------
        # CHECK EXISTING / OVERLAPPING DATE RANGE
        # -----------------------------------------

        duplicate_upload = AttendanceUpload.objects.filter(
            from_date__isnull=False,
            to_date__isnull=False,
            from_date__lte=selected_to,
            to_date__gte=selected_from
        ).exists()

        if duplicate_upload:
            messages.error(
                request,
                (
                    'Upload rejected! An attendance record already exists '
                    'within or overlapping your selected date range. '
                    'Please choose a different date range. '
                    'No records were uploaded.'
                )
            )
            return redirect('attendance_upload')

        try:

            # -----------------------------------------
            # READ CSV FILE
            # -----------------------------------------

            if filename.endswith('.csv'):

                file_content = uploaded_file.read().decode('utf-8-sig')

                reader = csv.DictReader(
                    io.StringIO(file_content)
                )

                records = []

                for row in reader:
                    clean_row = {
                        str(key).strip(): value
                        for key, value in row.items()
                        if key is not None
                    }

                    records.append(clean_row)

            # -----------------------------------------
            # READ EXCEL FILE
            # -----------------------------------------

            elif filename.endswith('.xlsx'):

                workbook = load_workbook(
                    uploaded_file,
                    read_only=True,
                    data_only=True
                )

                try:
                    sheet = workbook.active
                    rows = sheet.iter_rows(values_only=True)

                    headers = next(rows, None)

                    if not headers:
                        messages.error(
                            request,
                            'The uploaded Excel file is empty.'
                        )
                        return redirect('attendance_upload')

                    headers = [
                        str(header).strip()
                        if header is not None else ''
                        for header in headers
                    ]

                    records = []

                    for row in rows:
                        record = dict(zip(headers, row))
                        records.append(record)

                finally:
                    workbook.close()

            else:
                messages.error(
                    request,
                    'Only CSV and XLSX files are allowed.'
                )
                return redirect('attendance_upload')

            # -----------------------------------------
            # CHECK REQUIRED COLUMNS
            # -----------------------------------------

            required_columns = [
                'Emp ID',
                'Name',
                'Time',
                'Attendance State'
            ]

            if not records or not all(
                column in records[0]
                for column in required_columns
            ):
                messages.error(
                    request,
                    'Invalid file format. Required columns: Emp ID, Name, Time, Attendance State.'
                )
                return redirect('attendance_upload')

            # -----------------------------------------
            # GROUP ATTENDANCE AND CHECK FILE DATES
            # -----------------------------------------

            grouped = {}
            outside_dates = set()

            for row_number, record in enumerate(records, start=2):

                raw_time = record.get('Time')

                if raw_time is None or str(raw_time).strip() == '':
                    continue

                attendance_time = parse_attendance_datetime(raw_time)
                attendance_date = attendance_time.date()

                # CHECK SELECTED DATE RANGE

                if not (
                    selected_from
                    <= attendance_date
                    <= selected_to
                ):
                    outside_dates.add(attendance_date)

                emp_id = clean_attendance_value(
                    record.get('Emp ID')
                )

                name = clean_attendance_value(
                    record.get('Name')
                )

                raw_state = record.get('Attendance State')

                if not emp_id or not name:
                    continue

                # NORMALIZE ATTENDANCE STATE

                try:
                    state_number = int(
                        float(str(raw_state).strip())
                    )

                except (ValueError, TypeError):
                    continue

                key = (
                    emp_id,
                    name,
                    attendance_date.isoformat()
                )

                if key not in grouped:
                    grouped[key] = {
                        'ins': [],
                        'outs': []
                    }

                # STATE 0 = IN

                if state_number == 0:
                    grouped[key]['ins'].append(attendance_time)

                # STATE 1 = OUT

                elif state_number == 1:
                    grouped[key]['outs'].append(attendance_time)

            # -----------------------------------------
            # REJECT FILE IF OUTSIDE SELECTED DATES
            # -----------------------------------------

            if outside_dates:

                invalid_dates = ', '.join(
                    sorted(
                        d.strftime('%m/%d/%Y')
                        for d in outside_dates
                    )
                )

                messages.error(
                    request,
                    (
                        'The uploaded file does not meet the date requirement. '
                        f'Selected range: {selected_from:%m/%d/%Y} '
                        f'to {selected_to:%m/%d/%Y}. '
                        f'Outside dates found: {invalid_dates}. '
                        'No records were uploaded.'
                    )
                )

                return redirect('attendance_upload')

            # -----------------------------------------
            # ORGANIZE ATTENDANCE RECORDS
            # -----------------------------------------

            organized = []

            for key, times in sorted(grouped.items()):

                emp_id, name, attendance_date = key

                in_times = times['ins']
                out_times = times['outs']

                # EARLIEST IN

                time_in = min(in_times) if in_times else None

                # LATEST OUT

                time_out = max(out_times) if out_times else None

                warnings = []

                if not time_in:
                    warnings.append('Missing IN')

                if not time_out:
                    warnings.append('Missing OUT')

                if len(in_times) > 1:
                    warnings.append('Multiple IN records')

                if len(out_times) > 1:
                    warnings.append('Multiple OUT records')

                organized.append({
                    'emp_id': emp_id,
                    'name': name,
                    'attendance_date': attendance_date,
                    'in': (
                        time_in.strftime('%m/%d/%Y %H:%M:%S')
                        if time_in else ''
                    ),
                    'out': (
                        time_out.strftime('%m/%d/%Y %H:%M:%S')
                        if time_out else ''
                    ),
                    'status': (
                        ', '.join(warnings)
                        if warnings else 'Complete'
                    )
                })

            if not organized:
                messages.error(
                    request,
                    'No valid attendance records were found in the uploaded file.'
                )
                return redirect('attendance_upload')

            # -----------------------------------------
            # SAVE UPLOAD AND RECORDS TO DATABASE
            # -----------------------------------------

            with transaction.atomic():

                # CHECK AGAIN BEFORE SAVING

                duplicate_upload = AttendanceUpload.objects.filter(
                    from_date__isnull=False,
                    to_date__isnull=False,
                    from_date__lte=selected_to,
                    to_date__gte=selected_from
                ).exists()

                if duplicate_upload:
                    messages.error(
                        request,
                        (
                            'Upload rejected! Another attendance upload '
                            'already covers or overlaps this date range. '
                            'No records were saved.'
                        )
                    )
                    return redirect('attendance_upload')

                # SAVE UPLOAD HISTORY

                upload_history = AttendanceUpload.objects.create(
                    file_name=uploaded_file.name,
                    uploaded_by=request.user,
                    total_records=len(organized),
                    from_date=selected_from,
                    to_date=selected_to
                )

                attendance_objects = []

                for record in organized:

                    time_in = (
                        datetime.strptime(
                            record['in'],
                            '%m/%d/%Y %H:%M:%S'
                        )
                        if record['in'] else None
                    )

                    time_out = (
                        datetime.strptime(
                            record['out'],
                            '%m/%d/%Y %H:%M:%S'
                        )
                        if record['out'] else None
                    )

                    attendance_objects.append(
                        AttendanceRecord(
                            upload=upload_history,
                            emp_id=record['emp_id'],
                            name=record['name'],
                            attendance_date=date.fromisoformat(
                                record['attendance_date']
                            ),
                            time_in=time_in,
                            time_out=time_out,
                            status=record['status']
                        )
                    )

                AttendanceRecord.objects.bulk_create(
                    attendance_objects
                )

            # -----------------------------------------
            # SAVE SESSION AND SHOW PREVIEW
            # -----------------------------------------

            request.session['attendance_results'] = organized
            request.session.modified = True

            messages.success(
                request,
                'Attendance uploaded and saved successfully!'
            )

            return render(
                request,
                'accounts/attendance_preview.html',
                {
                    'attendance_records': organized
                }
            )

        except Exception as error:

            messages.error(
                request,
                f'Unable to process file: {error}'
            )

            return redirect('attendance_upload')

    return render(
        request,
        'accounts/attendance_upload.html'
    )





# =====================================================
# EXPORT ATTENDANCE TO EXCEL
# =====================================================

@login_required
def attendance_export_excel(request):

    records = request.session.get('attendance_results', [])

    if not records:
        messages.error(
            request,
            'No attendance records available to export.'
        )
        return redirect('attendance_upload')

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'Sheet1'

    sheet.append(['Emp ID', 'Name', 'IN', 'OUT'])

    for record in records:

        time_in = (
            datetime.strptime(record['in'], '%m/%d/%Y %H:%M:%S')
            if record['in'] else None
        )

        time_out = (
            datetime.strptime(record['out'], '%m/%d/%Y %H:%M:%S')
            if record['out'] else None
        )

        sheet.append([
            str(record['emp_id']),
            record['name'],
            time_in,
            time_out
        ])

    for row in sheet.iter_rows():
        for cell in row:
            cell.font = Font(name='Tahoma', size=8.25)

    for row in range(2, sheet.max_row + 1):
        sheet.cell(row=row, column=1).number_format = '@'

        for column in [3, 4]:
            sheet.cell(row=row, column=column).number_format = 'm/d/yy h:mm'

    sheet.column_dimensions['A'].width = 5.78
    sheet.column_dimensions['B'].width = 20
    sheet.column_dimensions['C'].width = 14.78
    sheet.column_dimensions['D'].width = 14.78

    response = HttpResponse(
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )

    response['Content-Disposition'] = (
        'attachment; filename="Clinic_Attendance_Output.xlsx"'
    )

    workbook.save(response)

    return response


# =====================================================
# EXPORT ATTENDANCE TO CSV
# =====================================================

@login_required
def attendance_export_csv(request):

    records = request.session.get('attendance_results', [])

    if not records:
        messages.error(
            request,
            'No attendance records available to export.'
        )
        return redirect('attendance_upload')

    response = HttpResponse(
        content_type='text/csv; charset=utf-8'
    )

    response['Content-Disposition'] = (
        'attachment; filename="Clinic_Attendance_Output.csv"'
    )

    response.write('\ufeff')

    writer = csv.writer(response)

    writer.writerow(['Emp ID', 'Name', 'IN', 'OUT'])

    for record in records:
        writer.writerow([
            record['emp_id'],
            record['name'],
            record['in'],
            record['out']
        ])

    return response


# =====================================================
# ATTENDANCE HISTORY
# =====================================================

@login_required
def attendance_history(request):

    show_archived = request.GET.get('show') == 'archived'

    uploads = AttendanceUpload.objects.filter(
        uploaded_by=request.user,
        is_deleted=show_archived
    ).order_by('-uploaded_at')

    return render(request, 'accounts/attendance_history.html', {
        'uploads': uploads,
        'show_archived': show_archived
    })

# =====================================================
# EXPORT SELECTED ATTENDANCE HISTORY TO EXCEL
# =====================================================

@login_required
def attendance_history_export_excel(request, upload_id):

    upload = get_object_or_404(
        AttendanceUpload,
        id=upload_id,
        uploaded_by=request.user
    )

    records = upload.records.all().order_by(
        'attendance_date',
        'emp_id'
    )

    if not records.exists():
        messages.error(
            request,
            'No attendance records available to export.'
        )
        return redirect(
            'attendance_history_detail',
            upload_id=upload.id
        )

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'Attendance Records'

    sheet.append(['Emp ID', 'Name', 'IN', 'OUT'])

    for record in records:

        # Convert timezone-aware datetime to local naive datetime
        time_in = record.time_in
        time_out = record.time_out

        if time_in and timezone.is_aware(time_in):
            time_in = timezone.localtime(time_in).replace(tzinfo=None)

        if time_out and timezone.is_aware(time_out):
            time_out = timezone.localtime(time_out).replace(tzinfo=None)

        sheet.append([
            str(record.emp_id),
            record.name,
            time_in,
            time_out
        ])

    # Font formatting
    for row in sheet.iter_rows():
        for cell in row:
            cell.font = Font(name='Tahoma', size=8.25)

    # Employee ID formatting
    for row in range(2, sheet.max_row + 1):
        sheet.cell(row=row, column=1).number_format = '@'

        # Date and time formatting
        for column in [3, 4]:
            sheet.cell(
                row=row,
                column=column
            ).number_format = 'm/d/yy h:mm'

    # Column widths
    sheet.column_dimensions['A'].width = 5.78
    sheet.column_dimensions['B'].width = 20
    sheet.column_dimensions['C'].width = 14.78
    sheet.column_dimensions['D'].width = 14.78

    response = HttpResponse(
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )

    response['Content-Disposition'] = (
        f'attachment; filename="Clinic_Attendance_{upload.id}.xlsx"'
    )

    workbook.save(response)

    return response


# =====================================================
# EXPORT SELECTED ATTENDANCE HISTORY TO CSV
# =====================================================

@login_required
def attendance_history_export_csv(request, upload_id):

    upload = get_object_or_404(
        AttendanceUpload,
        id=upload_id,
        uploaded_by=request.user
    )

    records = upload.records.all().order_by(
        'attendance_date',
        'emp_id'
    )

    if not records.exists():
        messages.error(
            request,
            'No attendance records available to export.'
        )
        return redirect(
            'attendance_history_detail',
            upload_id=upload.id
        )

    response = HttpResponse(
        content_type='text/csv; charset=utf-8'
    )

    response['Content-Disposition'] = (
        f'attachment; filename="Clinic_Attendance_{upload.id}.csv"'
    )

    response.write('\ufeff')

    writer = csv.writer(response)

    writer.writerow(['Emp ID', 'Name', 'IN', 'OUT'])

    for record in records:

        time_in = record.time_in
        time_out = record.time_out

        if time_in and timezone.is_aware(time_in):
            time_in = timezone.localtime(time_in)

        if time_out and timezone.is_aware(time_out):
            time_out = timezone.localtime(time_out)

        writer.writerow([
            record.emp_id,
            record.name,
            time_in.strftime('%m/%d/%Y %H:%M:%S') if time_in else '',
            time_out.strftime('%m/%d/%Y %H:%M:%S') if time_out else ''
        ])

    return response


# =====================================================
# VIEW ATTENDANCE RECORDS OF SELECTED UPLOAD
# =====================================================

@login_required
def attendance_history_detail(request, upload_id):

    upload = get_object_or_404(
        AttendanceUpload,
        id=upload_id,
        uploaded_by=request.user
    )

    records = upload.records.all()

    return render(
        request,
        'accounts/attendance_history_detail.html',
        {
            'upload': upload,
            'attendance_records': records
        }
    )


# =====================================================
# ARCHIVE ATTENDANCE HISTORY
# =====================================================

@login_required
def delete_attendance_upload(request, upload_id):

    if request.method == 'POST':

        upload = get_object_or_404(
            AttendanceUpload,
            id=upload_id,
            uploaded_by=request.user,
            is_deleted=False
        )

        upload.is_deleted = True
        upload.save(update_fields=['is_deleted'])

        messages.success(
            request,
            'Attendance upload successfully archived.'
        )

    return redirect('attendance_history')


# =====================================================
# RESTORE ATTENDANCE HISTORY
# =====================================================

@login_required
def restore_attendance_upload(request, upload_id):

    if request.method == 'POST':

        upload = get_object_or_404(
            AttendanceUpload,
            id=upload_id,
            uploaded_by=request.user,
            is_deleted=True
        )

        upload.is_deleted = False
        upload.save(update_fields=['is_deleted'])

        messages.success(
            request,
            'Attendance upload successfully restored.'
        )

    return redirect('attendance_history')

