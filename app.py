import os
import io
import re
import json
import uuid
import base64
import traceback
from datetime import datetime, time, timedelta
from itertools import zip_longest

from flask import Flask, render_template, request, jsonify, session, send_file
import pandas as pd
import numpy as np
import xlrd
from openpyxl import load_workbook
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import networkx as nx
from groq import Groq

app = Flask(__name__)
app.secret_key = "super_secret_key_change_in_production"

# ==========================================
# 💾 SERVER-SIDE SESSION STORAGE
# ==========================================
# Since DataFrames are too large for client cookies, we use a simple in-memory store.
# In production, use Redis or Flask-Session(filesystem).
SERVER_STORE = {}

def get_session_data():
    if 'user_uuid' not in session:
        session['user_uuid'] = str(uuid.uuid4())
    user_id = session['user_uuid']
    if user_id not in SERVER_STORE:
        SERVER_STORE[user_id] = {
            'processed_data': None,
            'employee_summary': None,
            'raw_data': None,
            'shift_schedule': None,
            'attendance_daily': None,
            'comparison_data': None,
            'employee_mapping': {},
            'parsing_info': {},
            'files_processed': False,
            'match_stats': {},
            'kb_graph': None,
            'kb_text_content': "",
            'kb_graph_hash': 0,
            'kb_chat_history': [],
            'deviation_config': {
                'MINOR_DEVIATION_TOLERANCE_HOURS': 2,
                'MAJOR_DEVIATION_THRESHOLD_HOURS': 4
            }
        }
    return SERVER_STORE[user_id]

def clear_session_data():
    if 'user_uuid' in session:
        user_id = session['user_uuid']
        SERVER_STORE[user_id] = {
             'processed_data': None,
            'employee_summary': None,
            'raw_data': None,
            'shift_schedule': None,
            'attendance_daily': None,
            'comparison_data': None,
            'employee_mapping': {},
            'parsing_info': {},
            'files_processed': False,
            'match_stats': {},
            'kb_graph': None,
            'kb_text_content': "",
            'kb_graph_hash': 0,
            'kb_chat_history': [],
            'deviation_config': {
                'MINOR_DEVIATION_TOLERANCE_HOURS': 2,
                'MAJOR_DEVIATION_THRESHOLD_HOURS': 4
            }
        }

# ==========================================
# ⚙️ CONSTANTS & CONFIG
# ==========================================
SHIFT_TIMINGS = {
    'Morning': {
        'name': 'Morning',
        'start_time': time(7, 30),
        'end_time': time(15, 0),
        'grace_period': 15
    },
    'Afternoon': {
        'name': 'Afternoon', 
        'start_time': time(15, 30),
        'end_time': time(23, 30),
        'grace_period': 15
    },
    'Night': {
        'name': 'Night',
        'start_time': time(23, 30),
        'end_time': time(7, 30),
        'grace_period': 15,
        'overnight': True
    }
}

# ==========================================
# 🛠️ HELPER FUNCTIONS (Exact Copy Logic)
# ==========================================

def clean_employee_name(name):
    """Clean and normalize employee names"""
    if pd.isna(name):
        return ""
    name_str = str(name).strip()
    name_str = re.sub(r'\s+', ' ', name_str)
    name_str = name_str.title()
    return name_str

def extract_employee_id(text):
    """Extract employee ID from text"""
    if pd.isna(text):
        return ""
    text_str = str(text).strip().upper()
    patterns = [
        r'INT\d+', r'EMP\d+', r'ID\d+', r'\b\d{5,}\b',
        r'[A-Z]{2,}\d+', r'\b[A-Z]+\d+[A-Z]*\b'
    ]
    for pattern in patterns:
        match = re.search(pattern, text_str)
        if match:
            return match.group(0)
    return ""

def get_department_from_filename(filename):
    """Extract department name from filename"""
    base = os.path.splitext(filename)[0]
    base = base.replace('_', ' ')
    base = re.sub(r'\s+', ' ', base).strip()
    return base

def parse_attendance_file(uploaded_file, department_name="Unknown"):
    try:
        # Flask file storage to bytes
        file_bytes = uploaded_file.read()
        uploaded_file.seek(0) # Reset pointer
        
        try:
            df = pd.read_excel(io.BytesIO(file_bytes), header=None, engine='xlrd')
        except:
            df = pd.read_excel(io.BytesIO(file_bytes), header=None, engine='openpyxl')

        header_row_idx = None
        data_start_row = None
        date_rows = {}
        
        for idx, row in df.iterrows():
            for cell in row:
                if isinstance(cell, str):
                    date_match = re.match(r'(\d{1,2}/\d{1,2}/\d{4})', cell.strip())
                    if date_match:
                        date_str = date_match.group(1)
                        try:
                            for fmt in ['%d/%m/%Y', '%m/%d/%Y', '%d-%m-%Y', '%m-%d-%Y']:
                                try:
                                    date_obj = datetime.strptime(date_str, fmt)
                                    date_rows[idx] = date_obj.strftime('%Y-%m-%d')
                                    break
                                except:
                                    continue
                        except:
                            date_rows[idx] = date_str
                        break
        
        first_date_row = min(date_rows.keys()) if date_rows else None
        
        if first_date_row is None:
            for idx, row in df.iterrows():
                for cell in row:
                    if isinstance(cell, str) and ('User ID' in cell or 'Employee ID' in cell or 'Emp ID' in cell):
                        header_row_idx = idx
                        data_start_row = idx + 1
                        break
                if header_row_idx is not None:
                    break
        else:
            for idx in range(first_date_row - 1, max(0, first_date_row - 10), -1):
                row = df.iloc[idx]
                for cell in row:
                    if isinstance(cell, str) and ('User ID' in cell or 'Employee ID' in cell or 'Emp ID' in cell):
                        header_row_idx = idx
                        data_start_row = first_date_row + 1
                        break
                if header_row_idx is not None:
                    break
        
        if header_row_idx is None:
            for idx, row in df.iterrows():
                row_str = ' '.join([str(cell) for cell in row if pd.notna(cell)])
                if any(keyword in row_str for keyword in ['User ID', 'Employee ID', 'Emp ID', 'Name', 'Punch Time', 'I/O']):
                    header_row_idx = idx
                    data_start_row = idx + 1
                    break
        
        if header_row_idx is None:
            return None
        
        header_names = df.iloc[header_row_idx].tolist()
        col_indices = {}
        for idx, name in enumerate(header_names):
            if pd.isna(name): continue
            name_str = str(name).strip()
            if 'User ID' in name_str or 'Employee ID' in name_str or 'Emp ID' in name_str: col_indices['user_id'] = idx
            elif 'Name' in name_str: col_indices['name'] = idx
            elif 'Punch' in name_str and 'Time' in name_str: col_indices['punch_time'] = idx
            elif 'I/O' in name_str or 'Type' in name_str: col_indices['io_type'] = idx
            elif 'Device' in name_str or 'Source' in name_str: col_indices['device'] = idx
        
        all_records = []
        current_date = None
        
        for idx in range(data_start_row, len(df)):
            row = df.iloc[idx]
            row_has_date = False
            for cell in row:
                if isinstance(cell, str):
                    date_match = re.match(r'(\d{1,2}/\d{1,2}/\d{4})', cell.strip())
                    if date_match:
                        date_str = date_match.group(1)
                        try:
                            for fmt in ['%d/%m/%Y', '%m/%d/%Y', '%d-%m-%Y', '%m-%d-%Y']:
                                try:
                                    date_obj = datetime.strptime(date_str, fmt)
                                    current_date = date_obj.strftime('%Y-%m-%d')
                                    break
                                except: continue
                        except:
                            current_date = date_str
                        row_has_date = True
                        break
            
            if row_has_date: continue
            
            user_id = ""
            if 'user_id' in col_indices:
                user_id_cell = row[col_indices['user_id']]
                if pd.notna(user_id_cell):
                    user_id = str(user_id_cell).strip()
                    extracted_id = extract_employee_id(user_id)
                    if extracted_id: user_id = extracted_id
            
            name = ""
            if 'name' in col_indices:
                name_cell = row[col_indices['name']]
                if pd.notna(name_cell):
                    name = clean_employee_name(name_cell)
            
            if not user_id and not name: continue
            
            record = {
                'Date': current_date, 'User ID': user_id, 'Name': name, 'Department': department_name
            }
            
            if 'punch_time' in col_indices:
                punch_cell = row[col_indices['punch_time']]
                if pd.notna(punch_cell):
                    try:
                        if isinstance(punch_cell, datetime):
                            record['Punch Time'] = punch_cell
                        elif isinstance(punch_cell, str):
                            for fmt in ['%Y-%m-%d %H:%M:%S', '%d/%m/%Y %H:%M:%S', '%Y/%m/%d %H:%M:%S', '%d-%m-%Y %H:%M:%S', '%H:%M:%S', '%I:%M:%S %p', '%H:%M']:
                                try:
                                    record['Punch Time'] = datetime.strptime(punch_cell.strip(), fmt)
                                    break
                                except: continue
                            if 'Punch Time' not in record:
                                try:
                                    time_only = datetime.strptime(punch_cell.strip(), '%H:%M:%S').time()
                                    if current_date:
                                        date_obj = pd.to_datetime(current_date)
                                        record['Punch Time'] = datetime.combine(date_obj, time_only)
                                except: record['Punch Time'] = None
                    except: record['Punch Time'] = None
            
            if 'io_type' in col_indices:
                io_cell = row[col_indices['io_type']]
                if pd.notna(io_cell):
                    io_str = str(io_cell).strip().upper()
                    if 'IN' in io_str or 'CHECK IN' in io_str: record['I/O Type'] = 'IN'
                    elif 'OUT' in io_str or 'CHECK OUT' in io_str: record['I/O Type'] = 'OUT'
                    else: record['I/O Type'] = io_str
            
            if 'device' in col_indices:
                device_cell = row[col_indices['device']]
                record['Device'] = str(device_cell).strip() if pd.notna(device_cell) else ''
            
            if 'Punch Time' in record and record['Punch Time'] is not None and 'I/O Type' in record:
                all_records.append(record)
        
        if not all_records: return None
        
        result_df = pd.DataFrame(all_records)
        result_df['Date'] = pd.to_datetime(result_df['Date'], errors='coerce')
        result_df = result_df.dropna(subset=['Date', 'Punch Time', 'I/O Type'])
        result_df['Employee_Key'] = result_df.apply(
            lambda x: f"{x['User ID']}_{x['Name']}" if x['User ID'] else x['Name'], 
            axis=1
        )
        return result_df
    
    except Exception as e:
        print(f"Error parsing attendance: {e}")
        return None

def parse_shift_schedule_file(uploaded_file):
    try:
        file_bytes = uploaded_file.read()
        uploaded_file.seek(0)
        wb = load_workbook(io.BytesIO(file_bytes), data_only=True)
        ws = wb.active
        data = ws.values
        cols = next(data)
        df = pd.DataFrame(data, columns=cols)
        
        shift_schedule = {}
        employee_info = {}
        date_col = df.columns[0]
        
        for idx, row in df.iterrows():
            date_val = row[date_col]
            if pd.isna(date_val): continue
            
            try:
                if isinstance(date_val, datetime): date_obj = date_val
                else: date_obj = pd.to_datetime(date_val)
                
                date_str = date_obj.strftime('%Y-%m-%d')
                shift_schedule[date_str] = {}
                
                for col_idx in range(2, len(row)):
                    col_name = df.columns[col_idx]
                    cell_value = row[col_idx]
                    if not col_name: continue
                    
                    if pd.isna(cell_value): shift_value = ''
                    else: shift_value = str(cell_value).strip()
                    
                    col_str = str(col_name).strip()
                    if '-' in col_str:
                        parts = col_str.split('-')
                        if len(parts) >= 2:
                            name = clean_employee_name(parts[0].strip())
                            user_id = parts[1].strip()
                            cleaned_id = extract_employee_id(user_id)
                            if cleaned_id: user_id = cleaned_id
                    else:
                        name = clean_employee_name(col_str)
                        user_id = ""
                    
                    if not name: continue
                    
                    key = f"{user_id}_{name}" if user_id else name
                    if key not in employee_info:
                        employee_info[key] = {'name': name, 'user_id': user_id, 'original_name': str(col_name)}
                    
                    shift_upper = shift_value.upper()
                    if shift_upper == 'LEAVE': work_type, shift_type = 'LEAVE', ''
                    elif shift_upper == 'WEEKOFF': work_type, shift_type = 'WEEKOFF', ''
                    elif shift_upper == 'WFH': work_type, shift_type = 'WFH', ''
                    elif shift_upper == 'WFO': work_type, shift_type = 'WFO', ''
                    elif shift_value in ['Morning', 'Afternoon', 'Night']: work_type, shift_type = 'WFO', shift_value
                    elif shift_value == '': work_type, shift_type = 'UNKNOWN', ''
                    else: work_type, shift_type = 'WFO', shift_value
                    
                    shift_schedule[date_str][key] = {
                        'name': name, 'user_id': user_id, 'work_type': work_type,
                        'shift_type': shift_type, 'day_of_week': date_obj.strftime('%A'),
                        'raw_value': shift_value, 'match_key': key
                    }
            except Exception as e: continue
        return shift_schedule
    except Exception as e:
        print(f"Error parsing shift: {e}")
        return None

def create_employee_mapping(attendance_df, shift_schedule):
    employee_mapping = {}
    attendance_employees = {}
    if not attendance_df.empty:
        for _, row in attendance_df.iterrows():
            user_id = row['User ID']
            name = row['Name']
            key = f"{user_id}_{name}" if user_id else name
            if key not in attendance_employees:
                attendance_employees[key] = {
                    'name': name, 'user_id': user_id, 'department': row['Department'], 'source': 'attendance'
                }
    
    schedule_employees = {}
    if shift_schedule:
        for date_schedule in shift_schedule.values():
            for emp_key, emp_info in date_schedule.items():
                if emp_key not in schedule_employees:
                    schedule_employees[emp_key] = {
                        'name': emp_info['name'], 'user_id': emp_info['user_id'],
                        'department': emp_info.get('department', 'Unassigned'), 'source': 'schedule'
                    }

    dept_alias_map = {}
    
    def create_entry(att_k, sched_k, m_type, note=''):
        att_emp = attendance_employees[att_k]
        sched_emp = schedule_employees[sched_k]
        source_dept = att_emp['department']
        target_dept = sched_emp['department']
        if source_dept != target_dept: dept_alias_map[source_dept] = target_dept
        return {
            'schedule_key': sched_k, 'match_type': m_type,
            'attendance_name': att_emp['name'], 'attendance_id': att_emp['user_id'],
            'department': target_dept, 'schedule_name': sched_emp['name'],
            'schedule_id': sched_emp['user_id'], 'note': note
        }

    for att_key, att_emp in attendance_employees.items():
        for sched_key, sched_emp in schedule_employees.items():
            if att_emp['user_id'] and sched_emp['user_id'] and att_emp['name'] == sched_emp['name'] and att_emp['user_id'] == sched_emp['user_id']:
                employee_mapping[att_key] = create_entry(att_key, sched_key, 'exact')
                break
    
    for att_key, att_emp in attendance_employees.items():
        if att_key not in employee_mapping:
            for sched_key, sched_emp in schedule_employees.items():
                if att_emp['name'] == sched_emp['name']:
                    employee_mapping[att_key] = create_entry(att_key, sched_key, 'name_only', 'Matched by name')
                    break
    
    for att_key, att_emp in attendance_employees.items():
        if att_key not in employee_mapping:
            for sched_key, sched_emp in schedule_employees.items():
                if att_emp['user_id'] and sched_emp['user_id'] and att_emp['user_id'] == sched_emp['user_id']:
                    employee_mapping[att_key] = create_entry(att_key, sched_key, 'id_only', 'Matched by ID')
                    break
    
    for att_key in attendance_employees:
        if att_key not in employee_mapping:
            original_dept = attendance_employees[att_key]['department']
            final_dept = dept_alias_map.get(original_dept, original_dept)
            employee_mapping[att_key] = {
                'schedule_key': None, 'match_type': 'no_match',
                'attendance_name': attendance_employees[att_key]['name'],
                'attendance_id': attendance_employees[att_key]['user_id'],
                'department': final_dept, 'note': 'No matching schedule found'
            }
    
    for sched_key, sched_emp in schedule_employees.items():
        found = False
        for mapping in employee_mapping.values():
            if mapping.get('schedule_key') == sched_key: found = True; break
        if not found:
            key = f"schedule_{sched_key}"
            employee_mapping[key] = {
                'schedule_key': sched_key, 'match_type': 'schedule_only',
                'schedule_name': sched_emp['name'], 'schedule_id': sched_emp['user_id'],
                'department': sched_emp.get('department', 'Unassigned'),
                'note': 'Only in schedule'
            }
    
    data = get_session_data()
    data['match_stats'] = {
        'exact_matches': sum(1 for m in employee_mapping.values() if m['match_type']=='exact'),
        'total_attendance': len(attendance_employees),
        'total_schedule': len(schedule_employees)
    }
    return employee_mapping

def process_attendance_data(df, employee_mapping):
    if df is None or df.empty: return None, None
    df_clean = df.copy()
    if not pd.api.types.is_datetime64_any_dtype(df_clean['Date']):
        df_clean['Date'] = pd.to_datetime(df_clean['Date'], errors='coerce')
    
    df_clean = df_clean.sort_values(['User ID', 'Date', 'Punch Time']).reset_index(drop=True)
    processed_records = []
    employee_daily_summary = []
    unique_employees = df_clean[['Employee_Key', 'User ID', 'Name', 'Department']].drop_duplicates()
    
    for _, emp_info in unique_employees.iterrows():
        emp_key = emp_info['Employee_Key']
        user_id = emp_info['User ID']
        user_name = emp_info['Name']
        if emp_key in employee_mapping: dept = employee_mapping[emp_key].get('department', emp_info['Department'])
        else: dept = emp_info['Department']
        
        user_data = df_clean[df_clean['Employee_Key'] == emp_key]
        for date in user_data['Date'].unique():
            date_data = user_data[user_data['Date'] == date].sort_values('Punch Time').reset_index(drop=True)
            tailgate_flags = []
            punches_list = date_data[['I/O Type', 'Punch Time']].to_dict('records')
            
            for i in range(1, len(punches_list)):
                current_punch = punches_list[i]
                prev_punch = punches_list[i-1]
                if current_punch['I/O Type'] == prev_punch['I/O Type']:
                    punch_time_diff = (current_punch['Punch Time'] - prev_punch['Punch Time']).total_seconds() / 60
                    info_dict = {
                        'Date': date, 'Employee_Key': emp_key, 'User ID': user_id,
                        'Name': user_name, 'Department': dept, 'Duration (hours)': None
                    }
                    if current_punch['I/O Type'] == 'IN':
                        info_dict.update({
                            'Type': 'Tailgating/Missing OUT',
                            'Info': f"Sequential INs (Missing OUT). Diff: {int(punch_time_diff)} min",
                            'Time': f"IN {prev_punch['Punch Time'].strftime('%H:%M')} -> IN {current_punch['Punch Time'].strftime('%H:%M')}",
                            'Raw_IN': prev_punch['Punch Time'], 'Raw_OUT': None
                        })
                    elif current_punch['I/O Type'] == 'OUT':
                        info_dict.update({
                            'Type': 'Tailgating/Missing IN',
                            'Info': f"Sequential OUTs (Missing IN). Diff: {int(punch_time_diff)} min",
                            'Time': f"OUT {prev_punch['Punch Time'].strftime('%H:%M')} -> OUT {current_punch['Punch Time'].strftime('%H:%M')}",
                            'Raw_IN': None, 'Raw_OUT': current_punch['Punch Time']
                        })
                    tailgate_flags.append(info_dict)
            
            processed_records.extend(tailgate_flags)
            all_punches = date_data['Punch Time'].tolist()
            if not all_punches: continue
            
            first_in_absolute = min(all_punches)
            last_out_absolute = max(all_punches)
            gross_total_hours = (last_out_absolute - first_in_absolute).total_seconds() / 3600 if last_out_absolute > first_in_absolute else 0
            
            in_events = [{'index': idx, 'time': row['Punch Time']} for idx, row in date_data.iterrows() if row.get('I/O Type') == 'IN']
            out_events = [{'index': idx, 'time': row['Punch Time']} for idx, row in date_data.iterrows() if row.get('I/O Type') == 'OUT']
            
            pairs = []
            used_in_indices = set()
            used_out_indices = set()
            in_idx = 0; out_idx = 0
            
            while in_idx < len(in_events) and out_idx < len(out_events):
                current_in = in_events[in_idx]
                matching_out_idx = None
                for j in range(out_idx, len(out_events)):
                    if out_events[j]['time'] > current_in['time']:
                        matching_out_idx = j; break
                
                if matching_out_idx is not None:
                    matching_out = out_events[matching_out_idx]
                    duration = (matching_out['time'] - current_in['time']).total_seconds() / 3600
                    pairs.append({'in_time': current_in['time'], 'out_time': matching_out['time'], 'duration': duration})
                    used_in_indices.add(in_idx); used_out_indices.add(matching_out_idx)
                    in_idx += 1; out_idx = matching_out_idx + 1
                else: in_idx += 1
            
            for pair_idx, pair in enumerate(pairs, 1):
                processed_records.append({
                    'Date': date, 'Employee_Key': emp_key, 'User ID': user_id, 'Name': user_name, 'Department': dept,
                    'Type': 'Session', 'Info': f"Session {pair_idx}",
                    'Time': f"{pair['in_time'].strftime('%H:%M')} - {pair['out_time'].strftime('%H:%M')}",
                    'Duration (hours)': round(pair['duration'], 2), 'Raw_IN': pair['in_time'], 'Raw_OUT': pair['out_time']
                })
            
            for i in range(len(in_events)):
                if i not in used_in_indices:
                    processed_records.append({
                        'Date': date, 'Employee_Key': emp_key, 'User ID': user_id, 'Name': user_name, 'Department': dept,
                        'Type': 'Missing OUT', 'Info': 'Unpaired IN',
                        'Time': f"IN at {in_events[i]['time'].strftime('%H:%M')} (Missing OUT)",
                        'Duration (hours)': None, 'Raw_IN': in_events[i]['time'], 'Raw_OUT': None
                    })
            for j in range(len(out_events)):
                if j not in used_out_indices:
                    processed_records.append({
                        'Date': date, 'Employee_Key': emp_key, 'User ID': user_id, 'Name': user_name, 'Department': dept,
                        'Type': 'Missing IN', 'Info': 'Unpaired OUT',
                        'Time': f"OUT at {out_events[j]['time'].strftime('%H:%M')} (Missing IN)",
                        'Duration (hours)': None, 'Raw_IN': None, 'Raw_OUT': out_events[j]['time']
                    })
            
            processed_records.append({
                'Date': date, 'Employee_Key': emp_key, 'User ID': user_id, 'Name': user_name, 'Department': dept,
                'Type': 'Daily Total', 'Info': 'Full Day (First IN - Last OUT)',
                'Time': f"{first_in_absolute.strftime('%H:%M')} - {last_out_absolute.strftime('%H:%M')}",
                'Duration (hours)': round(gross_total_hours, 2), 'Raw_IN': first_in_absolute, 'Raw_OUT': last_out_absolute
            })
            
            total_session_hours = sum(p['duration'] for p in pairs)
            unpaired_cnt = (len(in_events) - len(pairs)) + (len(out_events) - len(pairs))
            has_any_issue = unpaired_cnt > 0 or len(tailgate_flags) > 0
            summary_hours = gross_total_hours if has_any_issue else total_session_hours
            
            employee_daily_summary.append({
                'Date': date, 'Employee_Key': emp_key, 'User ID': user_id, 'Name': user_name, 'Department': dept,
                'Total Sessions': len(pairs), 'First IN': first_in_absolute.time(), 'Last OUT': last_out_absolute.time(),
                'Total Hours': round(summary_hours, 2), 'IN Events': len(in_events), 'OUT Events': len(out_events),
                'Unpaired IN': max(0, len(in_events) - len(pairs)), 'Unpaired OUT': max(0, len(out_events) - len(pairs)),
                'Has Issue': has_any_issue
            })
            
    detailed_df = pd.DataFrame(processed_records) if processed_records else pd.DataFrame()
    if not detailed_df.empty:
        detailed_df['Sort_Time'] = detailed_df['Raw_IN'].combine_first(detailed_df['Raw_OUT'])
        detailed_df = detailed_df.sort_values(['Date', 'Sort_Time']).drop(columns=['Sort_Time'])
    summary_df = pd.DataFrame(employee_daily_summary) if employee_daily_summary else pd.DataFrame()
    return detailed_df, summary_df

def create_daily_attendance_summary(df):
    if df is None or df.empty: return pd.DataFrame()
    df_clean = df.copy()
    if not pd.api.types.is_datetime64_any_dtype(df_clean['Date']):
        df_clean['Date'] = pd.to_datetime(df_clean['Date'], errors='coerce')
    df_clean = df_clean.dropna(subset=['Date', 'Punch Time'])
    daily_summary = []
    
    for (emp_key, date, dept), group in df_clean.groupby(['Employee_Key', 'Date', 'Department']):
        name = group['Name'].iloc[0] if 'Name' in group.columns else ''
        user_id = group['User ID'].iloc[0] if 'User ID' in group.columns else ''
        all_punches = sorted(group['Punch Time'].tolist())
        first_in = all_punches[0] if all_punches else None
        last_out = all_punches[-1] if all_punches else None
        total_hours = (last_out - first_in).total_seconds() / 3600 if first_in and last_out and first_in < last_out else 0
        in_events = group[group['I/O Type'] == 'IN']['Punch Time'].tolist()
        out_events = group[group['I/O Type'] == 'OUT']['Punch Time'].tolist()
        in_times = [t.time().strftime('%H:%M:%S') for t in in_events] if in_events else []
        out_times = [t.time().strftime('%H:%M:%S') for t in out_events] if out_events else []
        
        daily_summary.append({
            'Date': date, 'Date_Str': date.strftime('%Y-%m-%d'), 'Employee_Key': emp_key,
            'User ID': user_id, 'Name': name, 'Department': dept,
            'First IN': first_in.time() if first_in else None,
            'Last OUT': last_out.time() if last_out else None,
            'Total Hours': round(total_hours, 2), 'IN Count': len(in_events), 'OUT Count': len(out_events),
            'IN Times': ', '.join(in_times) if in_times else 'No IN',
            'OUT Times': ', '.join(out_times) if out_events else 'No OUT',
            'Present': len(all_punches) > 0
        })
    return pd.DataFrame(daily_summary)

def compare_attendance_with_schedule(attendance_daily, shift_schedule, employee_mapping, deviation_config):
    if attendance_daily.empty or not shift_schedule: return pd.DataFrame()
    major_dev_hours = deviation_config.get('MAJOR_DEVIATION_THRESHOLD_HOURS', 4)
    major_dev_minutes = major_dev_hours * 60
    comparison_results = []
    all_dates = set()
    if not attendance_daily.empty: all_dates.update(attendance_daily['Date_Str'].unique())
    if shift_schedule: all_dates.update(shift_schedule.keys())
    all_dates = sorted(list(all_dates))
    
    for date_str in all_dates:
        try:
            date_obj = pd.to_datetime(date_str)
            day_of_week = date_obj.strftime('%A')
            scheduled_employees = shift_schedule.get(date_str, {})
            date_attendance = attendance_daily[attendance_daily['Date_Str'] == date_str]
            
            for _, att_row in date_attendance.iterrows():
                att_emp_key = att_row['Employee_Key']
                mapping_info = employee_mapping.get(att_emp_key, {})
                schedule_key = mapping_info.get('schedule_key')
                mapped_dept = mapping_info.get('department', att_row['Department'])
                match_type = mapping_info.get('match_type', 'no_match')
                
                if schedule_key and schedule_key in scheduled_employees:
                    schedule_info = scheduled_employees[schedule_key]
                    work_type = schedule_info.get('work_type', '')
                    shift_type = schedule_info.get('shift_type', '')
                    sched_name = schedule_info.get('name', '')
                    sched_user_id = schedule_info.get('user_id', '')
                else:
                    work_type, shift_type, sched_name, sched_user_id = 'NO_SCHEDULE', '', '', ''
                
                first_in = att_row['First IN']
                status, late_minutes, shift_compliance, compliance = 'UNKNOWN', 0, '', 'N/A'
                
                if work_type == 'WFO':
                    if att_row['Present']:
                        if shift_type and first_in:
                            shift_timing = SHIFT_TIMINGS.get(shift_type, {})
                            if shift_timing:
                                shift_start = shift_timing['start_time']
                                grace_period = shift_timing.get('grace_period', 15)
                                first_in_dt = datetime.combine(date_obj.date(), first_in)
                                shift_dt = datetime.combine(date_obj.date(), shift_start)
                                if shift_timing.get('overnight', False) and first_in < time(12, 0):
                                    shift_dt = datetime.combine(date_obj.date() - timedelta(days=1), shift_start)
                                major_early_dt = shift_dt - timedelta(minutes=major_dev_minutes)
                                major_late_dt = shift_dt + timedelta(minutes=major_dev_minutes)
                                
                                if first_in_dt < major_early_dt or first_in_dt > major_late_dt:
                                    status = f'SHIFT_MISMATCH - {shift_type}'
                                    shift_compliance = f"Major Deviation (> {major_dev_hours} hrs)"
                                    late_minutes = (first_in_dt - shift_dt).total_seconds() / 60
                                    compliance = 'NON-COMPLIANT'
                                else:
                                    late_minutes_calc = (first_in_dt - shift_dt).total_seconds() / 60
                                    if late_minutes_calc <= grace_period:
                                        status, shift_compliance, compliance = 'PRESENT - ON TIME', f'On time for {shift_type}', 'COMPLIANT'
                                    else:
                                        status, shift_compliance, compliance = f'PRESENT - LATE ({int(late_minutes_calc)} min)', f'{int(late_minutes_calc)} min late', 'NON-COMPLIANT'
                                    late_minutes = max(0, late_minutes_calc)
                            else: status = 'PRESENT - SHIFT UNKNOWN'
                        else: status = 'PRESENT - NO SHIFT INFO'
                    else: status, compliance = 'ABSENT', 'NON-COMPLIANT'
                elif work_type in ['LEAVE', 'WEEKOFF']: status = work_type
                elif work_type == 'WFH': status, compliance = ('WFH - LOGGED', 'COMPLIANT') if att_row['Present'] else ('WFH - NO LOGIN', 'N/A')
                elif work_type == 'NO_SCHEDULE': status = 'PRESENT - NO SCHEDULE' if att_row['Present'] else 'NO SCHEDULE DATA'
                else: status = 'PRESENT - UNKNOWN TYPE' if att_row['Present'] else 'NO DATA'
                
                comparison_results.append({
                    'Date': date_obj, 'Date_Str': date_str, 'Day': day_of_week, 'Attendance_Key': att_emp_key,
                    'Schedule_Key': schedule_key if schedule_key else '', 'Department': mapped_dept,
                    'Match_Type': match_type, 'Attendance_Name': att_row['Name'], 'Attendance_ID': att_row['User ID'],
                    'Schedule_Name': sched_name, 'Schedule_ID': sched_user_id, 'Scheduled_Type': work_type,
                    'Scheduled_Shift': shift_type, 'Present': att_row['Present'], 'First_IN': first_in,
                    'Last_OUT': att_row['Last OUT'], 'IN_Times': att_row['IN Times'], 'OUT_Times': att_row['OUT Times'],
                    'Total_Hours': att_row['Total Hours'], 'Status': status, 'Shift_Compliance': shift_compliance,
                    'Late_Minutes': late_minutes, 'Compliance': compliance
                })

            for sched_key, schedule_info in scheduled_employees.items():
                processed = False
                for result in comparison_results:
                    if result['Schedule_Key'] == sched_key and result['Date_Str'] == date_str:
                        processed = True; break
                if not processed:
                    work_type = schedule_info.get('work_type', '')
                    shift_type = schedule_info.get('shift_type', '')
                    att_emp_key, dept, match_type = None, 'Unassigned', 'schedule_only'
                    for att_key, mapping in employee_mapping.items():
                        if mapping.get('schedule_key') == sched_key:
                            att_emp_key, dept, match_type = att_key, mapping.get('department', 'Unassigned'), mapping.get('match_type', 'schedule_only')
                            break
                    if work_type == 'WFO': status, compliance = 'ABSENT', 'NON-COMPLIANT'
                    elif work_type in ['LEAVE', 'WEEKOFF', 'WFH']: status, compliance = work_type, 'N/A'
                    else: status, compliance = 'NO ATTENDANCE', 'N/A'
                    
                    comparison_results.append({
                        'Date': date_obj, 'Date_Str': date_str, 'Day': day_of_week, 'Attendance_Key': att_emp_key if att_emp_key else '',
                        'Schedule_Key': sched_key, 'Department': dept, 'Match_Type': match_type,
                        'Attendance_Name': '', 'Attendance_ID': '', 'Schedule_Name': schedule_info.get('name', ''),
                        'Schedule_ID': schedule_info.get('user_id', ''), 'Scheduled_Type': work_type,
                        'Scheduled_Shift': shift_type, 'Present': False, 'First_IN': None, 'Last_OUT': None,
                        'IN_Times': 'No IN', 'OUT_Times': 'No OUT', 'Total_Hours': 0, 'Status': status,
                        'Shift_Compliance': f'Not present for {shift_type}', 'Late_Minutes': 0, 'Compliance': compliance
                    })
        except Exception: continue
    
    return pd.DataFrame(comparison_results)

# ==========================================
# 🤖 AI CHATBOT MODULE
# ==========================================
def get_groq_client():
    try:
        return Groq(api_key="")
    except Exception as e:
        print(f"Groq client error: {e}")
        return None

def build_attendance_graph_from_df(df):
    if df is None or df.empty: return None
    G = nx.DiGraph()
    for _, row in df.iterrows():
        emp_name = str(row.get("Attendance_Name", "Unknown"))
        if emp_name == "nan" or not emp_name: emp_name = str(row.get("Schedule_Name", "Unknown"))
        shift = str(row.get("Scheduled_Shift", "General"))
        date_str = str(row.get("Date_Str", ""))
        node_id = f"{emp_name}_{date_str}"
        
        G.add_node(node_id, type="Daily_Record", employee=emp_name, date=date_str,
                   in_time=str(row.get("First_IN", "")), out_time=str(row.get("Last_OUT", "")),
                   late_minutes=row.get("Late_Minutes", 0), status=row.get("Status", ""), dept=row.get("Department", ""))
        G.add_node(emp_name, type="Employee")
        G.add_edge(emp_name, node_id, relation="HAS_RECORD")
        G.add_node(shift, type="Shift")
        G.add_edge(node_id, shift, relation="ASSIGNED_TO")
    return G

def graph_rag_retrieve(G, question):
    if G is None: return None
    q = question.lower()
    results = []
    for node, data in G.nodes(data=True):
        if data.get("type") == "Daily_Record":
            emp_name = data.get("employee", "").lower()
            match = False
            if emp_name in q: match = True
            elif "late" in q and data.get("late_minutes", 0) > 0: match = True
            elif "absent" in q and "ABSENT" in str(data.get("status", "")): match = True
            elif "summary" in q or "report" in q: match = True
            
            if match:
                results.append({
                    "Date": data.get("date"), "Employee": data.get("employee"), "Department": data.get("dept"),
                    "In_Time": data.get("in_time"), "Out_Time": data.get("out_time"),
                    "Late_Minutes": data.get("late_minutes"), "Status": data.get("status")
                })
    return results[:50] if results else None

# ==========================================
# 🚦 ROUTES
# ==========================================

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload_files():
    data = get_session_data()
    
    att_files = request.files.getlist('attendance_files')
    shift_files = request.files.getlist('shift_files')
    
    if not att_files and not shift_files:
        return jsonify({'status': 'error', 'message': 'No files uploaded'})
    
    all_att_dfs = []
    for f in att_files:
        if f.filename == '': continue
        dept_name = get_department_from_filename(f.filename)
        df = parse_attendance_file(f, dept_name)
        if df is not None and not df.empty: all_att_dfs.append(df)
    
    if not all_att_dfs:
        return jsonify({'status': 'error', 'message': 'Failed to parse attendance files'})
    
    master_attendance_df = pd.concat(all_att_dfs, ignore_index=True)
    
    master_shift_schedule = {}
    for f in shift_files:
        if f.filename == '': continue
        sched = parse_shift_schedule_file(f)
        if sched:
            for date_str, emps in sched.items():
                if date_str not in master_shift_schedule: master_shift_schedule[date_str] = {}
                dept_name = get_department_from_filename(f.filename)
                for k, v in emps.items():
                    v['department'] = dept_name
                    master_shift_schedule[date_str][k] = v
    
    if not master_shift_schedule:
        return jsonify({'status': 'error', 'message': 'Failed to parse shift files'})
    
    employee_mapping = create_employee_mapping(master_attendance_df, master_shift_schedule)
    data['employee_mapping'] = employee_mapping
    
    detailed_df, summary_df = process_attendance_data(master_attendance_df, employee_mapping)
    if detailed_df is not None and not detailed_df.empty:
        attendance_daily = create_daily_attendance_summary(master_attendance_df)
        comparison_data = compare_attendance_with_schedule(attendance_daily, master_shift_schedule, employee_mapping, data['deviation_config'])
        
        data['processed_data'] = detailed_df
        data['employee_summary'] = summary_df
        data['attendance_daily'] = attendance_daily
        data['shift_schedule'] = master_shift_schedule
        data['comparison_data'] = comparison_data
        data['files_processed'] = True
        
        # Build KB Graph immediately
        data['kb_graph'] = build_attendance_graph_from_df(comparison_data)
        data['kb_text_content'] = comparison_data.to_csv(index=False)
        data['kb_graph_hash'] = len(comparison_data)
        
        return jsonify({'status': 'success', 'message': 'Processing Complete'})
    else:
        return jsonify({'status': 'error', 'message': 'Failed to process data'})

@app.route('/reset', methods=['POST'])
def reset_app():
    clear_session_data()
    return jsonify({'status': 'success'})

@app.route('/get_dashboard_data', methods=['POST'])
def get_dashboard_data():
    data = get_session_data()
    if not data['files_processed']:
        return jsonify({'status': 'empty'})
    
    req = request.json or {}
    selected_dept = req.get('department', 'All Departments')
    
    comp_df = data['comparison_data']
    proc_df = data['processed_data']
    summ_df = data['employee_summary']
    
    all_depts = sorted(comp_df['Department'].unique().astype(str).tolist())
    
    if selected_dept != 'All Departments':
        comp_df = comp_df[comp_df['Department'] == selected_dept]
        proc_df = proc_df[proc_df['Department'] == selected_dept]
        summ_df = summ_df[summ_df['Department'] == selected_dept]
    
    # Calculate Metrics
    total_emps = summ_df['Name'].nunique()
    total_days = len(summ_df['Date'].unique())
    avg_hours = round(summ_df['Total Hours'].mean(), 1) if not summ_df.empty else 0
    total_sessions = int(summ_df['Total Sessions'].sum())
    
    wfo_days = len(comp_df[comp_df['Scheduled_Type'] == 'WFO'])
    exact = data['match_stats'].get('exact_matches', 0)
    total_att = data['match_stats'].get('total_attendance', 0)
    match_rate = round((exact/total_att * 100), 1) if total_att > 0 else 0
    
    wfo_data = comp_df[comp_df['Scheduled_Type'] == 'WFO']
    compliant_wfo = len(wfo_data[wfo_data['Compliance'] == 'COMPLIANT'])
    compliance_rate = round((compliant_wfo / len(wfo_data) * 100), 1) if len(wfo_data) > 0 else 0
    
    return jsonify({
        'status': 'success',
        'departments': ['All Departments'] + all_depts,
        'metrics': {
            'total_emps': total_emps, 'total_days': total_days,
            'avg_hours': avg_hours, 'total_sessions': total_sessions,
            'wfo_days': wfo_days, 'match_rate': match_rate,
            'compliance_rate': compliance_rate
        }
    })

# --- TAB 1: LATE ANALYSIS RENDERER ---
@app.route('/render_tab_late', methods=['POST'])
def render_tab_late():
    data = get_session_data()
    req = request.json
    selected_dept = req.get('department', 'All Departments')
    selected_date = req.get('date', None)
    grace_time = int(req.get('grace_time', 10))
    
    df = data['comparison_data']
    if selected_dept != 'All Departments': df = df[df['Department'] == selected_dept]
    
    unique_dates = sorted(df['Date_Str'].unique().tolist())
    if not selected_date: selected_date = unique_dates[-1] if unique_dates else ""
    
    # Generate Graph
    daily_data = df[(df['Date_Str'] == selected_date) & (df['Scheduled_Type'] == 'WFO') & (df['Present'] == True)].copy()
    daily_data['Is_Late'] = daily_data['Late_Minutes'] > grace_time
    
    top_5 = daily_data[daily_data['Is_Late']].sort_values('Late_Minutes', ascending=False).head(5)
    graph_img = None
    if not top_5.empty:
        fig, ax = plt.subplots(figsize=(10, 5))
        bars = ax.bar(range(len(top_5)), top_5['Late_Minutes']/60, color='#EF4444')
        ax.set_xticks(range(len(top_5)))
        ax.set_xticklabels(top_5['Attendance_Name'], rotation=45)
        ax.set_title(f"Top 5 Latecomers - {selected_date}")
        
        img_io = io.BytesIO()
        plt.tight_layout()
        plt.savefig(img_io, format='png')
        img_io.seek(0)
        graph_img = base64.b64encode(img_io.getvalue()).decode()
        plt.close()
    
    return render_template('_tab_late.html', 
                           dates=unique_dates, selected_date=selected_date, 
                           graph=graph_img, employees=sorted(df['Attendance_Name'].dropna().unique().tolist()))

# --- TAB 2: SUMMARY RENDERER ---
@app.route('/render_tab_summary', methods=['POST'])
def render_tab_summary():
    data = get_session_data()
    req = request.json
    selected_dept = req.get('department', 'All Departments')
    selected_month = req.get('month', None)
    
    df = data['employee_summary']
    if selected_dept != 'All Departments': df = df[df['Department'] == selected_dept]
    
    all_dates = sorted(df['Date'].unique())
    months = sorted(list(set([d.strftime('%B %Y') for d in all_dates])))
    if not selected_month: selected_month = months[-1] if months else ""
    
    # Leaderboard Graph
    month_data = df[df['Date'].dt.strftime('%B %Y') == selected_month]
    issue_data = month_data[month_data['Has Issue'] == True]
    graph_img = None
    
    if not issue_data.empty:
        lb = issue_data.groupby(['Name']).size().sort_values(ascending=False).head(5)
        fig, ax = plt.subplots(figsize=(8, 4))
        ax.bar(lb.index, lb.values, color='#EF4444')
        ax.set_title(f"Top Missing Punches - {selected_month}")
        plt.xticks(rotation=45)
        
        img_io = io.BytesIO()
        plt.tight_layout()
        plt.savefig(img_io, format='png')
        img_io.seek(0)
        graph_img = base64.b64encode(img_io.getvalue()).decode()
        plt.close()

    employees = sorted(df['Name'].unique().tolist())
    
    return render_template('_tab_summary.html', months=months, selected_month=selected_month, 
                           graph=graph_img, employees=employees)

# --- TAB 3: SCHEDULE RENDERER ---
@app.route('/render_tab_schedule', methods=['POST'])
def render_tab_schedule():
    data = get_session_data()
    req = request.json
    selected_dept = req.get('department', 'All Departments')
    selected_date = req.get('date', None)
    
    df = data['comparison_data']
    if selected_dept != 'All Departments': df = df[df['Department'] == selected_dept]
    
    unique_dates = sorted(df['Date_Str'].unique().tolist())
    if not selected_date: selected_date = unique_dates[0] if unique_dates else ""
    
    date_df = df[df['Date_Str'] == selected_date]
    
    # Prepare categories for display
    categories = {}
    shift_mismatch = date_df[date_df['Status'].str.contains('SHIFT_MISMATCH', na=False)]
    if not shift_mismatch.empty: categories['Mismatch'] = shift_mismatch.to_dict('records')
    
    wfo = date_df[(date_df['Scheduled_Type'] == 'WFO') & (~date_df.index.isin(shift_mismatch.index))]
    
    morning = wfo[wfo['Scheduled_Shift'] == 'Morning']
    if not morning.empty: categories['Morning'] = morning.to_dict('records')
    
    afternoon = wfo[wfo['Scheduled_Shift'] == 'Afternoon']
    if not afternoon.empty: categories['Afternoon'] = afternoon.to_dict('records')
    
    night = wfo[wfo['Scheduled_Shift'] == 'Night']
    if not night.empty: categories['Night'] = night.to_dict('records')
    
    absent = date_df[(date_df['Status'] == 'ABSENT') & (date_df['Match_Type'].isin(['schedule_only', 'no_match']))]
    if not absent.empty: categories['Absent'] = absent.to_dict('records')
    
    return render_template('_tab_schedule.html', dates=unique_dates, selected_date=selected_date, categories=categories)

# --- TAB 4: DETAILED RENDERER ---
@app.route('/render_tab_detail', methods=['POST'])
def render_tab_detail():
    data = get_session_data()
    req = request.json
    dept = req.get('department', 'All Departments')
    emp = req.get('employee', None)
    
    df = data['processed_data']
    if dept != 'All Departments': df = df[df['Department'] == dept]
    
    employees = sorted(df['Name'].unique().tolist())
    records = []
    
    if emp:
        emp_df = df[df['Name'] == emp].copy()
        # Convert Timestamp to string
        for col in ['Date', 'Raw_IN', 'Raw_OUT']:
            if col in emp_df.columns:
                 emp_df[col] = emp_df[col].apply(lambda x: x.strftime('%Y-%m-%d %H:%M:%S') if pd.notna(x) else '')
        records = emp_df.to_dict('records')
        
    return render_template('_tab_detail.html', employees=employees, selected_emp=emp, records=records)

# --- TAB 5: AI CHAT ---
@app.route('/chat', methods=['POST'])
def chat():
    data = get_session_data()
    user_msg = request.json.get('message', '')
    
    client = get_groq_client()
    if not client: return jsonify({'response': "Error: Groq client not configured."})
    
    graph_data = graph_rag_retrieve(data['kb_graph'], user_msg)
    kb_text = json.dumps(graph_data, indent=2) if graph_data else data['kb_text_content'][:20000]
    
    system_prompt = "You are a helpful assistant. Use only provided knowledge base."
    user_prompt = f"Knowledge Base:\n{kb_text}\n\nQuestion: {user_msg}\n\nRules:\n- Late = Late_Minutes > 0\n- Working Hours = Out - In"
    
    try:
        resp = client.chat.completions.create(
            model="llama-3.3-70b-versatile",
            messages=[{"role": "system", "content": system_prompt}, {"role": "user", "content": user_prompt}],
            temperature=0.3, max_tokens=2000
        )
        answer = resp.choices[0].message.content.strip()
        return jsonify({'response': answer})
    except Exception as e:
        return jsonify({'response': f"AI Error: {str(e)}"})

if __name__ == '__main__':
    app.run(debug=True, port=5000)