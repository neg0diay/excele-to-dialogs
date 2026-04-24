import pandas as pd
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows
import os
import sys
from datetime import datetime
import math

def load_excel_file(file_path):
    """Загрузка Excel файла"""
    try:
        df = pd.read_excel(file_path, dtype=str)
        df = df.fillna('')
        return df
    except Exception as e:
        print(f"Ошибка при загрузке файла {file_path}: {e}")
        return None

def group_dialogs(questions_df, answers_df):
    """Группировка вопросов и ответов в диалоги"""
    answers_dict = {}
    for _, row in answers_df.iterrows():
        qid = str(row.get('questionId', ''))
        if qid:
            answers_dict[qid] = row
    
    dialogs = {}
    
    for _, row in questions_df.iterrows():
        user_id = str(row.get('userId', ''))
        session_id = str(row.get('sessionId', ''))
        question_id = str(row.get('questionId', ''))
        
        dialog_key = f"{user_id}_{session_id}"
        
        if dialog_key not in dialogs:
            dialogs[dialog_key] = {
                'userId': user_id,
                'sessionId': session_id,
                'productCode': row.get('productCode', ''),
                'cityCode': row.get('cityCode', ''),
                'messages': [],
                'user_name': f"User_{user_id}" if user_id != 'nan' else 'Anonymous'
            }
        
        message = {
            'timestamp': row.get('created', ''),
            'role': 'Клиент',
            'text': row.get('body', ''),
            'is_stop_question': row.get('isStopQuestion', '') == '1',
            'type': 'question',
            'question_id': question_id
        }
        dialogs[dialog_key]['messages'].append(message)
        
        if question_id in answers_dict:
            answer = answers_dict[question_id]
            if answer.get('body') and str(answer.get('body')) != 'nan':
                answer_msg = {
                    'timestamp': answer.get('created', ''),
                    'role': 'Ассистент',
                    'text': answer.get('body', ''),
                    'is_found': answer.get('isFound', '') == '1',
                    'type': 'answer',
                    'question_id': question_id
                }
                dialogs[dialog_key]['messages'].append(answer_msg)
    
    for dialog_key in dialogs:
        dialogs[dialog_key]['messages'].sort(key=lambda x: x['timestamp'])
    
    return dialogs

def create_dialog_sheet(writer, dialog_key, dialog_data, dialog_number):
    """Создание вкладки для отдельного диалога"""
    messages_data = []
    
    for idx, msg in enumerate(dialog_data['messages'], 1):
        messages_data.append({
            '№': idx,
            'Время': msg['timestamp'],
            'Роль': msg['role'],
            'Сообщение': msg['text'],
            'Тип сообщения': 'Стоп-вопрос' if msg.get('is_stop_question') else ('Вопрос' if msg['role'] == 'Клиент' else 'Ответ'),
            'Question ID': msg.get('question_id', '')
        })
    
    df_messages = pd.DataFrame(messages_data)
    
    # sheet_name = f"Диалог_{dialog_number}"
    sheet_name = f"Диалог_{dialog_key}"
    
    if len(sheet_name) > 31:
        sheet_name = sheet_name[:31]
    
    df_messages.to_excel(writer, sheet_name=sheet_name, index=False)
    
    worksheet = writer.sheets[sheet_name]
    
    # Форматируем заголовки
    header_font = Font(bold=True, color='FFFFFF')
    header_fill = PatternFill(start_color='366092', end_color='366092', fill_type='solid')
    header_alignment = Alignment(horizontal='center', vertical='center')
    
    for cell in worksheet[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
    
    # Форматируем сообщения
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    for row in worksheet.iter_rows(min_row=2, max_row=worksheet.max_row):
        for cell in row:
            cell.border = thin_border
            cell.alignment = Alignment(wrap_text=True, vertical='top')
            if cell.column == 5 and cell.value == 'Стоп-вопрос':
                cell.fill = PatternFill(start_color='FFE5E5', end_color='FFE5E5', fill_type='solid')
    
    column_widths = {'A': 6, 'B': 18, 'C': 12, 'D': 60, 'E': 14, 'F': 12}
    for col_letter, width in column_widths.items():
        worksheet.column_dimensions[col_letter].width = width
    
    for row in range(2, worksheet.max_row + 1):
        worksheet.row_dimensions[row].height = 60

def save_dialogs_to_files(dialogs, dialogs_per_file):
    """Сохраняет диалоги в несколько файлов"""
    dialog_list = list(dialogs.items())
    total_dialogs = len(dialog_list)
    num_files = math.ceil(total_dialogs / dialogs_per_file)
    
    print(f"\nСохранение {total_dialogs} диалогов в {num_files} файлов (по {dialogs_per_file} диалогов в файле)")
    
    files_info = []  # Для хранения информации о файлах
    
    for file_num in range(num_files):
        start_idx = file_num * dialogs_per_file
        end_idx = min(start_idx + dialogs_per_file, total_dialogs)
        current_dialogs = dict(dialog_list[start_idx:end_idx])
        
        # Имя файла
        filename = f"dialogs/dialogs_part_{file_num + 1}_of_{num_files}.xlsx"
        
        print(f"  - Создание файла {filename} (диалоги {start_idx + 1}-{end_idx})")
        
        with pd.ExcelWriter(filename, engine='openpyxl') as writer:
            dialog_number = 1
            for dialog_key, dialog_data in current_dialogs.items():
                create_dialog_sheet(writer, dialog_key, dialog_data, dialog_number)
                dialog_number += 1
            
            # Добавляем информацию о файле в список
            for i, (dialog_key, dialog_data) in enumerate(current_dialogs.items(), start=start_idx + 1):
                files_info.append({
                    'dialog_index': i,
                    'dialog_key': dialog_key,
                    'user_id': dialog_data['userId'] if dialog_data['userId'] != 'nan' else 'Не указан',
                    'session_id': dialog_data['sessionId'] if dialog_data['sessionId'] != 'nan' else 'Не указан',
                    'product_code': dialog_data.get('productCode', ''),
                    'city_code': dialog_data.get('cityCode', ''),
                    'total_messages': len(dialog_data['messages']),
                    'questions_count': sum(1 for m in dialog_data['messages'] if m['role'] == 'Клиент'),
                    'answers_count': sum(1 for m in dialog_data['messages'] if m['role'] == 'Ассистент'),
                    'stop_questions': sum(1 for m in dialog_data['messages'] if m.get('is_stop_question', False)),
                    'filename': filename
                })
        
        print(f"    ✓ Файл {filename} создан")
    
    return files_info

def create_statistics_file(files_info, questions_df, answers_df, dialogs_per_file):
    """Создает отдельный файл со статистикой"""
    print("\nСоздание файла статистики...")
    
    # Создаем DataFrame со статистикой по диалогам
    df_dialogs = pd.DataFrame(files_info)
    
    # Переименовываем колонки для удобства
    df_dialogs = df_dialogs.rename(columns={
        'dialog_index': '№ диалога',
        'user_id': 'User ID',
        'session_id': 'Session ID',
        'product_code': 'Product Code',
        'city_code': 'Город',
        'total_messages': 'Всего сообщений',
        'questions_count': 'Вопросов',
        'answers_count': 'Ответов',
        'stop_questions': 'Стоп-вопросов',
        'filename': 'Имя файла'
    })
    
    # Общая статистика
    total_dialogs = len(files_info)
    total_messages = df_dialogs['Всего сообщений'].sum()
    total_questions = df_dialogs['Вопросов'].sum()
    total_answers = df_dialogs['Ответов'].sum()
    total_stop = df_dialogs['Стоп-вопросов'].sum()
    
    # Вопросы без ответов
    questions_without_answers = 0
    for _, row in questions_df.iterrows():
        qid = str(row.get('questionId', ''))
        if qid not in answers_df['questionId'].astype(str).values:
            questions_without_answers += 1
    
    unique_users = df_dialogs['User ID'].nunique()
    unique_sessions = df_dialogs['Session ID'].nunique()
    
    stats_data = {
        'Показатель': [
            'Всего диалогов',
            'Всего сообщений',
            'Всего вопросов',
            'Всего ответов',
            'Стоп-вопросов',
            'Вопросов без ответов',
            'Уникальных пользователей',
            'Уникальных сессий',
            'Диалогов в файле'
        ],
        'Значение': [
            total_dialogs,
            total_messages,
            total_questions,
            total_answers,
            total_stop,
            questions_without_answers,
            unique_users,
            unique_sessions,
            dialogs_per_file
        ]
    }
    
    df_stats = pd.DataFrame(stats_data)
    
    # Сохраняем в Excel
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    stats_filename = f"dialogs/statistics_{timestamp}.xlsx"
    
    with pd.ExcelWriter(stats_filename, engine='openpyxl') as writer:
        # Лист со списком диалогов
        df_dialogs.to_excel(writer, sheet_name='Список диалогов', index=False)
        
        # Лист с общей статистикой
        df_stats.to_excel(writer, sheet_name='Общая статистика', index=False)
        
        # Форматируем оба листа
        for sheet_name in ['Список диалогов', 'Общая статистика']:
            worksheet = writer.sheets[sheet_name]
            
            # Форматируем заголовки
            header_font = Font(bold=True, color='FFFFFF')
            header_fill = PatternFill(start_color='366092', end_color='366092', fill_type='solid')
            header_alignment = Alignment(horizontal='center', vertical='center')
            
            for cell in worksheet[1]:
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = header_alignment
            
            # Автоматическая ширина столбцов
            for column in worksheet.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                worksheet.column_dimensions[column_letter].width = adjusted_width
    
    print(f"  ✓ Файл статистики сохранен: {stats_filename}")
    return stats_filename

def main():
    """Главная функция"""
    print("=" * 60)
    print("Генератор диалогов из Excel файлов (с разделением по файлам)")
    print("=" * 60)
    
    # Проверяем аргументы командной строки
    if len(sys.argv) < 3 or len(sys.argv) > 4:
        print("\nИспользование:")
        print(f"  python {sys.argv[0]} <файл_с_вопросами.xlsx> <файл_с_ответами.xlsx> [диалогов_в_файле]")
        print("\nПараметры:")
        print("  файл_с_вопросами.xlsx  - Excel файл с вопросами")
        print("  файл_с_ответами.xlsx   - Excel файл с ответами")
        print("  диалогов_в_файле      - количество диалогов в одном файле (по умолчанию 10)")
        print("\nПримеры:")
        print(f"  python {sys.argv[0]} questions.xlsx answers.xlsx")
        print(f"  python {sys.argv[0]} questions.xlsx answers.xlsx 20")
        return
    
    questions_file = sys.argv[1]
    answers_file = sys.argv[2]
    
    # Количество диалогов в файле (по умолчанию 10)
    dialogs_per_file = 10
    if len(sys.argv) == 4:
        try:
            dialogs_per_file = int(sys.argv[3])
            if dialogs_per_file <= 0:
                print("\nОшибка: количество диалогов в файле должно быть больше 0")
                return
        except ValueError:
            print("\nОшибка: количество диалогов в файле должно быть целым числом")
            return
    
    # Проверяем существование файлов
    if not os.path.exists(questions_file):
        print(f"\nОшибка: Файл '{questions_file}' не найден!")
        return
    
    if not os.path.exists(answers_file):
        print(f"\nОшибка: Файл '{answers_file}' не найден!")
        return
    
    print(f"\nЗагрузка файлов...")
    print(f"  - Вопросы: {questions_file}")
    print(f"  - Ответы: {answers_file}")
    print(f"  - Диалогов в файле: {dialogs_per_file}")
    
    questions_df = load_excel_file(questions_file)
    answers_df = load_excel_file(answers_file)
    
    if questions_df is None or answers_df is None:
        print("\nОшибка при загрузке файлов!")
        return
    
    print(f"\nНайдено:")
    print(f"  - Вопросов: {len(questions_df)}")
    print(f"  - Ответов: {len(answers_df)}")
    
    print("\nГруппировка сообщений в диалоги...")
    dialogs = group_dialogs(questions_df, answers_df)
    
    print(f"  - Сформировано диалогов: {len(dialogs)}")
    
    # Сохраняем диалоги в файлы
    files_info = save_dialogs_to_files(dialogs, dialogs_per_file)
    
    # Создаем файл со статистикой
    stats_filename = create_statistics_file(files_info, questions_df, answers_df, dialogs_per_file)
    
    print("\n" + "=" * 60)
    print("✅ ГОТОВО!")
    print("=" * 60)
    print(f"\nСоздано {math.ceil(len(dialogs) / dialogs_per_file)} файлов с диалогами:")
    for filename in set(info['filename'] for info in files_info):
        print(f"  - {filename}")
    print(f"\nФайл со статистикой: {stats_filename}")
    print(f"\nВ файле статистики для каждого диалога указано:")
    print("  - Номер диалога")
    print("  - User ID и Session ID")
    print("  - Количество сообщений")
    print("  - Имя файла, где лежит диалог")
    print("  - И общая статистика по всем диалогам")

if __name__ == "__main__":
    main()
