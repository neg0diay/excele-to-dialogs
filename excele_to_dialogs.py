import pandas as pd
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows
import os
import sys
from datetime import datetime

def load_excel_file(file_path):
    """Загрузка Excel файла"""
    try:
        # Пробуем прочитать файл, определяя типы данных
        df = pd.read_excel(file_path, dtype=str)
        # Заменяем NaN на пустые строки
        df = df.fillna('')
        return df
    except Exception as e:
        print(f"Ошибка при загрузке файла {file_path}: {e}")
        return None

def group_dialogs(questions_df, answers_df):
    """Группировка вопросов и ответов в диалоги"""
    # Создаем словарь для быстрого поиска ответов
    answers_dict = {}
    for _, row in answers_df.iterrows():
        qid = str(row.get('questionId', ''))
        if qid:
            answers_dict[qid] = row
    
    # Группируем вопросы по пользователю и сессии
    dialogs = {}
    
    for _, row in questions_df.iterrows():
        user_id = str(row.get('userId', ''))
        session_id = str(row.get('sessionId', ''))
        question_id = str(row.get('questionId', ''))
        
        # Ключ для диалога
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
        
        # Добавляем вопрос
        message = {
            'timestamp': row.get('created', ''),
            'role': 'Клиент',
            'text': row.get('body', ''),
            'is_stop_question': row.get('isStopQuestion', '') == '1',
            'type': 'question',
            'question_id': question_id
        }
        dialogs[dialog_key]['messages'].append(message)
        
        # Добавляем ответ, если есть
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
    
    # Сортируем сообщения в каждом диалоге по времени
    for dialog_key in dialogs:
        dialogs[dialog_key]['messages'].sort(key=lambda x: x['timestamp'])
    
    return dialogs

def create_dialog_list_sheet(writer, dialogs):
    """Создание вкладки со списком диалогов и статистикой"""
    dialog_list = []
    
    for dialog_key, dialog_data in dialogs.items():
        user_id = dialog_data['userId']
        session_id = dialog_data['sessionId']
        msg_count = len(dialog_data['messages'])
        question_count = sum(1 for m in dialog_data['messages'] if m['role'] == 'Клиент')
        answer_count = sum(1 for m in dialog_data['messages'] if m['role'] == 'Ассистент')
        stop_question_count = sum(1 for m in dialog_data['messages'] if m['role'] == 'Клиент' and m.get('is_stop_question', False))
        
        # Определяем время первого и последнего сообщения
        first_msg_time = dialog_data['messages'][0]['timestamp'] if dialog_data['messages'] else ''
        last_msg_time = dialog_data['messages'][-1]['timestamp'] if dialog_data['messages'] else ''
        
        dialog_list.append({
            'Номер диалога': len(dialog_list) + 1,
            'User ID': user_id if user_id != 'nan' else 'Не указан',
            'Session ID': session_id if session_id != 'nan' else 'Не указан',
            'Product Code': dialog_data.get('productCode', ''),
            'Город': dialog_data.get('cityCode', ''),
            'Всего сообщений': msg_count,
            'Вопросов': question_count,
            'Ответов': answer_count,
            'Стоп-вопросов': stop_question_count,
            'Первое сообщение': first_msg_time,
            'Последнее сообщение': last_msg_time
        })
    
    df_dialog_list = pd.DataFrame(dialog_list)
    
    # Записываем в Excel
    df_dialog_list.to_excel(writer, sheet_name='Список диалогов', index=False)
    
    # Настраиваем форматирование
    worksheet = writer.sheets['Список диалогов']
    
    # Форматируем заголовки
    header_font = Font(bold=True, color='FFFFFF')
    header_fill = PatternFill(start_color='366092', end_color='366092', fill_type='solid')
    header_alignment = Alignment(horizontal='center', vertical='center')
    
    for cell in worksheet[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
    
    # Автоматически подбираем ширину столбцов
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
    
    # Создаем название листа (не длиннее 31 символа)
    sheet_name = f"Диалог_{dialog_number}"
    if len(sheet_name) > 31:
        sheet_name = sheet_name[:31]
    
    df_messages.to_excel(writer, sheet_name=sheet_name, index=False)
    
    # Настраиваем форматирование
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
            # Подсветка стоп-вопросов
            if cell.column == 5 and cell.value == 'Стоп-вопрос':
                cell.fill = PatternFill(start_color='FFE5E5', end_color='FFE5E5', fill_type='solid')
    
    # Настраиваем ширину столбцов
    column_widths = {'A': 6, 'B': 18, 'C': 12, 'D': 60, 'E': 14, 'F': 12}
    for col_letter, width in column_widths.items():
        worksheet.column_dimensions[col_letter].width = width
    
    # Высота строки для сообщений
    for row in range(2, worksheet.max_row + 1):
        worksheet.row_dimensions[row].height = 60

def create_statistics_sheet(writer, dialogs, questions_df, answers_df):
    """Создание вкладки с общей статистикой"""
    total_dialogs = len(dialogs)
    total_messages = sum(len(d['messages']) for d in dialogs.values())
    total_questions = sum(1 for d in dialogs.values() for m in d['messages'] if m['role'] == 'Клиент')
    total_answers = sum(1 for d in dialogs.values() for m in d['messages'] if m['role'] == 'Ассистент')
    total_stop = sum(1 for d in dialogs.values() for m in d['messages'] if m.get('is_stop_question', False))
    
    # Статистика по вопросам без ответов
    questions_without_answers = 0
    for _, row in questions_df.iterrows():
        qid = str(row.get('questionId', ''))
        if qid not in answers_df['questionId'].astype(str).values:
            questions_without_answers += 1
    
    stats_data = {
        'Показатель': [
            'Всего диалогов',
            'Всего сообщений',
            'Всего вопросов',
            'Всего ответов',
            'Стоп-вопросов',
            'Вопросов без ответов',
            'Уникальных пользователей',
            'Уникальных сессий'
        ],
        'Значение': [
            total_dialogs,
            total_messages,
            total_questions,
            total_answers,
            total_stop,
            questions_without_answers,
            len(set(d['userId'] for d in dialogs.values() if d['userId'] != 'nan')),
            len(set(d['sessionId'] for d in dialogs.values() if d['sessionId'] != 'nan'))
        ]
    }
    
    df_stats = pd.DataFrame(stats_data)
    df_stats.to_excel(writer, sheet_name='Статистика', index=False)
    
    # Форматирование
    worksheet = writer.sheets['Статистика']
    header_font = Font(bold=True, color='FFFFFF')
    header_fill = PatternFill(start_color='366092', end_color='366092', fill_type='solid')
    
    for cell in worksheet[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center')
    
    worksheet.column_dimensions['A'].width = 25
    worksheet.column_dimensions['B'].width = 15

def main():
    """Главная функция"""
    print("=" * 60)
    print("Генератор диалогов из Excel файлов")
    print("=" * 60)
    
    # Проверяем аргументы командной строки
    if len(sys.argv) != 3:
        print("\nИспользование:")
        print(f"  python {sys.argv[0]} <файл_с_вопросами.xlsx> <файл_с_ответами.xlsx>")
        print("\nПример:")
        print(f"  python {sys.argv[0]} questions.xlsx answers.xlsx")
        return
    
    questions_file = sys.argv[1]
    answers_file = sys.argv[2]
    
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
    
    # Загружаем данные
    questions_df = load_excel_file(questions_file)
    answers_df = load_excel_file(answers_file)
    
    if questions_df is None or answers_df is None:
        print("\nОшибка при загрузке файлов!")
        return
    
    print(f"\nНайдено:")
    print(f"  - Вопросов: {len(questions_df)}")
    print(f"  - Ответов: {len(answers_df)}")
    
    # Группируем в диалоги
    print("\nГруппировка сообщений в диалоги...")
    dialogs = group_dialogs(questions_df, answers_df)
    
    print(f"  - Сформировано диалогов: {len(dialogs)}")
    
    # Создаем выходной файл
    output_file = f"dialogs_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    print(f"\nСоздание Excel файла: {output_file}")
    
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        # Создаем вкладку со списком диалогов
        print("  - Создание вкладки 'Список диалогов'...")
        create_dialog_list_sheet(writer, dialogs)
        
        # Создаем вкладку со статистикой
        print("  - Создание вкладки 'Статистика'...")
        create_statistics_sheet(writer, dialogs, questions_df, answers_df)
        
        # Создаем вкладки для каждого диалога
        print("  - Создание вкладок с диалогами...")
        dialog_number = 1
        for dialog_key, dialog_data in dialogs.items():
            if dialog_number % 10 == 0:
                print(f"    ... создано {dialog_number} из {len(dialogs)}")
            create_dialog_sheet(writer, dialog_key, dialog_data, dialog_number)
            dialog_number += 1
    
    print(f"\n✅ Готово! Файл сохранен: {output_file}")
    print(f"\nФайл содержит {len(dialogs)} вкладок с диалогами + 2 служебные вкладки.")
    print("  - 'Список диалогов' - список всех диалогов с количеством сообщений")
    print("  - 'Статистика' - общая статистика по всем диалогам")
    print("  - 'Диалог_X' - отдельная вкладка для каждого диалога")

if __name__ == "__main__":
    main()
