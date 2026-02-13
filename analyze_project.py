import os
import sys
import csv
from pathlib import Path

def analyze_project(directory_path):
    """
    Анализирует проект и выводит информацию о файлах:
    - Название файла
    - Количество строк
    - Размер в Кб
    """
    
    # Убираем кавычки, если пользователь их ввел
    directory_path = directory_path.strip('"\'')
    
    # Проверяем, существует ли указанная директория
    project_path = Path(directory_path)
    if not project_path.exists() or not project_path.is_dir():
        print(f"Ошибка: Директория '{directory_path}' не существует или не является папкой")
        return None
    
    # Статистика по проекту
    total_files = 0
    total_lines = 0
    total_size_kb = 0
    
    # Расширения файлов, которые нужно анализировать
    extensions_to_include = [
        '.py', '.html', '.css', '.js', '.txt', '.md', 
        '.json', '.yaml', '.yml', '.ini', '.cfg', '.conf',
        '.xml', '.sql', '.sh', '.bat', '.cpp', '.c', '.h',
        '.java', '.php', '.rb', '.go', '.rs', '.swift'
    ]
    
    # Папки, которые нужно игнорировать
    dirs_to_ignore = [
        '__pycache__', 'venv', '.venv', 'env', '.env',
        '.git', '.idea', '.vscode', 'node_modules',
        'dist', 'build', '*.egg-info', '.pytest_cache',
        'migrations', 'staticfiles', 'media'
    ]
    
    # Результаты анализа
    results = []
    
    print(f"\nАнализ проекта в папке: {project_path.absolute()}")
    print("-" * 80)
    
    # Обходим все файлы в директории
    for root, dirs, files in os.walk(project_path):
        # Исключаем игнорируемые папки
        dirs[:] = [d for d in dirs if d not in dirs_to_ignore]
        
        for file in files:
            file_path = Path(root) / file
            
            # Проверяем расширение файла
            if file_path.suffix.lower() not in extensions_to_include:
                continue
            
            try:
                # Получаем размер файла в байтах и переводим в Кб
                size_bytes = file_path.stat().st_size
                size_kb = size_bytes / 1024
                
                # Считаем количество строк
                try:
                    with open(file_path, 'r', encoding='utf-8') as f:
                        lines = f.readlines()
                        line_count = len(lines)
                except UnicodeDecodeError:
                    # Пробуем другую кодировку
                    try:
                        with open(file_path, 'r', encoding='cp1251') as f:
                            lines = f.readlines()
                            line_count = len(lines)
                    except:
                        # Если не получается прочитать, пропускаем подсчет строк
                        line_count = 0
                        print(f"  ⚠ Не удалось прочитать строки в: {file_path.name}")
                
                # Относительный путь от корня проекта
                try:
                    relative_path = file_path.relative_to(project_path)
                except ValueError:
                    relative_path = file_path.name
                
                results.append({
                    'name': str(relative_path),
                    'lines': line_count,
                    'size_kb': round(size_kb, 2)
                })
                
                total_files += 1
                total_lines += line_count
                total_size_kb += size_kb
                
                # Показываем прогресс
                print(f"  ✓ {file_path.name} - {line_count} строк, {round(size_kb, 2)} Кб")
                
            except PermissionError:
                print(f"  ✗ Нет доступа к файлу: {file_path}")
            except Exception as e:
                print(f"  ✗ Ошибка при обработке {file_path}: {e}")
    
    # Сортируем результаты по размеру (по убыванию)
    results.sort(key=lambda x: x['size_kb'], reverse=True)
    
    print("-" * 80)
    print(f"Всего проанализировано: {total_files} файлов, {total_lines} строк, {round(total_size_kb, 2)} Кб")
    
    return results

def export_to_excel_csv(results, filename='project_analysis.csv'):
    """
    Экспортирует результаты в CSV файл, оптимизированный для Excel
    """
    if not results:
        print("Нет данных для экспорта")
        return
    
    try:
        with open(filename, 'w', newline='', encoding='utf-8-sig') as csvfile:  # utf-8-sig для корректного отображения кириллицы в Excel
            # Создаем writer с правильными настройками для Excel
            writer = csv.writer(csvfile, delimiter=';', quotechar='"', quoting=csv.QUOTE_MINIMAL)
            
            # Записываем заголовки
            writer.writerow(['Название файла', 'Количество строк', 'Размер (Кб)', 'Путь к файлу'])
            
            # Записываем данные
            for item in results:
                # Разделяем имя файла и путь для удобства сортировки в Excel
                file_name = Path(item['name']).name
                file_path = str(Path(item['name']).parent)
                if file_path == '.':
                    file_path = 'Корневая папка'
                
                writer.writerow([
                    file_name,
                    item['lines'],
                    f"{item['size_kb']:.2f}".replace('.', ','),  # Заменяем точку на запятую для европейского формата Excel
                    file_path
                ])
            
            # Добавляем итоговую строку
            total_lines = sum(item['lines'] for item in results)
            total_size = sum(item['size_kb'] for item in results)
            writer.writerow([])
            writer.writerow(['ИТОГО:', f"{total_lines} строк", f"{total_size:.2f} Кб".replace('.', ','), f"Всего файлов: {len(results)}"])
        
        print(f"\n✅ Файл успешно сохранен: {os.path.abspath(filename)}")
        print(f"   Откройте его в Excel (файл с разделителями ';')")
        
    except Exception as e:
        print(f"\n❌ Ошибка при сохранении файла: {e}")

def export_multiple_sheets(results, base_filename='project_analysis'):
    """
    Экспортирует данные в несколько CSV файлов для разных листов Excel
    """
    if not results:
        return
    
    # 1. Основной файл со всеми данными
    export_to_excel_csv(results, f'{base_filename}_all.csv')
    
    # 2. Файл с группировкой по расширениям
    ext_stats = {}
    for item in results:
        ext = Path(item['name']).suffix
        if not ext:
            ext = '(без расширения)'
        
        if ext not in ext_stats:
            ext_stats[ext] = {'count': 0, 'lines': 0, 'size': 0, 'files': []}
        
        ext_stats[ext]['count'] += 1
        ext_stats[ext]['lines'] += item['lines']
        ext_stats[ext]['size'] += item['size_kb']
        ext_stats[ext]['files'].append(item['name'])
    
    # Сохраняем статистику по расширениям
    with open(f'{base_filename}_by_extension.csv', 'w', newline='', encoding='utf-8-sig') as csvfile:
        writer = csv.writer(csvfile, delimiter=';', quotechar='"', quoting=csv.QUOTE_MINIMAL)
        writer.writerow(['Расширение', 'Количество файлов', 'Всего строк', 'Общий размер (Кб)', 'Средний размер (Кб)'])
        
        for ext, stats in sorted(ext_stats.items(), key=lambda x: x[1]['size'], reverse=True):
            avg_size = stats['size'] / stats['count']
            writer.writerow([
                ext,
                stats['count'],
                stats['lines'],
                f"{stats['size']:.2f}".replace('.', ','),
                f"{avg_size:.2f}".replace('.', ',')
            ])
    
    # 3. Файл с топ-10 самых больших файлов
    with open(f'{base_filename}_top10.csv', 'w', newline='', encoding='utf-8-sig') as csvfile:
        writer = csv.writer(csvfile, delimiter=';', quotechar='"', quoting=csv.QUOTE_MINIMAL)
        writer.writerow(['Название файла', 'Количество строк', 'Размер (Кб)'])
        
        for item in results[:10]:
            writer.writerow([
                item['name'],
                item['lines'],
                f"{item['size_kb']:.2f}".replace('.', ',')
            ])
    
    print(f"\n✅ Дополнительные файлы:")
    print(f"   - {base_filename}_by_extension.csv (статистика по типам файлов)")
    print(f"   - {base_filename}_top10.csv (топ-10 самых больших файлов)")

if __name__ == "__main__":
    print("="*80)
    print("📊 АНАЛИЗАТОР ПРОЕКТА")
    print("="*80)
    
    # Если передан аргумент командной строки - используем его как путь
    if len(sys.argv) > 1:
        project_dir = sys.argv[1]
    else:
        # Иначе запрашиваем путь у пользователя
        project_dir = input("\nВведите путь к проекту (или нажмите Enter для текущей папки): ").strip()
        if not project_dir:
            project_dir = "."  # Текущая папка
    
    # Анализируем проект
    results = analyze_project(project_dir)
    
    if results:
        print("\n" + "="*80)
        print("💾 СОХРАНЕНИЕ РЕЗУЛЬТАТОВ")
        print("="*80)
        
        # Спрашиваем, как сохранить
        print("\nВыберите формат сохранения:")
        print("1 - Один CSV файл для Excel")
        print("2 - Несколько CSV файлов (основной + статистика + топ-10)")
        print("3 - Оба варианта")
        print("Enter - только показать результаты, без сохранения")
        
        export_choice = input("\nВаш выбор (1/2/3): ").strip()
        
        if export_choice == '1':
            filename = input("Имя файла (по умолчанию project_analysis.csv): ").strip()
            if not filename:
                filename = 'project_analysis.csv'
            if not filename.endswith('.csv'):
                filename += '.csv'
            export_to_excel_csv(results, filename)
            
        elif export_choice == '2':
            base_name = input("Базовое имя файлов (по умолчанию project_analysis): ").strip()
            if not base_name:
                base_name = 'project_analysis'
            export_multiple_sheets(results, base_name)
            
        elif export_choice == '3':
            base_name = input("Базовое имя файлов (по умолчанию project_analysis): ").strip()
            if not base_name:
                base_name = 'project_analysis'
            export_to_excel_csv(results, f'{base_name}_all.csv')
            export_multiple_sheets(results, base_name)
        
        print("\n" + "="*80)
        print("✅ АНАЛИЗ ЗАВЕРШЕН")
        print("="*80)