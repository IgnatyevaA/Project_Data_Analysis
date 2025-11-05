import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns
from scipy import stats
from scipy.stats import bootstrap, f_oneway
import os
import sys

# Настройка кодировки для Windows
if sys.platform == 'win32':
    import codecs
    sys.stdout = codecs.getwriter('utf-8')(sys.stdout.buffer, 'strict')
    sys.stderr = codecs.getwriter('utf-8')(sys.stderr.buffer, 'strict')

# Настройка для отображения всех колонок
pd.set_option('display.max_columns', None)
pd.set_option('display.width', None)

# Создаем папку для графиков
os.makedirs('charts', exist_ok=True)

print("=" * 60)
print("ШАГ 0: Загрузка и изучение данных")
print("=" * 60)

# Загружаем Excel-файл
file_path = 'Проект_Аналитика_данных_Игнатьева_Александра.xlsx'

try:
    xls = pd.ExcelFile(file_path)
except FileNotFoundError:
    print(f"ОШИБКА: Файл '{file_path}' не найден!")
    print("Пожалуйста, убедитесь, что файл находится в корневой папке проекта.")
    exit(1)
except Exception as e:
    print(f"ОШИБКА при открытии файла: {e}")
    exit(1)

# Посмотрим, какие вкладки есть в файле
sheet_names = xls.sheet_names
print("\nСписок вкладок (лекций):", sheet_names)

# Объединим все вкладки в один датафрейм
dfs = []
for sheet in sheet_names:
    df = pd.read_excel(xls, sheet_name=sheet)
    # Найдем колонку с оценкой
    score_cols = [c for c in df.columns if 'Оцени' in c]
    if score_cols:
        df = df.copy()
        df['lecture_name'] = score_cols[0]  # Название лекции из колонки
        df['lecture_id'] = sheet  # Дата опроса как идентификатор
        df['survey_date'] = sheet  # Дата опроса
        # Переименуем колонку с оценкой в стандартное имя
        df = df.rename(columns={score_cols[0]: 'score'})
        dfs.append(df)

# Объединяем все датафреймы
data = pd.concat(dfs, ignore_index=True)

print(f"\nОбъединенный датасет:")
print(f"Количество строк: {len(data)}")
print(f"Количество колонок: {len(data.columns)}")
print(f"\nКолонки: {list(data.columns)}")

# Сохраняем объединённый датасет в CSV
data.to_csv('csi_combined.csv', index=False)
print("\n[OK] Данные сохранены в csi_combined.csv")

print("\n" + "=" * 60)
print("ШАГ 1: Первичная проверка и очистка данных")
print("=" * 60)

# Посчитаем количество строк по лекциям
print("\nКоличество ответов по лекциям:")
lecture_counts = data['lecture_name'].value_counts()
print(lecture_counts)
print(f"\nВсего уникальных лекций/встреч: {data['lecture_name'].nunique()}")

# Проверим пропуски в колонке score
print("\nПроверка пропусков в оценках:")
missing_by_lecture = data.groupby('lecture_name')['score'].apply(lambda x: x.isna().sum())
total_by_lecture = data.groupby('lecture_name')['score'].count()
missing_df = pd.DataFrame({
    'Всего строк': data.groupby('lecture_name').size(),
    'Есть оценка': total_by_lecture,
    'Пропусков': missing_by_lecture,
    '% пропусков': (missing_by_lecture / data.groupby('lecture_name').size() * 100).round(2)
})
print(missing_df)

# Проверим диапазон оценок
print("\nДиапазон оценок по лекциям:")
score_stats = data.groupby('lecture_name')['score'].agg(['count', 'min', 'max', 'mean', 'median', 'std'])
print(score_stats.round(2))

# Проверим, есть ли оценки вне диапазона 1-5
invalid_scores = data[(data['score'] < 1) | (data['score'] > 5)]
print(f"\nОценок вне диапазона 1-5: {len(invalid_scores)}")
if len(invalid_scores) > 0:
    print(invalid_scores[['lecture_name', 'score']])
else:
    print("[OK] Все оценки в допустимом диапазоне (1-5)")

# Удалим оценки вне диапазона 1-5 (если есть)
data_cleaned = data[(data['score'].isna()) | ((data['score'] >= 1) & (data['score'] <= 5))].copy()
print(f"\nСтрок до очистки: {len(data)}")
print(f"Строк после очистки: {len(data_cleaned)}")
print(f"Удалено: {len(data) - len(data_cleaned)} строк с недопустимыми оценками")

# Проверим и обработаем дату (если есть колонка с временем)
if 'Отметка времени' in data_cleaned.columns:
    try:
        data_cleaned['timestamp'] = pd.to_datetime(data_cleaned['Отметка времени'], errors='coerce')
        print(f"\n[OK] Колонка времени преобразована в datetime")
    except:
        print("\n[!] Не удалось преобразовать дату")

# Создадим уникальный идентификатор студента (по имени)
student_col = None
for col in data_cleaned.columns:
    if 'Имя' in col or 'имя' in col or 'Фамилию' in col:
        student_col = col
        break

if student_col:
    # Очистим пробелы и приведем к нижнему регистру для сравнения
    data_cleaned['student_id'] = data_cleaned[student_col].astype(str).str.strip().str.lower()
    print(f"\n[OK] Колонка студента найдена: {student_col[:50]}")
else:
    print("\n[!] Колонка с именем студента не найдена")

# Удалим дубликаты (один студент оценил одну лекцию несколько раз)
# Оставим последнюю оценку
before_dedup = len(data_cleaned)
if 'student_id' in data_cleaned.columns and 'lecture_name' in data_cleaned.columns:
    data_cleaned = data_cleaned.drop_duplicates(
        subset=['student_id', 'lecture_name'], 
        keep='last'
    )
    print(f"\nДубликаты:")
    print(f"  Строк до удаления дубликатов: {before_dedup}")
    print(f"  Строк после удаления: {len(data_cleaned)}")
    print(f"  Удалено дубликатов: {before_dedup - len(data_cleaned)}")
else:
    print("\n[!] Не удалось определить дубликаты (нет колонки student_id или lecture_name)")

print(f"\n[OK] Финальный размер датасета: {len(data_cleaned)} строк")

print("\n" + "=" * 60)
print("ШАГ 2: Расчёт CSI")
print("=" * 60)

def calculate_csi_mean(df, score_col='score', min_score=1, max_score=5):
    """Рассчитывает CSI как средний нормированный балл."""
    df_clean = df.dropna(subset=[score_col])
    if len(df_clean) == 0:
        return pd.DataFrame()
    
    df_clean = df_clean.copy()
    df_clean['CSI_norm'] = ((df_clean[score_col] - min_score) / (max_score - min_score)) * 100
    
    result = df_clean.groupby('lecture_name').agg({
        'CSI_norm': 'mean',
        score_col: ['count', 'mean', 'median', 'std']
    }).round(2)
    
    # Упростим названия колонок
    result.columns = ['CSI', 'n', 'mean_score', 'median_score', 'std_score']
    result = result.reset_index()
    
    return result

def calculate_csi_nps(df, score_col='score'):
    """Рассчитывает CSI как NPS-подобную метрику."""
    df_clean = df.dropna(subset=[score_col])
    if len(df_clean) == 0:
        return pd.DataFrame()
    
    df_clean = df_clean.copy()
    df_clean['positive'] = df_clean[score_col].apply(lambda x: 1 if x >= 4 else 0)
    df_clean['negative'] = df_clean[score_col].apply(lambda x: 1 if x <= 2 else 0)
    df_clean['neutral'] = df_clean[score_col].apply(lambda x: 1 if x == 3 else 0)
    
    result = df_clean.groupby('lecture_name').agg({
        score_col: 'count',
        'positive': 'sum',
        'negative': 'sum',
        'neutral': 'sum'
    }).reset_index()
    
    result.columns = ['lecture_name', 'total', 'positive', 'negative', 'neutral']
    result['pct_positive'] = (result['positive'] / result['total'] * 100).round(2)
    result['pct_negative'] = (result['negative'] / result['total'] * 100).round(2)
    result['pct_neutral'] = (result['neutral'] / result['total'] * 100).round(2)
    result['CSI_NPS'] = (result['pct_positive'] - result['pct_negative']).round(2)
    
    return result[['lecture_name', 'total', 'positive', 'negative', 'neutral', 
                   'pct_positive', 'pct_negative', 'pct_neutral', 'CSI_NPS']]

# Рассчитаем CSI (нормированный балл)
csi_mean = calculate_csi_mean(data_cleaned)
print("\nCSI как средний нормированный балл (0-100):")
print(csi_mean.to_string(index=False))

# Сохраним результаты
csi_mean.to_csv('csi_mean_results.csv', index=False)
print("\n[OK] Результаты сохранены в csi_mean_results.csv")

# Рассчитаем CSI (NPS-подобная метрика)
csi_nps = calculate_csi_nps(data_cleaned)
print("\nCSI как NPS-подобная метрика:")
print(csi_nps.to_string(index=False))

# Сохраним результаты
csi_nps.to_csv('csi_nps_results.csv', index=False)
print("\n[OK] Результаты сохранены в csi_nps_results.csv")

# Объединим результаты обоих методов
csi_comparison = pd.merge(
    csi_mean[['lecture_name', 'CSI', 'n']],
    csi_nps[['lecture_name', 'CSI_NPS']],
    on='lecture_name',
    how='outer'
).sort_values('CSI', ascending=False)

print("\nСравнение двух методов расчета CSI:")
print(csi_comparison.to_string(index=False))
print("\n[] **Выбор метода:** Используем CSI как средний нормированный балл для финального анализа,")
print("   так как он более чувствителен к изменениям внутри диапазона и проще для интерпретации.")

print("\n" + "=" * 60)
print("ШАГ 3: Базовые метрики и визуализации")
print("=" * 60)

# Детальные метрики по лекциям
metrics = data_cleaned.groupby('lecture_name')['score'].agg([
    'count',
    'mean',
    'median',
    'std',
    'min',
    'max',
    lambda x: x.quantile(0.25),
    lambda x: x.quantile(0.75)
]).round(2)

metrics.columns = ['n', 'mean', 'median', 'std', 'min', 'max', 'Q1', 'Q3']
metrics['range'] = metrics['max'] - metrics['min']
metrics['IQR'] = metrics['Q3'] - metrics['Q1']

print("\nОсновные метрики по лекциям:")
print(metrics.to_string())

# Сохраним метрики
metrics.to_csv('metrics_by_lecture.csv', index=True)
print("\n[OK] Метрики сохранены в metrics_by_lecture.csv")

# Гистограммы распределения оценок для каждой лекции
lectures = data_cleaned['lecture_name'].unique()
n_lectures = len(lectures)

# Определим размер сетки
n_cols = 3
n_rows = (n_lectures + n_cols - 1) // n_cols

fig, axes = plt.subplots(n_rows, n_cols, figsize=(15, 5*n_rows))
axes = axes.flatten() if n_rows > 1 else [axes] if n_cols == 1 else axes

for idx, lecture in enumerate(lectures):
    lecture_data = data_cleaned[data_cleaned['lecture_name'] == lecture]['score'].dropna()
    
    if len(lecture_data) > 0:
        ax = axes[idx]
        lecture_data.hist(bins=5, ax=ax, edgecolor='black', alpha=0.7)
        ax.set_title(f"{lecture[:50]}\n(n={len(lecture_data)}, mean={lecture_data.mean():.2f})", 
                    fontsize=10, fontweight='bold')
        ax.set_xlabel('Оценка', fontsize=9)
        ax.set_ylabel('Частота', fontsize=9)
        ax.set_xticks([1, 2, 3, 4, 5])
        ax.grid(axis='y', alpha=0.3)

# Скрываем лишние подграфики
for idx in range(len(lectures), len(axes)):
    axes[idx].axis('off')

plt.tight_layout()
plt.savefig('charts/lecture_histograms.png', dpi=300, bbox_inches='tight')
plt.close()
print("\n[OK] Гистограммы сохранены в charts/lecture_histograms.png")

# Боксплоты для сравнения всех лекций
plt.figure(figsize=(14, 8))
sns.boxplot(x='lecture_name', y='score', data=data_cleaned, hue='lecture_name', palette='Set2', legend=False)
plt.title('Распределение оценок по лекциям (боксплоты)', fontsize=16, fontweight='bold')
plt.xlabel('Лекция', fontsize=12)
plt.ylabel('Оценка', fontsize=12)
plt.xticks(rotation=45, ha='right')
plt.grid(axis='y', alpha=0.3)

# Добавим средние значения
means = data_cleaned.groupby('lecture_name')['score'].mean()
for i, (lecture, mean_val) in enumerate(means.items()):
    plt.scatter(i, mean_val, color='red', s=100, zorder=3, marker='D', label='Среднее' if i == 0 else '')

plt.legend()
plt.tight_layout()
plt.savefig('charts/boxplots_all_lectures.png', dpi=300, bbox_inches='tight')
plt.close()
print("[OK] Боксплоты сохранены в charts/boxplots_all_lectures.png")

print("\n" + "=" * 60)
print("ШАГ 4: Доверительные интервалы и тесты значимости")
print("=" * 60)

# Функция для расчета доверительных интервалов методом бутстрэпа
def bootstrap_ci(data, func=np.mean, confidence_level=0.95, n_resamples=1000):
    """Рассчитывает доверительный интервал методом бутстрэпа"""
    if len(data) < 10:
        return None, None
    
    try:
        res = bootstrap(
            (data.values,), 
            func, 
            confidence_level=confidence_level,
            n_resamples=n_resamples,
            random_state=42,
            method='BCa'
        )
        return res.confidence_interval.low, res.confidence_interval.high
    except Exception as e:
        # Если бутстрэп не работает, используем стандартную ошибку
        mean_val = np.mean(data)
        std_err = stats.sem(data)
        ci_low, ci_high = stats.t.interval(confidence_level, len(data)-1, loc=mean_val, scale=std_err)
        return ci_low, ci_high

# Рассчитаем доверительные интервалы для каждой лекции
ci_results = []
for lecture in data_cleaned['lecture_name'].unique():
    lecture_data = data_cleaned[data_cleaned['lecture_name'] == lecture]['score'].dropna()
    
    if len(lecture_data) >= 10:
        # Для среднего
        mean_ci_low, mean_ci_high = bootstrap_ci(lecture_data, func=np.mean)
        
        # Для CSI (нормированный)
        min_score, max_score = 1, 5
        csi_data = ((lecture_data - min_score) / (max_score - min_score)) * 100
        csi_ci_low, csi_ci_high = bootstrap_ci(csi_data, func=np.mean)
        
        mean_val = lecture_data.mean()
        csi_val = csi_data.mean()
        
        ci_results.append({
            'lecture_name': lecture,
            'n': len(lecture_data),
            'mean_score': round(mean_val, 2),
            'mean_ci_low': round(mean_ci_low, 2) if mean_ci_low else None,
            'mean_ci_high': round(mean_ci_high, 2) if mean_ci_high else None,
            'CSI': round(csi_val, 2),
            'CSI_ci_low': round(csi_ci_low, 2) if csi_ci_low else None,
            'CSI_ci_high': round(csi_ci_high, 2) if csi_ci_high else None
        })

if ci_results:
    ci_df = pd.DataFrame(ci_results)
    print("\nДоверительные интервалы (95% CI) для средних оценок и CSI:")
    print(ci_df.to_string(index=False))
    
    # Сохраним результаты
    ci_df.to_csv('confidence_intervals.csv', index=False)
    print("\n[OK] Доверительные интервалы сохранены в confidence_intervals.csv")
else:
    print("\nНедостаточно данных для расчета доверительных интервалов (n < 10)")

# ANOVA для проверки значимости различий между лекциями
print("\n\nТест ANOVA (проверка значимости различий между лекциями):")
groups = []
group_names = []
for lecture in data_cleaned['lecture_name'].unique():
    scores = data_cleaned[data_cleaned['lecture_name'] == lecture]['score'].dropna()
    if len(scores) >= 3:
        groups.append(scores.values)
        group_names.append(lecture)

if len(groups) >= 2:
    try:
        f_stat, p_value = f_oneway(*groups)
        print(f"  F-статистика: {f_stat:.4f}")
        print(f"  p-value: {p_value:.4f}")
        if p_value < 0.05:
            print(f"  [OK] Статистически значимые различия между лекциями (p < 0.05)")
        else:
            print(f"  [X] Нет статистически значимых различий (p >= 0.05)")
    except Exception as e:
        print(f"  Ошибка при выполнении ANOVA: {e}")
else:
    print("Недостаточно данных для проведения ANOVA")

print("\n" + "=" * 60)
print("ШАГ 5: Анализ подгрупп (если есть данные)")
print("=" * 60)

# Проверим наличие колонки с группами/филиалами
if 'Выбери свой филиал' in data_cleaned.columns:
    print("\nАнализ CSI по филиалам:")
    df_subgroup = data_cleaned[['score', 'lecture_name', 'Выбери свой филиал']].dropna(subset=['score'])
    if len(df_subgroup) > 0 and df_subgroup['Выбери свой филиал'].notna().sum() > 0:
        subgroup_csi = df_subgroup.groupby(['lecture_name', 'Выбери свой филиал'])['score'].mean().unstack(fill_value=0)
        if len(subgroup_csi) > 0 and len(subgroup_csi.columns) > 0:
            print("\nCSI по лекциям и филиалам:")
            print(subgroup_csi.to_string())
            
            # Создадим тепловую карту
            plt.figure(figsize=(12, 6))
            sns.heatmap(subgroup_csi, annot=True, cmap='coolwarm', fmt='.2f', center=3)
            plt.title("CSI по лекциям и филиалам", fontsize=14, fontweight='bold')
            plt.xlabel('Филиал', fontsize=12)
            plt.ylabel('Лекция', fontsize=12)
            plt.tight_layout()
            plt.savefig('charts/heatmap_filial.png', dpi=300, bbox_inches='tight')
            plt.close()
            print("\n[OK] Тепловая карта сохранена в charts/heatmap_filial.png")
else:
    print("\nКолонка с филиалами/группами не найдена или пуста")

print("\n" + "=" * 60)
print("ШАГ 6: Анализ текстовых комментариев (если есть)")
print("=" * 60)

# Найдем колонку с комментариями
comment_columns = [col for col in data_cleaned.columns if 'комментари' in col.lower() or 'почему' in col.lower()]
print(f"\nНайдены колонки с комментариями: {comment_columns}")

for comment_col in comment_columns:
    if comment_col in data_cleaned.columns:
        comments = data_cleaned[comment_col].dropna()
        print(f"\n--- {comment_col} ---")
        print(f"Количество комментариев: {len(comments)}")
        
        if len(comments) > 0:
            # Простой анализ: посчитаем длину комментариев
            comment_lengths = comments.str.len()
            print(f"Средняя длина комментария: {comment_lengths.mean():.1f} символов")
            print(f"Минимальная длина: {comment_lengths.min()} символов")
            print(f"Максимальная длина: {comment_lengths.max()} символов")
            
            # Простой анализ частых слов (без NLTK для простоты)
            all_text = ' '.join(comments.astype(str)).lower()
            # Уберем пунктуацию и разделим на слова
            words = all_text.replace(',', ' ').replace('.', ' ').replace('!', ' ').replace('?', ' ').split()
            # Уберем короткие слова и стоп-слова
            russian_stopwords = {'и', 'в', 'на', 'с', 'для', 'что', 'как', 'это', 'то', 'так', 'но', 'а', 'или', 'от', 'по', 'из', 'за', 'к', 'о', 'у', 'оцен', 'оценка', 'лекция', 'лекции'}
            words_filtered = [w for w in words if len(w) > 3 and w not in russian_stopwords]
            
            from collections import Counter
            word_counts = Counter(words_filtered).most_common(15)
            print(f"\nТоп-15 слов в комментариях:")
            for word, count in word_counts:
                print(f"  {word}: {count}")

print("\n" + "=" * 60)
print("АНАЛИЗ ЗАВЕРШЕН")
print("=" * 60)
print("\nСозданные файлы:")
print("  - csi_combined.csv - объединенный датасет")
print("  - csi_mean_results.csv - CSI как средний нормированный балл")
print("  - csi_nps_results.csv - CSI как NPS-подобная метрика")
print("  - metrics_*.csv - метрики по каждой колонке оценок")
print("  - charts/ - папка с графиками")
print("\n")

