import random
from typing import List
from dataclasses import dataclass

import openpyxl

import matplotlib
matplotlib.use("TkAgg") 
import matplotlib.pyplot as plt
from matplotlib.patches import Rectangle
import itertools

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinter import font as tkfont
from tkinter import ttk

Matrix = List[List[int]]


def read_int(prompt: str) -> int:
    while True:
        try:
            return int(input(prompt))
        except ValueError:
            print("Введите целое число.")


def print_matrix(matrix: Matrix) -> None:
    for row in matrix:
        print(" ".join(f"{x:4d}" for x in row))


# ---------- ЧТЕНИЕ ИЗ EXCEL И ГЕНЕРАЦИЯ ----------

def read_matrix_from_excel() -> Matrix:
    """
    Читает матрицу времен обработки из Excel-файла (.xlsx).
    Лист: строки = детали, столбцы = станки.
    Пустые полностью строки игнорируются.
    """
    path = input("Введите путь к Excel-файлу (.xlsx): ").strip()
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
    except Exception as e:
        print(f"Не удалось открыть файл: {e}")
        return []

    sheet = wb[wb.sheetnames[0]]

    raw_rows: list[list] = []
    for row in sheet.iter_rows(values_only=True):
        if row is None:
            continue
        cleaned = list(row)
        if all(c is None for c in cleaned):
            continue
        raw_rows.append(cleaned)

    if not raw_rows:
        print("В листе не найдено данных.")
        return []

    # определяем фактическое число столбцов (до последнего не-None)
    max_cols = 0
    for r in raw_rows:
        last_idx = -1
        for idx, val in enumerate(r):
            if val is not None:
                last_idx = idx
        if last_idx + 1 > max_cols:
            max_cols = last_idx + 1

    matrix: Matrix = []
    for r in raw_rows:
        row_vals: list[int] = []
        for j in range(max_cols):
            val = r[j] if j < len(r) else None
            if val is None:
                print("Обнаружена пустая ячейка в данных. Проверьте Excel.")
                return []
            try:
                row_vals.append(int(val))
            except ValueError:
                print(f"Нечисловое значение в Excel: {val}.")
                return []
        matrix.append(row_vals)

    print("Прочитанная матрица из Excel:")
    print_matrix(matrix)
    return matrix


def generate_random_matrix() -> Matrix:
    print("Генерация случайной матрицы времен обработки.")
    n = read_int("Введите количество деталей n: ")
    m = read_int("Введите количество станков m: ")
    low = read_int("Нижняя граница времени обработки (включительно): ")
    high = read_int("Верхняя граница времени обработки (включительно): ")

    if low > high:
        low, high = high, low

    matrix: Matrix = [
        [random.randint(low, high) for _ in range(m)]
        for _ in range(n)
    ]

    print("Сгенерированная матрица:")
    print_matrix(matrix)
    return matrix


# ---------- МОДЕЛЬ РАСПИСАНИЯ ----------

def compute_machine_utilization(schedule: Schedule) -> list[dict]:
    """
    Возвращает список словарей по станкам:
    {
      'machine': int,
      'busy': int,
      'idle': int,
      'utilization': float  # 0..1
    }
    """
    if not schedule.entries:
        return []

    makespan = schedule.makespan
    # определяем количество станков
    max_machine_index = max(e.machine_index for e in schedule.entries)
    m = max_machine_index + 1

    busy_times = [0] * m

    # считаем суммарное время обработки по каждому станку
    for e in schedule.entries:
        busy_times[e.machine_index] += (e.end - e.start)

    result: list[dict] = []
    for machine in range(m):
        busy = busy_times[machine]
        idle = max(0, makespan - busy)
        utilization = busy / makespan if makespan > 0 else 0.0
        result.append(
            {
                "machine": machine,
                "busy": busy,
                "idle": idle,
                "utilization": utilization,
            }
        )
    return result

def print_utilization_report(schedule: Schedule) -> None:
    """
    Печатает BI-отчет по станкам:
    - рабочее время
    - простой
    - коэффициент загрузки (%)
    """
    stats = compute_machine_utilization(schedule)
    if not stats:
        print("Нет данных для BI-отчета.")
        return

    print("\nBI-отчет по станкам:")
    print("Станок |   Работа |   Простой | Загрузка, %")
    print("------------------------------------------")
    for s in stats:
        machine = s["machine"] + 1
        busy = s["busy"]
        idle = s["idle"]
        utilization_percent = s["utilization"] * 100
        print(f"{machine:6d} | {busy:7d} | {idle:8d} | {utilization_percent:10.2f}")

@dataclass
class ScheduleEntry:
    job_index: int     # индекс детали (0-based)
    machine_index: int # индекс станка (0-based)
    start: int
    end: int


@dataclass
class Schedule:
    entries: List[ScheduleEntry]
    end_times: List[List[int]]  # матрица окончаний [job][machine]
    makespan: int               # длительность производственного цикла

def build_gantt_schedule(order: List[int], matrix: Matrix) -> Schedule:
    """
    order: порядок деталей (список индексов 0..n-1)
    matrix: времена обработки [job][machine]
    """
    n = len(matrix)
    if n == 0:
        return Schedule(entries=[], end_times=[], makespan=0)
    m = len(matrix[0])

    end_times = [[0 for _ in range(m)] for _ in range(n)]
    entries: List[ScheduleEntry] = []
    machine_available = [0] * m

    for job in order:
        for machine in range(m):
            processing_time = matrix[job][machine]

            if machine == 0:
                prev_machine_end = 0
            else:
                prev_machine_end = end_times[job][machine - 1]

            start_time = max(prev_machine_end, machine_available[machine])
            end_time = start_time + processing_time

            end_times[job][machine] = end_time
            machine_available[machine] = end_time

            entries.append(
                ScheduleEntry(
                    job_index=job,
                    machine_index=machine,
                    start=start_time,
                    end=end_time
                )
            )

    makespan = max(end_times[j][m - 1] for j in range(n))
    return Schedule(entries=entries, end_times=end_times, makespan=makespan)

def print_schedule(schedule: Schedule) -> None:
    print("\nМатрица окончаний обработки (детали × станки):")
    if not schedule.end_times:
        print("Нет данных.")
        return

    for row in schedule.end_times:
        print(" ".join(f"{x:4d}" for x in row))

    print(f"\nДлительность производственного цикла (makespan): {schedule.makespan}")


# ---------- ДИАГРАММА ГАНТА (ОТДЕЛЬНОЕ ОКНО) ----------

def show_gantt(schedule: Schedule) -> None:
    """
    Отрисовка диаграммы Ганта в отдельном окне.
    Ось Y — станки, X — время.
    """
    if not schedule.entries:
        print("Нет данных для построения диаграммы Ганта.")
        return

    fig, ax = plt.subplots(figsize=(10, 5))

    by_machine: dict[int, List[ScheduleEntry]] = {}
    for e in schedule.entries:
        by_machine.setdefault(e.machine_index, []).append(e)

    colors = plt.cm.get_cmap("tab20")

    for machine_index, entries in by_machine.items():
        entries.sort(key=lambda e: e.start)
        y = machine_index
        for e in entries:
            start = e.start
            duration = e.end - e.start
            color = colors(e.job_index % 20)

            rect = Rectangle(
                (start, y - 0.4),
                duration,
                0.8,
                facecolor=color,
                edgecolor="black"
            )
            ax.add_patch(rect)
            ax.text(
                start + duration / 2,
                y,
                f"D{e.job_index + 1}",
                ha="center",
                va="center",
                fontsize=8,
                color="black"
            )

    ax.set_yticks(list(by_machine.keys()))
    ax.set_yticklabels([f"Станок {i + 1}" for i in by_machine.keys()])
    ax.set_xlabel("Время")
    ax.set_title("Диаграмма Ганта")

    ax.set_ylim(-1, len(by_machine))
    ax.set_xlim(0, schedule.makespan + 1)

    plt.tight_layout()
    plt.show()

def show_utilization_chart(schedule: Schedule) -> None:
    """
    Показывает в отдельном окне столбчатый график:
    для каждого станка - рабочее время и простой.
    """
    stats = compute_machine_utilization(schedule)
    if not stats:
        print("Нет данных для построения графика загрузки.")
        return

    machines = [s["machine"] + 1 for s in stats]
    busy = [s["busy"] for s in stats]
    idle = [s["idle"] for s in stats]

    x = range(len(machines))

    fig, ax = plt.subplots(figsize=(8, 5))

    ax.bar(x, busy, label="Работа", color="tab:blue")
    ax.bar(x, idle, bottom=busy, label="Простой", color="tab:orange")

    ax.set_xticks(list(x))
    ax.set_xticklabels([f"Станок {m}" for m in machines])
    ax.set_ylabel("Время")
    ax.set_title("Загрузка станков (работа + простой)")
    ax.legend()

    plt.tight_layout()
    plt.show()

def show_utilization_percent_chart(schedule: Schedule) -> None:
    """
    Показывает график коэффициента загрузки станков в процентах.
    """
    stats = compute_machine_utilization(schedule)
    if not stats:
        print("Нет данных для построения графика загрузки (%).")
        return

    machines = [s["machine"] + 1 for s in stats]
    utilization_percent = [s["utilization"] * 100 for s in stats]
    x = range(len(machines))

    fig, ax = plt.subplots(figsize=(8, 5))
    ax.bar(x, utilization_percent, color="tab:green")

    ax.set_xticks(list(x))
    ax.set_xticklabels([f"Станок {m}" for m in machines])
    ax.set_ylabel("Загрузка, %")
    ax.set_ylim(0, 100)
    ax.set_title("Коэффициент загрузки станков, %")

    for i, val in enumerate(utilization_percent):
        ax.text(i, val + 1, f"{val:.1f}%", ha="center", va="bottom", fontsize=8)

    plt.tight_layout()
    plt.show()

def compare_two_schedules_utilization(
    schedule_a: Schedule,
    label_a: str,
    schedule_b: Schedule,
    label_b: str
) -> None:
    """
    Сравнивает загрузку станков для двух расписаний.
    Рисует два графика коэффициента загрузки (%) по станкам.
    """
    stats_a = compute_machine_utilization(schedule_a)
    stats_b = compute_machine_utilization(schedule_b)

    if not stats_a or not stats_b:
        print("Недостаточно данных для сравнения расписаний.")
        return

    # предполагаем одинаковое количество станков
    m_a = len(stats_a)
    m_b = len(stats_b)
    m = min(m_a, m_b)

    machines = [i + 1 for i in range(m)]
    util_a = [stats_a[i]["utilization"] * 100 for i in range(m)]
    util_b = [stats_b[i]["utilization"] * 100 for i in range(m)]

    x = range(m)

    fig, ax = plt.subplots(figsize=(9, 5))

    width = 0.35
    ax.bar([i - width / 2 for i in x], util_a, width=width, label=label_a, color="tab:blue")
    ax.bar([i + width / 2 for i in x], util_b, width=width, label=label_b, color="tab:orange")

    ax.set_xticks(list(x))
    ax.set_xticklabels([f"Станок {m}" for m in machines])
    ax.set_ylabel("Загрузка, %")
    ax.set_ylim(0, 100)
    ax.set_title("Сравнение коэффициента загрузки станков, %")

    # подписи над столбцами
    for i in range(m):
        ax.text(i - width / 2, util_a[i] + 1, f"{util_a[i]:.1f}%", ha="center", va="bottom", fontsize=8)
        ax.text(i + width / 2, util_b[i] + 1, f"{util_b[i]:.1f}%", ha="center", va="bottom", fontsize=8)

    ax.legend()
    plt.tight_layout()
    plt.show()

# ---------- ЛОГИКА МЕНЮ ----------

def main_menu() -> None:
    print("Модуль оперативно-календарного планирования (консольная версия)")
    while True:
        print("\nГлавное меню:")
        print("1 - Загрузить матрицу из Excel (.xlsx)")
        print("2 - Сгенерировать случайную матрицу")
        print("0 - Выход")

        choice = input("Ваш выбор: ").strip()
        if choice == "0":
            print("Выход.")
            return
        elif choice == "1":
            matrix = read_matrix_from_excel()
            if matrix:
                handle_matrix(matrix)
        elif choice == "2":
            matrix = generate_random_matrix()
            handle_matrix(matrix)
        else:
            print("Неверный выбор.")


def handle_matrix(matrix: Matrix) -> None:
    print("\nИсходная матрица времен обработки (детали × станки):")
    print_matrix(matrix)

    n = len(matrix)
    m = len(matrix[0]) if n > 0 else 0
    print(f"Количество деталей: {n}, количество станков: {m}")

    while True:
        print("\nВыберите метод планирования:")
        print("1 - Простой порядок (1, 2, ..., n)")
        print("2 - Метод Петрова-Соколицына (m >= 3)")
        print("3 - Алгоритм Джонсона (m = 2)")
        print("4 - Алгоритм Джонсона для N станков (m >= 2)")
        print("5 - Метод полного перебора (n <= 8)")
        print("0 - Вернуться в главное меню")

        choice = input("Ваш выбор: ").strip()

        if choice == "0":
            return

        elif choice == "1":
            order = list(range(n))
            print("\nИспользуем простой порядок деталей: ", [i + 1 for i in order])
            schedule = build_gantt_schedule(order, matrix)
            print_schedule(schedule)
            show_gantt(schedule)

            # BI-отчёт и графики
            print_utilization_report(schedule)

            ans = input("Показать график загрузки станков (работа+простой) (y/n)? ").strip().lower()
            if ans == "y":
                show_utilization_chart(schedule)

            ans2 = input("Показать график коэффициента загрузки (%) (y/n)? ").strip().lower()
            if ans2 == "y":
                show_utilization_percent_chart(schedule)

            input("\nНажмите Enter, чтобы вернуться к выбору метода...")

        elif choice == "2":
            if m < 3:
                print("Метод Петрова-Соколицына рассчитан на m >= 3 станков.")
                continue
            order, schedule = petrov_sokolitsin(matrix)
            print("\nМетод Петрова-Соколицына.")
            print("Оптимальная последовательность деталей:", [i + 1 for i in order])
            print_schedule(schedule)
            show_gantt(schedule)

            # BI-отчёт и графики
            print_utilization_report(schedule)

            ans = input("Показать график загрузки станков (работа+простой) (y/n)? ").strip().lower()
            if ans == "y":
                show_utilization_chart(schedule)

            ans2 = input("Показать график коэффициента загрузки (%) (y/n)? ").strip().lower()
            if ans2 == "y":
                show_utilization_percent_chart(schedule)

            # сравнение с простым порядком
            ans_cmp = input("Сравнить с простым порядком (1..n) по загрузке (y/n)? ").strip().lower()
            if ans_cmp == "y":
                simple_order = list(range(n))
                simple_schedule = build_gantt_schedule(simple_order, matrix)
                print("\nСравнение: простой порядок vs Петрова-Соколицына")
                print("Простой порядок makespan:", simple_schedule.makespan)
                print("Петрова-Соколицына makespan:", schedule.makespan)
                compare_two_schedules_utilization(
                    simple_schedule, "Простой порядок",
                    schedule, "Петрова-Соколицына"
                )

            input("\nНажмите Enter, чтобы вернуться к выбору метода...")

        elif choice == "3":
            if m != 2:
                print("Алгоритм Джонсона применим только при m = 2 станках.")
                continue
            order, schedule = johnson_two_machines(matrix)
            print("\nАлгоритм Джонсона (2 станка).")
            print("Оптимальная последовательность деталей:", [i + 1 for i in order])
            print_schedule(schedule)
            show_gantt(schedule)

            # BI-отчёт и графики
            print_utilization_report(schedule)

            ans = input("Показать график загрузки станков (работа+простой) (y/n)? ").strip().lower()
            if ans == "y":
                show_utilization_chart(schedule)

            ans2 = input("Показать график коэффициента загрузки (%) (y/n)? ").strip().lower()
            if ans2 == "y":
                show_utilization_percent_chart(schedule)

            ans_cmp = input("Сравнить с простым порядком (1..n) по загрузке (y/n)? ").strip().lower()
            if ans_cmp == "y":
                simple_order = list(range(n))
                simple_schedule = build_gantt_schedule(simple_order, matrix)
                print("\nСравнение: простой порядок vs Джонсон (2 станка)")
                print("Простой порядок makespan:", simple_schedule.makespan)
                print("Джонсон makespan:", schedule.makespan)
                compare_two_schedules_utilization(
                    simple_schedule, "Простой порядок",
                    schedule, "Джонсон"
                )

            input("\nНажмите Enter, чтобы вернуться к выбору метода...")

        elif choice == "4":
            if m < 2:
                print("Алгоритм Джонсона для N станков применим при m >= 2.")
                continue
            order, schedule = johnson_n_machines(matrix)
            print("\nАлгоритм Джонсона для N станков.")
            print("Оптимальная последовательность деталей:", [i + 1 for i in order])
            print_schedule(schedule)
            show_gantt(schedule)

            # BI-отчёт и графики
            print_utilization_report(schedule)

            ans = input("Показать график загрузки станков (работа+простой) (y/n)? ").strip().lower()
            if ans == "y":
                show_utilization_chart(schedule)

            ans2 = input("Показать график коэффициента загрузки (%) (y/n)? ").strip().lower()
            if ans2 == "y":
                show_utilization_percent_chart(schedule)

            ans_cmp = input("Сравнить с простым порядком (1..n) по загрузке (y/n)? ").strip().lower()
            if ans_cmp == "y":
                simple_order = list(range(n))
                simple_schedule = build_gantt_schedule(simple_order, matrix)
                print("\nСравнение: простой порядок vs Джонсон N станков")
                print("Простой порядок makespan:", simple_schedule.makespan)
                print("Джонсон N станков makespan:", schedule.makespan)
                compare_two_schedules_utilization(
                    simple_schedule, "Простой порядок",
                    schedule, "Джонсон N станков"
                )

            input("\nНажмите Enter, чтобы вернуться к выбору метода...")

        elif choice == "5":
            order, schedule = brute_force_schedule(matrix, max_n=8)
            print("\nМетод полного перебора.")
            if len(order) == 0:
                print("Нет данных.")
                continue

            print("Оптимальная последовательность деталей:", [i + 1 for i in order])
            print_schedule(schedule)
            show_gantt(schedule)

            print_utilization_report(schedule)

            ans = input("Показать график загрузки станков (работа+простой) (y/n)? ").strip().lower()
            if ans == "y":
                show_utilization_chart(schedule)

            ans2 = input("Показать график коэффициента загрузки (%) (y/n)? ").strip().lower()
            if ans2 == "y":
                show_utilization_percent_chart(schedule)

            # сравнение с простым порядком
            ans_cmp = input("Сравнить с простым порядком (1..n) по загрузке (y/n)? ").strip().lower()
            if ans_cmp == "y":
                simple_order = list(range(n))
                simple_schedule = build_gantt_schedule(simple_order, matrix)
                print("\nСравнение: простой порядок vs полный перебор")
                print("Простой порядок makespan:", simple_schedule.makespan)
                print("Полный перебор makespan:", schedule.makespan)
                compare_two_schedules_utilization(
                    simple_schedule, "Простой порядок",
                    schedule, "Полный перебор"
                )

            input("\nНажмите Enter, чтобы вернуться к выбору метода...")

        else:
            print("Неверный выбор.")

def johnson_two_machines(matrix: Matrix) -> tuple[list[int], Schedule]:
    """
    Алгоритм Джонсона для двух станков (m = 2).
    Возвращает порядок деталей и расписание.
    """
    n = len(matrix)
    if n == 0:
        return [], Schedule(entries=[], end_times=[], makespan=0)
    m = len(matrix[0])
    if m != 2:
        raise ValueError("Алгоритм Джонсона применим только при m = 2.")

    # Список работ (индекс детали, время на 1-м станке, на 2-м)
    jobs = [(i, matrix[i][0], matrix[i][1]) for i in range(n)]

    # Результирующий порядок: будем заполнять с двух концов
    order = [None] * n
    left = 0
    right = n - 1

    # Копия списка для итераций
    remaining = jobs.copy()

    while remaining:
        # Находим минимальное значение среди всех a и b
        min_val = None
        min_idx = None
        min_is_first_machine = True  # True если минимум в Ai, False если в Bi

        for idx, (job, a, b) in enumerate(remaining):
            if (min_val is None) or (a < min_val):
                min_val = a
                min_idx = idx
                min_is_first_machine = True
            if (min_val is None) or (b < min_val):
                min_val = b
                min_idx = idx
                min_is_first_machine = False

        job, a, b = remaining[min_idx]

        if min_is_first_machine:
            # минимальное время на первом станке -> ставим в начало
            order[left] = job
            left += 1
        else:
            # минимальное время на втором станке -> ставим в конец
            order[right] = job
            right -= 1

        # удаляем выбранную работу из remaining
        remaining.pop(min_idx)

    # Преобразуем None -> int (на всякий случай проверим)
    order_int: list[int] = [int(j) for j in order]
    schedule = build_gantt_schedule(order_int, matrix)
    return order_int, schedule

def johnson_n_machines(matrix: Matrix) -> tuple[list[int], Schedule]:
    """
    Модификация алгоритма Джонсона для N станков (m >= 2).
    Минимум ищется только на первом и последнем станках.
    """
    n = len(matrix)
    if n == 0:
        return [], Schedule(entries=[], end_times=[], makespan=0)
    m = len(matrix[0])
    if m < 2:
        raise ValueError("Алгоритм Джонсона для N станков требует m >= 2.")

    # работаем с индексами деталей и их временами на 1-м и m-м станках
    jobs = [(i, matrix[i][0], matrix[i][m - 1]) for i in range(n)]

    order: list[int | None] = [None] * n
    left = 0
    right = n - 1

    remaining = jobs.copy()

    while remaining:
        min_val = None
        min_idx = None
        min_is_first_machine = True  # True: минимум на первом станке, False: на последнем

        for idx, (job, a1, a_last) in enumerate(remaining):
            # минимум по первому станку
            if (min_val is None) or (a1 < min_val):
                min_val = a1
                min_idx = idx
                min_is_first_machine = True
            # минимум по последнему станку
            if (min_val is None) or (a_last < min_val):
                min_val = a_last
                min_idx = idx
                min_is_first_machine = False

        job, a1, a_last = remaining[min_idx]

        if min_is_first_machine:
            order[left] = job
            left += 1
        else:
            order[right] = job
            right -= 1

        remaining.pop(min_idx)

    order_int: list[int] = [int(j) for j in order]
    schedule = build_gantt_schedule(order_int, matrix)
    return order_int, schedule

def petrov_sokolitsin(matrix: Matrix) -> tuple[list[int], Schedule]:
    """
    Реализация метода Петрова-Соколицына.
    Возвращает:
      - лучшую последовательность деталей (список индексов 0..n-1),
      - соответствующее расписание.
    """
    n = len(matrix)
    if n == 0:
        return [], Schedule(entries=[], end_times=[], makespan=0)
    m = len(matrix[0])

    # 1. Считаем первую сумму, вторую сумму и разность для каждой детали
    first_sums: list[tuple[int, int]] = []   # (job_index, sum1)
    second_sums: list[tuple[int, int]] = []  # (job_index, sum2)
    diffs: list[tuple[int, int]] = []        # (job_index, diff)

    for job in range(n):
        # сумма по всем станкам, кроме первого (индекс 0)
        sum1 = sum(matrix[job][j] for j in range(1, m))
        # сумма по всем станкам, кроме последнего (индекс m-1)
        sum2 = sum(matrix[job][j] for j in range(0, m - 1))
        diff = sum1 - sum2

        first_sums.append((job, sum1))
        second_sums.append((job, sum2))
        diffs.append((job, diff))

    # 2. Формируем три последовательности
    # по убыванию первой суммы
    order1 = [job for job, _ in sorted(first_sums, key=lambda x: x[1], reverse=True)]
    # по возрастанию второй суммы
    order2 = [job for job, _ in sorted(second_sums, key=lambda x: x[1])]
    # по убыванию разности
    order3 = [job for job, _ in sorted(diffs, key=lambda x: x[1], reverse=True)]

    # 3. Строим расписания и считаем makespan
    schedule1 = build_gantt_schedule(order1, matrix)
    schedule2 = build_gantt_schedule(order2, matrix)
    schedule3 = build_gantt_schedule(order3, matrix)

    candidates: list[tuple[list[int], Schedule]] = [
        (order1, schedule1),
        (order2, schedule2),
        (order3, schedule3),
    ]

    # 4. Выбираем наименьший makespan
    best_order, best_schedule = min(
        candidates,
        key=lambda pair: pair[1].makespan
    )

    return best_order, best_schedule

def brute_force_schedule(matrix: Matrix, max_n: int = 8) -> tuple[list[int], Schedule]:
    """
    Метод полного перебора всех перестановок работ.
    Для n > max_n не применяется (возвращает простой порядок).
    """
    n = len(matrix)
    if n == 0:
        return [], Schedule(entries=[], end_times=[], makespan=0)
    if n > max_n:
        print(f"Полный перебор запрещен для n > {max_n} (сейчас n = {n}). "
              f"Будет использован простой порядок.")
        order = list(range(n))
        schedule = build_gantt_schedule(order, matrix)
        return order, schedule

    best_order: list[int] | None = None
    best_schedule: Schedule | None = None

    for perm in itertools.permutations(range(n)):
        order = list(perm)
        schedule = build_gantt_schedule(order, matrix)
        if best_schedule is None or schedule.makespan < best_schedule.makespan:
            best_schedule = schedule
            best_order = order

    return best_order, best_schedule

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Модуль оперативно-календарного планирования")
        self.geometry("900x600")
        self.configure(bg="#f2f4f7")

        self.matrix: Matrix | None = None
        self.schedule: Schedule | None = None
        self.current_order: list[int] | None = None  # для сохранения очереди

        # ---------- стили ----------
        self.style = ttk.Style(self)
        try:
            self.style.theme_use("clam")
        except tk.TclError:
            pass

        base_font = tkfont.Font(family="Segoe UI", size=9)
        self.option_add("*Font", base_font)

        self.style.configure("TFrame", background="#f2f4f7")
        self.style.configure("Toolbar.TFrame", background="#ffffff")
        self.style.configure(
            "Header.TLabel",
            font=("Segoe UI", 11, "bold"),
            background="#ffffff",
        )
        self.style.configure("Status.TLabel", background="#f2f4f7", foreground="#555555")
        self.style.configure("TButton", padding=(8, 4))
        self.style.map(
            "TButton",
            background=[("active", "#e1e7f5")],
        )

        # ---------- верхняя панель (toolbar) ----------
        control = ttk.Frame(self, style="Toolbar.TFrame")
        control.pack(side=tk.TOP, fill=tk.X)

        left_bar = ttk.Frame(control, style="Toolbar.TFrame")
        left_bar.pack(side=tk.LEFT, padx=10, pady=6)

        right_bar = ttk.Frame(control, style="Toolbar.TFrame")
        right_bar.pack(side=tk.RIGHT, padx=10, pady=6)

        ttk.Label(
            left_bar,
            text="Модуль оперативно-календарного планирования",
            style="Header.TLabel",
        ).pack(side=tk.LEFT, padx=(0, 20))

        ttk.Button(
            left_bar,
            text="Загрузить Excel",
            command=self.load_excel,
        ).pack(side=tk.LEFT, padx=4)

        ttk.Button(
            left_bar,
            text="Сгенерировать матрицу",
            command=self.open_generate_dialog,
        ).pack(side=tk.LEFT, padx=4)

        # подпись "Метод:"
        tk.Label(
            left_bar,
            text="Метод:",
            bg="#ffffff",
        ).pack(side=tk.LEFT, padx=(16, 4))

        self.method_var = tk.StringVar(value="Простой порядок")
        self.method_combo = ttk.Combobox(
            left_bar,
            textvariable=self.method_var,
            state="readonly",
            width=28,
            values=[
                "Простой порядок",
                "Петрова-Соколицына",
                "Джонсон (2 станка)",
                "Джонсон (N станков)",
                "Полный перебор (n<=8)",
            ],
        )
        self.method_combo.pack(side=tk.LEFT, padx=4)

        ttk.Button(
            right_bar,
            text="Рассчитать",
            command=self.calculate_schedule,
        ).pack(side=tk.LEFT, padx=4)

        ttk.Button(
            right_bar,
            text="Диаграмма Ганта",
            command=self.show_gantt_gui,
        ).pack(side=tk.LEFT, padx=4)

        ttk.Button(
            right_bar,
            text="BI-графики",
            command=self.show_bi_gui,
        ).pack(side=tk.LEFT, padx=4)

        ttk.Button(
            right_bar,
            text="Сравнить с простым",
            command=self.compare_with_simple,
        ).pack(side=tk.LEFT, padx=4)

        ttk.Button(
            right_bar,
            text="Сохранить очередь",
            command=self.save_sequence,
        ).pack(side=tk.LEFT, padx=4)

        # ---------- основная область: слева инфо, справа текст ----------
        main = ttk.Frame(self)
        main.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=8, pady=8)

        # левая панель (краткая информация)
        left_panel = ttk.Frame(main)
        left_panel.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 8))

        ttk.Label(left_panel, text="Информация", style="Header.TLabel").pack(
            anchor="w", pady=(0, 4)
        )
        self.info_label = ttk.Label(
            left_panel,
            text="Матрица не задана.",
            style="Status.TLabel",
            justify="left",
            wraplength=220,
        )
        self.info_label.pack(anchor="w")

        # правая панель (результаты / отчёт)
        right_panel = ttk.Frame(main)
        right_panel.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.text = tk.Text(
            right_panel,
            wrap="word",
            font=("Consolas", 10),
            bg="#ffffff",
            relief="flat",
            borderwidth=1,
        )
        scroll = ttk.Scrollbar(right_panel, command=self.text.yview)
        self.text.configure(yscrollcommand=scroll.set)

        self.text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll.pack(side=tk.RIGHT, fill=tk.Y)

    # ---------- загрузка/генерация матрицы ----------

    def load_excel(self):
        path = filedialog.askopenfilename(
            title="Выберите Excel-файл",
            filetypes=[("Excel files", "*.xlsx *.xls")],
        )
        if not path:
            return
        try:
            wb = openpyxl.load_workbook(path, data_only=True)
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось открыть файл:\n{e}")
            return

        sheet = wb[wb.sheetnames[0]]
        raw_rows: list[list] = []
        for row in sheet.iter_rows(values_only=True):
            if row is None:
                continue
            cleaned = list(row)
            if all(c is None for c in cleaned):
                continue
            raw_rows.append(cleaned)

        if not raw_rows:
            messagebox.showerror("Ошибка", "В листе не найдено данных.")
            return

        max_cols = 0
        for r in raw_rows:
            last_idx = -1
            for idx, val in enumerate(r):
                if val is not None:
                    last_idx = idx
            if last_idx + 1 > max_cols:
                max_cols = last_idx + 1

        matrix: Matrix = []
        for r in raw_rows:
            row_vals: list[int] = []
            for j in range(max_cols):
                val = r[j] if j < len(r) else None
                if val is None:
                    messagebox.showerror("Ошибка", "Обнаружена пустая ячейка в данных.")
                    return
                try:
                    row_vals.append(int(val))
                except ValueError:
                    messagebox.showerror("Ошибка", f"Нечисловое значение в Excel: {val}.")
                    return
            matrix.append(row_vals)

        n = len(matrix)
        m = len(matrix[0]) if n > 0 else 0
        if not (3 <= n <= 100 and 3 <= m <= 100):
            messagebox.showerror("Ошибка", f"n={n}, m={m}. Требуется 3..100.")
            return

        self.matrix = matrix
        self.schedule = None
        self.current_order = None
        self.show_matrix()

    def open_generate_dialog(self):
        dlg = tk.Toplevel(self)
        dlg.title("Генерация матрицы")
        dlg.transient(self)
        dlg.grab_set()
        dlg.configure(bg="#f2f4f7")

        frame = ttk.Frame(dlg, padding=10)
        frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(
            frame, text="Количество деталей n (3..100):"
        ).grid(row=0, column=0, sticky="w", padx=5, pady=2)
        e_n = ttk.Entry(frame)
        e_n.grid(row=0, column=1, padx=5, pady=2)

        ttk.Label(
            frame, text="Количество станков m (3..100):"
        ).grid(row=1, column=0, sticky="w", padx=5, pady=2)
        e_m = ttk.Entry(frame)
        e_m.grid(row=1, column=1, padx=5, pady=2)

        ttk.Label(frame, text="Мин. время обработки:").grid(
            row=2, column=0, sticky="w", padx=5, pady=2
        )
        e_low = ttk.Entry(frame)
        e_low.grid(row=2, column=1, padx=5, pady=2)

        ttk.Label(frame, text="Макс. время обработки:").grid(
            row=3, column=0, sticky="w", padx=5, pady=2
        )
        e_high = ttk.Entry(frame)
        e_high.grid(row=3, column=1, padx=5, pady=2)

        def do_generate():
            try:
                n = int(e_n.get())
                m = int(e_m.get())
                low = int(e_low.get())
                high = int(e_high.get())
            except ValueError:
                messagebox.showerror("Ошибка", "Все значения должны быть целыми числами.")
                return
            if not (3 <= n <= 100 and 3 <= m <= 100):
                messagebox.showerror("Ошибка", "n и m должны быть в диапазоне 3..100.")
                return
            if low > high:
                low, high = high, low

            matrix: Matrix = [
                [random.randint(low, high) for _ in range(m)] for _ in range(n)
            ]
            self.matrix = matrix
            self.schedule = None
            self.current_order = None
            self.show_matrix()
            dlg.destroy()

        ttk.Button(frame, text="Сгенерировать", command=do_generate).grid(
            row=4, column=0, columnspan=2, pady=8
        )

    def show_matrix(self):
        self.text.delete("1.0", tk.END)
        if not self.matrix:
            self.text.insert(tk.END, "Матрица не задана.\n")
            self.info_label.config(text="Матрица не задана.")
            return
        n = len(self.matrix)
        m = len(self.matrix[0])
        self.info_label.config(text=f"Размер матрицы: n={n}, m={m}")
        self.text.insert(tk.END, f"Матрица времен обработки (n={n}, m={m}):\n")
        for row in self.matrix:
            self.text.insert(tk.END, " ".join(f"{x:4d}" for x in row) + "\n")

    # ---------- расчёт расписания ----------

    def calculate_schedule(self):
        if self.matrix is None:
            messagebox.showwarning(
                "Внимание", "Сначала загрузите или сгенерируйте матрицу."
            )
            return

        n = len(self.matrix)
        m = len(self.matrix[0])
        method = self.method_var.get()

        order: list[int] | None = None
        schedule: Schedule | None = None

        if method == "Простой порядок":
            order = list(range(n))
            schedule = build_gantt_schedule(order, self.matrix)
        elif method == "Петрова-Соколицына":
            if m < 3:
                messagebox.showerror(
                    "Ошибка", "Метод Петрова-Соколицына рассчитан на m >= 3."
                )
                return
            order, schedule = petrov_sokolitsin(self.matrix)
        elif method == "Джонсон (2 станка)":
            if m != 2:
                messagebox.showerror(
                    "Ошибка", "Алгоритм Джонсона (2 станка) применим при m = 2."
                )
                return
            order, schedule = johnson_two_machines(self.matrix)
        elif method == "Джонсон (N станков)":
            order, schedule = johnson_n_machines(self.matrix)
        elif method == "Полный перебор (n<=8)":
            order, schedule = brute_force_schedule(self.matrix, max_n=8)
        else:
            messagebox.showerror("Ошибка", "Неизвестный метод.")
            return

        self.schedule = schedule
        self.current_order = order

        self.text.delete("1.0", tk.END)
        self.text.insert(tk.END, f"Метод: {method}\n")
        if order is not None:
            self.text.insert(
                tk.END,
                "Последовательность деталей: "
                + " ".join(str(i + 1) for i in order)
                + "\n\n",
            )

        self.text.insert(tk.END, "Матрица окончаний:\n")
        for row in schedule.end_times:
            self.text.insert(tk.END, " ".join(f"{x:4d}" for x in row) + "\n")
        self.text.insert(
            tk.END,
            f"\nДлительность производственного цикла (makespan): {schedule.makespan}\n\n",
        )

        self.text.insert(tk.END, "BI-отчёт по станкам:\n")
        stats = compute_machine_utilization(schedule)
        self.text.insert(tk.END, "Станок | Работа | Простой | Загрузка, %\n")
        self.text.insert(tk.END, "------------------------------------------\n")
        for s in stats:
            machine = s["machine"] + 1
            busy = s["busy"]
            idle = s["idle"]
            util = s["utilization"] * 100
            self.text.insert(
                tk.END,
                f"{machine:6d} | {busy:7d} | {idle:8d} | {util:10.2f}\n",
            )

    # ---------- сохранение очереди ----------

    def save_sequence(self):
        if self.current_order is None or self.matrix is None or self.schedule is None:
            messagebox.showwarning(
                "Внимание",
                "Нет рассчитанной очереди для сохранения. Сначала выполните расчёт.",
            )
            return

        path = filedialog.asksaveasfilename(
            title="Сохранить очередь",
            defaultextension=".txt",
            filetypes=[("Text files", "*.txt"), ("All files", "*.*")],
        )
        if not path:
            return

        try:
            with open(path, "w", encoding="utf-8") as f:
                n = len(self.matrix)
                m = len(self.matrix[0]) if n > 0 else 0

                f.write("Метод планирования: " + self.method_var.get() + "\n")
                f.write("Размер матрицы: n=" + str(n) + ", m=" + str(m) + "\n\n")

                f.write("Последовательность деталей (1-based):\n")
                f.write(" ".join(str(i + 1) for i in self.current_order) + "\n\n")

                f.write(f"Makespan: {self.schedule.makespan}\n\n")

                f.write("Матрица окончаний (детали × станки):\n")
                for row in self.schedule.end_times:
                    f.write(" ".join(f"{x:4d}" for x in row) + "\n")
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось сохранить файл:\n{e}")
            return

        messagebox.showinfo("Готово", "Очередь успешно сохранена.")

    # ---------- кнопки графиков и сравнения ----------

    def show_gantt_gui(self):
        if self.schedule is None:
            messagebox.showwarning("Внимание", "Сначала рассчитайте расписание.")
            return
        show_gantt(self.schedule)

    def show_bi_gui(self):
        if self.schedule is None:
            messagebox.showwarning("Внимание", "Сначала рассчитайте расписание.")
            return
        show_utilization_chart(self.schedule)
        show_utilization_percent_chart(self.schedule)

    def compare_with_simple(self):
        if self.matrix is None or self.schedule is None:
            messagebox.showwarning("Внимание", "Сначала рассчитайте расписание.")
            return
        n = len(self.matrix)
        simple_order = list(range(n))
        simple_schedule = build_gantt_schedule(simple_order, self.matrix)

        self.text.insert(tk.END, "\n\nСравнение с простым порядком:\n")
        self.text.insert(
            tk.END, f"Простой порядок makespan: {simple_schedule.makespan}\n"
        )
        self.text.insert(
            tk.END, f"Текущий метод makespan:   {self.schedule.makespan}\n"
        )

        compare_two_schedules_utilization(
            simple_schedule,
            "Простой порядок",
            self.schedule,
            "Текущий метод",
        )

def run_gui():
    app = App()
    app.mainloop()


if __name__ == "__main__":
    run_gui()
    main_menu()