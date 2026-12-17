import os
import random
import tempfile
import tkinter as tk
from tkinter import filedialog, messagebox
from docxtpl import DocxTemplate
from docxcompose.composer import Composer
from docx import Document


def prepare_questions(filepath: str, count: int, shuffle: bool) -> list[str]:
    """Читает вопросы из файла, дополняет до нужного количества и перемешивает."""
    with open(filepath, "r", encoding="utf-8") as f:
        questions = [line.strip() for line in f if line.strip()]

    if not questions:
        raise ValueError(f"Файл {os.path.basename(filepath)} пуст!")

    if len(questions) < count:
        full_repeats = count // len(questions)
        remainder = count % len(questions)
        questions = questions * full_repeats + random.sample(questions, remainder)
    else:
        if shuffle:
            questions = random.sample(questions, count)
        else:
            questions = questions[:count]

    if shuffle:
        random.shuffle(questions)

    return questions


class TicketGeneratorApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Генератор экзаменационных билетов")
        self.root.resizable(False, False)

        # Метаданные
        self.template_path = tk.StringVar()
        self.group_var = tk.StringVar()
        self.year_var = tk.StringVar(value="2026")
        self.semester_var = tk.IntVar(value=1)
        self.discipline_var = tk.StringVar()
        self.teacher_var = tk.StringVar()

        # Настройки генерации
        self.count_var = tk.IntVar(value=25)
        self.q_count_var = tk.IntVar(value=3)
        self.shuffle_var = tk.BooleanVar(value=True)

        # Список переменных для динамических путей к файлам вопросов
        self.question_paths: list[tk.StringVar] = []

        self._build_ui()

    def _build_ui(self):
        pad_opts = {"padx": 10, "pady": 5}

        # --- Блок 1: Метаданные билета ---
        meta_frame = tk.LabelFrame(self.root, text="Данные для подстановки в шаблон", padx=10, pady=10)
        meta_frame.pack(fill="x", **pad_opts)

        tk.Label(meta_frame, text="Группа:", width=20, anchor="w").grid(row=0, column=0, pady=3)
        tk.Entry(meta_frame, textvariable=self.group_var, width=45).grid(row=0, column=1, columnspan=2, pady=3, sticky="w")

        tk.Label(meta_frame, text="Учебный год:", width=20, anchor="w").grid(row=1, column=0, pady=3)
        tk.Entry(meta_frame, textvariable=self.year_var, width=20).grid(row=1, column=1, pady=3, sticky="w")

        # Выбор семестра в той же строке справа
        sem_subframe = tk.Frame(meta_frame)
        sem_subframe.grid(row=1, column=2, pady=3, sticky="e")
        tk.Label(sem_subframe, text="Семестр:").pack(side="left", padx=(0, 5))
        tk.Spinbox(sem_subframe, from_=1, to=8, textvariable=self.semester_var, width=4, state="readonly").pack(side="left")

        tk.Label(meta_frame, text="Дисциплина:", width=20, anchor="w").grid(row=2, column=0, pady=3)
        tk.Entry(meta_frame, textvariable=self.discipline_var, width=45).grid(row=2, column=1, columnspan=2, pady=3, sticky="w")

        tk.Label(meta_frame, text="ФИО преподавателя:", width=20, anchor="w").grid(row=3, column=0, pady=3)
        tk.Entry(meta_frame, textvariable=self.teacher_var, width=45).grid(row=3, column=1, columnspan=2, pady=3, sticky="w")

        # --- Блок 2: Настройки количества билетов и вопросов ---
        opts_frame = tk.LabelFrame(self.root, text="Параметры генерации", padx=10, pady=8)
        opts_frame.pack(fill="x", **pad_opts)

        tk.Label(opts_frame, text="Билетов:").grid(row=0, column=0, sticky="w")
        tk.Spinbox(opts_frame, from_=1, to=200, textvariable=self.count_var, width=5).grid(row=0, column=1, padx=(5, 15))

        tk.Label(opts_frame, text="Вопросов в билете:").grid(row=0, column=2, sticky="w")
        tk.Spinbox(
            opts_frame,
            from_=1,
            to=6,
            textvariable=self.q_count_var,
            width=4,
            state="readonly",
            command=self._render_question_rows,
        ).grid(row=0, column=3, padx=(5, 15))

        tk.Checkbutton(
            opts_frame,
            text="Перемешивать вопросы",
            variable=self.shuffle_var,
        ).grid(row=0, column=4, sticky="w")

        # --- Блок 3: Файлы (шаблон и вопросы) ---
        files_frame = tk.LabelFrame(self.root, text="Файлы шаблона и вопросов (.txt)", padx=10, pady=10)
        files_frame.pack(fill="x", **pad_opts)

        # Строка шаблона (статичная)
        tk.Label(files_frame, text="Шаблон (.docx):", width=20, anchor="w").grid(row=0, column=0, pady=3)
        tk.Entry(files_frame, textvariable=self.template_path, width=35, state="readonly").grid(row=0, column=1, pady=3)
        tk.Button(
            files_frame,
            text="Обзор...",
            command=lambda: self._select_file(self.template_path, [("Word файлы", "*.docx")]),
        ).grid(row=0, column=2, padx=5, pady=3)

        # Контейнер для динамических строк вопросов
        self.questions_container = tk.Frame(files_frame)
        self.questions_container.grid(row=1, column=0, columnspan=3, sticky="ew")

        self._render_question_rows()

        # --- Кнопка запуска ---
        tk.Button(
            self.root,
            text="Сгенерировать билеты",
            command=self.generate,
            bg="#2e7d32",
            fg="white",
            font=("Arial", 11, "bold"),
            pady=8,
        ).pack(fill="x", padx=10, pady=12)

    def _render_question_rows(self):
        """Динамически перерисовывает поля выбора файлов в зависимости от числа вопросов."""
        q_count = self.q_count_var.get()

        # Сохраняем уже выбранные пути при изменении количества
        old_paths = [var.get() for var in self.question_paths]
        self.question_paths.clear()

        for widget in self.questions_container.winfo_children():
            widget.destroy()

        for i in range(q_count):
            var = tk.StringVar(value=old_paths[i] if i < len(old_paths) else "")
            self.question_paths.append(var)

            tk.Label(self.questions_container, text=f"Вопрос {i + 1} (.txt):", width=20, anchor="w").grid(row=i, column=0, pady=3)
            tk.Entry(self.questions_container, textvariable=var, width=35, state="readonly").grid(row=i, column=1, pady=3)
            tk.Button(
                self.questions_container,
                text="Обзор...",
                command=lambda v=var: self._select_file(v, [("Текстовые файлы", "*.txt")]),
            ).grid(row=i, column=2, padx=5, pady=3)

    def _select_file(self, target_var: tk.StringVar, filetypes: list):
        path = filedialog.askopenfilename(filetypes=filetypes)
        if path:
            target_var.set(path)

    def generate(self):
        if not self.template_path.get():
            messagebox.showwarning("Внимание", "Выберите файл шаблона (.docx)!")
            return

        if any(not var.get() for var in self.question_paths):
            messagebox.showwarning("Внимание", "Выберите текстовые файлы для всех вопросов!")
            return

        count = self.count_var.get()
        shuffle = self.shuffle_var.get()

        save_path = filedialog.asksaveasfilename(
            defaultextension=".docx",
            filetypes=[("Word документ", "*.docx")],
            initialfile=f"Билеты_{self.group_var.get() or 'экзамен'}.docx",
        )
        if not save_path:
            return

        try:
            # Подготавливаем списки вопросов для каждого слота (q1, q2, ...)
            prepared_lists = [
                prepare_questions(var.get(), count, shuffle)
                for var in self.question_paths
            ]

            with tempfile.TemporaryDirectory() as tmpdir:
                master_doc = None
                composer = None

                for i in range(count):
                    tpl = DocxTemplate(self.template_path.get())

                    ticket_questions = [q_list[i] for q_list in prepared_lists]

                    context = {
                        "number": i + 1,
                        "group": self.group_var.get(),
                        "year": self.year_var.get(),
                        "semester": self.semester_var.get(),
                        "discipline": self.discipline_var.get(),
                        "teacher": self.teacher_var.get(),
                        "questions": ticket_questions,
                    }

                    tpl.render(context)

                    temp_ticket_path = os.path.join(tmpdir, f"ticket_{i}.docx")
                    tpl.save(temp_ticket_path)

                    if i == 0:
                        master_doc = Document(temp_ticket_path)
                        composer = Composer(master_doc)
                    else:
                        master_doc.add_page_break()
                        sub_doc = Document(temp_ticket_path)
                        composer.append(sub_doc)

                composer.save(save_path)

            messagebox.showinfo("Готово", f"Успешно сгенерировано билетов: {count}\nСохранено в: {save_path}")

        except Exception as e:
            messagebox.showerror("Ошибка генерации", str(e))


if __name__ == "__main__":
    root = tk.Tk()
    app = TicketGeneratorApp(root)
    root.mainloop()

