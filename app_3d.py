import pandas as pd
import numpy as np
import streamlit as st
from io import BytesIO

def generate_borehole_data(df, sheet_name='Sheet1'):
    """
    Генерирует структурированный текстовый вывод на основе данных из DataFrame.
    """
    output_text = ""
    rename_commands = []  # Список для хранения команд rename

    # --- Определение диапазонов ---
    row1_data = df.iloc[0]
    last_col_index_c_to_n = -1
    for col_idx in range(2, len(row1_data)):
        if pd.notna(row1_data[col_idx]):
            last_col_index_c_to_n = col_idx
        else:
            break

    if last_col_index_c_to_n == -1:
        return "Ошибка: Не найдено данных в строке 1 (индекс 0) для определения диапазона C:n."

    num_columns_to_process = last_col_index_c_to_n + 1

    last_row_index_7_to_k = -1
    if len(df) > 6:
        for row_idx in range(6, len(df)):
            if pd.notna(df.iloc[row_idx, 1]):
                last_row_index_7_to_k = row_idx
            else:
                break
    else:
        return "Ошибка: В Excel файле недостаточно строк для обработки слоев грунта."

    if last_row_index_7_to_k == -1:
        return "Ошибка: Не найдено данных в столбце B (индекс 1) для определения диапазона 7:k."

    num_rows_to_process = last_row_index_7_to_k + 1

    # --- Генерация текстового вывода ---
    first_column = True  # Флаг для определения первого столбца
    
    for i_idx in range(2, num_columns_to_process): # Начинаем с C (индекс 2)
        X = df.iloc[1, i_idx] if pd.notna(df.iloc[1, i_idx]) else "N/A"
        Y = df.iloc[2, i_idx] if pd.notna(df.iloc[2, i_idx]) else "N/A"

        # --- Получение номера скважины (N) ---
        N_value_from_row1 = df.iloc[0, i_idx]
        
        # Пробуем преобразовать в число разными способами
        try:
            # Пробуем преобразовать в float, затем в int
            N_borehole_number = int(float(N_value_from_row1))
            N_for_output = N_borehole_number
            array_index = N_borehole_number - 1
        except (ValueError, TypeError):
            # Если преобразование не удалось, проверяем строку
            try:
                cleaned_N_value = str(N_value_from_row1).strip()
                if cleaned_N_value.replace('.', '', 1).isdigit():  # Разрешаем одну точку для float
                    N_borehole_number = int(float(cleaned_N_value))
                    N_for_output = N_borehole_number
                    array_index = N_borehole_number - 1
                else:
                    N_for_output = "N/A"
                    array_index = 0
            except:
                N_for_output = "N/A"
                array_index = 0

        output_text += f"_borehole {X} {Y}\n"

        WL = df.iloc[4, i_idx] if pd.notna(df.iloc[4, i_idx]) else "N/A"
        output_text += f"_set Borehole_{N_for_output}.Head {WL}\n"

        # --- Сохраняем команду rename для вывода в конце ---
        borehole_name = df.iloc[5, i_idx] if pd.notna(df.iloc[5, i_idx]) else ""
        if borehole_name:  # Добавляем только если имя не пустое
            rename_commands.append(f'_rename Borehole_{N_for_output} "{borehole_name}"')

        # --- Выводим _soillayer 0 только для первого столбца ---
        if first_column:
            for j_idx in range(6, num_rows_to_process):
                if pd.notna(df.iloc[j_idx, i_idx]):  # Проверяем, есть ли данные в ячейке
                    output_text += f"_soillayer 0\n"
            first_column = False  # Сбрасываем флаг после первого столбца

        # --- Затем выводим Top для первого слоя ---
        DL = df.iloc[3, i_idx] if pd.notna(df.iloc[3, i_idx]) else "N/A"
        output_text += f"_set Soillayer_1.Zones[{array_index}].Top {DL}\n"

        # --- Затем выводим данные по слоям (Bottom и Material) ---
        layer_number_counter = 1
        for j_idx in range(6, num_rows_to_process):
            Zij = df.iloc[j_idx, i_idx] if pd.notna(df.iloc[j_idx, i_idx]) else "N/A"
            Mat_j = df.iloc[j_idx, 1] if pd.notna(df.iloc[j_idx, 1]) else "N/A"
            
            # Пропускаем пустые слои
            if pd.isna(df.iloc[j_idx, i_idx]):
                continue
                
            # Исправленный формат для Bottom
            output_text += f"_set Soillayer_{layer_number_counter}.Zones[{array_index}].Bottom {Zij}\n"
            output_text += f"_set Soillayer_{layer_number_counter}.Soil.Material {Mat_j}\n"
            
            layer_number_counter += 1

    # --- Добавляем все команды rename в конец ---
    if rename_commands:
        output_text += "\n" + "\n".join(rename_commands)

    return output_text

def main():
    st.set_page_config(
        page_title="3D Генератор рельефа скважин", 
        page_icon="🗻",
        layout="wide"
    )
    
    st.title("🗻 3D Генератор рельефа по данным скважин")
    st.markdown("""
    ### Загрузите Excel-файл для генерации данных 3D рельефа
    **Формат файла должен содержать:**
    - **Строка 1:** Номера скважин
    - **Строка 2:** Координаты X
    - **Строка 3:** Координаты Y  
    - **Строка 4:** Уровень грунтовых вод (WL)
    - **Строка 5:** Названия скважин
    - **Строка 6+:** Данные по слоям грунта
    """)
    
    # Загрузка файла
    uploaded_file = st.file_uploader(
        "📤 Выберите Excel файл с данными скважин", 
        type=['xlsx', 'xls'],
        help="Файл должен соответствовать указанному формату"
    )
    
    if uploaded_file is not None:
        try:
            # Чтение файла
            df = pd.read_excel(uploaded_file, header=None)
            
            # Показываем превью исходных данных
            st.subheader("📊 Предпросмотр загруженных данных")
            st.dataframe(df.head(15), height=400)
            
            # Обработка данных
            with st.spinner("🔄 Генерируем данные для 3D рельефа..."):
                result_text = generate_borehole_data(df)
            
            if result_text.startswith("Ошибка"):
                st.error(result_text)
            else:
                st.success("✅ Генерация завершена успешно!")
                
                # Показываем результат
                st.subheader("📝 Сгенерированный вывод")
                
                # Создаем две колонки для лучшего отображения
                col1, col2 = st.columns([1, 1])
                
                with col1:
                    st.text_area(
                        "Результат:",
                        value=result_text,
                        height=400,
                        help="Скопируйте этот текст или скачайте файл"
                    )
                
                with col2:
                    st.info("""
                    **📋 О формате вывода:**
                    - `_borehole X Y` - координаты скважины
                    - `_set Borehole_N.Head WL` - уровень грунтовых вод
                    - `_soillayer 0` - определение слоев
                    - `_set Soillayer_N.Zones[].Top/Bottom` - границы слоев
                    - `_set Soillayer_N.Soil.Material` - материал слоя
                    - `_rename` - переименование скважин
                    """)
                
                # Подготовка файла для скачивания
                output_bytes = result_text.encode('utf-8')
                
                # Кнопка скачивания
                st.download_button(
                    label="📥 Скачать текстовый файл с данными",
                    data=output_bytes,
                    file_name="3d_terrain_data.txt",
                    mime="text/plain",
                    help="Скачайте сгенерированные данные для импорта в систему 3D моделирования"
                )
                
                # Статистика
                lines_count = len(result_text.split('\n'))
                boreholes_count = result_text.count('_borehole')
                st.info(f"📈 Сгенерировано: {lines_count} строк, {boreholes_count} скважин")
            
        except Exception as e:
            st.error(f"❌ Произошла ошибка при обработке файла: {str(e)}")
            st.info("""
            🔍 **Проверьте формат файла:**
            - Убедитесь, что данные соответствуют ожидаемой структуре
            - Проверьте, что нет пустых строк или столбцов в начале
            - Убедитесь, что файл не защищен паролем
            """)

    else:
        st.info("👆 Пожалуйста, загрузите Excel-файл для генерации 3D рельефа")

if __name__ == "__main__":
    main()