#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Создание красочной презентации для SAMO N=1
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

def add_gradient_background(slide, colors):
    """Создает фон для слайда"""
    # Заполняем фон прямоугольником с цветом
    left = top = Inches(0)
    width = Inches(13.333)
    height = Inches(7.5)
    
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = colors[0]
    shape.line.fill.background()
    return shape

def add_title_slide(prs, title, subtitle):
    """Добавляет титульный слайд"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # Blank layout
    
    # Градиентный фон (темно-синий к фиолетовому)
    bg = add_gradient_background(slide, [RGBColor(25, 25, 75), RGBColor(75, 25, 100)])
    
    # Заголовок
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(2.5), Inches(9), Inches(2))
    title_frame = title_box.text_frame
    title_para = title_frame.paragraphs[0]
    title_para.text = title
    title_para.font.size = Pt(44)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)
    title_para.alignment = PP_ALIGN.CENTER
    
    # Подзаголовок
    sub_box = slide.shapes.add_textbox(Inches(0.5), Inches(4.2), Inches(9), Inches(1.5))
    sub_frame = sub_box.text_frame
    sub_para = sub_frame.paragraphs[0]
    sub_para.text = subtitle
    sub_para.font.size = Pt(24)
    sub_para.font.color.rgb = RGBColor(200, 200, 255)
    sub_para.alignment = PP_ALIGN.CENTER
    
    # Декоративный элемент
    circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(8), Inches(0.5), Inches(1.5), Inches(1.5))
    circle.fill.solid()
    circle.fill.fore_color.rgb = RGBColor(255, 100, 150)
    circle.line.fill.background()
    
    circle2 = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.5), Inches(6), Inches(1), Inches(1))
    circle2.fill.solid()
    circle2.fill.fore_color.rgb = RGBColor(100, 200, 255)
    circle2.line.fill.background()

def add_content_slide(prs, title, content_points, slide_number=None, accent_color=RGBColor(255, 100, 150)):
    """Добавляет слайд с контентом"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # Blank layout
    
    # Светлый фон
    bg = add_gradient_background(slide, [RGBColor(245, 245, 255), RGBColor(230, 240, 255)])
    
    # Заголовок
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(9), Inches(1))
    title_frame = title_box.text_frame
    title_para = title_frame.paragraphs[0]
    title_para.text = title
    title_para.font.size = Pt(32)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(25, 25, 75)
    
    # Линия под заголовком
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5), Inches(1.1), Inches(2), Inches(0.05))
    line.fill.solid()
    line.fill.fore_color.rgb = accent_color
    line.line.fill.background()
    
    # Контент
    content_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.4), Inches(9), Inches(5))
    content_frame = content_box.text_frame
    content_frame.word_wrap = True
    
    for i, point in enumerate(content_points):
        if i == 0:
            para = content_frame.paragraphs[0]
        else:
            para = content_frame.add_paragraph()
        
        para.text = "• " + point
        para.font.size = Pt(20)
        para.font.color.rgb = RGBColor(50, 50, 80)
        para.space_after = Pt(14)
        para.line_spacing = 1.4
    
    # Номер слайда
    if slide_number:
        num_box = slide.shapes.add_textbox(Inches(9), Inches(6.8), Inches(0.5), Inches(0.3))
        num_frame = num_box.text_frame
        num_para = num_frame.paragraphs[0]
        num_para.text = str(slide_number)
        num_para.font.size = Pt(14)
        num_para.font.color.rgb = RGBColor(150, 150, 180)
        num_para.alignment = PP_ALIGN.RIGHT
    
    # Декоративные элементы
    triangle = slide.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE, Inches(8.5), Inches(0.3), Inches(0.8), Inches(0.8))
    triangle.fill.solid()
    triangle.fill.fore_color.rgb = accent_color
    triangle.line.fill.background()
    triangle.rotation = 45

def add_quote_slide(prs, quote, author=""):
    """Добавляет слайд с цитатой"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    
    # Яркий фон
    bg = add_gradient_background(slide, [RGBColor(75, 25, 100), RGBColor(255, 100, 150)])
    
    # Кавычки
    quote_box = slide.shapes.add_textbox(Inches(1), Inches(1.5), Inches(8), Inches(4))
    quote_frame = quote_box.text_frame
    quote_frame.word_wrap = True
    
    para = quote_frame.paragraphs[0]
    para.text = '"' + quote + '"'
    para.font.size = Pt(28)
    para.font.color.rgb = RGBColor(255, 255, 255)
    para.alignment = PP_ALIGN.CENTER
    para.line_spacing = 1.5
    
    if author:
        auth_para = quote_frame.add_paragraph()
        auth_para.text = "\n— " + author
        auth_para.font.size = Pt(18)
        auth_para.font.color.rgb = RGBColor(200, 200, 255)
        auth_para.alignment = PP_ALIGN.CENTER
    
    # Декор
    circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.2), Inches(5.5), Inches(1.2), Inches(1.2))
    circle.fill.solid()
    circle.fill.fore_color.rgb = RGBColor(100, 200, 255)
    circle.line.fill.background()
    circle.transparency = 0.3

def main():
    prs = Presentation()
    
    # Установка размера слайда 16:9
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    # Слайд 1: Титульный
    add_title_slide(prs, "SAMO: Метод N=1", "Персонализированный подход к вашему здоровью")
    
    # Слайд 2: Проблема
    add_content_slide(prs, "Знакомая ситуация?", [
        "Усталость после обеда становится нормой",
        "Вздутие мешает спать по ночам",
        "Выходные не возвращают сил",
        "Убрали кофеин, пьёте воду, ложитесь раньше — но симптомы возвращаются",
        "Проблема не в вашей дисциплине!",
        "Усреднённые рекомендации не учитывают вашу биохимию"
    ], 1, RGBColor(255, 100, 100))
    
    # Слайд 3: Научное объяснение
    add_content_slide(prs, "Почему это происходит?", [
        "Печень выводит стимуляторы за разное время у разных людей",
        "Желудок по-разному реагирует на одну и ту же крупу в зависимости от часа",
        "Гадать методом проб и ошибок — дорого и неэффективно",
        "Каждый организм уникален и требует индивидуального подхода"
    ], 2, RGBColor(100, 150, 255))
    
    # Слайд 4: Решение
    add_content_slide(prs, "Метод N=1 от SAMO", [
        "Работаем с одним человеком — с ВАМИ",
        "N=1: протокол, где выборка равна единице",
        "Никаких усреднённых норм для всех",
        "Только ваши цифры, ваш ритм, ваша реакция",
        "Индивидуальный анализ реакции на пищу, нагрузку и стресс"
    ], 3, RGBColor(100, 200, 150))
    
    # Слайд 5: Цитата
    add_quote_slide(prs, "Никаких норм для всех. Только ваши цифры, ваш ритм, ваша реакция.", "SAMO")
    
    # Слайд 6: Этап 1
    add_content_slide(prs, "Неделя 1: Сбор данных", [
        "Ведём подробный дневник наблюдений",
        "Фиксируем: время приёмов пищи и состав порций",
        "Отмечаем: часы отбоя и подъёма",
        "Замеряем: уровень энергии в 14:00 и 18:00",
        "Записываем: тяжесть, тревожность, дискомфорт",
        "Рацион НЕ меняем — только фиксируем факты"
    ], 4, RGBColor(255, 150, 100))
    
    # Слайд 7: Этап 2
    add_content_slide(prs, "День 7: Анализ паттернов", [
        "Изучаем собранную таблицу данных",
        "Ищем причинно-следственные связи:",
        "→ Тяжёлый обед в 13:30 → туман в голове к 16:00",
        "→ Молочный десерт после 19:00 → засыпание сдвигается на 40 минут",
        "→ Утренняя прогулка → вечерняя раздражительность снижается на 60%",
        "Находим ваши личные триггеры дискомфорта"
    ], 5, RGBColor(150, 100, 255))
    
    # Слайд 8: Этап 3
    add_content_slide(prs, "Неделя 2+: Тестирование", [
        "Меняем ОДИН параметр за раз",
        "Не «садимся на систему питания»",
        "А конкретно: «переносим ужин на 18:30 и убираем сливочный сыр»",
        "Тестируем изменение → смотрим на отклик организма",
        "Повторяем цикл, пока дискомфорт не исчезнет",
        "Постепенно находим оптимальный режим"
    ], 6, RGBColor(255, 200, 100))
    
    # Слайд 9: Инсайты
    add_content_slide(prs, "Что мы обнаруживаем?", [
        "Пищеварение реагирует на ИНТЕРВАЛЫ, а не только на состав пищи",
        "Сон ломается от вечернего кортизола, а не от экранов",
        "Энергия падает не от лени, а от скрытых скачков глюкозы",
        "Настроение зависит от связки: «время ужина — качество глубокой фазы сна»",
        "Меняем одно — подтягивается остальное"
    ], 7, RGBColor(100, 255, 200))
    
    # Слайд 10: Границы метода
    add_content_slide(prs, "Важные границы метода", [
        "✓ Врачи лечат болезни | SAMO настраивает быт",
        "✓ Диагнозы не ставим",
        "✓ Назначения гастроэнтеролога/эндокринолога не отменяем",
        "✓ Острые состояния не берём",
        "✓ Работаем в поле профилактики и восстановления после выгорания",
        "✓ Данные показывают красные флаги → направляем к специалисту",
        "Честность в приоритете"
    ], 8, RGBColor(255, 100, 200))
    
    # Слайд 11: Цитата
    add_quote_slide(prs, "Цифры не врут. Они просто ждут, когда их соберут в систему.")
    
    # Слайд 12: Призыв к действию
    add_content_slide(prs, "Начните прямо сейчас", [
        "Приходите с дневником за неделю",
        "Разберём ваши индивидуальные паттерны",
        "Получите чёткий план на следующие 7 дней",
        "Без догм и универсальных запретов",
        "Только то, что работает с ВАШЕЙ нервной системой",
        "Только то, что совместимо с ВАШИМ обменом веществ",
        "Прямо здесь и сейчас"
    ], 9, RGBColor(100, 150, 255))
    
    # Слайд 13: Финальный
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = add_gradient_background(slide, [RGBColor(25, 25, 75), RGBColor(75, 25, 100)])
    
    # Текст
    text_box = slide.shapes.add_textbox(Inches(0.5), Inches(2.5), Inches(9), Inches(2))
    text_frame = text_box.text_frame
    para = text_frame.paragraphs[0]
    para.text = "SAMO: Ваш персональный путь к энергии"
    para.font.size = Pt(36)
    para.font.bold = True
    para.font.color.rgb = RGBColor(255, 255, 255)
    para.alignment = PP_ALIGN.CENTER
    
    # Декор
    for i in range(5):
        circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, 
                                        Inches(1 + i*2), Inches(5.5), 
                                        Inches(0.8), Inches(0.8))
        circle.fill.solid()
        circle.fill.fore_color.rgb = RGBColor(255, 100, 150)
        circle.line.fill.background()
        circle.transparency = 0.2 + i*0.1
    
    # Сохранение
    output_file = "/workspace/SAMO_Presentation.pptx"
    prs.save(output_file)
    print(f"Презентация успешно создана: {output_file}")
    print(f"Количество слайдов: {len(prs.slides)}")

if __name__ == "__main__":
    main()
