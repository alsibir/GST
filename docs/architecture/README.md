# Архитектура шаблона ГСТ 7.11.4

Шаблон выполняется в настольном Word. Пользователь вызывает команды через ленту, сочетания клавиш и диалоговые формы. VBA-процедуры работают с активным документом и его выделением. Для части операций требуются поставляемые с шаблоном файлы BWT.

## Компоненты и зависимости

![Точки входа, группы модулей VBA и объекты данных](components.svg)

[Исходник PlantUML](components.puml)

Стрелка показывает направление вызова или обращения к данным. Прикладные блоки объединяют модули по назначению. На схеме показаны основные маршруты выполнения команд. Из 56 компонентов VBA 45 являются стандартными модулями, девять — формами, один — классом MouseOverControl, один — модулем документа ThisDocument. У ThisDocument в данной версии отсутствуют обработчики событий.

| Что требуется изменить | Где искать реализацию |
|---|---|
| Подпись кнопки или привязку команды | [XML ленты](../../src/package/customUI/customUI.xml). Действие определяется атрибутом onAction. |
| Действие по нажатию кнопки | [modBwtMain](../../src/vba/modules/modBwtMain.bas). Два обработчика выбирают команду по control.ID. |
| Видимость группы или состояние флажка | [modBwtXML](../../src/vba/modules/modBwtXML.bas). В основной ленте 151 назначение onAction ведёт в modBwtMain, ещё восемь — в обработчик флажков modBwtXML. |
| Команду клавиатуры | [mod___BwtHotkeyMacros](../../src/vba/modules/mod___BwtHotkeyMacros.bas). В частности, команды заголовков вызывают FormatHeading напрямую. |
| Настройки документа и действия диалогов | [modBwtOptions](../../src/vba/modules/modBwtOptions.bas) и [формы](../../src/vba/forms). Для хранения настроек используются переменные Word. |
| Стиль или уровень нумерации | [Применение стилей](../../src/vba/modules/modBwt_C_ApplyStyles.bas), [нумерация заголовков](../../src/vba/modules/modBwt_D_ListNumHeadings.bas), [нумерация списков](../../src/vba/modules/modBwt_D_ListNumLists.bas). |
| Подпись, перекрёстную ссылку или преобразование полей в текст | [Подписи](../../src/vba/modules/modBwt_A_Caption.bas), [ссылки](../../src/vba/modules/modBwt_B_Ref.bas), [преобразование полей](../../src/vba/modules/modBwt_G_TransformFields.bas). |
| Рамку, колонтитул или реквизит | [Стандартные блоки и формы листов](../../src/vba/modules/mod___BwtStructureShapes.bas), [перенос геометрии из Visio](../../src/vba/modules/mod___BwtFrameDrawer.bas), [свойства документа](../../src/vba/modules/Module_Change_Properties.bas). |
| Обработку текста по файлам замен | [modBwtReplace](../../src/vba/modules/modBwtReplace.bas). ExecuteReplace получает номер базы, читает правила и обрабатывает выделенный текст. |
| Прокрутку элементов форм | [MouseOverControl](../../src/vba/classes/MouseOverControl.cls) отслеживает элемент под указателем, [MouseScroll](../../src/vba/modules/MouseScroll.bas) обрабатывает события колеса. |

## Пример вызова из ленты

![Открытие параметров ГСТ и импорт профиля стилей 12 пт](import-styles.svg)

[Исходник PlantUML](import-styles.puml)

На вкладке ГСТ команда настроек передаёт управление в InvokeOptionDialog. При отпущенной Shift открывается немодальная форма. Следующее действие выполняется уже по событию формы, когда пользователь выбирает профиль. Вариант LISTNUM определяет базовое имя файла. Процедура импорта перебирает четыре расположения BWT/Styles и пять расширений. Признак blnError возвращается в форму по ссылке. На диаграмме цикл показан на уровне попыток импорта. В исходнике успешный вызов CopyStylesFromTemplate повторяется до выхода из цикла. [Обработчик формы](../../src/vba/forms/frmBwtOptionDialog.vba) · [Процедура импорта](../../src/vba/modules/modBwtStylesCopyFromFile.bas)

Обе диаграммы построены статическим чтением исходников версии 7.11.4. Для повторного рендеринга из каталога диаграмм используется PlantUML с Graphviz.

~~~sh
plantuml -charset UTF-8 -tsvg -nometadata components.puml import-styles.puml
~~~
