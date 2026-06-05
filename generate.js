const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  HeadingLevel, AlignmentType, BorderStyle, WidthType, ShadingType,
  LevelFormat, PageNumber, Header, Footer, TabStopType, TabStopPosition
} = require('docx');
const fs = require('fs');

const border = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
const borders = { top: border, bottom: border, left: border, right: border };
const headerBorder = { style: BorderStyle.SINGLE, size: 1, color: "2E75B6" };
const headerBorders = { top: headerBorder, bottom: headerBorder, left: headerBorder, right: headerBorder };

function h1(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    children: [new TextRun({ text, bold: true, size: 28, font: "Arial", color: "1F4E79" })],
    spacing: { before: 360, after: 160 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: "2E75B6", space: 4 } }
  });
}

function h2(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    children: [new TextRun({ text, bold: true, size: 24, font: "Arial", color: "2E75B6" })],
    spacing: { before: 280, after: 120 }
  });
}

function h3(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_3,
    children: [new TextRun({ text, bold: true, size: 22, font: "Arial", color: "375A7F" })],
    spacing: { before: 200, after: 80 }
  });
}

function p(text, opts = {}) {
  return new Paragraph({
    children: [new TextRun({ text, size: 22, font: "Arial", ...opts })],
    spacing: { before: 60, after: 60 },
    ...(opts.indent ? { indent: { left: 720 } } : {})
  });
}

function bullet(text, level = 0) {
  return new Paragraph({
    numbering: { reference: "bullets", level },
    children: [new TextRun({ text, size: 22, font: "Arial" })],
    spacing: { before: 40, after: 40 }
  });
}

function numbered(text, level = 0) {
  return new Paragraph({
    numbering: { reference: "numbers", level },
    children: [new TextRun({ text, size: 22, font: "Arial" })],
    spacing: { before: 60, after: 60 }
  });
}

function emptyLine() {
  return new Paragraph({ children: [new TextRun("")], spacing: { before: 0, after: 0 } });
}

function coloredPara(label, text, color = "C00000") {
  return new Paragraph({
    children: [
      new TextRun({ text: label + " ", bold: true, size: 22, font: "Arial", color }),
      new TextRun({ text, size: 22, font: "Arial" })
    ],
    spacing: { before: 60, after: 60 }
  });
}

function makeTable(headers, rows, colWidths) {
  const totalW = colWidths.reduce((a, b) => a + b, 0);
  return new Table({
    width: { size: totalW, type: WidthType.DXA },
    columnWidths: colWidths,
    rows: [
      new TableRow({
        tableHeader: true,
        children: headers.map((h, i) => new TableCell({
          borders: headerBorders,
          width: { size: colWidths[i], type: WidthType.DXA },
          shading: { fill: "1F4E79", type: ShadingType.CLEAR },
          margins: { top: 80, bottom: 80, left: 120, right: 120 },
          children: [new Paragraph({
            children: [new TextRun({ text: h, bold: true, size: 20, font: "Arial", color: "FFFFFF" })]
          })]
        }))
      }),
      ...rows.map((row, ri) => new TableRow({
        children: row.map((cell, i) => new TableCell({
          borders,
          width: { size: colWidths[i], type: WidthType.DXA },
          shading: { fill: ri % 2 === 0 ? "EBF3FB" : "FFFFFF", type: ShadingType.CLEAR },
          margins: { top: 80, bottom: 80, left: 120, right: 120 },
          children: [new Paragraph({
            children: [new TextRun({ text: cell, size: 20, font: "Arial" })]
          })]
        }))
      }))
    ]
  });
}

function codeBlock(text) {
  return new Paragraph({
    children: [new TextRun({ text, size: 18, font: "Courier New", color: "1F4E79" })],
    shading: { fill: "F2F2F2", type: ShadingType.CLEAR },
    spacing: { before: 40, after: 40 },
    indent: { left: 360 },
    border: {
      left: { style: BorderStyle.SINGLE, size: 6, color: "2E75B6", space: 4 }
    }
  });
}

const doc = new Document({
  numbering: {
    config: [
      {
        reference: "bullets",
        levels: [
          { level: 0, format: LevelFormat.BULLET, text: "\u2022", alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: 720, hanging: 360 } } } },
          { level: 1, format: LevelFormat.BULLET, text: "\u25E6", alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: 1080, hanging: 360 } } } }
        ]
      },
      {
        reference: "numbers",
        levels: [
          { level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: 720, hanging: 360 } } } }
        ]
      }
    ]
  },
  styles: {
    default: { document: { run: { font: "Arial", size: 22 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 28, bold: true, font: "Arial", color: "1F4E79" },
        paragraph: { spacing: { before: 360, after: 160 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 24, bold: true, font: "Arial", color: "2E75B6" },
        paragraph: { spacing: { before: 280, after: 120 }, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 22, bold: true, font: "Arial", color: "375A7F" },
        paragraph: { spacing: { before: 200, after: 80 }, outlineLevel: 2 } }
    ]
  },
  sections: [{
    properties: {
      page: {
        size: { width: 11906, height: 16838 },
        margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }
      }
    },
    headers: {
      default: new Header({
        children: [
          new Paragraph({
            children: [
              new TextRun({ text: "Тестовое задание — Системный аналитик | Интернет-магазин «Петрушка Зеленая»", size: 18, font: "Arial", color: "888888" })
            ],
            border: { bottom: { style: BorderStyle.SINGLE, size: 2, color: "CCCCCC", space: 4 } }
          })
        ]
      })
    },
    footers: {
      default: new Footer({
        children: [
          new Paragraph({
            children: [
              new TextRun({ text: "Стр. ", size: 18, font: "Arial", color: "888888" }),
              new TextRun({ children: [PageNumber.CURRENT], size: 18, font: "Arial", color: "888888" }),
              new TextRun({ text: " / ", size: 18, font: "Arial", color: "888888" }),
              new TextRun({ children: [PageNumber.TOTAL_PAGES], size: 18, font: "Arial", color: "888888" }),
            ],
            alignment: AlignmentType.RIGHT,
            border: { top: { style: BorderStyle.SINGLE, size: 2, color: "CCCCCC", space: 4 } }
          })
        ]
      })
    },
    children: [

      // TITLE
      new Paragraph({
        children: [new TextRun({ text: "Тестовое задание", bold: true, size: 52, font: "Arial", color: "1F4E79" })],
        alignment: AlignmentType.CENTER,
        spacing: { before: 480, after: 120 }
      }),
      new Paragraph({
        children: [new TextRun({ text: "Системный аналитик | Интернет-магазин «Петрушка Зеленая»", size: 26, font: "Arial", color: "2E75B6" })],
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 480 }
      }),

      // ─── ЗАДАНИЕ 1 ───
      h1("Задание 1: Анализ требований"),

      h2("1.1 Найденные противоречия и недочёты"),

      p("Ниже приведён анализ каждого проблемного пункта ТЗ."),
      emptyLine(),

      makeTable(
        ["№ пункта", "Проблема", "Тип"],
        [
          ["П.1 + П.2", "Противоречие: п.1 ограничивает добавление до 10 единиц, а п.2 говорит «изменить не менее, чем до 1». Не указан максимум при изменении — пользователь может изменить количество до 1000.", "Противоречие"],
          ["П.2 + П.9", "П.2 говорит, что минимум при изменении = 1, а п.9 — что при уменьшении до 0 товар удаляется. Это взаимоисключающие правила. Что происходит при вводе 0?", "Противоречие"],
          ["П.3 + П.4", "Лимиты конкурируют: 5 товаров × 10 единиц = 50, но п.4 ограничивает суммарно до 20. Неясно, что проверяется первым и какое сообщение показывать.", "Неполнота"],
          ["П.5", "«Товары в корзине могут быть разные» — очевидное утверждение, не несёт ограничений и ценности. Дублирует смысл п.3.", "Избыточность"],
          ["П.7 + П.13", "Прямое противоречие: п.7 фиксирует цену в момент добавления, п.13 требует автоматически обновить цену у всех. Нельзя выполнить оба правила одновременно.", "Противоречие"],
          ["П.10 + П.11", "П.10 допускает рекламу в корзине, но не определяет её поведение. П.11 задаёт расписание (будние дни, утро/вечер) без определения «утро» и «вечер» в часах.", "Неполнота"],
          ["П.11", "Пропущен п.12 в нумерации (после п.11 идёт п.13). Техническая ошибка оформления документа.", "Оформление"],
          ["П.6", "Единое сообщение «Лимит корзины превышен» для всех случаев: лимит по числу товаров (5), по количеству единиц (10/20). Пользователь не понимает, что именно превышено.", "Неполнота"],
          ["П.8", "Не указано, как рассчитывается «общая стоимость позиции» при разных ценах и как это соотносится с п.7 и п.13.", "Неполнота"]
        ],
        [900, 5800, 1900]
      ),
      emptyLine(),

      h2("1.2 Исправленная версия ТЗ"),

      p("Ниже представлена переработанная версия раздела «Функционал корзины», устраняющая выявленные противоречия."),
      emptyLine(),

      h3("Раздел ТЗ: Функционал корзины (ред. 2)"),

      numbered("Пользователь может добавить в корзину от 1 до 10 единиц одного товара за одну операцию."),
      numbered("Пользователь может изменить количество каждого товара в корзине от 1 до 10 единиц. Для удаления товара из корзины используется отдельная кнопка «Удалить»."),
      numbered("В корзине может находиться не более 5 различных позиций (SKU)."),
      numbered("Суммарное количество всех товаров в корзине не может превышать 20 штук."),
      numbered("При попытке добавить товар или изменить количество, нарушающей лимиты, система отображает уточнённое сообщение:"),
      bullet("«Достигнут лимит позиций в корзине (максимум 5 товаров)» — при превышении п.3;", 1),
      bullet("«Достигнут лимит количества в корзине (максимум 20 штук)» — при превышении п.4;", 1),
      bullet("«Максимальное количество данного товара — 10 штук» — при превышении п.2.", 1),
      numbered("Цена товара фиксируется на момент добавления в корзину. При изменении цены в каталоге пользователь уведомляется о расхождении с предложением обновить цену или оформить заказ по зафиксированной цене. Автоматическое обновление цены без согласия пользователя не производится."),
      numbered("На странице корзины отображается: список товаров, количество каждого, цена за единицу на момент добавления, сумма по позиции (количество × цена), итоговая стоимость корзины."),
      numbered("Реклама партнёрских товаров отображается в блоке под списком корзины. Рекламный блок показывается с 07:00 до 10:00 и с 17:00 до 22:00 по московскому времени в будние дни (пн–пт). В остальное время блок скрыт."),
      emptyLine(),

      h2("1.3 Уточняющие вопросы продакт-менеджеру"),

      numbered("Что должно происходить при попытке добавить 6-й товар (уже в корзине 5)? Показываем ошибку или разрешаем заменить позицию?"),
      numbered("Что приоритетнее — лимит в 5 позиций или лимит в 20 штук? Какое ограничение проверяется первым?"),
      numbered("Какое поведение ожидается, если пользователь изменил количество уже добавленного товара до значения, превышающего текущий суммарный лимит корзины?"),
      numbered("Как технически реализуется реклама в корзине: внешний рекламный сервис (SSP/DSP), ручная настройка через CMS или статичные баннеры?"),
      numbered("Нужно ли сохранять корзину между сессиями для авторизованных пользователей? Для неавторизованных?"),
      numbered("Что происходит с корзиной, если товар снят с продажи? Оставляем позицию как «недоступную» или автоматически удаляем?"),
      numbered("При уведомлении об изменении цены (п.6 исправленного ТЗ): сколько дней хранится зафиксированная цена? Есть ли TTL у «заморозки»?"),
      numbered("Должны ли рекламные блоки быть персонализированы (на основе истории просмотров) или они единые для всех пользователей?"),
      emptyLine(),

      // ─── ЗАДАНИЕ 2 ───
      h1("Задание 2: Проектирование API"),

      h2("2.1 REST API запрос"),

      p("При переходе пользователя на экран выбора магазина-партнёра вызывается следующий запрос:"),
      emptyLine(),

      codeBlock("GET /api/v1/partner-stores"),
      codeBlock("Host: api.petrushka-green.ru"),
      codeBlock("Authorization: Bearer <access_token>"),
      codeBlock("Accept: application/json"),
      codeBlock("Accept-Language: ru"),
      codeBlock("X-App-Version: 2.4.1"),
      codeBlock("X-Platform: ios"),
      emptyLine(),

      p("Параметры запроса (query string, опционально):"),
      bullet("city_id — идентификатор города пользователя (для фильтрации актуальных магазинов)"),
      bullet("lat, lon — координаты для сортировки по расстоянию"),
      emptyLine(),

      h2("2.2 Пример ответа API"),

      p("HTTP 200 OK"),
      emptyLine(),

      codeBlock("{"),
      codeBlock('  "status": "success",'),
      codeBlock('  "data": {'),
      codeBlock('    "title": "Выберите магазин",'),
      codeBlock('    "stores": ['),
      codeBlock('      {'),
      codeBlock('        "id": "store_metro_001",'),
      codeBlock('        "name": "METRO",'),
      codeBlock('        "logo_url": "https://cdn.petrushka-green.ru/logos/metro.png",'),
      codeBlock('        "logo_background_color": "#003399",'),
      codeBlock('        "delivery_label": "Ближайшая доставка",'),
      codeBlock('        "delivery_time": "сегодня 21:00–23:00",'),
      codeBlock('        "delivery_highlight": false,'),
      codeBlock('        "external_url": "https://metro.petrushka-green.ru/catalog",'),
      codeBlock('        "is_available": true'),
      codeBlock('      },'),
      codeBlock('      {'),
      codeBlock('        "id": "store_auchan_001",'),
      codeBlock('        "name": "Ашан",'),
      codeBlock('        "logo_url": "https://cdn.petrushka-green.ru/logos/auchan.png",'),
      codeBlock('        "logo_background_color": "#FFFFFF",'),
      codeBlock('        "delivery_label": "Ближайшая доставка",'),
      codeBlock('        "delivery_time": "сегодня 18:00–20:00",'),
      codeBlock('        "delivery_highlight": false,'),
      codeBlock('        "external_url": "https://auchan.petrushka-green.ru/catalog",'),
      codeBlock('        "is_available": true'),
      codeBlock('      },'),
      codeBlock('      {'),
      codeBlock('        "id": "store_vkusvill_001",'),
      codeBlock('        "name": "ВкусВилл",'),
      codeBlock('        "logo_url": "https://cdn.petrushka-green.ru/logos/vkusvill.png",'),
      codeBlock('        "logo_background_color": "#FFFFFF",'),
      codeBlock('        "delivery_label": "Быстрая доставка",'),
      codeBlock('        "delivery_time": "от 20 до 60 минут",'),
      codeBlock('        "delivery_highlight": true,'),
      codeBlock('        "external_url": "https://vkusvill.petrushka-green.ru/catalog",'),
      codeBlock('        "is_available": true'),
      codeBlock('      },'),
      codeBlock('      {'),
      codeBlock('        "id": "store_victoria_001",'),
      codeBlock('        "name": "ВИКТОРИЯ",'),
      codeBlock('        "logo_url": "https://cdn.petrushka-green.ru/logos/victoria.png",'),
      codeBlock('        "logo_background_color": "#B5D334",'),
      codeBlock('        "delivery_label": "Ближайшая доставка",'),
      codeBlock('        "delivery_time": "сегодня 17:00–19:00",'),
      codeBlock('        "delivery_highlight": false,'),
      codeBlock('        "external_url": "https://victoria.petrushka-green.ru/catalog",'),
      codeBlock('        "is_available": true'),
      codeBlock('      }'),
      codeBlock('    ]'),
      codeBlock('  }'),
      codeBlock('}'),
      emptyLine(),

      h2("2.3 Пояснение к полям ответа"),

      makeTable(
        ["Поле", "Тип", "Описание"],
        [
          ["id", "string", "Уникальный идентификатор магазина"],
          ["name", "string", "Отображаемое название магазина"],
          ["logo_url", "string (URL)", "Ссылка на логотип в CDN"],
          ["logo_background_color", "string (HEX)", "Цвет фона плашки логотипа"],
          ["delivery_label", "string", "Заголовок типа доставки"],
          ["delivery_time", "string", "Текст временного слота доставки"],
          ["delivery_highlight", "boolean", "true — текст доставки выделяется цветом (акцент)"],
          ["external_url", "string (URL)", "URL внешнего ресурса — открывается при клике на плашку"],
          ["is_available", "boolean", "false — магазин недоступен (скрыт или заблокирован)"]
        ],
        [1800, 1500, 5360]
      ),
      emptyLine(),

      h2("2.4 Обработка ошибок"),

      makeTable(
        ["HTTP-код", "Сценарий", "Тело ответа (поле error.code)"],
        [
          ["401 Unauthorized", "Невалидный или просроченный токен", "UNAUTHORIZED"],
          ["403 Forbidden", "Доступ запрещён для данного региона", "ACCESS_DENIED"],
          ["404 Not Found", "Магазины-партнёры не найдены для города", "STORES_NOT_FOUND"],
          ["500 Internal Server Error", "Ошибка на сервере", "INTERNAL_ERROR"]
        ],
        [1500, 3500, 3660]
      ),
      emptyLine(),

      // ─── ЗАДАНИЕ 3 ───
      h1("Задание 3: Архитектура Push-уведомлений"),

      h2("3.1 Описание архитектуры"),

      p("Система строится на микросервисной архитектуре. Ключевые компоненты:"),
      emptyLine(),

      bullet("Микросервисы-продюсеры — генерируют события (Order Service, Cart Service, Marketing Service и др.)"),
      bullet("Message Broker (Apache Kafka) — обеспечивает надёжную асинхронную передачу событий"),
      bullet("Notification Service — подписывается на топики Kafka, маршрутизирует и формирует пуш-сообщения"),
      bullet("Push Gateway — интегрируется с платформенными провайдерами (FCM для Android, APNs для iOS)"),
      bullet("Device Token Service — хранит и обновляет токены устройств пользователей"),
      bullet("Template Service — управляет шаблонами уведомлений и персонализацией"),
      emptyLine(),

      h2("3.2 Типы уведомлений и источники"),

      makeTable(
        ["Тип пуша", "Источник события", "Топик Kafka", "Приоритет"],
        [
          ["Товар долго в корзине", "Cart Service", "cart.abandoned", "Medium"],
          ["Заказ отменён", "Order Service", "order.cancelled", "High"],
          ["Заказ доставлен", "Order Service", "order.delivered", "High"],
          ["Изменение статуса заказа", "Order Service", "order.status_changed", "High"],
          ["Рекламная рассылка", "Marketing Service", "marketing.promo", "Low"],
          ["Изменение цены товара из вишлиста", "Catalog Service", "catalog.price_changed", "Medium"]
        ],
        [2400, 2200, 2200, 1360]
      ),
      emptyLine(),

      h2("3.3 Схема потока данных"),

      p("Полная архитектурная схема системы PUSH-уведомлений представлена ниже:"),
      emptyLine(),

      makeTable(
        ["Шаг", "Компонент", "Действие"],
        [
          ["1", "Микросервис (Cart / Order / Marketing)", "Генерирует событие и публикует его в соответствующий топик Kafka"],
          ["2", "Apache Kafka", "Хранит событие, обеспечивает at-least-once доставку, масштабирование через партиции"],
          ["3", "Notification Service (Consumer)", "Читает событие из Kafka, применяет бизнес-правила (расписание, фильтры), запрашивает токен устройства из Device Token Service"],
          ["4", "Template Service", "Подбирает шаблон уведомления, персонализирует текст (имя, сумма, название товара)"],
          ["5", "Push Gateway", "Передаёт готовое уведомление в FCM (Android) или APNs (iOS) с учётом приоритета"],
          ["6", "FCM / APNs", "Доставляет пуш на устройство конечного пользователя"],
          ["7", "Analytics / Dead Letter Queue", "Результат доставки (успех / ошибка) логируется; недоставленные сообщения уходят в DLQ для повторной обработки"]
        ],
        [540, 2100, 5520]
      ),
      emptyLine(),

      h2("3.4 Ключевые архитектурные решения"),

      h3("Почему Kafka, а не RabbitMQ?"),
      bullet("Высокая пропускная способность при массовых рекламных рассылках (тысячи сообщений/сек)"),
      bullet("Хранение событий с возможностью переигрывания (replay) при сбоях Notification Service"),
      bullet("Гарантия порядка доставки событий в рамках одной партиции (важно для статусов заказа)"),
      emptyLine(),

      h3("Гарантии доставки"),
      bullet("At-least-once delivery через Kafka + идемпотентные операции в Notification Service"),
      bullet("Dead Letter Queue для событий, которые не удалось обработать после N попыток"),
      bullet("Callback от FCM/APNs обрабатывается асинхронно; невалидные токены автоматически удаляются из Device Token Service"),
      emptyLine(),

      h3("Масштабирование"),
      bullet("Notification Service горизонтально масштабируется через consumer groups в Kafka"),
      bullet("Push Gateway может быть реализован как отдельный микросервис или использован готовый провайдер (Firebase, OneSignal)"),
      emptyLine(),

      h3("Персонализация и расписание (маркетинговые пуши)"),
      bullet("Marketing Service публикует событие в Kafka только после прохождения планировщика (scheduler)"),
      bullet("Notification Service проверяет timezone пользователя перед отправкой, чтобы избежать ночных пушей"),
      bullet("Пользователь может управлять подпиской на типы уведомлений через настройки приложения"),
      emptyLine(),

    ]
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("/mnt/user-data/outputs/petrushka_green_test_assignment.docx", buffer);
  console.log("Done!");
});