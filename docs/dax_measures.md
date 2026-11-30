# Меры DAX для дашборда KazTel

Таблицы в модели Power BI (переименованы после загрузки):

| Имя в Power BI | Представление в PostgreSQL | Что хранит |
|---|---|---|
| `DimMonth` | `bi.dim_month` | Месяцы 2025 года |
| `DimSubscriber` | `bi.dim_subscriber` | Абоненты и их сегменты |
| `FactMonth` | `bi.fact_subscriber_month` | Абонент × месяц: активность, оплаты, долг |

Связи: `FactMonth[subscriber_id]` → `DimSubscriber[subscriber_id]`,
`FactMonth[month]` → `DimMonth[month]` (многие к одному).

Все меры создаются в таблице `FactMonth`.

---

## Абоненты

```dax
Активные абоненты =
CALCULATE ( SUM ( FactMonth[is_active] ), LASTDATE ( DimMonth[month] ) )
```
Сколько абонентов было активно в последнем выбранном месяце.

```dax
Новые абоненты = SUM ( FactMonth[is_new] )
```

```dax
Ушедшие абоненты = SUM ( FactMonth[is_churned] )
```

```dax
Отток % =
DIVIDE ( [Ушедшие абоненты], SUM ( FactMonth[is_active] ) )
```
Доля ушедших от активных. Если выбрано несколько месяцев, это средний
месячный отток. Формат: процент.

## Деньги

```dax
Выручка = SUM ( FactMonth[paid_kzt] )
```

```dax
ARPU =
DIVIDE ( [Выручка], SUM ( FactMonth[is_active] ) )
```
Средний доход с одного абонента в месяц.

```dax
Выручка прошлого месяца =
CALCULATE (
    [Выручка],
    FILTER (
        ALL ( DimMonth ),
        DimMonth[month_num] = MAX ( DimMonth[month_num] ) - 1
    )
)
```

```dax
Выручка к прошлому месяцу % =
DIVIDE ( [Выручка] - [Выручка прошлого месяца], [Выручка прошлого месяца] )
```

## Задолженность

```dax
Задолженность =
CALCULATE ( SUM ( FactMonth[debt_kzt] ), LASTDATE ( DimMonth[month] ) )
```
Сумма долга абонентов на конец последнего выбранного месяца.

```dax
Должники =
CALCULATE ( SUM ( FactMonth[has_debt] ), LASTDATE ( DimMonth[month] ) )
```

```dax
Доля должников % =
DIVIDE ( [Должники], [Активные абоненты] )
```

---

**Если Power BI ругается на запятые:** в русской версии разделителем
может быть точка с запятой. Тогда замени `,` на `;` или включи
*Файл → Параметры → Региональные параметры → Разделители DAX: рекомендуемые*.
