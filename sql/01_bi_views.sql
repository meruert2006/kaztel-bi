-- =============================================================
-- 01_bi_views.sql
-- Слой BI: представления (VIEW) для Power BI и Excel.
-- Источник — хранилище KazTel DWH (проект kaztel-dwh).
--
-- Модель «звезда» для Power BI:
--   bi.dim_month       — справочник месяцев
--   bi.dim_subscriber  — абоненты с сегментами
--   bi.fact_subscriber_month — абонент × месяц: активность,
--                              начисления, оплаты, долг
-- =============================================================

CREATE SCHEMA IF NOT EXISTS bi;

-- -------------------------------------------------------------
-- 1. Справочник месяцев
-- -------------------------------------------------------------
CREATE OR REPLACE VIEW bi.dim_month AS
SELECT m::date                                   AS month,
       EXTRACT(YEAR FROM m)::int                 AS year,
       EXTRACT(QUARTER FROM m)::int              AS quarter,
       EXTRACT(MONTH FROM m)::int                AS month_num,
       (ARRAY['Январь','Февраль','Март','Апрель','Май','Июнь','Июль',
              'Август','Сентябрь','Октябрь','Ноябрь','Декабрь'])
           [EXTRACT(MONTH FROM m)::int]          AS month_name
FROM generate_series(DATE '2025-01-01', DATE '2025-12-01', INTERVAL '1 month') AS m;


-- -------------------------------------------------------------
-- 2. Абоненты с сегментами
-- -------------------------------------------------------------
CREATE OR REPLACE VIEW bi.dim_subscriber AS
SELECT p.subscriber_id,
       p.gender,
       p.age_group,
       COALESCE(p.city_name, 'Не указан')           AS city_name,
       p.tariff_name,
       p.tariff_type,
       p.monthly_fee_kzt,
       p.activation_date,
       p.status,
       p.churn_date,
       p.is_churned,
       p.tenure_months,
       p.total_paid_kzt,
       p.tickets_cnt,
       -- Ценность абонента: 4 равные группы по сумме платежей
       CASE NTILE(4) OVER (ORDER BY p.total_paid_kzt DESC)
           WHEN 1 THEN '1. Высокая'
           WHEN 2 THEN '2. Выше средней'
           WHEN 3 THEN '3. Ниже средней'
           ELSE        '4. Низкая'
       END                                           AS value_segment,
       CASE
           WHEN p.tickets_cnt = 0 THEN '0'
           WHEN p.tickets_cnt = 1 THEN '1'
           WHEN p.tickets_cnt <= 3 THEN '2–3'
           ELSE '4+'
       END                                           AS tickets_group,
       -- Зона риска: активный абонент, у которого трафик
       -- в последнем месяце упал больше чем вдвое от среднего
       CASE
           WHEN p.status = 'active'
            AND p.last_month_data_mb < 0.5 * p.avg_data_mb THEN 'В зоне риска'
           WHEN p.status = 'active' THEN 'Стабильный'
           ELSE 'Ушёл'
       END                                           AS risk_status
FROM mart.subscriber_profile p;


-- -------------------------------------------------------------
-- 3. Абонент × месяц: активность, начисления, оплаты, долг
--
-- Начисление (charged) — абонплата за каждый месяц, когда абонент активен.
-- Баланс — нарастающий итог (оплачено − начислено) с начала 2025 года.
-- Долг (debt) — отрицательный баланс на конец месяца.
-- -------------------------------------------------------------
CREATE OR REPLACE VIEW bi.fact_subscriber_month AS
WITH active_months AS (
    SELECT s.subscriber_id,
           m.month,
           t.monthly_fee_kzt,
           (date_trunc('month', s.activation_date) = m.month)::int AS is_new,
           (date_trunc('month', s.churn_date) = m.month)::int      AS is_churned
    FROM dwh.dim_subscriber s
    JOIN dwh.dim_tariff t ON t.tariff_id = s.tariff_id
    JOIN bi.dim_month m
      ON s.activation_date < m.month + INTERVAL '1 month'
     AND (s.churn_date IS NULL OR s.churn_date >= m.month)
),
paid AS (
    SELECT subscriber_id,
           date_trunc('month', payment_date)::date AS month,
           SUM(amount_kzt)                         AS paid_kzt
    FROM dwh.fact_payments
    GROUP BY 1, 2
),
balance AS (
    SELECT a.subscriber_id,
           a.month,
           a.is_new,
           a.is_churned,
           a.monthly_fee_kzt                      AS charged_kzt,
           COALESCE(p.paid_kzt, 0)                AS paid_kzt,
           SUM(COALESCE(p.paid_kzt, 0) - a.monthly_fee_kzt)
               OVER (PARTITION BY a.subscriber_id ORDER BY a.month) AS balance_kzt
    FROM active_months a
    LEFT JOIN paid p ON p.subscriber_id = a.subscriber_id AND p.month = a.month
)
SELECT subscriber_id,
       month,
       1                                AS is_active,
       is_new,
       is_churned,
       charged_kzt,
       paid_kzt,
       balance_kzt,
       GREATEST(-balance_kzt, 0)        AS debt_kzt,
       (balance_kzt < 0)::int           AS has_debt
FROM balance;
