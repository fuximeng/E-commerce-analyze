-- 电商销售经营分析项目：SQLite 建表与练习查询
-- 建议先通过 DB Browser for SQLite / SQLiteStudio 导入 Excel 各工作表为同名表。
-- 日期字段可按文本存储，格式建议 YYYY-MM-DD HH:MM:SS。

-- 1. 查看订单状态分布
SELECT status, COUNT(*) AS order_count
FROM Orders
GROUP BY status
ORDER BY order_count DESC;

-- 2. 查看订单月份分布
SELECT substr(order_date, 1, 7) AS month,
       COUNT(*) AS order_count
FROM Orders
GROUP BY substr(order_date, 1, 7)
ORDER BY month;

-- 3. 后续练习：只统计已完成订单的销售额
-- 提示：先关联 Orders 和 Order_Items，再按订单状态筛选。
