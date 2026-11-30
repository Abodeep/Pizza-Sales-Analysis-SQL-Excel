select * from pizza_sales
-- ** KPI's **

-- Total Revenue
select sum(total_price) Total_Revenue
from pizza_sales

-- Average Order Value
select round((sum(total_price) / COUNT(distinct order_id)), 2) Avg_Order_Value
from pizza_sales

-- Total Pizza Sold
select sum(quantity) Total_Pizza_Sold
from pizza_sales

-- Total Orders
select count(distinct order_id) Total_Orders
from pizza_sales

-- Average Pizza Per Orders
select 
	cast(cast(sum(quantity) as decimal(10, 2)) /
	cast(count(distinct order_id) as decimal(10, 2)) as decimal(10, 2)) Avg_Pizza_Per_Orders
from pizza_sales

-- Daily Trend For Total Orders
select 
	DATENAME(DW, order_date) Order_Day, 
	COUNT(distinct order_id) Total_Orders
from pizza_sales
group by DATENAME(DW, order_date)

-- Hourly Trend For Total Orders
select
	DATEPART(HOUR, order_time) Order_Hour,
	COUNT(distinct order_id) Total_Orders
from pizza_sales
group by DATEPART(HOUR, order_time)
order by DATEPART(HOUR, order_time)

-- Percentage Of Sales By Category
select 
	pizza_category,
	cast(SUM(total_price) as decimal(10, 2)) Total_Sales,
	cast(SUM(total_price) * 100 / (select SUM(total_price) from pizza_sales) as decimal(10, 2)) PCT
from pizza_sales
group by pizza_category

-- Percentage Of Sales By Pizza Size
select 
	pizza_size,
	cast(sum(total_price) as decimal(10, 2)) Total_Sales,
	cast(sum(total_price) * 100 / (select sum(total_price) from pizza_sales) as decimal(10, 2)) PCT
from pizza_sales
group by pizza_size
order by PCT desc

-- Total Pizzas Sold BY Category
select 
	pizza_category,
	sum(quantity) Total_Pizza_Sold
from pizza_sales
group by pizza_category
order by Total_Pizza_Sold desc

-- Top 5 Best Seller By Total Sold
select top 5 
	pizza_name,
	sum(quantity) Total_Pizza_Sold
from pizza_sales
group by pizza_name
order by Total_Pizza_Sold desc

-- Top 5 Worst Seller By Total Sold
select
	top 5 pizza_name,
	sum(quantity) Total_Pizza_Sold
from pizza_sales
where MONTH(order_date) = 12
group by pizza_name
order by Total_Pizza_Sold