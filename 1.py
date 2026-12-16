import pandas as pd

from pathlib import Path

# 1. 创建结果保存文件夹
output_dir = Path('项目分析结果')
output_dir.mkdir(exist_ok=True)
file_path = '电商销售经营分析_练习数据.xlsx'
orders = pd.read_excel(file_path,sheet_name="Orders")
items = pd.read_excel(file_path,sheet_name="Order_Items")
traffic = pd.read_excel(file_path,sheet_name="Traffic")
products=pd.read_excel(file_path,sheet_name='Products')
# print(orders["order_id"].isnull().sum())
# print(items["net_amount"].isnull().sum())
# print(orders["order_id"].duplicated().sum())
# print(items["order_id"].duplicated().sum())
# neg_a = (items["net_amount"] <0 ).sum()
# print(neg_a)
# 查看订单表字段
# print(orders.columns)
#
# # 查看商品明细表字段
# print(items.columns)
#
# # 查看订单状态及数量
# print(orders["status"].value_counts())
df = pd.merge(orders, items, left_on='order_id', right_on='order_id',how='inner')
# print(df.head())
# print(df.shape)

# 筛选已完成订单，并提取月份
df_com = df[df['status'] == '已完成'].copy()
print(df_com.shape)

df_com['month']=df_com['order_date'].dt.to_period('M')
# 2. 月度销售分析
monthly_sales=df_com.groupby('month')['net_amount'].sum()
print(monthly_sales)
mom_rate = monthly_sales.pct_change()
print(mom_rate)
max_month = monthly_sales.idxmax()
max_amount = monthly_sales.max()
# 提取最高销售额月份
print(f"最高销售额月份: {max_month}, 金额: {max_amount}")
# 3. 渠道经营分析
# 销售与订单统计
c_sales =df_com.groupby('channel')['net_amount'].sum()
print(c_sales)
c_orders = df_com.groupby('channel')['order_id'].nunique()
print(c_orders)
c_so = c_sales/c_orders
print(c_so)
# 构建渠道分析表
c_analysis = pd.DataFrame(
    {'销售总额': c_sales, '订单数量': c_orders, '客单价': c_so}
)
print(c_analysis)
c_analysis = c_analysis.sort_values(by='销售总额', ascending=False)
print(c_analysis)
# 销售额占比
c_ratio = (c_sales/c_sales.sum()*100)
print(c_ratio)
# print(traffic.head())
# print(traffic.info())
# 流量与转化率
c_vis = traffic.groupby('channel')['visitors'].sum()
print(c_vis)
c_v_conversion=c_orders/c_vis
print(c_v_conversion*100)
# 渠道毛利分析
channel_profit = df_com.groupby('channel').agg(
    销售额=('net_amount', 'sum'),
    商品成本=('cost_amount', 'sum')
)

print(channel_profit)
channel_profit['毛利'] = (
    channel_profit['销售额'] - channel_profit['商品成本']
)

print(channel_profit)
channel_profit['毛利率'] = (
    channel_profit['毛利'] / channel_profit['销售额']
)

print(channel_profit)
# print(products.head())
# print(products.info())
# 4. 商品与品类分析
# 合并商品信息与已完成订单明细
df_pro=pd.merge(
    products,
    df_com,
    on='product_id',
    how='inner'
)
# print(df_com.shape)
# print(df_com.head())
# print(df_pro.shape)
# print(df_pro.head())
# print(df_pro['product_name'].isnull().sum())
#商品维度分析
c_pro=df_pro.groupby('product_name').agg(
销售额总和=('net_amount', 'sum'),
商品销量=('quantity','sum'),
商品成本总和=('cost_amount','sum'),
)
# c_pro=c_pro.sort_values(by='销售额总和',ascending=False)
# c_pro_quantity=c_pro.sort_values(by='商品销量',ascending=False)
# print(c_pro.head(10))
# print(c_pro_quantity.head(10))
# c_pro['price']=c_pro['销售额总和']/c_pro['商品销量']
# print(c_pro['price'])
c_pro['商品毛利']=c_pro['销售额总和']-c_pro['商品成本总和']
c_pro['商品毛利率']=c_pro['商品毛利']/c_pro['销售额总和']
print(c_pro['商品毛利率'])
# 商品毛利 Top5
c_pro_e=c_pro.sort_values(by='商品毛利',ascending=False)
print(c_pro_e.head(5))
# 商品毛利率 Top5
c_pro_lv=c_pro.sort_values(by='商品毛利率',ascending=False)
print(c_pro_lv.head(5))
# 品类维度分析
c_pro_c=df_pro.groupby('category').agg(
    品类销售额总和=('net_amount', 'sum'),
    品类商品销量=('quantity', 'sum'),
    品类商品成本总和=('cost_amount', 'sum')
)
c_pro_c['品类毛利额']=c_pro_c['品类销售额总和']-c_pro_c['品类商品成本总和']
c_pro_c['品类毛利率']=c_pro_c['品类毛利额']/c_pro_c['品类销售额总和']
c_pro_c=c_pro_c.sort_values(by=['品类销售额总和', '品类毛利额', '品类毛利率'], ascending=[False,False,False])
print(c_pro_c)



# 2. 整理月度销售分析
monthly_result = pd.DataFrame({
    '销售额': monthly_sales,
    '环比增长率(%)': mom_rate * 100
})

monthly_result.index = monthly_result.index.astype(str)

# 3. 整理渠道经营分析
channel_result = c_analysis.copy()

channel_result['访客数'] = c_vis
channel_result['转化率(%)'] = c_v_conversion * 100
channel_result['销售额占比(%)'] = c_ratio

# 合并渠道毛利数据，避免重复添加销售额
channel_result = channel_result.join(
    channel_profit[['商品成本', '毛利', '毛利率']]
)

# 4. 整理商品分析结果
product_result = c_pro.sort_values(
    by='销售额总和',
    ascending=False
)

# 5. 整理品类分析结果
category_result = c_pro_c.copy()

# 6. 导出 Excel
excel_path = output_dir / '电商经营分析结果.xlsx'

with pd.ExcelWriter(excel_path, engine='openpyxl') as writer:

    monthly_result.to_excel(
        writer,
        sheet_name='月度销售分析'
    )

    channel_result.to_excel(
        writer,
        sheet_name='渠道经营分析'
    )

    product_result.to_excel(
        writer,
        sheet_name='商品经营分析'
    )

    category_result.to_excel(
        writer,
        sheet_name='品类经营分析'
    )

    df_pro.to_excel(
        writer,
        sheet_name='清洗后订单明细',
        index=False
    )

print('Excel分析结果导出成功！')
print('保存位置：', excel_path.resolve())

# 7. 单独导出清洗后的明细数据 CSV
csv_path = output_dir / '电商订单明细.csv'

df_pro.to_csv(
    csv_path,
    index=False,
    encoding='utf-8-sig'
)

print('CSV明细数据导出成功！')
print('保存位置：', csv_path.resolve())