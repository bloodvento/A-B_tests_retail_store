# A/B-tests retail store
## Цель проекта: 
Оценить эффективность нового формата маркетинговых уведомлений (пуш-уведомления) в приложении крупной ретейл-сети, сравнить его с баннерами, выявить влияние на конверсию в покупку и средний чек, и подготовить рекомендации для оптимизации маркетинговой стратегии.


## Что сделал:
* Изучил структуру исходных данных и подготовил их к анализу.
* Очистил и объединил таблицы клиентов, заказов и регионов.
* Рассчитал агрегированные показатели по каждому клиенту и торговой точке.
* Провел статистический анализ результатов A/B-теста: сравнил конверсию и средний чек между тестовой и контрольной группами с использованием t-теста и критерия Манна-Уитни.
* Сегментировал данные по городам и торговым точкам и повторил анализ на каждом сегменте.
* Подготовил итоговую таблицу-калькулятор в Excel для оценки финансового эффекта внедрения нового формата уведомлений.

## Навыки и инструменты: 
* Python (Jupyter Notebook): работа с pandas, numpy, matplotlib/seaborn, написание функций для автоматизации анализа.
* Статистические методы: t-критерий, критерий Манна-Уитни, расчет p-value и интерпретация результатов.
* Excel: построение калькулятора с промежуточными и итоговыми расчетами, подготовка таблиц для презентации результатов.
* Работа с большими данными: объединение нескольких таблиц, очистка пропусков и аномалий, агрегация по клиентам и торговым точкам.

## Результат: 
* Подготовлена интерактивная таблица-калькулятор, демонстрирующая результаты A/B-теста на уровне торговых точек и городов.
* Рассчитан эффект внедрения пуш-уведомлений на средний чек и конверсию клиентов.
* Выявлены сегменты с положительным, отрицательным и нейтральным эффектом от нового формата уведомлений.
* Представлены рекомендации для руководства по дальнейшему внедрению нового формата уведомлений.
* Весь анализ оформлен в Jupyter Notebook и экспортирован в Excel с визуализациями и итоговыми расчетами, готовыми к презентации менеджменту.


# Jupiter Notebook:
```python
import pandas as pd
import numpy as np
import hashlib
import scipy.stats as st
import seaborn as sns
import matplotlib.pyplot as plt
import datetime as dt
from statsmodels.stats.multitest import multipletests
from scipy.stats import mannwhitneyu
```

### 1. Импорт и анализ таблиц
- Импорт данных в окружение Jupyter Notebook.
- Изучение всех трех таблиц и проверка их на наличие пустых значений.
- Исключение из таблиц всех строк, в которых есть нулловые значения. Можно также подумать об альтернативных действиях — замене нуллов на нули или на другие значения.
- Исследование количества торговых точек в каждом городе — построить группировку по количеству в каждом городе и визуализировать с помощью столбчатой диаграммы.


```python
file_path = 'Датасет update.xlsx'

df_data = pd.read_excel(file_path, sheet_name='Данные')
df_customers = pd.read_excel(file_path, sheet_name='Clients')
df_region_dict = pd.read_excel(file_path, sheet_name='Region_dict')
```


```python
# Выбираю замену нуллов на нули, пригодятся
```


```python
df_data.head()
```




<div>

<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th></th>
      <th>id_order</th>
      <th>id_client</th>
      <th>amt_payment</th>
      <th>dtime_pay</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>0</th>
      <td>100238</td>
      <td>194569.0</td>
      <td>5373.0</td>
      <td>2022-07-17 21:48:15.896</td>
    </tr>
    <tr>
      <th>1</th>
      <td>100242</td>
      <td>191056.0</td>
      <td>4151.0</td>
      <td>2022-07-07 03:09:39.699</td>
    </tr>
    <tr>
      <th>2</th>
      <td>100249</td>
      <td>200049.0</td>
      <td>5688.0</td>
      <td>2022-07-29 13:25:59.976</td>
    </tr>
    <tr>
      <th>3</th>
      <td>100258</td>
      <td>206161.0</td>
      <td>4330.0</td>
      <td>2022-08-15 22:55:02.538</td>
    </tr>
    <tr>
      <th>4</th>
      <td>100267</td>
      <td>190945.0</td>
      <td>5488.0</td>
      <td>2022-07-05 19:46:47.174</td>
    </tr>
  </tbody>
</table>
</div>




```python
df_customers.head()
```




<div>

<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th></th>
      <th>id_client</th>
      <th>dtime_ad</th>
      <th>nflag_test</th>
      <th>id_trading_point</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>0</th>
      <td>180844</td>
      <td>2022-06-08 18:38:41.414</td>
      <td>0</td>
      <td>212</td>
    </tr>
    <tr>
      <th>1</th>
      <td>193942</td>
      <td>NaT</td>
      <td>0</td>
      <td>13</td>
    </tr>
    <tr>
      <th>2</th>
      <td>226069</td>
      <td>2022-07-11 16:28:38.511</td>
      <td>1</td>
      <td>54</td>
    </tr>
    <tr>
      <th>3</th>
      <td>183981</td>
      <td>2022-06-16 12:23:59.289</td>
      <td>1</td>
      <td>991</td>
    </tr>
    <tr>
      <th>4</th>
      <td>322530</td>
      <td>2022-07-08 08:56:08.714</td>
      <td>0</td>
      <td>1015</td>
    </tr>
  </tbody>
</table>
</div>




```python
df_region_dict.head()
```




<div>

<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th></th>
      <th>id_trading_point</th>
      <th>city</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>0</th>
      <td>1</td>
      <td>Петрозаводск</td>
    </tr>
    <tr>
      <th>1</th>
      <td>2</td>
      <td>Дмитров</td>
    </tr>
    <tr>
      <th>2</th>
      <td>4</td>
      <td>Чехов</td>
    </tr>
    <tr>
      <th>3</th>
      <td>7</td>
      <td>Ростов Великий</td>
    </tr>
    <tr>
      <th>4</th>
      <td>11</td>
      <td>Владимир</td>
    </tr>
  </tbody>
</table>
</div>




```python
df_data.describe()
```




<div>

<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th></th>
      <th>id_order</th>
      <th>id_client</th>
      <th>amt_payment</th>
      <th>dtime_pay</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>count</th>
      <td>37989.000000</td>
      <td>37401.000000</td>
      <td>35845.000000</td>
      <td>35560</td>
    </tr>
    <tr>
      <th>mean</th>
      <td>197751.747085</td>
      <td>194078.460710</td>
      <td>3542.546464</td>
      <td>2022-07-15 06:05:14.001493248</td>
    </tr>
    <tr>
      <th>min</th>
      <td>100238.000000</td>
      <td>178561.000000</td>
      <td>498.000000</td>
      <td>2022-06-04 02:51:21.878000</td>
    </tr>
    <tr>
      <th>25%</th>
      <td>148504.000000</td>
      <td>186334.000000</td>
      <td>2582.000000</td>
      <td>2022-06-25 22:28:13.217499904</td>
    </tr>
    <tr>
      <th>50%</th>
      <td>197658.000000</td>
      <td>194069.000000</td>
      <td>3470.000000</td>
      <td>2022-07-15 04:35:15.531500032</td>
    </tr>
    <tr>
      <th>75%</th>
      <td>246441.000000</td>
      <td>201831.000000</td>
      <td>4389.000000</td>
      <td>2022-08-03 14:11:16.191000064</td>
    </tr>
    <tr>
      <th>max</th>
      <td>297607.000000</td>
      <td>209634.000000</td>
      <td>7633.000000</td>
      <td>2022-08-29 10:21:05.025000</td>
    </tr>
    <tr>
      <th>std</th>
      <td>56733.647764</td>
      <td>8972.581221</td>
      <td>1426.815593</td>
      <td>NaN</td>
    </tr>
  </tbody>
</table>
</div>




```python
df_data_new = df_data.dropna(subset = 'dtime_pay')
df_customers_new = df_customers.dropna()
```


```python
df_data_new.describe()
```




<div>

<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th></th>
      <th>id_order</th>
      <th>id_client</th>
      <th>amt_payment</th>
      <th>dtime_pay</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>count</th>
      <td>35560.000000</td>
      <td>35560.000000</td>
      <td>35560.000000</td>
      <td>35560</td>
    </tr>
    <tr>
      <th>mean</th>
      <td>197768.890804</td>
      <td>194089.864511</td>
      <td>3542.339623</td>
      <td>2022-07-15 06:05:14.001493248</td>
    </tr>
    <tr>
      <th>min</th>
      <td>100238.000000</td>
      <td>178561.000000</td>
      <td>498.000000</td>
      <td>2022-06-04 02:51:21.878000</td>
    </tr>
    <tr>
      <th>25%</th>
      <td>148567.000000</td>
      <td>186352.750000</td>
      <td>2581.000000</td>
      <td>2022-06-25 22:28:13.217499904</td>
    </tr>
    <tr>
      <th>50%</th>
      <td>197639.500000</td>
      <td>194074.500000</td>
      <td>3470.000000</td>
      <td>2022-07-15 04:35:15.531500032</td>
    </tr>
    <tr>
      <th>75%</th>
      <td>246340.500000</td>
      <td>201863.250000</td>
      <td>4390.000000</td>
      <td>2022-08-03 14:11:16.191000064</td>
    </tr>
    <tr>
      <th>max</th>
      <td>297607.000000</td>
      <td>209634.000000</td>
      <td>7633.000000</td>
      <td>2022-08-29 10:21:05.025000</td>
    </tr>
    <tr>
      <th>std</th>
      <td>56689.034409</td>
      <td>8973.216267</td>
      <td>1427.383578</td>
      <td>NaN</td>
    </tr>
  </tbody>
</table>
</div>




```python
df_customers_new.describe()
```




<div>

<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th></th>
      <th>id_client</th>
      <th>dtime_ad</th>
      <th>nflag_test</th>
      <th>id_trading_point</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>count</th>
      <td>55356.000000</td>
      <td>55356</td>
      <td>55356.000000</td>
      <td>55356.000000</td>
    </tr>
    <tr>
      <th>mean</th>
      <td>228125.335284</td>
      <td>2022-07-15 01:22:51.286130432</td>
      <td>0.463870</td>
      <td>1100.387546</td>
    </tr>
    <tr>
      <th>min</th>
      <td>178561.000000</td>
      <td>2022-06-03 02:47:49.183000</td>
      <td>0.000000</td>
      <td>1.000000</td>
    </tr>
    <tr>
      <th>25%</th>
      <td>192502.750000</td>
      <td>2022-06-24 23:53:54.804250112</td>
      <td>0.000000</td>
      <td>112.000000</td>
    </tr>
    <tr>
      <th>50%</th>
      <td>206464.500000</td>
      <td>2022-07-15 00:49:12.296999936</td>
      <td>0.000000</td>
      <td>516.000000</td>
    </tr>
    <tr>
      <th>75%</th>
      <td>262980.500000</td>
      <td>2022-08-03 21:31:50.369250048</td>
      <td>1.000000</td>
      <td>1101.000000</td>
    </tr>
    <tr>
      <th>max</th>
      <td>331964.000000</td>
      <td>2022-08-29 00:02:17.878000</td>
      <td>1.000000</td>
      <td>9931.000000</td>
    </tr>
    <tr>
      <th>std</th>
      <td>45314.421035</td>
      <td>NaN</td>
      <td>0.498697</td>
      <td>1644.737965</td>
    </tr>
  </tbody>
</table>
</div>




```python
df_data_new.head()
```




<div>

<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th></th>
      <th>id_order</th>
      <th>id_client</th>
      <th>amt_payment</th>
      <th>dtime_pay</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>0</th>
      <td>100238</td>
      <td>194569.0</td>
      <td>5373.0</td>
      <td>2022-07-17 21:48:15.896</td>
    </tr>
    <tr>
      <th>1</th>
      <td>100242</td>
      <td>191056.0</td>
      <td>4151.0</td>
      <td>2022-07-07 03:09:39.699</td>
    </tr>
    <tr>
      <th>2</th>
      <td>100249</td>
      <td>200049.0</td>
      <td>5688.0</td>
      <td>2022-07-29 13:25:59.976</td>
    </tr>
    <tr>
      <th>3</th>
      <td>100258</td>
      <td>206161.0</td>
      <td>4330.0</td>
      <td>2022-08-15 22:55:02.538</td>
    </tr>
    <tr>
      <th>4</th>
      <td>100267</td>
      <td>190945.0</td>
      <td>5488.0</td>
      <td>2022-07-05 19:46:47.174</td>
    </tr>
  </tbody>
</table>
</div>




```python
df_region_dict_gr = df_region_dict.groupby('city').agg(cnt_tp = ('id_trading_point', 'count')).reset_index().sort_values('cnt_tp', ascending = False)
df_region_dict_gr.head(30)
```




<div>

<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th></th>
      <th>city</th>
      <th>cnt_tp</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>15</th>
      <td>Санкт-Петербург</td>
      <td>11</td>
    </tr>
    <tr>
      <th>7</th>
      <td>Москва</td>
      <td>11</td>
    </tr>
    <tr>
      <th>4</th>
      <td>Казань</td>
      <td>6</td>
    </tr>
    <tr>
      <th>10</th>
      <td>Новосибирск</td>
      <td>6</td>
    </tr>
    <tr>
      <th>6</th>
      <td>Красноярск</td>
      <td>5</td>
    </tr>
    <tr>
      <th>5</th>
      <td>Краснодар</td>
      <td>4</td>
    </tr>
    <tr>
      <th>14</th>
      <td>Самара</td>
      <td>4</td>
    </tr>
    <tr>
      <th>8</th>
      <td>Мурманск</td>
      <td>2</td>
    </tr>
    <tr>
      <th>18</th>
      <td>Сочи</td>
      <td>2</td>
    </tr>
    <tr>
      <th>16</th>
      <td>Саратов</td>
      <td>2</td>
    </tr>
    <tr>
      <th>0</th>
      <td>Великий Новгород</td>
      <td>1</td>
    </tr>
    <tr>
      <th>21</th>
      <td>Чехов</td>
      <td>1</td>
    </tr>
    <tr>
      <th>20</th>
      <td>Тюмень</td>
      <td>1</td>
    </tr>
    <tr>
      <th>19</th>
      <td>Тольятти</td>
      <td>1</td>
    </tr>
    <tr>
      <th>17</th>
      <td>Сахалинск</td>
      <td>1</td>
    </tr>
    <tr>
      <th>11</th>
      <td>Петрозаводск</td>
      <td>1</td>
    </tr>
    <tr>
      <th>13</th>
      <td>Ростов-на-Дону</td>
      <td>1</td>
    </tr>
    <tr>
      <th>12</th>
      <td>Ростов Великий</td>
      <td>1</td>
    </tr>
    <tr>
      <th>1</th>
      <td>Владимир</td>
      <td>1</td>
    </tr>
    <tr>
      <th>9</th>
      <td>Нижний Новгород</td>
      <td>1</td>
    </tr>
    <tr>
      <th>3</th>
      <td>Дмитров</td>
      <td>1</td>
    </tr>
    <tr>
      <th>2</th>
      <td>Волгоград</td>
      <td>1</td>
    </tr>
    <tr>
      <th>22</th>
      <td>Ярославль</td>
      <td>1</td>
    </tr>
  </tbody>
</table>
</div>




```python
df_region_dict_gr.set_index('city', inplace = True)
df_region_dict_gr.plot(kind = 'bar', figsize = (10, 6), alpha = 0.8)

# plt.bar(df_region_dict_gr['city'], df_region_dict_gr['cnt_tp'], color='skyblue', edgecolor='navy')

plt.title('Количество торговых точек по городам')
plt.xlabel('Город')
plt.ylabel('Количество точек')
plt.xticks(rotation = 90)
plt.grid(axis = 'y', alpha = 0.3)
plt.show()
```


<img width="842" height="668" alt="output_13_0" src="https://github.com/user-attachments/assets/0c05dc92-6a19-42fe-9f2c-3fd0cf20c865" />
   



```python
df_region_dict_gr.reset_index()
```




<div>

<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th></th>
      <th>city</th>
      <th>cnt_tp</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>0</th>
      <td>Санкт-Петербург</td>
      <td>11</td>
    </tr>
    <tr>
      <th>1</th>
      <td>Москва</td>
      <td>11</td>
    </tr>
    <tr>
      <th>2</th>
      <td>Казань</td>
      <td>6</td>
    </tr>
    <tr>
      <th>3</th>
      <td>Новосибирск</td>
      <td>6</td>
    </tr>
    <tr>
      <th>4</th>
      <td>Красноярск</td>
      <td>5</td>
    </tr>
    <tr>
      <th>5</th>
      <td>Краснодар</td>
      <td>4</td>
    </tr>
    <tr>
      <th>6</th>
      <td>Самара</td>
      <td>4</td>
    </tr>
    <tr>
      <th>7</th>
      <td>Мурманск</td>
      <td>2</td>
    </tr>
    <tr>
      <th>8</th>
      <td>Сочи</td>
      <td>2</td>
    </tr>
    <tr>
      <th>9</th>
      <td>Саратов</td>
      <td>2</td>
    </tr>
    <tr>
      <th>10</th>
      <td>Великий Новгород</td>
      <td>1</td>
    </tr>
    <tr>
      <th>11</th>
      <td>Чехов</td>
      <td>1</td>
    </tr>
    <tr>
      <th>12</th>
      <td>Тюмень</td>
      <td>1</td>
    </tr>
    <tr>
      <th>13</th>
      <td>Тольятти</td>
      <td>1</td>
    </tr>
    <tr>
      <th>14</th>
      <td>Сахалинск</td>
      <td>1</td>
    </tr>
    <tr>
      <th>15</th>
      <td>Петрозаводск</td>
      <td>1</td>
    </tr>
    <tr>
      <th>16</th>
      <td>Ростов-на-Дону</td>
      <td>1</td>
    </tr>
    <tr>
      <th>17</th>
      <td>Ростов Великий</td>
      <td>1</td>
    </tr>
    <tr>
      <th>18</th>
      <td>Владимир</td>
      <td>1</td>
    </tr>
    <tr>
      <th>19</th>
      <td>Нижний Новгород</td>
      <td>1</td>
    </tr>
    <tr>
      <th>20</th>
      <td>Дмитров</td>
      <td>1</td>
    </tr>
    <tr>
      <th>21</th>
      <td>Волгоград</td>
      <td>1</td>
    </tr>
    <tr>
      <th>22</th>
      <td>Ярославль</td>
      <td>1</td>
    </tr>
  </tbody>
</table>
</div>



### 2. Объединение таблиц
- У одного клиента может быть несколько платежей. Построить агрегацию таблицы с платежами, где вычислить сумму платежей на каждого клиента.
- Соединить (по клиенту) сгруппированную таблицу с платежами с клиентской таблицей. Убедиться, что в таблице остались все клиенты из клиентской таблицы.
- Заполнить нулями суммы покупок тех клиентов, которые их не совершали.
- С помощью словаря регионов подтянуть к каждой торговой точке город, в котором она находится.
- Создать поле флаг платежа, который принимает значения 0 или 1 в зависимости от того, заплатил клиент или нет.


```python
# У одного клиента может быть несколько платежей. 
# Построить агрегацию таблицы с платежами, где вычислить сумму платежей на каждого клиента.
```


```python
df_data_new_gr = df_data_new.groupby('id_client').agg(cnt_orders = ('id_order', 'count'), sum_pmnt = ('amt_payment', 'sum')).reset_index()
df_data_new_gr.head(10)
```




<div>

<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th></th>
      <th>id_client</th>
      <th>cnt_orders</th>
      <th>sum_pmnt</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>0</th>
      <td>178561.0</td>
      <td>1</td>
      <td>3052.0</td>
    </tr>
    <tr>
      <th>1</th>
      <td>178562.0</td>
      <td>1</td>
      <td>2439.0</td>
    </tr>
    <tr>
      <th>2</th>
      <td>178563.0</td>
      <td>1</td>
      <td>768.0</td>
    </tr>
    <tr>
      <th>3</th>
      <td>178565.0</td>
      <td>1</td>
      <td>958.0</td>
    </tr>
    <tr>
      <th>4</th>
      <td>178566.0</td>
      <td>1</td>
      <td>5474.0</td>
    </tr>
    <tr>
      <th>5</th>
      <td>178567.0</td>
      <td>1</td>
      <td>2663.0</td>
    </tr>
    <tr>
      <th>6</th>
      <td>178568.0</td>
      <td>3</td>
      <td>13537.0</td>
    </tr>
    <tr>
      <th>7</th>
      <td>178569.0</td>
      <td>1</td>
      <td>2008.0</td>
    </tr>
    <tr>
      <th>8</th>
      <td>178570.0</td>
      <td>2</td>
      <td>6651.0</td>
    </tr>
    <tr>
      <th>9</th>
      <td>178571.0</td>
      <td>1</td>
      <td>3063.0</td>
    </tr>
  </tbody>
</table>
</div>




```python
# Соединить (по клиенту) сгруппированную таблицу с платежами с клиентской таблицей. 
# Убедиться, что в таблице остались все клиенты из клиентской таблицы.
```


```python
merged_data_clients = df_data_new_gr.merge(df_customers_new, left_on = ['id_client'], right_on = ['id_client'], how = 'right')
merged_data_clients.head(10)
```




<div>

<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th></th>
      <th>id_client</th>
      <th>cnt_orders</th>
      <th>sum_pmnt</th>
      <th>dtime_ad</th>
      <th>nflag_test</th>
      <th>id_trading_point</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>0</th>
      <td>180844.0</td>
      <td>1.0</td>
      <td>5349.0</td>
      <td>2022-06-08 18:38:41.414</td>
      <td>0</td>
      <td>212</td>
    </tr>
    <tr>
      <th>1</th>
      <td>226069.0</td>
      <td>NaN</td>
      <td>NaN</td>
      <td>2022-07-11 16:28:38.511</td>
      <td>1</td>
      <td>54</td>
    </tr>
    <tr>
      <th>2</th>
      <td>183981.0</td>
      <td>2.0</td>
      <td>6322.0</td>
      <td>2022-06-16 12:23:59.289</td>
      <td>1</td>
      <td>991</td>
    </tr>
    <tr>
      <th>3</th>
      <td>322530.0</td>
      <td>NaN</td>
      <td>NaN</td>
      <td>2022-07-08 08:56:08.714</td>
      <td>0</td>
      <td>1015</td>
    </tr>
    <tr>
      <th>4</th>
      <td>254313.0</td>
      <td>NaN</td>
      <td>NaN</td>
      <td>2022-06-19 22:18:01.770</td>
      <td>1</td>
      <td>453</td>
    </tr>
    <tr>
      <th>5</th>
      <td>195818.0</td>
      <td>1.0</td>
      <td>4021.0</td>
      <td>2022-07-16 01:30:59.088</td>
      <td>1</td>
      <td>2652</td>
    </tr>
    <tr>
      <th>6</th>
      <td>267165.0</td>
      <td>NaN</td>
      <td>NaN</td>
      <td>2022-06-25 09:54:06.470</td>
      <td>0</td>
      <td>866</td>
    </tr>
    <tr>
      <th>7</th>
      <td>246645.0</td>
      <td>NaN</td>
      <td>NaN</td>
      <td>2022-07-03 22:13:08.299</td>
      <td>0</td>
      <td>1099</td>
    </tr>
    <tr>
      <th>8</th>
      <td>274394.0</td>
      <td>NaN</td>
      <td>NaN</td>
      <td>2022-06-25 00:46:07.492</td>
      <td>1</td>
      <td>2652</td>
    </tr>
    <tr>
      <th>9</th>
      <td>200225.0</td>
      <td>2.0</td>
      <td>4372.0</td>
      <td>2022-07-27 00:18:47.370</td>
      <td>0</td>
      <td>453</td>
    </tr>
  </tbody>
</table>
</div>




```python
# надо примерджить справочник с городами
# С помощью словаря регионов подтянуть к каждой торговой точке город, в котором она находится.
```


```python
merged_data_clients_city = merged_data_clients.merge(df_region_dict, left_on = ['id_trading_point'], right_on = ['id_trading_point'], how = 'left')
merged_data_clients_city.head(10)
```




<div>

<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th></th>
      <th>id_client</th>
      <th>cnt_orders</th>
      <th>sum_pmnt</th>
      <th>dtime_ad</th>
      <th>nflag_test</th>
      <th>id_trading_point</th>
      <th>city</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>0</th>
      <td>180844.0</td>
      <td>1.0</td>
      <td>5349.0</td>
      <td>2022-06-08 18:38:41.414</td>
      <td>0</td>
      <td>212</td>
      <td>Красноярск</td>
    </tr>
    <tr>
      <th>1</th>
      <td>226069.0</td>
      <td>NaN</td>
      <td>NaN</td>
      <td>2022-07-11 16:28:38.511</td>
      <td>1</td>
      <td>54</td>
      <td>Мурманск</td>
    </tr>
    <tr>
      <th>2</th>
      <td>183981.0</td>
      <td>2.0</td>
      <td>6322.0</td>
      <td>2022-06-16 12:23:59.289</td>
      <td>1</td>
      <td>991</td>
      <td>Казань</td>
    </tr>
    <tr>
      <th>3</th>
      <td>322530.0</td>
      <td>NaN</td>
      <td>NaN</td>
      <td>2022-07-08 08:56:08.714</td>
      <td>0</td>
      <td>1015</td>
      <td>Краснодар</td>
    </tr>
    <tr>
      <th>4</th>
      <td>254313.0</td>
      <td>NaN</td>
      <td>NaN</td>
      <td>2022-06-19 22:18:01.770</td>
      <td>1</td>
      <td>453</td>
      <td>Санкт-Петербург</td>
    </tr>
    <tr>
      <th>5</th>
      <td>195818.0</td>
      <td>1.0</td>
      <td>4021.0</td>
      <td>2022-07-16 01:30:59.088</td>
      <td>1</td>
      <td>2652</td>
      <td>Москва</td>
    </tr>
    <tr>
      <th>6</th>
      <td>267165.0</td>
      <td>NaN</td>
      <td>NaN</td>
      <td>2022-06-25 09:54:06.470</td>
      <td>0</td>
      <td>866</td>
      <td>Новосибирск</td>
    </tr>
    <tr>
      <th>7</th>
      <td>246645.0</td>
      <td>NaN</td>
      <td>NaN</td>
      <td>2022-07-03 22:13:08.299</td>
      <td>0</td>
      <td>1099</td>
      <td>Краснодар</td>
    </tr>
    <tr>
      <th>8</th>
      <td>274394.0</td>
      <td>NaN</td>
      <td>NaN</td>
      <td>2022-06-25 00:46:07.492</td>
      <td>1</td>
      <td>2652</td>
      <td>Москва</td>
    </tr>
    <tr>
      <th>9</th>
      <td>200225.0</td>
      <td>2.0</td>
      <td>4372.0</td>
      <td>2022-07-27 00:18:47.370</td>
      <td>0</td>
      <td>453</td>
      <td>Санкт-Петербург</td>
    </tr>
  </tbody>
</table>
</div>




```python
merged_data_clients.describe()
```




<div>

<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th></th>
      <th>id_client</th>
      <th>cnt_orders</th>
      <th>sum_pmnt</th>
      <th>dtime_ad</th>
      <th>nflag_test</th>
      <th>id_trading_point</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>count</th>
      <td>55356.000000</td>
      <td>28383.000000</td>
      <td>28383.000000</td>
      <td>55356</td>
      <td>55356.000000</td>
      <td>55356.000000</td>
    </tr>
    <tr>
      <th>mean</th>
      <td>228125.335284</td>
      <td>1.252863</td>
      <td>4438.064933</td>
      <td>2022-07-15 01:22:51.286130432</td>
      <td>0.463870</td>
      <td>1100.387546</td>
    </tr>
    <tr>
      <th>min</th>
      <td>178561.000000</td>
      <td>1.000000</td>
      <td>498.000000</td>
      <td>2022-06-03 02:47:49.183000</td>
      <td>0.000000</td>
      <td>1.000000</td>
    </tr>
    <tr>
      <th>25%</th>
      <td>192502.750000</td>
      <td>1.000000</td>
      <td>2845.500000</td>
      <td>2022-06-24 23:53:54.804250112</td>
      <td>0.000000</td>
      <td>112.000000</td>
    </tr>
    <tr>
      <th>50%</th>
      <td>206464.500000</td>
      <td>1.000000</td>
      <td>3835.000000</td>
      <td>2022-07-15 00:49:12.296999936</td>
      <td>0.000000</td>
      <td>516.000000</td>
    </tr>
    <tr>
      <th>75%</th>
      <td>262980.500000</td>
      <td>1.000000</td>
      <td>5552.000000</td>
      <td>2022-08-03 21:31:50.369250048</td>
      <td>1.000000</td>
      <td>1101.000000</td>
    </tr>
    <tr>
      <th>max</th>
      <td>331964.000000</td>
      <td>10.000000</td>
      <td>43083.000000</td>
      <td>2022-08-29 00:02:17.878000</td>
      <td>1.000000</td>
      <td>9931.000000</td>
    </tr>
    <tr>
      <th>std</th>
      <td>45314.421035</td>
      <td>0.596073</td>
      <td>2666.485215</td>
      <td>NaN</td>
      <td>0.498697</td>
      <td>1644.737965</td>
    </tr>
  </tbody>
</table>
</div>




```python
# Заполнить нулями суммы покупок тех клиентов, которые их не совершали.
```


```python
merged_data_clients_clean = merged_data_clients_city.fillna(0)
merged_data_clients_clean.head(20)
```




<div>

<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th></th>
      <th>id_client</th>
      <th>cnt_orders</th>
      <th>sum_pmnt</th>
      <th>dtime_ad</th>
      <th>nflag_test</th>
      <th>id_trading_point</th>
      <th>city</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>0</th>
      <td>180844.0</td>
      <td>1.0</td>
      <td>5349.0</td>
      <td>2022-06-08 18:38:41.414</td>
      <td>0</td>
      <td>212</td>
      <td>Красноярск</td>
    </tr>
    <tr>
      <th>1</th>
      <td>226069.0</td>
      <td>0.0</td>
      <td>0.0</td>
      <td>2022-07-11 16:28:38.511</td>
      <td>1</td>
      <td>54</td>
      <td>Мурманск</td>
    </tr>
    <tr>
      <th>2</th>
      <td>183981.0</td>
      <td>2.0</td>
      <td>6322.0</td>
      <td>2022-06-16 12:23:59.289</td>
      <td>1</td>
      <td>991</td>
      <td>Казань</td>
    </tr>
    <tr>
      <th>3</th>
      <td>322530.0</td>
      <td>0.0</td>
      <td>0.0</td>
      <td>2022-07-08 08:56:08.714</td>
      <td>0</td>
      <td>1015</td>
      <td>Краснодар</td>
    </tr>
    <tr>
      <th>4</th>
      <td>254313.0</td>
      <td>0.0</td>
      <td>0.0</td>
      <td>2022-06-19 22:18:01.770</td>
      <td>1</td>
      <td>453</td>
      <td>Санкт-Петербург</td>
    </tr>
    <tr>
      <th>5</th>
      <td>195818.0</td>
      <td>1.0</td>
      <td>4021.0</td>
      <td>2022-07-16 01:30:59.088</td>
      <td>1</td>
      <td>2652</td>
      <td>Москва</td>
    </tr>
    <tr>
      <th>6</th>
      <td>267165.0</td>
      <td>0.0</td>
      <td>0.0</td>
      <td>2022-06-25 09:54:06.470</td>
      <td>0</td>
      <td>866</td>
      <td>Новосибирск</td>
    </tr>
    <tr>
      <th>7</th>
      <td>246645.0</td>
      <td>0.0</td>
      <td>0.0</td>
      <td>2022-07-03 22:13:08.299</td>
      <td>0</td>
      <td>1099</td>
      <td>Краснодар</td>
    </tr>
    <tr>
      <th>8</th>
      <td>274394.0</td>
      <td>0.0</td>
      <td>0.0</td>
      <td>2022-06-25 00:46:07.492</td>
      <td>1</td>
      <td>2652</td>
      <td>Москва</td>
    </tr>
    <tr>
      <th>9</th>
      <td>200225.0</td>
      <td>2.0</td>
      <td>4372.0</td>
      <td>2022-07-27 00:18:47.370</td>
      <td>0</td>
      <td>453</td>
      <td>Санкт-Петербург</td>
    </tr>
    <tr>
      <th>10</th>
      <td>199072.0</td>
      <td>1.0</td>
      <td>6947.0</td>
      <td>2022-07-24 03:38:52.845</td>
      <td>1</td>
      <td>739</td>
      <td>Новосибирск</td>
    </tr>
    <tr>
      <th>11</th>
      <td>208667.0</td>
      <td>1.0</td>
      <td>4144.0</td>
      <td>2022-08-17 04:43:08.120</td>
      <td>0</td>
      <td>866</td>
      <td>Новосибирск</td>
    </tr>
    <tr>
      <th>12</th>
      <td>212625.0</td>
      <td>0.0</td>
      <td>0.0</td>
      <td>2022-08-16 14:19:05.040</td>
      <td>0</td>
      <td>278</td>
      <td>Красноярск</td>
    </tr>
    <tr>
      <th>13</th>
      <td>201373.0</td>
      <td>1.0</td>
      <td>5009.0</td>
      <td>2022-07-29 22:27:46.612</td>
      <td>1</td>
      <td>6543</td>
      <td>Москва</td>
    </tr>
    <tr>
      <th>14</th>
      <td>287462.0</td>
      <td>0.0</td>
      <td>0.0</td>
      <td>2022-07-13 12:13:50.168</td>
      <td>1</td>
      <td>699</td>
      <td>Казань</td>
    </tr>
    <tr>
      <th>15</th>
      <td>205357.0</td>
      <td>1.0</td>
      <td>2818.0</td>
      <td>2022-08-08 21:22:23.684</td>
      <td>0</td>
      <td>453</td>
      <td>Санкт-Петербург</td>
    </tr>
    <tr>
      <th>16</th>
      <td>205352.0</td>
      <td>0.0</td>
      <td>0.0</td>
      <td>2022-08-08 20:59:32.806</td>
      <td>0</td>
      <td>2652</td>
      <td>Москва</td>
    </tr>
    <tr>
      <th>17</th>
      <td>191832.0</td>
      <td>2.0</td>
      <td>7236.0</td>
      <td>2022-07-06 01:44:26.322</td>
      <td>1</td>
      <td>739</td>
      <td>Новосибирск</td>
    </tr>
    <tr>
      <th>18</th>
      <td>286523.0</td>
      <td>0.0</td>
      <td>0.0</td>
      <td>2022-08-10 23:01:05.400</td>
      <td>1</td>
      <td>477</td>
      <td>Казань</td>
    </tr>
    <tr>
      <th>19</th>
      <td>183632.0</td>
      <td>1.0</td>
      <td>3214.0</td>
      <td>2022-06-15 15:05:14.961</td>
      <td>0</td>
      <td>544</td>
      <td>Казань</td>
    </tr>
  </tbody>
</table>
</div>




```python
merged_data_clients_clean['flag_pay'] = np.where(merged_data_clients_clean['sum_pmnt'] == 0, 0, 1)
merged_data_clients_clean.head()
```




<div>

<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th></th>
      <th>id_client</th>
      <th>cnt_orders</th>
      <th>sum_pmnt</th>
      <th>dtime_ad</th>
      <th>nflag_test</th>
      <th>id_trading_point</th>
      <th>city</th>
      <th>flag_pay</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>0</th>
      <td>180844.0</td>
      <td>1.0</td>
      <td>5349.0</td>
      <td>2022-06-08 18:38:41.414</td>
      <td>0</td>
      <td>212</td>
      <td>Красноярск</td>
      <td>1</td>
    </tr>
    <tr>
      <th>1</th>
      <td>226069.0</td>
      <td>0.0</td>
      <td>0.0</td>
      <td>2022-07-11 16:28:38.511</td>
      <td>1</td>
      <td>54</td>
      <td>Мурманск</td>
      <td>0</td>
    </tr>
    <tr>
      <th>2</th>
      <td>183981.0</td>
      <td>2.0</td>
      <td>6322.0</td>
      <td>2022-06-16 12:23:59.289</td>
      <td>1</td>
      <td>991</td>
      <td>Казань</td>
      <td>1</td>
    </tr>
    <tr>
      <th>3</th>
      <td>322530.0</td>
      <td>0.0</td>
      <td>0.0</td>
      <td>2022-07-08 08:56:08.714</td>
      <td>0</td>
      <td>1015</td>
      <td>Краснодар</td>
      <td>0</td>
    </tr>
    <tr>
      <th>4</th>
      <td>254313.0</td>
      <td>0.0</td>
      <td>0.0</td>
      <td>2022-06-19 22:18:01.770</td>
      <td>1</td>
      <td>453</td>
      <td>Санкт-Петербург</td>
      <td>0</td>
    </tr>
  </tbody>
</table>
</div>



### 3. Автоматизация статистических вычислений
- Создание функции test_calc, которая будет вычислять значение t-критерия (критерия Стьюдента) и p_value для сравнения средних и с помощью функции print выводить сообщение о том, существует ли разница между средними (на основании p_value).
- Аргументы функции: r1 (первая выборка), r2 (вторая выборка), alpha (уровень значимости, имеет значение по умолчанию 5%).
- Создание функции mann_whitney_func, которая будет рассчитывать значение критерия Манна Уитни и p_value для сравнения распределений и с помощью функции print выводить сообщение о том, существует ли разница между средними (на основании p_value).
- Аргументы функции: r1 (первая выборка), r2 (вторая выборка), alpha (уровень значимости, имеет значение по умолчанию 5%).


```python
# Создаем функцию test_calc, которая будет вычислять значение t-критерия (критерия Стьюдента) и p_value 
# для сравнения средних и с помощью функции print выводить сообщение о том, 
# существует ли разница между средними (на основании p_value).
# Аргументы функции: r1 (первая выборка), r2 (вторая выборка), 
# alpha (уровень значимости, имеет значение по умолчанию 5%).
```


```python
def test_calc (r1, r2, alpha = 0.05):
    print('разница между двумя средними:', r1.mean() - r2.mean())
    s, p = st.ttest_ind(r1, r2)
    if p <= alpha:
        print('Гипотеза отвергается, разница статистически значима')
    else:
        print('Гипотеза не отвергается, средние равны')
```


```python
# Создаем функцию mann_whitney_func, которая будет рассчитывать значение критерия Манна Уитни 
# и p_value для сравнения распределений и с помощью функции print выводить сообщение о том, 
# существует ли разница между средними (на основании p_value).
# Аргументы функции: r1 (первая выборка), r2 (вторая выборка), 
# alpha (уровень значимости, имеет значение по умолчанию 5%).
```


```python
def mann_whitney_func(r1, r2, alpha=0.05):
    stat, p_value = mannwhitneyu(r1, r2, alternative = 'two-sided')
    
    print(f"U-статистика: {stat}")
    print(f"p_value: {p_value}")

    if p_value < alpha:
        print(f"Разница между выборками есть (p_value < {alpha}).")
    else:
        print(f"Статистически значимой разницы нет (p_value >= {alpha}).")
    
    return stat, p_value
```

### 4. Чистка неверно заполненных точек
- Создать пустой список. Запустить цикл по всем торговым точкам и добавить к этому списку все торговые точки, в которых в тестовой или в контрольной группе не было заплачено ни одного рубля ни одним клиентом.
- Создать еще один пустой список. Запустить цикл по всем торговым точкам и добавить к этому списку все торговые точки, в которых пустует или контрольная, или тестовая группа.


```python
# Создаем пустой список. Запускаем цикл по всем торговым точкам и добавляем к этому списку все торговые точки, 
# в которых в тестовой или в контрольной группе не было заплачено ни одного рубля ни одним клиентом.
```


```python
all_trading_points = merged_data_clients_clean['id_trading_point'].unique()
```


```python
# Точки, где в тестовой ИЛИ контрольной группе нет оплат (sum_pmnt = 0)

no_payments_points = []

for point in all_trading_points:
    test_sum = merged_data_clients_clean.loc[(merged_data_clients_clean['id_trading_point'] == point) & (merged_data_clients_clean['nflag_test'] == 1), 'sum_pmnt'].sum()
    control_sum = merged_data_clients_clean.loc[(merged_data_clients_clean['id_trading_point'] == point) & (merged_data_clients_clean['nflag_test'] == 0), 'sum_pmnt'].sum()
    
    if test_sum == 0 or control_sum == 0:
        no_payments_points.append(point)
        
print("Точки без оплат:", no_payments_points)
```

    Точки без оплат: [np.int64(1015), np.int64(866), np.int64(1099), np.int64(739), np.int64(46), np.int64(228), np.int64(26), np.int64(603), np.int64(810), np.int64(800), np.int64(7), np.int64(23), np.int64(4), np.int64(1), np.int64(13)]
    


```python
# Точки, где пустует тестовая ИЛИ контрольная группа

empty_group_points = []

for point in all_trading_points:
    test_group = merged_data_clients_clean.loc[(merged_data_clients_clean['id_trading_point'] == point) & (merged_data_clients_clean['nflag_test'] == 1)]
    control_group = merged_data_clients_clean.loc[(merged_data_clients_clean['id_trading_point'] == point) & (merged_data_clients_clean['nflag_test'] == 0)]
    
    if test_group.empty or control_group.empty:
        empty_group_points.append(point)

print("Точки с пустой группой:", empty_group_points)
```

    Точки с пустой группой: [np.int64(1015), np.int64(866), np.int64(1099), np.int64(739), np.int64(228), np.int64(603), np.int64(810), np.int64(800)]
    

### 5. Расчет общих результатов A/B-теста
- Отбросить все торговые точки, которые были обнаружены в пункте 4. Пояснение: если сумма платежей или количество наблюдений в одной из групп будет равна 0, то нельзя будет сравнить платежи в тестовой и контрольной группах, или такое сравнение будет неверным.
- Изобразить гистограмму платежей, на которой различными цветами изображены группы «тест» и «контроль».
- Применить функцию test_calc и сделать вывод (сравниваем средние платежи)
- Применить функцию test_calc и сделать вывод (сравниваем конверсию в платеж, то есть 
r1
 и 
r2
 — это ряды нулей и единиц, в зависимости от того, оплатил ли что-то клиент или нет).
- Применить функцию mann_whitney_func и сделать вывод.


```python
# Объединяем списки проблемных точек (без дубликатов)
bad_points = list(set(no_payments_points + empty_group_points))

# Отбрасываем проблемные точки из датафрейма
data_cleaned = merged_data_clients_clean[~merged_data_clients_clean['id_trading_point'].isin(bad_points)].copy()

print(f"Было точек: {len(all_trading_points)}")
print(f"Проблемных точек: {len(bad_points)}")
print(f"Осталось точек: {data_cleaned['id_trading_point'].nunique()}")
```

    Было точек: 66
    Проблемных точек: 15
    Осталось точек: 51
    


```python
# Изображаем гистограмму платежей, на которой различными цветами изображены группы «тест» и «контроль».
```


```python
plt.figure(figsize = (12, 6))
sns.histplot(data = data_cleaned, x = 'sum_pmnt', hue = 'nflag_test', 
             bins = 50, alpha = 0.7, stat = 'density',
             palette = ['green', 'red'], 
             multiple = 'dodge')
plt.title('Распределение платежей: тестовая группа (1) и контрольная группа (0)')
plt.xlabel('Сумма платежей')
plt.ylabel('Плотность')
plt.show()
```


<img width="1036" height="545" alt="output_39_0" src="https://github.com/user-attachments/assets/3f978a2b-a086-4077-b438-afc0681fa6b3" />
   


```python
# Применяем функцию test_calc (сравниваем средние платежи)
```


```python
# Разделяем данные по группам
test_payments = data_cleaned[data_cleaned['nflag_test'] == 1]['sum_pmnt']
control_payments = data_cleaned[data_cleaned['nflag_test'] == 0]['sum_pmnt']

# Применяем тест
test_calc(test_payments, control_payments, alpha=0.05)
```

    разница между двумя средними: 263.088912844727
    Гипотеза отвергается, разница статистически значима
    


```python
# Написать вывод
```


```python
# Применяем функцию test_calc (сравниваем конверсию в платеж, то есть r1 и r2 — это ряды нулей и единиц, 
# в зависимости от того, оплатил ли что-то клиент или нет).
```


```python
# Создаем ряды конверсии (1 = оплатил, 0 = не оплатил)
test_conversion = data_cleaned[data_cleaned['nflag_test'] == 1]['flag_pay']
control_conversion = data_cleaned[data_cleaned['nflag_test'] == 0]['flag_pay']

# Применяем тест на конверсию
test_calc(test_conversion, control_conversion, alpha=0.05)
```

    разница между двумя средними: 0.043524040271688325
    Гипотеза отвергается, разница статистически значима
    


```python
# Написать вывод
```


```python
# Применяем функцию mann_whitney_func.
```


```python
# Разделяем платежи по группам (из очищенного датафрейма)
test_payments = data_cleaned[data_cleaned['nflag_test'] == 1]['sum_pmnt']
control_payments = data_cleaned[data_cleaned['nflag_test'] == 0]['sum_pmnt']

# Применяем U-тест Манна-Уитни
mann_whitney_func(test_payments, control_payments, alpha=0.05)
```

    U-статистика: 270040116.0
    p_value: 3.008345273971901e-24
    Разница между выборками есть (p_value < 0.05).
    




    (np.float64(270040116.0), np.float64(3.008345273971901e-24))




```python
# Написать вывод
```

### 6. Сегментация результатов A/B-теста
#### Москва
- Повторить аналитику из пункта 5 в отношении Москвы. Сделать выводы.
#### Санкт-Петербург
- Повторить аналитику из пункта 5 в отношении Санкт-Петербурга. Сделать выводы.
#### Другие города
- Запустить цикл по оставшимся городам. Провести такой же анализ.


```python
# Москва
```


```python
data_cleaned_moscow = data_cleaned[data_cleaned['city'] == 'Москва'].copy()
data_cleaned_moscow.head()
```




<div>

<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th></th>
      <th>id_client</th>
      <th>cnt_orders</th>
      <th>sum_pmnt</th>
      <th>dtime_ad</th>
      <th>nflag_test</th>
      <th>id_trading_point</th>
      <th>city</th>
      <th>flag_pay</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>5</th>
      <td>195818.0</td>
      <td>1.0</td>
      <td>4021.0</td>
      <td>2022-07-16 01:30:59.088</td>
      <td>1</td>
      <td>2652</td>
      <td>Москва</td>
      <td>1</td>
    </tr>
    <tr>
      <th>8</th>
      <td>274394.0</td>
      <td>0.0</td>
      <td>0.0</td>
      <td>2022-06-25 00:46:07.492</td>
      <td>1</td>
      <td>2652</td>
      <td>Москва</td>
      <td>0</td>
    </tr>
    <tr>
      <th>13</th>
      <td>201373.0</td>
      <td>1.0</td>
      <td>5009.0</td>
      <td>2022-07-29 22:27:46.612</td>
      <td>1</td>
      <td>6543</td>
      <td>Москва</td>
      <td>1</td>
    </tr>
    <tr>
      <th>16</th>
      <td>205352.0</td>
      <td>0.0</td>
      <td>0.0</td>
      <td>2022-08-08 20:59:32.806</td>
      <td>0</td>
      <td>2652</td>
      <td>Москва</td>
      <td>0</td>
    </tr>
    <tr>
      <th>29</th>
      <td>185585.0</td>
      <td>0.0</td>
      <td>0.0</td>
      <td>2022-06-20 12:40:52.026</td>
      <td>0</td>
      <td>2652</td>
      <td>Москва</td>
      <td>0</td>
    </tr>
  </tbody>
</table>
</div>




```python
print(data_cleaned_moscow['nflag_test'].value_counts())
print(data_cleaned_moscow['id_trading_point'].nunique())
```

    nflag_test
    0    6224
    1    6134
    Name: count, dtype: int64
    11
    


```python
# Сравниваем средние платежи
```


```python
test_payments_moscow = data_cleaned_moscow[data_cleaned_moscow['nflag_test'] == 1]['sum_pmnt']
control_payments_moscow = data_cleaned_moscow[data_cleaned_moscow['nflag_test'] == 0]['sum_pmnt']

test_calc(test_payments_moscow, control_payments_moscow, alpha=0.05)
```

    разница между двумя средними: 381.7784892750842
    Гипотеза отвергается, разница статистически значима
    


```python
# Сравниваем конверсию в платеж
```


```python
test_conversion_moscow = data_cleaned_moscow[data_cleaned_moscow['nflag_test'] == 1]['flag_pay']
control_conversion_moscow = data_cleaned_moscow[data_cleaned_moscow['nflag_test'] == 0]['flag_pay']

test_calc(test_conversion_moscow, control_conversion_moscow, alpha=0.05)
```

    разница между двумя средними: 0.05557800593933432
    Гипотеза отвергается, разница статистически значима
    


```python
# Критерий Манна-Уитни
```


```python
mann_whitney_func(test_payments_moscow, control_payments_moscow, alpha=0.05)
```

    U-статистика: 20595574.5
    p_value: 7.010591402203484e-16
    Разница между выборками есть (p_value < 0.05).
    




    (np.float64(20595574.5), np.float64(7.010591402203484e-16))




```python
# Написать вывод
```


```python
# Санкт - Петербург
```


```python
data_cleaned_spb = data_cleaned[data_cleaned['city'] == 'Санкт-Петербург'].copy()
data_cleaned_spb.head()
```




<div>

<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th></th>
      <th>id_client</th>
      <th>cnt_orders</th>
      <th>sum_pmnt</th>
      <th>dtime_ad</th>
      <th>nflag_test</th>
      <th>id_trading_point</th>
      <th>city</th>
      <th>flag_pay</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>4</th>
      <td>254313.0</td>
      <td>0.0</td>
      <td>0.0</td>
      <td>2022-06-19 22:18:01.770</td>
      <td>1</td>
      <td>453</td>
      <td>Санкт-Петербург</td>
      <td>0</td>
    </tr>
    <tr>
      <th>9</th>
      <td>200225.0</td>
      <td>2.0</td>
      <td>4372.0</td>
      <td>2022-07-27 00:18:47.370</td>
      <td>0</td>
      <td>453</td>
      <td>Санкт-Петербург</td>
      <td>1</td>
    </tr>
    <tr>
      <th>15</th>
      <td>205357.0</td>
      <td>1.0</td>
      <td>2818.0</td>
      <td>2022-08-08 21:22:23.684</td>
      <td>0</td>
      <td>453</td>
      <td>Санкт-Петербург</td>
      <td>1</td>
    </tr>
    <tr>
      <th>26</th>
      <td>248371.0</td>
      <td>0.0</td>
      <td>0.0</td>
      <td>2022-08-02 01:44:51.638</td>
      <td>0</td>
      <td>112</td>
      <td>Санкт-Петербург</td>
      <td>0</td>
    </tr>
    <tr>
      <th>30</th>
      <td>277149.0</td>
      <td>0.0</td>
      <td>0.0</td>
      <td>2022-07-15 01:31:37.312</td>
      <td>0</td>
      <td>394</td>
      <td>Санкт-Петербург</td>
      <td>0</td>
    </tr>
  </tbody>
</table>
</div>




```python
print(data_cleaned_spb['nflag_test'].value_counts())
print(data_cleaned_spb['id_trading_point'].nunique())
```

    nflag_test
    1    4445
    0    4434
    Name: count, dtype: int64
    11
    


```python
# Сравниваем средние платежи
```


```python
test_payments_spb = data_cleaned_spb[data_cleaned_spb['nflag_test'] == 1]['sum_pmnt']
control_payments_spb = data_cleaned_spb[data_cleaned_spb['nflag_test'] == 0]['sum_pmnt']

test_calc(test_payments_spb, control_payments_spb, alpha=0.05)
```

    разница между двумя средними: 513.9039043833998
    Гипотеза отвергается, разница статистически значима
    


```python
# Сравниваем конверсию в платеж
```


```python
test_conversion_spb = data_cleaned_spb[data_cleaned_spb['nflag_test'] == 1]['flag_pay']
control_conversion_spb = data_cleaned_spb[data_cleaned_spb['nflag_test'] == 0]['flag_pay']

test_calc(test_conversion_spb, control_conversion_spb, alpha=0.05)
```

    разница между двумя средними: 0.09877797751600403
    Гипотеза отвергается, разница статистически значима
    


```python
# Критерий Манна-Уитни
```


```python
mann_whitney_func(test_payments_spb, control_payments_spb, alpha=0.05)
```

    U-статистика: 10899685.5
    p_value: 2.0392184217953754e-20
    Разница между выборками есть (p_value < 0.05).
    




    (np.float64(10899685.5), np.float64(2.0392184217953754e-20))




```python
# Написать вывод
```


```python
# Другие города
```


```python
data_cleaned_not_default_city = data_cleaned[~data_cleaned['city'].isin(['Москва', 'Санкт-Петербург'])].copy()
data_cleaned_not_default_city.head()
```




<div>

<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th></th>
      <th>id_client</th>
      <th>cnt_orders</th>
      <th>sum_pmnt</th>
      <th>dtime_ad</th>
      <th>nflag_test</th>
      <th>id_trading_point</th>
      <th>city</th>
      <th>flag_pay</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>0</th>
      <td>180844.0</td>
      <td>1.0</td>
      <td>5349.0</td>
      <td>2022-06-08 18:38:41.414</td>
      <td>0</td>
      <td>212</td>
      <td>Красноярск</td>
      <td>1</td>
    </tr>
    <tr>
      <th>1</th>
      <td>226069.0</td>
      <td>0.0</td>
      <td>0.0</td>
      <td>2022-07-11 16:28:38.511</td>
      <td>1</td>
      <td>54</td>
      <td>Мурманск</td>
      <td>0</td>
    </tr>
    <tr>
      <th>2</th>
      <td>183981.0</td>
      <td>2.0</td>
      <td>6322.0</td>
      <td>2022-06-16 12:23:59.289</td>
      <td>1</td>
      <td>991</td>
      <td>Казань</td>
      <td>1</td>
    </tr>
    <tr>
      <th>12</th>
      <td>212625.0</td>
      <td>0.0</td>
      <td>0.0</td>
      <td>2022-08-16 14:19:05.040</td>
      <td>0</td>
      <td>278</td>
      <td>Красноярск</td>
      <td>0</td>
    </tr>
    <tr>
      <th>14</th>
      <td>287462.0</td>
      <td>0.0</td>
      <td>0.0</td>
      <td>2022-07-13 12:13:50.168</td>
      <td>1</td>
      <td>699</td>
      <td>Казань</td>
      <td>0</td>
    </tr>
  </tbody>
</table>
</div>




```python
# Сравниваем средние платежи
```


```python
test_payments_dc = data_cleaned_not_default_city[data_cleaned_not_default_city['nflag_test'] == 1]['sum_pmnt']
control_payments_dc = data_cleaned_not_default_city[data_cleaned_not_default_city['nflag_test'] == 0]['sum_pmnt']

test_calc(test_payments_dc, control_payments_dc, alpha=0.05)
```

    разница между двумя средними: 112.47924441983105
    Гипотеза отвергается, разница статистически значима
    


```python
# Сравниваем конверсию в платеж
```


```python
test_conversion_dc = data_cleaned_not_default_city[data_cleaned_not_default_city['nflag_test'] == 1]['flag_pay']
control_conversion_dc = data_cleaned_not_default_city[data_cleaned_not_default_city['nflag_test'] == 0]['flag_pay']

test_calc(test_conversion_dc, control_conversion_dc, alpha=0.05)
```

    разница между двумя средними: 0.017278659314728717
    Гипотеза отвергается, разница статистически значима
    


```python
# Критерий Манна-Уитни
```


```python
mann_whitney_func(test_payments_dc, control_payments_dc, alpha=0.05)
```

    U-статистика: 73908153.5
    p_value: 0.0049446987638856145
    Разница между выборками есть (p_value < 0.05).
    




    (np.float64(73908153.5), np.float64(0.0049446987638856145))




```python
# Вывод: если отбросить Москву и СПб p_value очень близок к альфе, получается Москва и СПб - города, 
# где самый сильный эффект и влияние при тестировании новой гипотезы
```

### 7. Отчет по A/B-тесту
- Создать пустой датафрейм. Запустить цикл по всем городам и торговым точкам.
- Заполнить для каждой торговой точки все поля, указанные в требовании к таблице (ниже).
- Не забыть задать один из трех лейблов, в зависимости от результата теста в данной торговой точке.
- Выгрузить полученные результаты в Excel. Разнести результаты по трем разным листам в зависимости от лейбла.

##### Поля итоговой таблицы должны быть следующими:

1. city — город.
2. id_trading_point — уникальный идентификатор торговой точки, к которой прикреплен данный пользователь.
3. count_test — кол-во наблюдений в тестовой группе.
4. count_control — кол-во наблюдений в контрольной группе.
5. count_all — суммарное кол-во наблюдений.
6. percent_count — процент кол-ва наблюдений данной ТТ от всех наблюдений.
7. avg_payment_test — средний платеж в тестовой группе.
8. avg_payment_control — средний платеж в контрольной группе.
9. diff — разница между средними платежами.
10. sigma_test — стандартное отклонение платежей в тестовой группе.
11. sigma_control — стандартное отклонение платежей в контрольной группе.
12. ttest — значение статистического критерия (критерий Стьюдента для сравнения средних платежей).
13. pvalue_ttest — pvalue статистического критерия (критерий Стьюдента для сравнения средних платежей).
- В таблице также должен присутствовать флаг (лейбл), по которому можно будет разделить торговые точки по результатам эксперимента.
- Если результат (поле diff) положительный и разница на самом деле есть (на основании p_value), то это положительный исход.
- Если результат (поле diff) отрицательный и разница на самом деле есть (на основании p_value), то это отрицательный исход.
- Если разницы на самом деле нет (на основании p_value), то это нейтральный исход.


```python
# Получаем уникальные комбинации город-торговая точка
city_point_pairs = data_cleaned.groupby(['city', 'id_trading_point']).size().reset_index( name = 'total')
total_observations = len(data_cleaned)

```


```python
rows_list = []

# Цикл по всем городам и торговым точкам
for _, row in city_point_pairs.iterrows():
    city = row['city']
    point = row['id_trading_point']
    
    # Фильтруем данные для конкретной точки
    point_data = data_cleaned[(data_cleaned['city'] == city) & (data_cleaned['id_trading_point'] == point)]
    
    # Разделяем группы
    test_data = point_data[point_data['nflag_test'] == 1]
    control_data = point_data[point_data['nflag_test'] == 0]
    
    # Платежи для теста и контроля
    test_payments = test_data['sum_pmnt']
    control_payments = control_data['sum_pmnt']
    
    # t-тест (проверяем, что группы не пустые)
    if len(test_payments) > 1 and len(control_payments) > 1:
        t_stat, p_value = st.ttest_ind(test_payments, control_payments, equal_var=False)
    else:
        t_stat, p_value = np.nan, np.nan
    
    #label
    alpha = 0.05
    diff = test_payments.mean() - control_payments.mean()
    
    if pd.isna(p_value) or p_value >= alpha:
        label = 'нейтральный'  # Нет статистически значимой разницы
    elif diff > 0:
        label = 'положительный'  # diff > 0 И p_value < alpha
    else:  # diff < 0 И p_value < alpha
        label = 'отрицательный'
    
    new_row = {
        'city': city,
        'id_trading_point': point,
        'count_test': len(test_data),
        'count_control': len(control_data),
        'count_all': len(point_data),
        'percent_count': len(point_data) / total_observations * 100,
        'avg_payment_test': test_payments.mean(),
        'avg_payment_control': control_payments.mean(),
        'diff': diff,
        'sigma_test': test_payments.std(),
        'sigma_control': control_payments.std(),
        'ttest': t_stat,
        'pvalue_ttest': p_value,
        'label': label
    }
    
    rows_list.append(new_row)

report_ab_df = pd.DataFrame(rows_list)
print(report_ab_df['label'].value_counts())
```

    label
    нейтральный      31
    положительный    17
    отрицательный     3
    Name: count, dtype: int64
    


```python
report_ab_df.head()
```




<div>

<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th></th>
      <th>city</th>
      <th>id_trading_point</th>
      <th>count_test</th>
      <th>count_control</th>
      <th>count_all</th>
      <th>percent_count</th>
      <th>avg_payment_test</th>
      <th>avg_payment_control</th>
      <th>diff</th>
      <th>sigma_test</th>
      <th>sigma_control</th>
      <th>ttest</th>
      <th>pvalue_ttest</th>
      <th>label</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>0</th>
      <td>Владимир</td>
      <td>11</td>
      <td>509</td>
      <td>608</td>
      <td>1117</td>
      <td>2.464804</td>
      <td>2547.220039</td>
      <td>2108.610197</td>
      <td>438.609842</td>
      <td>3023.702164</td>
      <td>2663.038392</td>
      <td>2.548235</td>
      <td>0.010972</td>
      <td>положительный</td>
    </tr>
    <tr>
      <th>1</th>
      <td>Волгоград</td>
      <td>66</td>
      <td>657</td>
      <td>703</td>
      <td>1360</td>
      <td>3.001015</td>
      <td>2288.870624</td>
      <td>2601.761024</td>
      <td>-312.890400</td>
      <td>2682.567610</td>
      <td>2830.193773</td>
      <td>-2.093060</td>
      <td>0.036529</td>
      <td>отрицательный</td>
    </tr>
    <tr>
      <th>2</th>
      <td>Дмитров</td>
      <td>2</td>
      <td>78</td>
      <td>71</td>
      <td>149</td>
      <td>0.328788</td>
      <td>579.333333</td>
      <td>483.450704</td>
      <td>95.882629</td>
      <td>1860.762430</td>
      <td>1654.923182</td>
      <td>0.332885</td>
      <td>0.739696</td>
      <td>нейтральный</td>
    </tr>
    <tr>
      <th>3</th>
      <td>Казань</td>
      <td>439</td>
      <td>355</td>
      <td>351</td>
      <td>706</td>
      <td>1.557880</td>
      <td>2481.960563</td>
      <td>2400.635328</td>
      <td>81.325236</td>
      <td>4040.441007</td>
      <td>3722.117072</td>
      <td>0.278197</td>
      <td>0.780944</td>
      <td>нейтральный</td>
    </tr>
    <tr>
      <th>4</th>
      <td>Казань</td>
      <td>477</td>
      <td>382</td>
      <td>386</td>
      <td>768</td>
      <td>1.694691</td>
      <td>2259.623037</td>
      <td>2496.987047</td>
      <td>-237.364010</td>
      <td>3482.846094</td>
      <td>3881.994719</td>
      <td>-0.892096</td>
      <td>0.372624</td>
      <td>нейтральный</td>
    </tr>
  </tbody>
</table>
</div>




```python
!pip install xlsxwriter
```
  


```python
positive = report_ab_df[report_ab_df['label'] == 'положительный'].copy()
negative = report_ab_df[report_ab_df['label'] == 'отрицательный'].copy() 
neutral = report_ab_df[report_ab_df['label'] == 'нейтральный'].copy()
```


```python
with pd.ExcelWriter('report.xlsx', engine='openpyxl') as writer:
    positive.to_excel(writer, sheet_name='Положительные', index=False)
    negative.to_excel(writer, sheet_name='Отрицательные', index=False)
    neutral.to_excel(writer, sheet_name='Нейтральные', index=False)
```
