from faker import Faker
import pandas as pd

fake = Faker('zh_CN')

# 生成10个虚假中文数据Excel
for i in range(1):
    data = []
    for j in range(100):
        row = [fake.name(), fake.address(), fake.phone_number(), fake.email(), fake.date_of_birth(),
               fake.company(), fake.job(), fake.credit_card_number(), fake.iban(), fake.ipv4()]
        data.append(row)
    df = pd.DataFrame(data, columns=['姓名', '地址', '电话', '电子邮件', '出生日期', '公司', '职位', '信用卡号码', 'IBAN', 'IP地址'])
    df.to_excel(f'测试数据源/fake_data_{i}.xlsx', index=False)
