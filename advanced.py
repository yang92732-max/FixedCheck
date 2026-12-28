"""Deterministic, synthetic case set. No external workbooks."""
from openpyxl import Workbook
from pathlib import Path

def build():
    for side in 'AB':
        wb=Workbook()
        ws=wb.active
        ws.title='设备清单'
        ws.append(['FixedCheck · '+side])
        ws.append(['卡片编号','资产编码','资产名称','原值','净值','规格型号','资产类别'])
        for i in range(1,43):
            row=[f'C{i:03}',f'Z{i:03}',f'设备{i}',100*i,80*i,f'M{i}','设备']
            if i in (9,10):
                row[2:6]=['起重机',18000,0,None]
            if i in (11,12):
                row[0]='C011'
            if i==13:
                row[4]=0
            if i==14:
                row[6]='长摊资产'
            if i==15:
                row[3]=100.001
            if side=='B':
                if i==2: row[2]='数控机床'
                if i==3: row[3:5]=[350,250]
                if i==4: row[0]=None
                if i==5: row[1]=None
                if i==6: row[:2]=['ALT6','NEW6']
                if i in (9,10): row[:2]=[f'ALT{i}',f'NEW{i}']
                if i==15: row[3]=100.002
                if i==16: row[4]=None
                if i==17: row[5:]=['Y','运输']
                if i==18: row[1]='Z-018'
                if i==19: row[1]='Z020'
                if i==42: row=['X','X','车辆',502,499,'X','车辆']
            ws.append(row)
            if (side,i) in [('A',8),('B',7)]: ws.append(row.copy())
            if i in (20,35): ws.append(['小计',None,None,10000])
        ws.append(['总计',None,None,20000])
        wb.save(Path(__file__).parent/'examples'/f'advanced_{side}.xlsx')

if __name__=='__main__':
    build()
