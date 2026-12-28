from openpyxl import Workbook
FIELDS="资产编码 资产名称 原值 累计折旧 净值 规格型号 资产类别 卡片编号".split()
names='打印机 服务器 投影仪 叉车 电脑 机床 仓库 空调 摄像机 扫描仪 办公桌 生产线 配件甲 配件乙'.split()
A=[[f'BR01-{i:04}',n,i*1000,i*100,i*900,'M'+str(i),'设备'] for i,n in enumerate(names,1)]
B=[r.copy() for r in A]
B[1][0]='BR01 -0002'
B[2][0]='NEW003'
B[3][1]='电动叉车'
B[4][2]=5100
B[5][3]=650
B[6][6]='投资性房地产'
B[7][1:3]=['中央空调',8500]
B[8]=['X099','切割机',3200,0,3200,'K','设备']
B[11:]=[['BR01-0012','生产线',6000],['BR01-0012','生产线',6000],['M1','配件组合',27000]]
B.append(B[10].copy())
for i,row in enumerate(A,1):
    row.append(f'CARD{i:04}')
for i,row in enumerate(B,1):
    card = {9:99,12:12,13:22,14:23,15:11}.get(i,i)
    row.extend(['']*(7-len(row))+[f'CARD{card:04}'])
for s,rows in zip('AB',[A,B]):
    wb=Workbook()
    ws=wb.active
    ws.title='资产清单'
    ws.append(['FixedCheck 合成数据 '+s])
    ws.append(FIELDS[:8])
    for row in rows: ws.append(row)
    ws.append(['总计',None,f'=SUM(C3:C{len(rows)+2})'])
    wb.create_sheet('说明').append(['仅用于测试'])
    wb.save('examples/'+s+'.xlsx')
