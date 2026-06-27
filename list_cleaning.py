import os
import openpyxl
from datetime import datetime
import csv

def main():
    print('このプログラムはシートの名前やデータの配置が変わると使えなくなります。ご注意ください。')
    file_select=False

    while not file_select:
        print('\nExcelファイルをドロップしてEnter')
        file_path=input()
        file_path.strip("'\"")
        if os.path.exists(file_path):
            try:
                wb=openpyxl.load_workbook(file_path,data_only=True)
                file_select=True
            
            except Exception as e:
                print(f'エラーが発生しました。\n{e}')

        else:
            print('ファイルが存在しません。パスを確認してください。')
    
    cleaned_attend=attendance(wb)
    cleaned_campany=campany(cleaned_attend)

    output_data=[]
    for line in cleaned_campany:
        line=list(line)
        del line[16:26]
        line.pop(0)
        output_data.append(line)

    now=datetime.now()
    file_name=now.strftime('%Y%m%d_%H%M%S')
    with open(f'cleaned_data_{file_name}.csv','w',newline='',encoding='utf-8-sig') as file:
        writer=csv.writer(file)
        writer.writerows(output_data)
    
    print(f'cleaned_data_{file_name}.csvが出力されました。')
    
    input('\nEnterを押して終了')


def attendance(wb):
    sheet=wb['マージデータ']

    cleaned_attend=[]
    for row in sheet.iter_rows(min_col=3,max_col=31,values_only=True):
        
        if row[0]!='欠席(キャンセル料１００％)':
            cleaned_attend.append(row)
    
    return cleaned_attend

def campany(cleaned_attend):
    processing=[]
    processing.append(cleaned_attend[0])
    for cell in cleaned_attend[1:]:
        cell=list(cell)
        try:
            cell[2]=int(cell[2])

        except:
            cell[2]=float('inf')
        
        processing.append(cell)
    
    header=processing[0]
    cleaned_campany=sorted(processing[1:],key=lambda row:row[2])
    cleaned_campany=[header]+cleaned_campany
    for line in cleaned_campany[1:]:
        if isinstance(line[2],float):
            line[2]='#N/A'

    return cleaned_campany



if __name__=='__main__':
    main()

