import os
import sys
import pandas as pd
from tkinter import Tk, Label, messagebox
from tkinterdnd2 import DND_FILES, TkinterDnD

def process_shipment_sheets(file_path):
    try:
        # 엑셀 파일 로드
        xl = pd.ExcelFile(file_path)
        summary_data = {}
        
        # 제외할 시트 목록 지정
        exclude_sheets = ['Kalvin stock']
        
        for sheet_name in xl.sheet_names:
            # Kalvin stock 시트 제외 및 날짜 형태 등의 시트만 타겟팅
            if sheet_name in exclude_sheets:
                continue
                
            # 5번째 행(Header 기준 index 3 또는 4)부터 데이터가 시작하므로 적절히 조정
            # 이미지 기준 4번째 행에 Line#, Item/Style # 등이 있으므로 header=3 지정
            df = pd.read_excel(file_path, sheet_name=sheet_name, header=3)
            
            # 열 이름 양끝 공백 제거
            df.columns = [str(col).strip() for col in df.columns]
            
            # B열(Item/Style #)과 H열(order qty) 찾기
            item_col = [c for c in df.columns if 'Item' in c or 'Style' in c]
            qty_col = [c for c in df.columns if 'order' in c or 'qty' in c]
            
            if not item_col or not qty_col:
                continue
                
            item_col = item_col[0]
            qty_col = qty_col[0]
            
            # 1. 병합셀 처리: Item Code가 수직 병합되어 아래가 빈 값(NaN)일 때 위 데이터로 채움
            df[item_col] = df[item_col].ffill()
            
            # 2. 주문 수량 데이터 숫자 형변환 (문자나 빈 값은 0 처리)
            df[qty_col] = pd.to_numeric(df[qty_col], errors='coerce').fillna(0)
            
            # 3. 대표값만 추출: 동일 아이템 코드 구역 내에서 주문수량(H열)의 대표값(Max)을 취함
            sheet_summary = df.groupby(item_col)[qty_col].max()
            
            # 4. 모든 시트 데이터 누적 합산
            for item_code, qty in sheet_summary.items():
                if pd.isna(item_code) or str(item_code).strip() == '' or str(item_code).lower() == 'nan':
                    continue
                summary_data[item_code] = summary_data.get(item_code, 0) + qty

        if not summary_data:
            raise ValueError("취합할 수 있는 올바른 데이터가 시트에 없습니다.")

        # 최종 데이터프레임 빌드 및 정렬
        result_df = pd.DataFrame(list(summary_data.items()), columns=['Item_Code', 'Total_Order_Quantity'])
        result_df = result_df.sort_values(by='Item_Code').reset_index(drop=True)
        
        # 1. 화면(콘솔)에 일괄 출력
        print("\n================ [ 아이템별 주문 수량 최종 종합 ] ================")
        print(result_df.to_string(index=False))
        print("===============================================================\n")
        
        # 2. 파일이 있던 동일한 폴더에 결과 엑셀 저장
        dir_name = os.path.dirname(file_path)
        output_filename = os.path.join(dir_name, "Shipment_Total_Summary.xlsx")
        result_df.to_excel(output_filename, index=False)
        
        messagebox.showinfo("성공", f"데이터 취합 완료!\n결과 파일이 생성되었습니다:\n{output_filename}")
        
    except Exception as e:
        messagebox.showerror("오류 발생", f"파일 처리 중 에러가 발생했습니다:\n{str(e)}")

# 드래그 앤 드롭을 위한 GUI 설정
def drop(event):
    # 드래그앤드롭 경로에 중괄호 {}가 포함되는 경우 제거 처리 (Windows 특성)
    file_path = event.data.strip('{}')
    if file_path.endswith('.xlsx') or file_path.endswith('.xls'):
        label.config(text=f"처리 중인 파일:\n{os.path.basename(file_path)}")
        root.update()
        process_shipment_sheets(file_path)
        label.config(text="엑셀 파일을 여기에 드래그 앤 드롭 하세요.")
    else:
        messagebox.showwarning("경고", "엑셀 파일(.xlsx, .xls)만 지원합니다.")

if __name__ == "__main__":
    root = TkinterDnD.Tk()
    root.title("선적 정보 일괄 취합 프로그램")
    root.geometry("450x250")
    
    label = Label(root, text="엑셀 파일을 여기에 드래그 앤 드롭 하세요.", font=("Arial", 12), bg="#f0f0f0", width=40, height=10)
    label.pack(padx=20, pady=20, fill="both", expand=True)
    
    # 드래그앤드롭 기능 연결
    label.drop_target_register(DND_FILES)
    label.dnd_bind('<<Drop>>', drop)
    
    root.mainloop()
    