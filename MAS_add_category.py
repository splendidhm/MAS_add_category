# MAS 판매품목 품목별 육종 카테고리 추가

import pandas as pd
import sqlite3
import os

# 1. 품목 키워드 리스트 (각 키워드를 개별 문자열로 분리)

Category_keyword = {
    '소고기': [
        # 구체적인 소고기 키워드 (우선순위 높음)
        '한우', '한우갈비', '한우등심', '한우안심', '한우목살',
        '한우다짐육', '한우불고기', '한우국거리', '한우사골',
        '참맛소불고기', '소불고기', '소갈비살', '소등심살',
        '소안심살', '소목심살', '소다짐살', '소국거리', '소사골',
        '소갈비', '소등심', '소안심', '소목살', '소다짐육',
        '소고기', '소살', '소육', '소껍데기', '소껍질',
        '소족발', '소머리', '소내장', '소간', '소폐', '소심장',
        '소신장', '소대장', '소소장', '소위', '소혀', '소꼬리',
        '소발', '소귀', '소코', '소뼈', '소골', '소수육',
        '소보쌈', '소김치찌개', '소된장찌개', '소고추장찌개',
        # 일반적인 소 키워드 (우선순위 낮음)
        '소'
    ],
    '닭고기': [
        # 구체적인 닭고기 키워드 (우선순위 높음)
        '닭가슴살', '닭다리살', '닭날개', '닭목살', '닭안심', '닭다짐육',
        '닭껍데기', '닭껍질', '닭발', '닭머리', '닭내장', '닭갈비',
        '닭간', '닭폐', '닭심장', '닭신장', '닭위', '닭목',
        '닭뼈', '닭골', '닭수육', '닭보쌈', '닭불고기',
        '닭김치찌개', '닭된장찌개', '닭고추장찌개', '닭볶음',
        '닭찜', '닭조림', '닭튀김', '닭구이', '닭스테이크',
        '닭샐러드', '닭스프', '닭국', '닭탕', '닭죽',
        '치킨가슴살', '치킨다리살', '치킨날개', '치킨목살', '치킨안심', '치킨다짐육',
        '치킨껍데기', '치킨껍질', '치킨발', '치킨머리', '치킨내장',
        '치킨간', '치킨폐', '치킨심장', '치킨신장', '치킨위', '치킨목',
        '치킨뼈', '치킨골', '치킨수육', '치킨보쌈', '치킨불고기',
        '치킨김치찌개', '치킨된장찌개', '치킨고추장찌개', '치킨볶음',
        '치킨찜', '치킨조림', '치킨튀김', '치킨구이', '치킨스테이크',
        '치킨샐러드', '치킨스프', '치킨국', '치킨탕', '치킨죽',
        '닭고기', '닭살', '닭봉', '윙봉'
        # 일반적인 닭/치킨 키워드 (우선순위 낮음)
        '닭', '치킨', '닭강정', '찜닭', '갈릭치킨', '간장닭갈비', '고추장닭갈비', '통닭', '통닭다리'
        '닭주물럭', '가라아게', '치킨가라아게', '불닭', '불닭발', '닭도리', '닭꼬치', '텐터', '치킨텐더',
        '치킨너겟','버팔로', 
        ],
    '돼지고기': [
        # 구체적인 돼지고기 키워드 (우선순위 높음)
        '돼지갈비', '돼지목살', '돼지등심', '돼지안심', '돼지다짐육',
        '돼지고기', '돼지살', '돼지육', '돼지껍데기', '돼지껍질',
        '돼지족발', '돼지머리', '돼지내장', '돼지간', '돼지폐',
        '돼지심장', '돼지신장', '돼지대장', '돼지소장', '돼지위',
        '돼지혀', '돼지꼬리', '돼지발', '돼지귀', '돼지코',
        '돼지뼈', '돼지골', '돼지수육', '돼지보쌈', '돼지불고기',
        '돼지김치찌개', '돼지된장찌개', '돼지고추장찌개','돈육','돈불고기', '돈목살', '한돈'
        # 일반적인 돼지고기 키워드 (우선순위 낮음)
        '돼지', '삼겹', '편육','제육' '립', '족발', '왕족발', '장충동', '학센',   ]
}

# 2. 유형분류 함수

def classify_category(product_name):
    """
    품목명을 분석하여 육종 카테고리를 분류하는 함수
    키워드 우선순위를 고려하여 더 정확한 분류를 수행
    """
    if pd.isna(product_name) or product_name == '':
        return '기타'
    
    product_name = str(product_name).strip()
    
    # 우선순위가 높은 키워드부터 검사 (더 구체적인 키워드가 우선)
    # 1. 소고기 관련 키워드 (한우, 소 등이 먼저 매칭되어야 함)
    for keyword in Category_keyword['소고기']:
        if keyword in product_name:
            return '소고기'
    
    # 2. 돼지고기 관련 키워드
    for keyword in Category_keyword['돼지고기']:
        if keyword in product_name:
            return '돼지고기'
    
    # 3. 닭고기 관련 키워드
    for keyword in Category_keyword['닭고기']:
        if keyword in product_name:
            return '닭고기'
    
    return '기타'

# 3. 파일로딩 및 처리

def process_file(file_path):
    """
    엑셀 파일을 읽어서 카테고리를 추가하고 처리하는 함수
    """
    try:
        # 엑셀 파일 읽기 (read_excel은 encoding 매개변수를 지원하지 않음)
        df = pd.read_excel(file_path)
        
        # 컬럼명 확인 및 수정
        print(f"엑셀 파일 컬럼: {list(df.columns)}")
        
        # 품목명 컬럼 찾기 (대소문자 구분 없이)
        product_column = None
        for col in df.columns:
            if '품목' in str(col) or 'product' in str(col).lower():
                product_column = col
                break
        
        if product_column is None:
            raise ValueError("품목명 컬럼을 찾을 수 없습니다. 엑셀 파일에 '품목명' 또는 'product' 컬럼이 있는지 확인해주세요.")
        
        print(f"품목명 컬럼 사용: {product_column}")
        
        # 카테고리 분류
        df['카테고리'] = df[product_column].apply(classify_category)
        
        # A열에 카테고리 추가 (기존 컬럼들을 오른쪽으로 이동)
        cols = ['카테고리'] + [col for col in df.columns if col != '카테고리']
        df = df[cols]
        
        return df, product_column
        
    except Exception as e:
        print(f"파일 처리 중 오류 발생: {e}")
        raise

# 4. 데이터베이스 저장

def save_to_db(df, db_path="product_category.db"):
    """
    처리된 데이터를 SQLite 데이터베이스에 저장하는 함수
    """
    try:
        conn = sqlite3.connect(db_path)
        df.to_sql('product_category', conn, if_exists='replace', index=False)
        conn.close()
        print(f"데이터베이스 저장 완료: {db_path}")
    except Exception as e:
        print(f"데이터베이스 저장 중 오류 발생: {e}")
        raise

# 5. 엑셀 파일 저장

def save_to_excel(df, output_path):
    """
    처리된 데이터를 엑셀 파일로 저장하는 함수
    """
    try:
        df.to_excel(output_path, index=False)
        print(f"엑셀 파일 저장 완료: {output_path}")
    except Exception as e:
        print(f"엑셀 파일 저장 중 오류 발생: {e}")
        raise

# 6. 카테고리 통계 출력

def print_category_stats(df):
    """
    카테고리별 통계를 출력하는 함수
    """
    print("\n=== 카테고리별 분류 결과 ===")
    category_counts = df['카테고리'].value_counts()
    for category, count in category_counts.items():
        print(f"{category}: {count}개")
    print(f"총 품목 수: {len(df)}개")

# 7. 메인 함수

if __name__ == "__main__":
    print("=== MAS 판매품목 육종 카테고리 분류 프로그램 ===")
    print("엑셀 파일의 품목명을 분석하여 돼지고기, 소고기, 닭고기, 기타로 분류합니다.\n")
    
    # 파일 경로 입력
    file_path = input("처리할 엑셀 파일 경로를 입력하세요: ").strip()
    
    # 파일 존재 확인
    if not os.path.exists(file_path):
        print(f"오류: 파일을 찾을 수 없습니다 - {file_path}")
        exit(1)
    
    try:
        # 파일 처리
        print(f"\n파일 처리 중: {file_path}")
        df, product_column = process_file(file_path)
        
        # 결과 출력
        print_category_stats(df)
        
        # 데이터베이스 저장
        save_to_db(df)
        
        # 엑셀 파일 저장 (원본 파일명에 _categorized 추가)
        base_name = os.path.splitext(file_path)[0]
        output_path = f"{base_name}_categorized.xlsx"
        save_to_excel(df, output_path)
        
        # 샘플 데이터 출력
        print(f"\n=== 처리 결과 샘플 (상위 10개) ===")
        print(df[['카테고리', product_column]].head(10).to_string(index=False))
        
        print(f"\n처리 완료! 결과 파일: {output_path}")
        
    except Exception as e:
        print(f"오류 발생: {e}")
        print("프로그램을 종료합니다.")