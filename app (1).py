"""쿠팡 매입 확인 — pip install streamlit pandas openpyxl; streamlit run app_coupang_purchase.py"""
import io
import unicodedata
from collections import defaultdict
import pandas as pd
import streamlit as st
from st_aggrid import AgGrid, GridOptionsBuilder, JsCode

st.set_page_config(page_title='쿠팡 매입 확인',page_icon='📦',layout='wide')
st.title('쿠팡 매입 확인')
st.caption('버전 1208 · 매입 현황 통합')
st.caption('통합 서식 1개 업로드 · 원본 RAW 모든 행 합산 · 센터 및 SKU 매핑 검증 · 이력 저장 없음')

def compact_dataframe(data, **kwargs):
    frame = data.data if not isinstance(data, pd.DataFrame) else data
    height = min(720, 38 + 35 * max(1, len(frame)) + 20)
    def text_width(value):
        return sum(14 if unicodedata.east_asian_width(ch) in ('W', 'F') else 8 for ch in str(value))
    config = dict(kwargs.pop('column_config', {}) or {})
    flexible = next((c for c in ('SKU명', '품목명', '제품명') if c in frame.columns), None)
    for col in frame.columns:
        if col == flexible or col in config:
            continue
        def display_value(v):
            if pd.isna(v): return '—'
            if isinstance(v, pd.Timestamp): return str(v)
            if isinstance(v, (int, float)):
                return f'{v:,.2f}'.rstrip('0').rstrip('.') if v % 1 else f'{v:,.0f}'
            return str(v)
        longest = max([text_width(col)] + [text_width(display_value(v)) for v in frame[col]])
        config[col] = st.column_config.Column(width=max(48, longest + 28))
    kwargs['use_container_width'] = True
    st.dataframe(data, height=height, column_config=config, **kwargs)

@st.cache_data(show_spinner=False)
def load(raw):
    xl=pd.ExcelFile(io.BytesIO(raw))
    required=['RAW_입고상세내역','Sales Report (Coupang)','센터 참조','상품매핑관리']
    missing=set(required)-set(xl.sheet_names)
    if missing: raise ValueError('필수 시트 누락: '+', '.join(sorted(missing)))
    raw_df=pd.read_excel(xl,'RAW_입고상세내역',dtype={'SKU번호':str,'물류센터':str})
    sales=pd.read_excel(xl,'Sales Report (Coupang)',dtype={'제품코드':str,'점포':str})
    centers=pd.read_excel(xl,'센터 참조',header=None,usecols='A:B',names=['센터코드','센터명'],dtype=str)
    products=pd.read_excel(xl,'상품매핑관리',dtype={'SKU ID':str,'ME코드':str})
    return raw_df,sales,centers,products

def clean(v):
    if pd.isna(v): return ''
    s=str(v).strip()
    return s[:-2] if s.endswith('.0') and s[:-2].isdigit() else s

def num(s): return pd.to_numeric(s,errors='coerce').fillna(0)

def center_key(v):
    # RAW may use min34 / MIN34 while the reference uses another case.
    return ''.join(clean(v).split()).casefold()


file=st.file_uploader('업데이트한 통합 엑셀 파일 업로드',type=['xlsx'])
if file is None:
    st.info('RAW_입고상세내역 / Sales Report (Coupang) / 센터 참조 / 상품매핑관리 시트가 있는 파일을 업로드해 주세요.')
    st.stop()
try:
    raw,sales,centers,products=load(file.getvalue())
    for sheet,df,cols in [('RAW_입고상세내역',raw,['SKU번호','물류센터','입고/반출시각','수량','총공급가액']),('Sales Report',sales,['Date','점포','제품코드','수량','Total Amount']),('상품매핑관리',products,['SKU ID','ME코드'])]:
        absent=set(cols)-set(df.columns)
        if absent:raise ValueError(f'{sheet}: 열 누락 {sorted(absent)}')
except Exception as e:
    st.error(f'파일 구조를 확인해 주세요: {e}')
    st.stop()

# Remove empty template rows, not duplicate transactions.
raw=raw[raw['SKU번호'].notna() & raw['물류센터'].notna()].copy()
sales=sales[sales['제품코드'].notna() & sales['점포'].notna()].copy()
raw['_raw_id']=range(len(raw))
raw['SKU번호']=raw['SKU번호'].map(clean)
raw['센터코드']=raw['물류센터'].map(clean)
raw['센터키']=raw['센터코드'].map(center_key)
raw['입고일']=pd.to_datetime(raw['입고/반출시각'],errors='coerce').dt.normalize()
raw['입고수량']=num(raw['수량'])
raw['입고금액']=num(raw['총공급가액'])
sales['ME코드']=sales['제품코드'].map(clean)
sales['센터명']=sales['점포'].map(clean)
sales['발주수량']=num(sales['수량'])
sales['발주금액']=num(sales['Total Amount'])
sales['예정일']=pd.to_datetime(sales['Date'],errors='coerce').dt.normalize()

centers['센터코드']=centers['센터코드'].map(clean)
centers['센터명']=centers['센터명'].map(clean)
centers['센터키']=centers['센터코드'].map(center_key)
centers=centers[(centers['센터코드']!='')&(centers['센터명']!='')]
center_map=centers.groupby('센터키')['센터명'].agg(lambda s:sorted(set(s))).to_dict()
products['SKU ID']=products['SKU ID'].map(clean)
products['ME코드']=products['ME코드'].map(clean)
products=products[products['SKU ID'].str.fullmatch(r'\d+',na=False) & products['ME코드'].str.startswith('ME',na=False)]
product_map=products.groupby('SKU ID')['ME코드'].agg(lambda s:sorted(set(s))).to_dict()
shared_sku=products.groupby('SKU ID')['ME코드'].nunique()
shared_sku=shared_sku[shared_sku>1]
if not shared_sku.empty:
    with st.expander('상품 매핑 확인: 동일 SKU에 복수 ME코드 등록'):
        st.caption('동일 제품의 코드 전환일 수도 있으나, 용량이 다른 제품은 SKU ID를 확인해 주세요.')
        compact_dataframe(products[products['SKU ID'].isin(shared_sku.index)][['SKU ID','ME코드','상품명']].drop_duplicates(),hide_index=True,use_container_width=True)
raw['센터후보']=raw['센터키'].map(lambda x:center_map.get(x,[]))
raw['ME후보']=raw['SKU번호'].map(lambda x:product_map.get(x,[]))
raw['센터명']=raw['센터후보'].map(lambda a:a[0] if len(a)==1 else '')
raw['ME코드']=raw['ME후보'].map(lambda a:a[0] if len(a)==1 else '')
raw['매핑상태']=raw.apply(lambda r:'센터 미등록' if not r['센터후보'] else '센터 중복 매핑' if len(r['센터후보'])>1 else 'SKU 미등록' if not r['ME후보'] else 'SKU 중복 매핑' if len(r['ME후보'])>1 else '정상',axis=1)


import re

def norm(v):
    return re.sub(r'\s+', '', clean(v)).casefold()

def dates_between(df, col, start, end):
    return df[df[col].between(pd.Timestamp(start), pd.Timestamp(end), inclusive='both')].copy()

st.sidebar.header('기간별 일괄 매입확인')
order_dates=sales['예정일'].dropna()
receipt_dates=raw['입고일'].dropna()
if order_dates.empty or receipt_dates.empty:
    st.error('입고예정일 또는 RAW 실제 입고일이 없습니다. 원본 날짜 열을 확인해 주세요.')
    st.stop()
order_start=st.sidebar.date_input('입고예정일 시작', value=order_dates.min().date(), key='os')
order_end=st.sidebar.date_input('입고예정일 종료 (포함)', value=order_dates.max().date(), key='oe')
receipt_start=order_start
receipt_end=receipt_dates.max().date()
st.sidebar.caption(f'RAW 실제 입고기간 (자동): {receipt_start} ~ {receipt_end}')
if order_start>order_end:
    st.error('입고예정일 시작일이 종료일보다 늦을 수 없습니다.')
    st.stop()
selected_sales=dates_between(sales,'예정일',order_start,order_end)
selected_raw=dates_between(raw,'입고일',receipt_start,receipt_end)
if receipt_start>receipt_end:
    st.warning('RAW 데이터의 마지막 실제 입고일이 선택한 입고예정일 시작일보다 빠릅니다. RAW 조회 결과가 비어 있습니다.')

# 센터별 입고예정일을 기준으로 실제 입고일을 가장 가까운 이전 예정일에 연결합니다.
# 선택 범위 밖의 다음 예정일도 경계로 사용하여 잘못된 배분을 방지합니다.
selected_sales['상품명키']=selected_sales.get('제품명',pd.Series('',index=selected_sales.index)).map(norm)
selected_sales=selected_sales.reset_index(drop=True)
selected_sales['연결SKU']=selected_sales['ME코드'].map(lambda me:set(products.loc[products['ME코드']==me,'SKU ID']))
parent=list(range(len(selected_sales)))
def find(i):
    while parent[i]!=i:
        parent[i]=parent[parent[i]]
        i=parent[i]
    return i
def union(i,j):
    a,b=find(i),find(j)
    if a!=b:parent[b]=a
# 같은 센터, 같은 입고예정일, 같은 품목만 하나의 발주 그룹으로 합칩니다.
for (center,planned_date),indices in selected_sales.groupby(['센터명','예정일']).groups.items():
    indices=list(indices)
    for pos,i in enumerate(indices):
        for j in indices[pos+1:]:
            a,b=selected_sales.loc[i],selected_sales.loc[j]
            if (a['상품명키'] and a['상품명키']==b['상품명키']) or (a['연결SKU'] & b['연결SKU']):
                union(i,j)
selected_sales['그룹']=[find(i) for i in range(len(selected_sales))]
items=[]
for gid,g in selected_sales.groupby('그룹',sort=False):
    items.append(dict(센터명=g['센터명'].iloc[0],ME코드=', '.join(sorted(set(g['ME코드']))),
        품목명=' / '.join(dict.fromkeys(g.get('제품명',pd.Series('',index=g.index)).map(clean))),
        입고예정일=g['예정일'].iloc[0],
        발주수량=g['발주수량'].sum(),발주금액=g['발주금액'].sum(),
        입고수량=0.,입고금액=0.,SKU집합=set().union(*g['연결SKU'].tolist()),그룹=gid))
lookup={}
for item in items:
    for sku in item['SKU집합']:
        lookup.setdefault((item['센터명'],item['입고예정일'],sku),[]).append(item)
# 센터별 전체 Sales Report 날짜를 경계로 사용합니다. (선택 범위 내 날짜만 쓰면
# 다음 발주일 이후 입고가 이전 발주에 잘못 연결될 수 있습니다.)
center_dates={c:sorted(set(g['예정일'].dropna())) for c,g in sales.groupby('센터명')}
from bisect import bisect_right
receipt_rows=[]
for _,r in selected_raw.iterrows():
    row=r.to_dict();candidates=[];target_date=pd.NaT
    if len(r['센터후보'])==1 and pd.notna(r['입고일']):
        center=r['센터후보'][0]
        dates=center_dates.get(center,[])
        idx=bisect_right(dates,r['입고일'])-1
        if idx>=0:
            target_date=dates[idx]
            candidates=lookup.get((center,target_date,r['SKU번호']),[])
            if not candidates:
                name=norm(r.get('SKU명',''))
                if name:
                    candidates=[it for it in items if it['센터명']==center and it['입고예정일']==target_date
                                and name in [norm(n) for n in it['품목명'].split(' / ')]]
    row['연결입고예정일']=target_date
    if len(candidates)==1:
        it=candidates[0]
        it['입고수량']+=r['입고수량'];it['입고금액']+=r['입고금액']
        row['연결그룹']=it['그룹'];row['매칭상태']='발주 연결'
    else:
        row['연결그룹']=None
        row['연결입고예정일']=pd.NaT
        row['매칭상태']=('센터 매핑 확인 필요' if len(r['센터후보'])!=1 else
                       '복수 발주 후보' if len(candidates)>1 else
                       '연결 입고예정일 없음' if pd.isna(target_date) else '발주 미연결')
    receipt_rows.append(row)
receipt=pd.DataFrame(receipt_rows)

# 2차 수량/금액 대조: 날짜 기준으로 미완료된 건만 재배정합니다.
# 원본 RAW 행을 삭제하거나 쪼개지 않고 동일 센터·품목·입고일 단위로 이동합니다.
# 같은 센터의 인접 입고예정일 사이에서만 후보를 찾고, 정확히 완료되는
# 발주 수를 우선 최대화한 다음 원래 날짜 연결에서의 변경을 최소화합니다.
def reconcile_receipts(receipt, items):
    if receipt.empty:
        return receipt
    receipt['매칭방식']='미연결'
    if not items:
        return receipt
    from itertools import product as iter_product
    import math
    by_gid={it['그룹']:it for it in items}
    receipt['매칭방식']='날짜 기준'
    receipt.loc[receipt['매칭상태']!='발주 연결','매칭방식']='미연결'
    # 확실한 센터/SKU 매핑이 없는 건은 수량만으로 억지 연결하지 않습니다.
    eligible=receipt[(receipt['센터후보'].map(len)==1) & (receipt['ME후보'].map(len)>0) & receipt['입고일'].notna() &
                     (receipt['입고수량']>0)].copy()
    if eligible.empty:return receipt
    for (center,sku),part in eligible.groupby(['센터명','SKU번호'],sort=False):
        relevant=[it for it in items if it['센터명']==center and sku in it['SKU집합']]
        if not relevant:continue
        # 조회기간 외 발주와 경쟁하는 경우 자동 재배정하지 않음
        outside=sales[(sales['센터명']==center)&sales['ME코드'].isin(product_map.get(sku,[]))&~sales['예정일'].between(pd.Timestamp(order_start),pd.Timestamp(order_end))]
        if any(outside['예정일'].between(day-pd.Timedelta(days=7),day).any() for day in part['입고일'].unique()):continue
        relevant=sorted(relevant,key=lambda x:x['입고예정일'])
        # 한 SKU가 동일 예정일에 복수 발주그룹으로 매칭되면 자동 재배정하지 않습니다.
        if len({it['입고예정일'] for it in relevant})!=len(relevant):continue
        gids={it['그룹'] for it in relevant}
        # 다른 SKU 입고와 혼합된 발주그룹은 개별 SKU 재배정 시 이중 계산 우려가 있어 제외.
        # 복수 ME 매핑도 실제 연결 그룹이 유일하면 검토
        # 같은 센터·SKU·실제 입고일의 RAW 행을 하나의 이동 단위로 취급합니다.
        blocks=[]
        for block_key,rows in part.groupby(['입고일']+(['번호'] if '번호' in part.columns else []),sort=True,dropna=False):
            day=rows['입고일'].iloc[0]
            idxs=list(rows.index)
            assigned=set(receipt.loc[idxs,'연결그룹'].dropna())
            if assigned-gids:continue
            blocks.append((day,idxs,float(rows['입고수량'].sum()),float(rows['입고금액'].sum()),
                           next(iter(assigned)) if len(assigned)==1 else None))
        if not blocks or len(blocks)>11 or len(relevant)>7:continue
        # 다른 SKU/행이 이미 해당 그룹에 연결되어 있는 경우 재배정 금지.
        all_indices={idx for _,idxs,_,_,_ in blocks for idx in idxs}
        if any(not receipt.index[(receipt['연결그룹']==it['그룹']) & (~receipt.index.isin(all_indices))].empty
               for it in relevant):continue
        targets=[it['그룹'] for it in relevant]
        dates=[it['입고예정일'] for it in relevant]
        qty=[float(it['발주수량']) for it in relevant]
        amount=[float(it['발주금액']) for it in relevant]
        options=[]
        for day,idxs,q,a,original in blocks:
            choices=[]
            for j,dt in enumerate(dates):
                distance=abs((day-dt).days)
                # 인접 예정일 간 혼동만 교정. 다른 월/장기 지연은 추정 매칭하지 않음.
                if 0 <= (day-dt).days <= 7 and (original not in targets or abs(j-targets.index(original))<=1):
                    choices.append(j)
            if original in targets:
                j=targets.index(original)
                if j not in choices:choices.append(j)
            if original not in targets:
                choices.append(-1)  # 기존 연결은 해제하지 않음
            options.append(choices)
        # 탐색 폭 제한: 지나치게 복잡한 조합은 기존 결과를 유지합니다.
        complexity=math.prod(map(len,options))
        if complexity>250000:continue
        original_assignment=[targets.index(b[4]) if b[4] in targets else -1 for b in blocks]
        def quality(assign):
            qsum=[0.]*len(targets);asum=[0.]*len(targets)
            for j,b in zip(assign,blocks):
                if j>=0:qsum[j]+=b[2];asum[j]+=b[3]
            complete=sum(abs(qsum[j]-qty[j])<0.00001
                         for j in range(len(targets)))
            over=sum(max(0,qsum[j]-qty[j]) for j in range(len(targets)))
            # 원래 매칭이 유지되면 동점에서 우선, 그 다음 날짜 근접도.
            changes=sum(j!=old for j,old in zip(assign,original_assignment))
            dist=sum(abs((b[0]-dates[j]).days) for j,b in zip(assign,blocks) if j>=0)
            unmatched=sum(b[2] for j,b in zip(assign,blocks) if j<0)
            price_error=sum(abs(asum[j]-qsum[j]*amount[j]/qty[j]) for j in range(len(targets)) if qty[j]>0)
            return (complete,-sum(abs(qsum[j]-qty[j]) for j in range(len(targets))),-unmatched,-changes,-over,-dist)
        baseline=quality(original_assignment)
        best=baseline;winner=None; ambiguous=False
        for choice in iter_product(*options):
            score=quality(choice)
            if score>best:
                best=score;winner=choice;ambiguous=False
            elif score==best and winner is not None and choice!=winner:
                ambiguous=True
        if winner is None or ambiguous:continue
        for j,old,block in zip(winner,original_assignment,blocks):
            if j==old:continue
            day,idxs,_,_,_=block
            if j<0:
                receipt.loc[idxs,'연결그룹']=None
                receipt.loc[idxs,'연결입고예정일']=pd.NaT
                receipt.loc[idxs,'매칭상태']='발주 미연결'
                receipt.loc[idxs,'매칭방식']='미연결'
            else:
                receipt.loc[idxs,'연결그룹']=targets[j]
                receipt.loc[idxs,'연결입고예정일']=dates[j]
                receipt.loc[idxs,'매칭상태']='발주 연결'
                receipt.loc[idxs,'매칭방식']='수량 기준 재배정'
    # 미연결 RAW: 동일 센터/SKU의 유일한 발주 후보를 재검토합니다.
    for (center,sku),part in receipt[(receipt['연결그룹'].isna()) & (receipt['센터후보'].map(len)==1) & (receipt['입고수량']>0)].groupby(['센터명','SKU번호']):
        for day,rows in part.groupby('입고일'):
            candidates=[it for it in items if it['센터명']==center and sku in it['SKU집합'] and 0 <= (day-it['입고예정일']).days <= 7]
            # 조회기간 밖의 동일 SKU 발주도 경쟁 후보로 확인합니다.
            me_codes=product_map.get(sku,[])
            outside=sales[(sales['센터명']==center)&sales['ME코드'].isin(me_codes)&sales['예정일'].between(day-pd.Timedelta(days=7),day)&~sales['예정일'].between(pd.Timestamp(order_start),pd.Timestamp(order_end))]
            if len(candidates)!=1 or not outside.empty:continue
            it=candidates[0]; gid=it['그룹']
            prior=receipt[receipt['연결그룹']==gid]
            q=rows['입고수량'].sum(); a=rows['입고금액'].sum()
            if q<=0 or it['발주수량']<=0 or prior['입고수량'].sum()+q>it['발주수량']:continue
            if abs(prior['입고수량'].sum()+q-it['발주수량'])>0.00001:continue
            receipt.loc[rows.index,'연결그룹']=gid
            receipt.loc[rows.index,'연결입고예정일']=it['입고예정일']
            receipt.loc[rows.index,'매칭상태']='발주 연결'
            receipt.loc[rows.index,'매칭방식']='동일 SKU 지연 입고 추정'
    # 최종 잔량 대조: 같은 센터·SKU/ME의 미연결 입고를 부족 발주와 비교.
    # 금액은 연결 조건이 아니라 연결 후 검증 항목입니다.
    for (center,sku),part in receipt[(receipt['연결그룹'].isna()) & (receipt['센터후보'].map(len)==1) & (receipt['입고수량']>0)].groupby(['센터명','SKU번호']):
        for day,rows in part.groupby('입고일'):
            q=rows['입고수량'].sum()
            mes=set(product_map.get(sku,[]))
            candidates=[it for it in items if it['센터명']==center and (sku in it['SKU집합'] or mes.intersection(it['ME코드'].split(', '))) and 0 <= (day-it['입고예정일']).days <= 7]
            outside=sales[(sales['센터명']==center)&sales['ME코드'].isin(mes)&sales['예정일'].between(day-pd.Timedelta(days=7),day)&~sales['예정일'].between(pd.Timestamp(order_start),pd.Timestamp(order_end))]
            if not outside.empty: continue
            exact=[it for it in candidates if abs(it['발주수량']-receipt.loc[receipt['연결그룹']==it['그룹'],'입고수량'].sum()-q)<0.00001]
            if len(exact)!=1: continue
            it=exact[0]
            receipt.loc[rows.index,'연결그룹']=it['그룹']
            receipt.loc[rows.index,'연결입고예정일']=it['입고예정일']
            receipt.loc[rows.index,'매칭상태']='발주 연결'
            receipt.loc[rows.index,'매칭방식']='잔여 수량 일치 연결'
    # 최초 계산 누적치는 재배정된 최종 결과로 재산출합니다.
    for it in items:
        group_rows=receipt[receipt['연결그룹']==it['그룹']]
        it['입고수량']=group_rows['입고수량'].sum()
        it['입고금액']=group_rows['입고금액'].sum()
    return receipt

if not receipt.empty:
    receipt=reconcile_receipts(receipt,items)
records=[]
for it in items:
    rec={k:v for k,v in it.items() if k!='SKU집합'}
    rec['수량차이']=rec['입고수량']-rec['발주수량']
    rec['금액차이']=rec['입고금액']-rec['발주금액']
    if rec['입고수량']==0:status='미입고'
    elif rec['입고수량']<rec['발주수량']:status='부분 입고'
    elif rec['입고수량']>rec['발주수량']:status='초과 입고'
    elif abs(rec['금액차이'])>0.5:status='금액 확인 필요'
    else:status='매입 완료'
    rec['매입상태']=status
    records.append(rec)
columns=['센터명','입고예정일','ME코드','품목명','발주수량','입고수량','수량차이','발주금액','입고금액','금액차이','매입상태','그룹']
merged=pd.DataFrame(records,columns=columns)
if not receipt.empty:
    status_map={r['그룹']:r['매입상태'] for r in records}
    receipt['품목매입상태']=receipt['연결그룹'].map(status_map).fillna('발주 미연결')
else:
    receipt=pd.DataFrame(columns=list(selected_raw.columns)+['연결입고예정일','연결그룹','매칭방식','매칭상태','품목매입상태'])

# 매핑 불확실 건은 최종 매입 판정과 분리 (원본 합계는 유지).
valid_me=set(products['ME코드'])
known_centers=set(centers['센터명'])
review_groups=set()
review_reasons={}
for it in items:
    codes=set(it['ME코드'].split(', '))
    reasons=[]
    if codes-valid_me: reasons.append('ME코드 미등록')
    if it['센터명'] not in known_centers: reasons.append('센터 미등록')
    if it['SKU집합'] & set(shared_sku.index): reasons.append('SKU 복수 ME 매핑')
    if reasons:
        review_groups.add(it['그룹']); review_reasons[it['그룹']]=' / '.join(reasons)
# RAW 매핑 오류와 연결된 발주도 함께 검증 대상으로 이동.
for _,r in receipt.iterrows():
    if r['매핑상태']!='정상' or r['매칭상태']=='복수 발주 후보':
        if pd.notna(r['연결그룹']):
            review_groups.add(r['연결그룹']); review_reasons[r['연결그룹']]=r['매핑상태'] if r['매핑상태']!='정상' else r['매칭상태']
        # 미연결 오류 RAW와 동일 품목명 또는 후보 코드인 미완료 발주만 보류.
        for it in items:
            if it['센터명'] not in r['센터후보'] or it['입고수량']>=it['발주수량']: continue
            if not 0 <= (r['입고일']-it['입고예정일']).days <= 7: continue
            if set(r['ME후보']) & set(it['ME코드'].split(', ')) or (norm(r.get('SKU명','')) and norm(r.get('SKU명','')) in [norm(n) for n in it['품목명'].split(' / ')]):
                review_groups.add(it['그룹']); review_reasons[it['그룹']]='RAW 상품 매핑 확인 필요'
merged.loc[merged['그룹'].isin(review_groups),'매입상태']='매핑 확인 필요'
receipt['매핑검증사유']=receipt['매핑상태'].where(receipt['매핑상태']!='정상','')
mask=receipt['연결그룹'].isin(review_groups)
receipt.loc[mask,'매핑검증사유']=receipt.loc[mask,'연결그룹'].map(review_reasons)
receipt.loc[receipt['매칭상태']=='복수 발주 후보','매핑검증사유']='복수 발주 후보'
receipt.loc[receipt['매핑검증사유']!='','품목매입상태']='매핑 확인 필요'

st.caption(f'입고예정일 {order_start} ~ {order_end} / RAW 실제 입고일 {receipt_start} ~ {receipt_end} (자동) · 센터별 날짜 우선 연결 후 인접 예정일의 수량 일치 우선 재배정')
centers_available=sorted(set(selected_sales['센터명'].dropna()) | set(selected_raw['센터명'].dropna()))
summary_slot=st.container()
verification_slot=st.empty()
center=st.selectbox('센터 선택',['전체 센터']+centers_available)
orders_view=merged if center=='전체 센터' else merged[merged['센터명']==center]
raw_view=receipt if center=='전체 센터' else receipt[receipt['센터명']==center]
order_sum=orders_view['발주금액'].sum()
raw_sum=raw_view['입고금액'].sum()
matched_sum=raw_view.loc[raw_view['매칭상태']=='발주 연결','입고금액'].sum()
unmatched_sum=raw_sum-matched_sum
with summary_slot:
    m1,m2,m3=st.columns(3)
    m1.metric('기간 발주 총금액',f'{order_sum:,.0f}원')
    m2.metric('기간 RAW 전체 입고금액',f'{raw_sum:,.0f}원')
    m3.metric('전체 금액 차이 (RAW − 발주)',f'{raw_sum-order_sum:+,.0f}원')
    # 수량 요약: 금액 요약과 동일한 센터 및 조회기간 기준 (표시 필터 적용 전).
    order_qty=orders_view['발주수량'].sum()
    raw_qty=raw_view['입고수량'].sum()
    matched_qty=raw_view.loc[raw_view['매칭상태']=='발주 연결','입고수량'].sum()
    qty_diff=raw_qty-order_qty
    q1,q2,q3=st.columns(3)
    q1.metric('기간 발주 총수량',f'{order_qty:,.0f} EA')
    q2.metric('기간 RAW 전체 입고수량',f'{raw_qty:,.0f} EA')
    q3.metric('전체 수량 차이 (RAW − 발주)',f'{qty_diff:+,.0f} EA' if qty_diff else '0 EA')
    st.caption(f'발주 미연결 RAW 수량 {raw_qty-matched_qty:,.0f} EA · 수량은 RAW 원본의 부호를 유지하여 합산하며, 반출이 포함될 수 있습니다.')
    st.caption(f'발주 미연결 RAW 금액 {unmatched_sum:,.0f}원 · 기간 차이에는 이전 발주 지연 입고, 반출, 다른 발주 건이 포함될 수 있으므로 품목별 대조가 필요합니다.')

t1,t2=st.tabs(['① 매입 현황','② 매핑 검증'])
with t1:
    st.subheader('발주 · 입고 차이')
    date_options_raw=sorted(raw_view['입고일'].dt.date.dropna().unique())
    selected_raw_dates=st.multiselect('RAW 실제 입고일 필터',date_options_raw,default=date_options_raw)
    filtered=raw_view[raw_view['입고일'].dt.date.isin(selected_raw_dates)].copy()
    st.caption(f'선택 날짜 RAW 전체 금액 {raw_view.loc[raw_view["입고일"].dt.date.isin(selected_raw_dates),"입고금액"].sum():,.0f}원')
    # 날짜 필터는 발주 그룹 선택에만 적용하고 선택된 그룹의 전체 입고를 합산합니다.
    def unique_join(values):
        return ', '.join(dict.fromkeys(x for x in values.map(clean) if x))
    def date_join(values):
        return ', '.join(sorted({pd.Timestamp(v).strftime('%Y-%m-%d') for v in values if pd.notna(v)}))
    def build_grouped(filtered):
        cols=['입고일','연결입고예정일','센터명','센터코드','SKU번호','SKU명','ME코드','발주수량','입고수량','연결 누적 입고수량','입고금액','원본행수','매칭방식','매칭상태','품목매입상태','연결그룹']
        selected_groups=filtered['연결그룹'].dropna().unique()
        linked=raw_view[raw_view['연결그룹'].isin(selected_groups)].copy()
        unlinked=filtered[filtered['연결그룹'].isna()].copy()
        linked=linked[linked['매핑검증사유']=='']
        unlinked=unlinked[unlinked['매핑검증사유']=='']
        rows=[]
        order_index=merged.set_index('그룹')
        for gid,g in linked.groupby('연결그룹'):
            o=order_index.loc[gid]
            rows.append({'입고일':date_join(g['입고일']),'연결입고예정일':o['입고예정일'].strftime('%Y-%m-%d'),
                '센터명':o['센터명'],'센터코드':unique_join(g['센터코드']),'SKU번호':unique_join(g['SKU번호']),
                'SKU명':unique_join(g['SKU명']),'ME코드':o['ME코드'],'발주수량':o['발주수량'],
                '입고수량':g['입고수량'].sum(),'연결 누적 입고수량':o['입고수량'],'입고금액':g['입고금액'].sum(),
                '원본행수':len(g),'매칭방식':unique_join(g['매칭방식']),'매칭상태':'발주 연결','품목매입상태':o['매입상태'],'연결그룹':gid})
        for _,g in unlinked.groupby(['입고일','센터명','센터코드','SKU번호','SKU명','ME코드'],dropna=False):
            r=g.iloc[0]; rows.append({**{c:r[c] for c in ['센터명','센터코드','SKU번호','SKU명','ME코드']},
                '입고일':date_join(g['입고일']),'연결입고예정일':'','입고수량':g['입고수량'].sum(),'입고금액':g['입고금액'].sum(),
                '원본행수':len(g),'매칭방식':unique_join(g['매칭방식']),'매칭상태':unique_join(g['매칭상태']), '품목매입상태':'발주 미연결'})
        grouped=pd.DataFrame(rows,columns=cols)
        for c in ['발주수량','입고수량','연결 누적 입고수량','입고금액']:
            grouped[c]=pd.to_numeric(grouped[c],errors='coerce')
        # 미입고 발주에는 RAW 행이 없으므로 화면 표시용 행만 추가합니다.
        # 실제 입고일 필터와 무관하게 선택 센터·발주기간의 미입고를 표시합니다.
        missing_orders=orders_view[(orders_view['매입상태']=='미입고') & ~orders_view['그룹'].isin(raw_view['연결그룹'].dropna())]
        if not missing_orders.empty:
            missing_rows=pd.DataFrame([
                {'입고일':None,'연결입고예정일':r['입고예정일'].strftime('%Y-%m-%d') if pd.notna(r['입고예정일']) else None,
                 '센터명':r['센터명'],'센터코드':', '.join(sorted(set(centers.loc[centers['센터명']==r['센터명'],'센터코드']))),'연결그룹':r['그룹'],
                 'SKU번호':', '.join(sorted(set().union(*(set(products.loc[products['ME코드']==me,'SKU ID']) for me in r['ME코드'].split(', '))))),
                 'SKU명':r['품목명'],'ME코드':r['ME코드'],
                 '발주수량':r['발주수량'],'입고수량':0,'연결 누적 입고수량':0,'입고금액':0,'원본행수':0,
                 '매칭방식':'-','매칭상태':'실제 입고 없음','품목매입상태':'미입고'}
                for _,r in missing_orders.iterrows()],columns=grouped.columns)
            grouped=pd.concat([grouped,missing_rows],ignore_index=True)
        # 화면 분류만 변경: 기존 매입 판정 및 연결 로직 유지.
        grouped['수량 차이']=grouped['연결 누적 입고수량']-grouped['발주수량']
        order_index=merged.set_index('그룹')
        grouped['발주금액']=grouped['연결그룹'].map(order_index['발주금액'])
        grouped['금액 차이']=grouped['연결그룹'].map(order_index['금액차이'])
        grouped['발주단가']=grouped['발주금액'].div(grouped['발주수량'].where(grouped['발주수량']!=0))
        grouped['입고단가']=grouped['입고금액'].div(grouped['입고수량'].where(grouped['입고수량']!=0))
        grouped['단가 차이']=grouped['입고단가']-grouped['발주단가']
        return grouped
    grouped=build_grouped(filtered)
    base_cols=['입고일','연결입고예정일','센터명','ME코드','SKU명',
               '발주수량','입고수량','수량 차이','입고단가','입고금액']
    done=grouped[grouped['품목매입상태']=='매입 완료'].copy()
    pending=grouped[grouped['품목매입상태'].isin(['미입고','발주 미연결'])].copy()
    differences=grouped[~grouped['품목매입상태'].isin(['매입 완료','미입고','발주 미연결'])].copy()
    def candidate_info(r):
        skus=set(clean(r['SKU번호']).split(', '))-{''}
        matches=[it for it in items if it['센터명']==r['센터명'] and skus & it['SKU집합']]
        day=pd.to_datetime(r['입고일'],errors='coerce')
        candidates=[it for it in matches if pd.notna(day) and it['입고예정일']<=day and it['입고수량']<it['발주수량']]
        dates=', '.join(sorted({it['입고예정일'].strftime('%Y-%m-%d') for it in candidates}))
        return (sum(it['발주수량'] for it in matches) if matches else None, dates)
    info=[candidate_info(r) for _,r in pending.iterrows()]
    pending['동일 SKU 기간 발주수량(참고)']=[x[0] for x in info]
    pending['추정 입고예정일']=[x[1] for x in info]
    pending['품목매입상태']=pending['품목매입상태'].replace({'발주 미연결':'발주 외 입고(미연결)'})
    pending.loc[(pending['품목매입상태']!='미입고') & (pending['ME코드'].fillna('')==''),'품목매입상태']='매핑 확인 필요'
    pending=pending.sort_values(['센터명','SKU번호','ME코드','입고일'],na_position='first')
    def show_detail(frame, cols, totals=False, key='detail'):
        if frame.empty:
            st.info('해당 품목 없음')
            return
        frame=frame.copy()
        priority={'부분 입고':0,'부분입고':0,'미입고':1}
        frame['_sort']=frame['품목매입상태'].map(priority).fillna(2)
        frame=frame.sort_values(['_sort','센터명'],kind='stable').reset_index(drop=True)
        view=frame[cols].copy()
        for col in ['입고일','연결입고예정일']:
            view[col]=view[col].map(lambda v: clean(v) or '—')
        numeric=[c for c in ['발주수량','입고수량','수량 차이','입고금액','발주금액','금액 차이','동일 SKU 기간 발주수량(참고)','발주단가','입고단가'] if c in view]
        for c in numeric: view[c]=pd.to_numeric(view[c],errors='coerce')
        view['_price_diff']=pd.to_numeric(frame['단가 차이'],errors='coerce')
        gb=GridOptionsBuilder.from_dataframe(view)
        gb.configure_default_column(sortable=True,filter=False,resizable=True,editable=False,suppressMovable=True)
        gb.configure_column('_price_diff',hide=True)
        for c in ['품목매입상태','센터명']:
            gb.configure_column(c,filter='agTextColumnFilter',filterParams={'filterOptions':['equals','contains','notEqual'],'defaultOption':'equals','maxNumConditions':2,'buttons':['reset','apply']},suppressHeaderFilterButton=False)
        fmt=JsCode("function(p){return p.value == null ? '—' : Number(p.value).toLocaleString('en-US',{maximumFractionDigits:2});}")
        diff=JsCode("function(p){return p.value == null ? '—' : (p.value>0?'+':'')+Number(p.value).toLocaleString('en-US',{maximumFractionDigits:2});}")
        red=JsCode("function(p){return p.value != null && Number(p.value)!==0 ? {color:'#c62828',fontWeight:'600'} : {};}")
        price=JsCode("function(p){return p.data && p.data._price_diff != null && Math.abs(p.data._price_diff)>0.000001 ? {color:'#c62828',fontWeight:'600'} : {};}")
        for c in numeric:
            opts={'valueFormatter':diff if c in ['수량 차이','금액 차이'] else fmt,'type':'numericColumn'}
            if c in ['수량 차이','금액 차이']: opts['cellStyle']=red
            if c=='입고단가': opts['cellStyle']=price
            gb.configure_column(c,**opts)
        for c in cols:
            width=max([len(str(c))*14+38]+[sum(14 if unicodedata.east_asian_width(ch) in ('W','F') else 8 for ch in str(v))+30 for v in view[c].dropna()])
            gb.configure_column(c,width=max(85,min(width,550)),**({'flex':1,'minWidth':max(240,min(width,550))} if c=='SKU명' else {}))
        options=gb.build()
        if totals:
            update=JsCode("""function(e){const t={'품목매입상태':'합계'}; for(const k of ['수량 차이','금액 차이']){let sum=0,n=0;e.api.forEachNodeAfterFilter(function(node){const v=node.data[k];if(v!==null && v!==undefined && Number.isFinite(Number(v))){sum+=Number(v);n++;}});t[k]=n?sum:null;}e.api.setGridOption('pinnedBottomRowData',[t]);}""")
            options['onFirstDataRendered']=update
            options['onFilterChanged']=update
            options['getRowStyle']=JsCode("function(p){return p.node.rowPinned ? {fontWeight:'700',backgroundColor:'rgba(128,128,128,0.12)'} : {};}")
        result=AgGrid(view,gridOptions=options,allow_unsafe_jscode=True,enable_enterprise_modules=False,height=min(720,65+35*(len(view)+int(totals))),key=key,update_on=['filterChanged'],data_return_mode='FILTERED',theme='streamlit')
        visible=pd.DataFrame(result.data) if result.data is not None else view
        if totals:
            def fmt_total(c):
                vals=pd.to_numeric(visible[c],errors='coerce') if c in visible else pd.Series(dtype=float)
                v=vals.sum(min_count=1)
                return f'{v:+,.0f}' if pd.notna(v) and v else ('0' if pd.notna(v) else '미확정')
            st.caption(f"표 합계 · 총 수량 차이: {fmt_total('수량 차이')} EA · 총 금액 차이: {fmt_total('금액 차이')}원")
            if frame['수량 차이'].isna().any() or frame['금액 차이'].isna().any():
                st.caption('차이 미확정 행은 합계에서 제외됩니다.')
    # 최종 발주 그룹 상태 기준: 수량 차이 우선, 금액 차이는 수량 일치 건만.
    exceptions=pd.concat([pending,differences],ignore_index=True)
    exceptions=exceptions[exceptions['품목매입상태']!='매핑 확인 필요'].copy()
    exceptions=exceptions.sort_values(['센터명','ME코드','SKU명','입고일'],na_position='first')
    amount_mask=exceptions['품목매입상태'].eq('금액 확인 필요') & exceptions['수량 차이'].eq(0)
    amount_only=exceptions[amount_mask].copy()
    quantity_issues=exceptions[~amount_mask].copy()
    assert not set(amount_only.index) & set(quantity_issues.index)
    assert len(amount_only)+len(quantity_issues)==len(exceptions)
    # 검증은 상세 날짜/상태 필터와 무관하게 상단과 동일한 기간·센터 범위로 계산.
    full_grouped=build_grouped(raw_view)
    full_exceptions=full_grouped[~full_grouped['품목매입상태'].isin(['매입 완료','매핑 확인 필요'])].copy()
    full_exceptions=full_exceptions[~(full_exceptions['품목매입상태'].eq('발주 미연결') & full_exceptions['ME코드'].fillna('').eq(''))]
    full_amount_mask=full_exceptions['품목매입상태'].eq('금액 확인 필요') & full_exceptions['수량 차이'].eq(0)
    def diff_totals(frame):
        return tuple(float(pd.to_numeric(frame[c],errors='coerce').sum()) for c in ['수량 차이','금액 차이'])
    aq,aa=diff_totals(full_exceptions[full_amount_mask])
    qq,qa=diff_totals(full_exceptions[~full_amount_mask])
    dq,da=aq+qq,aa+qa
    tq,ta=float(qty_diff),float(raw_sum-order_sum)
    vq,va=tq-dq,ta-da
    with verification_slot.container():
        st.subheader('발주 · 입고 차이 검증')
        verification=pd.DataFrame([
            ['금액 차이 탭 합계',aq,aa],['수량 차이 탭 합계',qq,qa],
            ['상세 분석 합계',dq,da],['전체 발주·입고 차이',tq,ta],['검증 차이',vq,va]],
            columns=['구분','수량 차이(EA)','금액 차이(원)'])
        def verify_style(row):
            return ['font-weight: 700; background-color: rgba(128,128,128,0.12)' if row.name in (2,4) else '' for _ in row]
        def verify_fmt(v):
            return f'{v:+,.2f}'.rstrip('0').rstrip('.') if abs(v)>1e-6 else '0'
        styled=verification.style.format({c:verify_fmt for c in verification.columns[1:]}).apply(verify_style,axis=1)
        compact_dataframe(styled,hide_index=True,use_container_width=True)
        unresolved=int(full_exceptions[['수량 차이','금액 차이']].isna().any(axis=1).sum())
        mapping_pending=bool(orders_view['그룹'].isin(review_groups).any() or (raw_view['매핑검증사유']!='').any())
        if abs(vq)<1e-6 and abs(va)<1e-6:
            if unresolved or mapping_pending:
                st.warning('합계는 일치하지만 매핑 또는 발주 연결 미확정 건이 남아 있습니다.')
            else:
                st.success('검증 완료 — 전체 차이와 상세 분석 합계가 일치합니다.')
        else:
            st.warning(f'검증 필요 — 미반영 수량 차이 {verify_fmt(vq)} EA / 금액 차이 {verify_fmt(va)}원. 매핑 및 발주 연결 상태를 확인해 주세요.')
        st.caption('상단과 동일한 기간·센터 기준입니다. 상세 입고일 및 매입상태 필터는 반영하지 않으며, 차이 미확정 행은 합계에서 제외합니다.')
    detail_cols=['품목매입상태']+base_cols[:-2]+['발주단가','입고단가','발주금액','입고금액','금액 차이','매칭상태','매칭방식']
    a,b,c=st.tabs([f'매입완료 ({len(done):,})',f'금액 차이 ({len(amount_only):,})',f'수량 차이 ({len(quantity_issues):,})'])
    with a:
        show_detail(done,['품목매입상태']+base_cols,key='done_grid')
    with b:
        st.caption('수량은 일치하나 금액이 불일치하는 품목입니다.')
        show_detail(amount_only,detail_cols,totals=True,key='amount_grid')
    with c:
        show_detail(quantity_issues,detail_cols+['동일 SKU 기간 발주수량(참고)','추정 입고예정일'],totals=True,key='quantity_grid')
        st.caption('수량과 금액이 모두 다른 품목은 이 탭에만 표시합니다. 미연결 입고는 발주 외 입고 확정이 아닙니다.')
    st.caption('연결된 발주 그룹당 한 행으로 모든 분할입고 수량·금액을 합산합니다. 실제 입고일 필터는 그룹 선택에만 적용되며 선택된 그룹의 전체 입고일과 누적 수량·금액을 표시합니다. 미연결 행의 발주수량 및 차이는 미확정으로 공란 표시합니다. 미입고는 RAW 날짜 필터와 무관하게 표시합니다. 탭 건수는 표시 행 기준입니다.')

    review_count=int(orders_view['그룹'].isin(review_groups).sum())
    raw_review_count=int((raw_view['매핑검증사유']!='').sum())
    if review_count or raw_review_count:
        st.warning(f'매핑 확인 필요: 발주 그룹 {review_count}건 / RAW 원본 {raw_review_count}행. 실제 미입고·발주 외 입고 확정 전 ② 매핑 검증 탭을 확인하세요.')

with t2:
    st.subheader('발주 미연결 / 센터·SKU 매핑 확인')
    issues=raw_view[raw_view['매핑검증사유']!=''].copy()
    review_orders=orders_view[orders_view['그룹'].isin(review_groups)].copy()
    review_orders['검증사유']=review_orders['그룹'].map(review_reasons)
    if review_orders.empty and issues.empty:
        st.success('선택 센터 및 기간에 매핑 확인이 필요한 품목이 없습니다.')
    else:
        st.warning(f'매핑 확인 필요: 발주 그룹 {len(review_orders):,}건 / RAW 원본 {len(issues):,}행')
        order_check=review_orders.rename(columns={'품목명':'상품명','입고예정일':'일자','검증사유':'확인 사유'}).assign(구분='발주')
        raw_check=issues.rename(columns={'SKU명':'상품명','입고일':'일자','매핑검증사유':'확인 사유'}).assign(구분='RAW 입고')
        check_cols=['확인 사유','구분','일자','센터명','센터코드','ME코드','SKU번호','상품명','발주수량','입고수량']
        checks=pd.concat([order_check.reindex(columns=check_cols),raw_check.reindex(columns=check_cols)],ignore_index=True)
        checks['일자']=pd.to_datetime(checks['일자'],errors='coerce').dt.strftime('%Y-%m-%d')
        checks=checks.sort_values(['센터명','ME코드','상품명','구분'],na_position='last')
        compact_dataframe(checks,hide_index=True,use_container_width=True)

    st.caption('입고가 발주 조회기간보다 이전 발주에 속하는 경우도 미연결로 나타날 수 있습니다. 이를 곧바로 발주 외 입고로 확정하지 않습니다.')

buf=io.BytesIO()
with pd.ExcelWriter(buf,engine='openpyxl') as writer:
    orders_view.drop(columns=['그룹']).to_excel(writer,sheet_name='기간별 품목 대조',index=False)
    selected_sales[['예정일','센터명','ME코드','제품명','발주수량','발주금액']].to_excel(writer,sheet_name='Sales Report 발주',index=False)
    receipt[['입고/반출시각','연결입고예정일','센터명','센터코드','SKU번호','SKU명','ME코드','입고수량','입고금액','매칭방식','매칭상태','품목매입상태']].to_excel(writer,sheet_name='RAW 원본 대조',index=False)
    issues[['입고/반출시각','센터코드','SKU번호','SKU명','입고수량','입고금액','매핑검증사유']].to_excel(writer,sheet_name='매핑 확인 필요',index=False)
    review_orders.drop(columns=['그룹']).to_excel(writer,sheet_name='발주 매핑 확인',index=False)
st.download_button('매입 확인 결과 엑셀 다운로드',data=buf.getvalue(),file_name=f'쿠팡_매입확인_{order_start}_{order_end}.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
