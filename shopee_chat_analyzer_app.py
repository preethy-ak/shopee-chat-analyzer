"""
Shopee Chat Enquiries — Standalone Web Analyzer
────────────────────────────────────────────────
Run with:  streamlit run shopee_chat_analyzer_app.py

Install dependencies first:
    pip install streamlit pandas openpyxl

Then open http://localhost:8501 in your browser.
Upload your daily Shopee chat .xlsx file and click Analyze.
"""

import streamlit as st
import pandas as pd
import numpy as np
from datetime import datetime, timedelta
import re
import io
import os
import warnings
warnings.filterwarnings('ignore')

# ─────────────────────────────────────────────────────────────────────────────
# PAGE CONFIG
# ─────────────────────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Shopee Chat Analyzer",
    page_icon="🛒",
    layout="wide",
)

st.title("🛒 Shopee Chat Enquiries — Daily Analyzer")
st.markdown(
    "Upload your daily Shopee chat `.xlsx` file. "
    "Get CSAT, sentiment, unreplied/unresolved analysis, "
    "and priority action items per store — ready to download."
)

# ─────────────────────────────────────────────────────────────────────────────
# AUTO-REPLY PATTERNS
# ─────────────────────────────────────────────────────────────────────────────
AUTO_REPLY_PATTERNS = [
    r'ยินดีต้อนรับ', r'แอดมินยินดีให้บริการ', r'ยินดีให้บริการ', r'เวลาทำการ',
    r'kami sudah menerima', r'mohon ditunggu', r'thank you for contacting',
    r'we will get back to you', r'our team will respond', r"we'll reply",
    r'auto.?reply', r'automated', r'outside.*hours', r'business hours',
    r'จะติดต่อกลับ.*โดยเร็ว', r'กลับมาให้บริการ.*โดยเร็ว',
    r'สวัสดีค่ะ แอดมิน', r'สวัสดีครับ แอดมิน',
]

ANGRY_KEYWORDS = [
    'ผิดหวัง','โกรธ','รำคาญ','ไม่พอใจ','แย่มาก','แย่','หลอกลวง','ห่วย','ยกเลิก',
    'คืนเงิน','เสียหาย','ไม่ได้รับ','ของเสีย','ของปลอม','ช้ามาก','รอนาน','ไม่ส่ง',
    'สินค้าไม่ตรง','ผิดสินค้า','หัก','แตก','เสีย','ชำรุด','ไม่ได้รับของ','หายไป',
    'terrible','worst','angry','disappointed','frustrated','cheated','scam','fraud',
    'fake','broken','damaged','wrong item','missing','never received','unacceptable',
    'horrible','awful','refund','cancel','complain','complaint','pathetic','useless',
    'waste','lied','not working','defective','overcharged',
    'tipu','bohong','rusak','cacat','mengecewakan','marah','kecewa','buruk',
    'jelek','parah','tidak diterima','hilang','salah barang','minta refund','batal',
    'sira','peke','hindi natanggap','basura',
]

HAPPY_KEYWORDS = [
    'ขอบคุณ','ขอบใจ','ดีมาก','ประทับใจ','พอใจ','สุดยอด','เยี่ยม','ขอบพระคุณ',
    'ดีเลย','ได้เลย','ขอบคุณค่ะ','ขอบคุณครับ','รับทราบ','ยอดเยี่ยม',
    'thank you','thanks','great','excellent','awesome','perfect','love it',
    'good','nice','happy','satisfied','wonderful','amazing','fantastic','superb',
    'appreciate','helpful','fast','quick','well done','5 star','recommend',
    'terima kasih','bagus','mantap','oke','baik','sip','keren','memuaskan','puas',
    'salamat','maganda','ayos','galing','masaya',
]

ISSUE_KEYWORDS = {
    'Shipping/Delivery':   ['จัดส่ง','ส่ง','delivery','shipping','ยังไม่ได้รับ','ไม่ส่ง','ช้า','ติดตาม','track','pengiriman','kurir','kirim'],
    'Wrong/Damaged Item':  ['ผิดสินค้า','สินค้าไม่ตรง','สินค้าชำรุด','ของแตก','ของเสีย','wrong item','damaged','broken','defective','salah','rusak','cacat'],
    'Refund/Cancel':       ['คืนเงิน','ยกเลิก','refund','cancel','return','คืนสินค้า','batal','pengembalian'],
    'Stock/Availability':  ['หมด','out of stock','สินค้าหมด','ไม่มีสินค้า','stock','habis','tidak tersedia'],
    'Product Inquiry':     ['ราคา','price','สินค้า','product','item','สี','size','ขนาด','specification','spec','รุ่น','model'],
    'Order Status':        ['สถานะ','order','คำสั่งซื้อ','status','pesanan','order status','ออเดอร์'],
    'Payment':             ['ชำระ','payment','เงิน','โอน','pay','จ่าย','pembayaran','bayar'],
}

OPENERS = {
    'ANGRY':   "We sincerely apologize for the inconvenience. We understand your frustration and want to resolve this right away.",
    'NEUTRAL': "Thank you for reaching out! We're happy to help.",
    'HAPPY':   "Thank you so much for your kind words! We're glad to hear from you.",
}
ISSUE_RESPONSES = {
    'Shipping/Delivery':  "We are checking your order status with our logistics team now and will update you within 24 hours.",
    'Wrong/Damaged Item': "Please share clear photos of the item. We will arrange an immediate replacement or full refund.",
    'Refund/Cancel':      "We have initiated the process. Please allow 3–5 business days for the refund to reflect.",
    'Stock/Availability': "We apologize — this item is currently out of stock. Please follow our store to be notified when restocked.",
    'Product Inquiry':    "Here are the product details you asked about. Feel free to ask any follow-up questions!",
    'Order Status':       "We are checking your order now and will update you shortly.",
    'Payment':            "Thank you for your payment — we are processing your order now.",
    'General Inquiry':    "Our team will get back to you with a detailed response shortly.",
}
ACTION_MAP = {
    'Shipping/Delivery':  "Check tracking → update buyer → escalate if >3 days delayed",
    'Wrong/Damaged Item': "Request photo proof → initiate return/replacement → escalate to ops",
    'Refund/Cancel':      "Process cancellation in Seller Center → confirm with buyer",
    'Stock/Availability': "Update listing → notify buyer → suggest alternatives",
    'Product Inquiry':    "Reply with specs/photos → guide to purchase",
    'Order Status':       "Check Seller Center → update buyer → resolve if stuck",
    'Payment':            "Verify payment received → confirm order processing",
    'General Inquiry':    "Read full conversation → provide accurate info → follow up",
}


# ─────────────────────────────────────────────────────────────────────────────
# HELPER FUNCTIONS
# ─────────────────────────────────────────────────────────────────────────────
def is_auto_reply(msg):
    if pd.isna(msg): return False
    return any(re.search(p, str(msg).lower()) for p in AUTO_REPLY_PATTERNS)

def get_sentiment(messages):
    text = ' '.join([str(m).lower() for m in messages if pd.notna(m)])
    angry = sum(1 for kw in ANGRY_KEYWORDS if kw in text)
    happy = sum(1 for kw in HAPPY_KEYWORDS if kw in text)
    if angry > happy and angry >= 1: return 'ANGRY'
    if happy > angry and happy >= 1: return 'HAPPY'
    return 'NEUTRAL'

def get_issue(messages):
    text = ' '.join([str(m).lower() for m in messages if pd.notna(m)])
    for cat, kws in ISSUE_KEYWORDS.items():
        if any(kw in text for kw in kws): return cat
    return 'General Inquiry'

def csat(sentiment):
    return {'HAPPY': 5, 'NEUTRAL': 3, 'ANGRY': 1}[sentiment]

def analyse_conv(grp):
    grp    = grp.sort_values('MESSAGE_TIME')
    buyer  = grp[grp['SENDER'] == 'buyer']
    seller = grp[grp['SENDER'] == 'seller']
    real_seller = seller[~seller['IS_AUTO_REPLY']]
    last_sender       = grp.iloc[-1]['SENDER']
    only_auto_replied = len(seller) > 0 and len(real_seller) == 0
    is_unreplied      = (last_sender == 'buyer') or only_auto_replied
    is_unresolved     = grp['IS_ANSWERED'].iloc[-1] == False
    buyer_texts       = buyer['MESSAGE_PARSED'].tolist()
    sentiment         = get_sentiment(buyer_texts)
    issue             = get_issue(buyer_texts + seller['MESSAGE_PARSED'].tolist())
    last_buyer_msg    = buyer['MESSAGE_PARSED'].iloc[-1] if len(buyer) > 0 else ''
    reply  = f"{OPENERS[sentiment]} {ISSUE_RESPONSES.get(issue, ISSUE_RESPONSES['General Inquiry'])}"
    action = ACTION_MAP.get(issue, ACTION_MAP['General Inquiry'])
    return pd.Series({
        'STORE_CODE':         grp['STORE_CODE'].iloc[0],
        'COUNTRY_CODE':       grp['COUNTRY_CODE'].iloc[0],
        'BUYER_NAME':         grp['BUYER_NAME'].dropna().iloc[0] if grp['BUYER_NAME'].dropna().shape[0]>0 else 'Unknown',
        'FIRST_MSG_TIME':     grp['MESSAGE_TIME'].min(),
        'LAST_MSG_TIME':      grp['MESSAGE_TIME'].max(),
        'AGE_HOURS':          round((grp['MESSAGE_TIME'].max()-grp['MESSAGE_TIME'].min()).total_seconds()/3600, 1),
        'TOTAL_MESSAGES':     len(grp),
        'BUYER_MESSAGES':     len(buyer),
        'SELLER_MESSAGES':    len(seller),
        'REAL_SELLER_REPLIES':len(real_seller),
        'IS_UNREPLIED':       is_unreplied,
        'IS_UNRESOLVED':      is_unresolved,
        'ONLY_AUTO_REPLIED':  only_auto_replied,
        'SENTIMENT':          sentiment,
        'CSAT_SCORE':         csat(sentiment),
        'ISSUE_CATEGORY':     issue,
        'LAST_BUYER_MESSAGE': str(last_buyer_msg)[:300] if last_buyer_msg else '',
        'SUGGESTED_REPLY':    reply,
        'ACTION_ITEM':        action,
    })

def store_summary(grp):
    unreplied  = int(grp['IS_UNREPLIED'].sum())
    unresolved = int(grp['IS_UNRESOLVED'].sum())
    angry      = int((grp['SENTIMENT']=='ANGRY').sum())
    top_issues = grp['ISSUE_CATEGORY'].value_counts().head(3).index.tolist()
    angry_buyers = grp[grp['SENTIMENT']=='ANGRY']['BUYER_NAME'].dropna().unique()[:5].tolist()
    avg_csat   = round(grp['CSAT_SCORE'].mean(), 2)
    country    = grp['COUNTRY_CODE'].mode().iloc[0] if len(grp)>0 else ''

    if   angry>=3 or unreplied>=10 or unresolved>=15: priority='P1 - CRITICAL'
    elif angry>=1 or unreplied>=5  or unresolved>=8:  priority='P2 - HIGH'
    elif unreplied>=2 or unresolved>=3:               priority='P3 - MEDIUM'
    else:                                             priority='P4 - LOW'

    actions = []
    if unreplied  > 0: actions.append(f"Reply to {unreplied} unreplied chat(s) immediately")
    if angry      > 0: actions.append(f"Address {angry} angry buyer(s): {', '.join(angry_buyers[:3])}")
    if unresolved > 0: actions.append(f"Resolve {unresolved} open ticket(s)")
    if avg_csat < 2.5: actions.append("CSAT critical — review all negative chats & escalate")
    if 'Shipping/Delivery'  in top_issues: actions.append("Investigate delivery delays — check logistics partner")
    if 'Wrong/Damaged Item' in top_issues: actions.append("Review packing quality — coordinate with warehouse")
    if 'Refund/Cancel'      in top_issues: actions.append("Process pending refunds/cancellations in Seller Center")

    return pd.Series({
        'PRIORITY':          priority,
        'STORE_CODE':        grp['STORE_CODE'].iloc[0],
        'COUNTRY':           country,
        'TOTAL_CHATS_7D':    len(grp),
        'UNREPLIED':         unreplied,
        'AUTO_REPLY_ONLY':   int(grp['ONLY_AUTO_REPLIED'].sum()),
        'UNRESOLVED':        unresolved,
        'ANGRY_BUYERS':      angry,
        'NEUTRAL_BUYERS':    int((grp['SENTIMENT']=='NEUTRAL').sum()),
        'HAPPY_BUYERS':      int((grp['SENTIMENT']=='HAPPY').sum()),
        'AVG_CSAT':          avg_csat,
        'TOP_ISSUES':        ' | '.join(top_issues),
        'ANGRY_BUYER_NAMES': ', '.join(angry_buyers[:5]) if angry_buyers else '-',
        'ACTION_ITEMS':      '\n'.join(f"• {a}" for a in actions) if actions else '✓ No critical actions',
    })


# ─────────────────────────────────────────────────────────────────────────────
# BUILD EXCEL OUTPUT (in memory)
# ─────────────────────────────────────────────────────────────────────────────
def build_excel(summary_df, trend_df, detail_df, today, seven_days_ago):
    import openpyxl
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

    wb  = openpyxl.Workbook()
    C_HDR_BG='FF1A3C6E'; C_HDR_FG='FFFFFFFF'; C_TITLE='FF0D2137'; C_ALT='FFF0F4FF'
    C_P1='FFFF4444'; C_P2='FFFF8C00'; C_P3='FFFFE000'; C_P4='FF00BB77'
    thin  = Side(style='thin',   color='FFB0B8C4')
    thick = Side(style='medium', color='FF1A3C6E')

    def hdr_style(ws, row):
        for c in ws[row]:
            c.fill=PatternFill('solid',fgColor=C_HDR_BG)
            c.font=Font(bold=True,color=C_HDR_FG,size=10,name='Calibri')
            c.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
            c.border=Border(top=thick,bottom=thick,left=thin,right=thin)

    def title_banner(ws, title, subtitle, ncols):
        ws.row_dimensions[1].height=30; ws.row_dimensions[2].height=16
        for row,txt,sz,bold,fg,bg in [
            (1,title,14,True,'FFFFFFFF',C_TITLE),
            (2,subtitle,9,False,'FF888888','FFFAFAFA'),
        ]:
            c=ws.cell(row=row,column=1,value=txt)
            c.font=Font(bold=bold,size=sz,color=fg,name='Calibri')
            c.fill=PatternFill('solid',fgColor=bg)
            c.alignment=Alignment(horizontal='left',vertical='center',indent=1)
            ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=ncols)

    def alt_rows(ws, start, end, ncols):
        for r in range(start,end+1):
            if r%2==0:
                for c in range(1,ncols+1):
                    cell=ws.cell(row=r,column=c)
                    rgb=cell.fill.fgColor.rgb if cell.fill.patternType else '00000000'
                    if rgb in ('00000000','FFFFFFFF','FFFAFAFA'):
                        cell.fill=PatternFill('solid',fgColor=C_ALT)

    def set_widths(ws, widths):
        from openpyxl.utils import get_column_letter
        for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=w

    PCOLORS={'P1 - CRITICAL':C_P1,'P2 - HIGH':C_P2,'P3 - MEDIUM':C_P3,'P4 - LOW':C_P4}

    # Sheet 1
    ws1=wb.active; ws1.title='📊 Summary & Actions'
    S_COLS=[('PRIORITY','Priority'),('STORE_CODE','Store Code'),('COUNTRY','Country'),
            ('TOTAL_CHATS_7D','Total Chats\n(7 Days)'),('UNREPLIED','Unreplied'),
            ('AUTO_REPLY_ONLY','Auto-Reply\nOnly'),('UNRESOLVED','Unresolved'),
            ('ANGRY_BUYERS','😡 Angry'),('NEUTRAL_BUYERS','😐 Neutral'),('HAPPY_BUYERS','😊 Happy'),
            ('AVG_CSAT','Avg CSAT\n(1-5)'),('TOP_ISSUES','Top Issues'),
            ('ANGRY_BUYER_NAMES','Angry Buyers'),('ACTION_ITEMS','Action Items')]
    title_banner(ws1,f'🛒 Shopee Chat — Daily Summary & Action Items',
        f'Last 7 Days: {seven_days_ago} → {today}  |  Generated: {datetime.now().strftime("%Y-%m-%d %H:%M")}',len(S_COLS))
    HR=4; ws1.row_dimensions[HR].height=36
    for ci,(_,lbl) in enumerate(S_COLS,1): ws1.cell(row=HR,column=ci,value=lbl)
    hdr_style(ws1,HR)
    for ri,row in enumerate(summary_df.itertuples(),start=HR+1):
        ws1.row_dimensions[ri].height=60
        for ci,(field,_) in enumerate(S_COLS,1):
            val=getattr(row,field); c=ws1.cell(row=ri,column=ci,value=val)
            c.font=Font(size=9,name='Calibri'); c.alignment=Alignment(vertical='top',wrap_text=True)
            c.border=Border(left=thin,right=thin,top=thin,bottom=thin)
            if field=='PRIORITY':
                col=PCOLORS.get(str(val)[:12],'FFFAFAFA'); c.fill=PatternFill('solid',fgColor=col)
                c.font=Font(bold=True,size=9,color='FFFFFFFF' if 'P1' in str(val) or 'P2' in str(val) else '00000000',name='Calibri')
                c.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
            if field=='ANGRY_BUYERS' and int(val or 0)>0:
                c.fill=PatternFill('solid',fgColor='FFFFCCCC'); c.font=Font(bold=True,size=9,color='FFCC0000',name='Calibri')
            if field=='AVG_CSAT':
                v=float(val or 0); c.fill=PatternFill('solid',fgColor='FFFFCCCC' if v<2 else ('FFFFFF99' if v<3.5 else 'FFCCFFCC'))
                c.font=Font(bold=True,size=9,name='Calibri'); c.alignment=Alignment(horizontal='center',vertical='center')
    alt_rows(ws1,HR+1,HR+len(summary_df),len(S_COLS))
    set_widths(ws1,[15,10,9,10,10,10,10,8,8,8,9,25,22,45]); ws1.freeze_panes=f'A{HR+1}'

    # Sheet 2
    ws2=wb.create_sheet('📅 7-Day Trend')
    T_COLS=[('STORE_CODE','Store Code'),('DATE','Date'),('TOTAL_CHATS','Total Chats'),
            ('UNREPLIED','Unreplied'),('UNRESOLVED','Unresolved'),('UNREPLIED_RATE_PCT','Unreplied\nRate %'),
            ('ANGRY','😡 Angry'),('NEUTRAL','😐 Neutral'),('HAPPY','😊 Happy'),
            ('AVG_CSAT','Avg CSAT'),('TOP_ISSUE','Top Issue')]
    title_banner(ws2,'📅 7-Day Daily Trend per Store Code',f'Date range: {seven_days_ago} → {today}',len(T_COLS))
    HR2=4; ws2.row_dimensions[HR2].height=36
    for ci,(_,lbl) in enumerate(T_COLS,1): ws2.cell(row=HR2,column=ci,value=lbl)
    hdr_style(ws2,HR2)
    for ri,row in enumerate(trend_df.itertuples(),start=HR2+1):
        ws2.row_dimensions[ri].height=18
        for ci,(field,_) in enumerate(T_COLS,1):
            val=getattr(row,field); c=ws2.cell(row=ri,column=ci,value=val)
            c.font=Font(size=9,name='Calibri'); c.alignment=Alignment(horizontal='center',vertical='center')
            c.border=Border(left=thin,right=thin,top=thin,bottom=thin)
            if field=='ANGRY' and int(val or 0)>0: c.fill=PatternFill('solid',fgColor='FFFFCCCC'); c.font=Font(bold=True,size=9,color='FFCC0000')
            if field=='HAPPY' and int(val or 0)>0: c.fill=PatternFill('solid',fgColor='FFCCFFCC')
            if field=='UNREPLIED' and int(val or 0)>0: c.fill=PatternFill('solid',fgColor='FFFFF4CC')
            if field=='AVG_CSAT':
                v=float(val or 0); c.fill=PatternFill('solid',fgColor='FFFFCCCC' if v<2 else ('FFFFFF99' if v<3.5 else 'FFCCFFCC'))
                c.font=Font(bold=True,size=9)
    alt_rows(ws2,HR2+1,HR2+len(trend_df),len(T_COLS))
    set_widths(ws2,[12,12,12,12,12,12,9,9,9,9,22]); ws2.freeze_panes=f'A{HR2+1}'

    # Sheet 3
    ws3=wb.create_sheet('🔍 Detailed Analysis')
    D_COLS=[('STORE_CODE','Store Code'),('COUNTRY_CODE','Country'),
            ('CONVERSATION_ID','Conversation ID'),('BUYER_NAME','Buyer Name'),
            ('FIRST_MSG_TIME','First Message'),('LAST_MSG_TIME','Last Message'),
            ('AGE_HOURS','Age (hrs)'),('TOTAL_MESSAGES','Total Msgs'),
            ('BUYER_MESSAGES','Buyer Msgs'),('REAL_SELLER_REPLIES','Real Replies'),
            ('IS_UNREPLIED','Unreplied?'),('ONLY_AUTO_REPLIED','Auto Only?'),
            ('IS_UNRESOLVED','Unresolved?'),('SENTIMENT','Sentiment'),
            ('CSAT_SCORE','CSAT\n(1-5)'),('ISSUE_CATEGORY','Issue Type'),
            ('LAST_BUYER_MESSAGE','Last Buyer Message'),
            ('SUGGESTED_REPLY','Suggested Reply'),('ACTION_ITEM','Action Item')]
    title_banner(ws3,'🔍 Detailed Chat Analysis — Last 7 Days','All conversations · Sentiment · Status · Suggested Replies',len(D_COLS))
    HR3=4; ws3.row_dimensions[HR3].height=36
    for ci,(_,lbl) in enumerate(D_COLS,1): ws3.cell(row=HR3,column=ci,value=lbl)
    hdr_style(ws3,HR3)
    SFILL={'ANGRY':PatternFill('solid',fgColor='FFFFCCCC'),'HAPPY':PatternFill('solid',fgColor='FFCCFFCC'),'NEUTRAL':PatternFill('solid',fgColor='FFFFFF99')}
    for ri,row in enumerate(detail_df.itertuples(),start=HR3+1):
        ws3.row_dimensions[ri].height=55; sv=row.SENTIMENT
        for ci,(field,_) in enumerate(D_COLS,1):
            val=getattr(row,field); c=ws3.cell(row=ri,column=ci,value=val)
            c.font=Font(size=8,name='Calibri'); c.alignment=Alignment(vertical='top',wrap_text=True)
            c.border=Border(left=thin,right=thin,top=thin,bottom=thin)
            if field=='SENTIMENT':
                c.fill=SFILL.get(sv,PatternFill()); c.font=Font(bold=True,size=8,color={'ANGRY':'FFCC0000','HAPPY':'FF006600','NEUTRAL':'FF666600'}.get(sv,''))
                c.alignment=Alignment(horizontal='center',vertical='center')
            if field=='CSAT_SCORE':
                v=int(val or 3); c.fill=PatternFill('solid',fgColor='FFFFCCCC' if v<=2 else ('FFFFFF99' if v==3 else 'FFCCFFCC'))
                c.font=Font(bold=True,size=8); c.alignment=Alignment(horizontal='center',vertical='center')
            if field=='IS_UNREPLIED' and str(val)=='YES':
                c.fill=PatternFill('solid',fgColor='FFFFCC00'); c.font=Font(bold=True,size=8,color='FFCC6600'); c.alignment=Alignment(horizontal='center',vertical='center')
            if field=='IS_UNRESOLVED' and str(val)=='YES':
                c.fill=PatternFill('solid',fgColor='FFFFEECC'); c.font=Font(bold=True,size=8,color='FFCC4400'); c.alignment=Alignment(horizontal='center',vertical='center')
    alt_rows(ws3,HR3+1,HR3+len(detail_df),len(D_COLS))
    set_widths(ws3,[10,8,20,15,16,16,8,8,8,8,10,10,10,10,7,16,30,40,30]); ws3.freeze_panes=f'A{HR3+1}'

    buf=io.BytesIO(); wb.save(buf); buf.seek(0)
    return buf


# ─────────────────────────────────────────────────────────────────────────────
# STREAMLIT UI
# ─────────────────────────────────────────────────────────────────────────────
uploaded = st.file_uploader(
    "Upload your Shopee chat .xlsx file",
    type=["xlsx"],
    help="Must contain a 'shopee_chat_enquiries' sheet (or the first sheet is used)"
)

if uploaded:
    with st.spinner("Loading data…"):
        xl = pd.ExcelFile(uploaded)
        shopee_sheet = next((s for s in xl.sheet_names if 'shopee' in s.lower()), xl.sheet_names[0])
        df = xl.parse(shopee_sheet)
        df['MESSAGE_TIME'] = pd.to_datetime(df['MESSAGE_TIME'], errors='coerce')
        df = df.dropna(subset=['MESSAGE_TIME']).sort_values('MESSAGE_TIME')

    TODAY          = df['MESSAGE_TIME'].max().normalize()
    SEVEN_DAYS_AGO = TODAY - timedelta(days=6)

    st.success(f"✅ Loaded **{len(df):,} rows** from sheet `{shopee_sheet}` — data up to **{TODAY.date()}**")

    st.info(f"Analysing last 7 days: **{SEVEN_DAYS_AGO.date()}** → **{TODAY.date()}**")

    with st.spinner("Running analysis…"):
        df['IS_AUTO_REPLY'] = df.apply(
            lambda r: is_auto_reply(r['MESSAGE_PARSED']) if r['SENDER']=='seller' else False, axis=1
        )
        conv_df = df.groupby('CONVERSATION_ID').apply(analyse_conv).reset_index()
        conv_7d = conv_df[conv_df['LAST_MSG_TIME'] >= SEVEN_DAYS_AGO].copy()
        conv_7d['DATE'] = conv_7d['LAST_MSG_TIME'].dt.date

        summary_df = conv_7d.groupby('STORE_CODE').apply(store_summary).reset_index(drop=True)
        summary_df = summary_df.sort_values(['PRIORITY','UNREPLIED'], ascending=[True,False])

        trend_df = conv_7d.groupby(['STORE_CODE','DATE']).agg(
            TOTAL_CHATS  =('CONVERSATION_ID','count'),
            UNREPLIED    =('IS_UNREPLIED','sum'),
            UNRESOLVED   =('IS_UNRESOLVED','sum'),
            ANGRY        =('SENTIMENT', lambda x: (x=='ANGRY').sum()),
            NEUTRAL      =('SENTIMENT', lambda x: (x=='NEUTRAL').sum()),
            HAPPY        =('SENTIMENT', lambda x: (x=='HAPPY').sum()),
            AVG_CSAT     =('CSAT_SCORE','mean'),
            TOP_ISSUE    =('ISSUE_CATEGORY', lambda x: x.mode().iloc[0] if len(x)>0 else '-'),
        ).reset_index()
        trend_df['UNREPLIED_RATE_PCT']=(trend_df['UNREPLIED']/trend_df['TOTAL_CHATS']*100).round(1)
        trend_df['AVG_CSAT']=trend_df['AVG_CSAT'].round(2)
        trend_df=trend_df.sort_values(['STORE_CODE','DATE'])

        detail_cols=['STORE_CODE','COUNTRY_CODE','CONVERSATION_ID','BUYER_NAME',
                     'FIRST_MSG_TIME','LAST_MSG_TIME','AGE_HOURS','TOTAL_MESSAGES',
                     'BUYER_MESSAGES','SELLER_MESSAGES','REAL_SELLER_REPLIES',
                     'IS_UNREPLIED','ONLY_AUTO_REPLIED','IS_UNRESOLVED',
                     'SENTIMENT','CSAT_SCORE','ISSUE_CATEGORY',
                     'LAST_BUYER_MESSAGE','SUGGESTED_REPLY','ACTION_ITEM']
        detail_df=conv_7d[detail_cols].copy()
        detail_df['IS_UNREPLIED']    =detail_df['IS_UNREPLIED'].map({True:'YES',False:'NO'})
        detail_df['ONLY_AUTO_REPLIED']=detail_df['ONLY_AUTO_REPLIED'].map({True:'YES',False:'NO'})
        detail_df['IS_UNRESOLVED']   =detail_df['IS_UNRESOLVED'].map({True:'YES',False:'NO'})
        detail_df=detail_df.sort_values(['STORE_CODE','IS_UNREPLIED','SENTIMENT'],ascending=[True,False,True])

    # ── Headline metrics ────────────────────────────────────────────────────
    st.subheader("📊 Overview")
    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("Store Codes", summary_df.shape[0])
    c2.metric("Chats (7d)",  len(conv_7d))
    c3.metric("😡 Unreplied", int(conv_7d['IS_UNREPLIED'].sum()))
    c4.metric("📭 Unresolved",int(conv_7d['IS_UNRESOLVED'].sum()))
    c5.metric("😡 Angry Buyers", int((conv_7d['SENTIMENT']=='ANGRY').sum()))

    p_counts = summary_df['PRIORITY'].value_counts()
    st.markdown("**Priority Breakdown:** " + "  |  ".join(
        f"`{p}`: {p_counts.get(p, 0)}" for p in ['P1 - CRITICAL','P2 - HIGH','P3 - MEDIUM','P4 - LOW']
    ))

    # ── Summary table preview ───────────────────────────────────────────────
    st.subheader("📋 Summary & Action Items")
    st.dataframe(
        summary_df[['PRIORITY','STORE_CODE','COUNTRY','TOTAL_CHATS_7D','UNREPLIED','UNRESOLVED',
                    'ANGRY_BUYERS','AVG_CSAT','TOP_ISSUES','ACTION_ITEMS']],
        use_container_width=True, height=400
    )

    # ── Download ─────────────────────────────────────────────────────────────
    st.subheader("⬇️ Download Full Analysis")
    with st.spinner("Building Excel file…"):
        excel_bytes = build_excel(summary_df, trend_df, detail_df, TODAY.date(), SEVEN_DAYS_AGO.date())

    filename = f"Shopee_Chat_Analysis_{TODAY.date()}.xlsx"
    st.download_button(
        label=f"📥 Download {filename}",
        data=excel_bytes,
        file_name=filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    st.caption("The Excel file contains 3 sheets: Summary & Actions | 7-Day Trend | Detailed Analysis")
