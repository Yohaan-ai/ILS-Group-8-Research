"""ILS Group 8: offline research screening + coding workbook.
Requires: pip install pandas openpyxl
Raw inputs: collected_posts.csv and collected_comments.csv, in the research folder.
Run: python Data_Collection.py
"""
from pathlib import Path
from datetime import datetime, timezone
import re
import sys
import shutil
import os
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.views import Selection
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent
if ROOT.name.lower() != 'ils group 8 research data':
    ROOT = Path.home() / 'Downloads' / 'ILS Group 8 Research Data'
ROOT.mkdir(parents=True, exist_ok=True)
WORKBOOK = ROOT / 'Research_Coding_Workbook.xlsx'
REPAIRED = ROOT / 'Research_Coding_Workbook_Repaired.xlsx'
SCHOOLS = ['Purdue','OSU','uofm','UIUC','UWMadison','uofmn','uiowa','rutgers','UMD','msu']
TARGET = 5
BEHAVIORS = ['verification','challenge','support','requests_evidence','correction','evidence_provided','evidence_credible']
POST_FIELDS = ['post_id','subreddit','title','post_text','author','created_utc','num_comments','post_score','reddit_url','reviewed','news_related','questionable_claim_present','claim_text','claim_accuracy','screening_notes']
COMMENT_FIELDS = ['comment_id','post_id','subreddit','post_title','comment_text','comment_url','included_in_selected_sample','relevant_response'] + BEHAVIORS + ['claim_id','coder_notes']
POST_EDIT = ['reviewed','news_related','questionable_claim_present','claim_text','claim_accuracy','screening_notes']
COMMENT_EDIT = ['relevant_response'] + BEHAVIORS + ['claim_id','coder_notes']


def clean(x):
    if x is None or pd.isna(x): return ''
    return str(x).strip()


def clean_id(x):
    return clean(x).removeprefix('t3_').removeprefix('t1_')


def read_csv(name):
    path = ROOT / name
    if not path.exists(): return pd.DataFrame()
    return pd.read_csv(path, dtype=str, keep_default_na=False, encoding='utf-8-sig')


def field(row, *names):
    for n in names:
        v=clean(row.get(n,''))
        if v: return v
    return ''


def post_rows(df):
    result=[]
    for _,r in df.iterrows():
        pid=clean_id(field(r,'post_id','id'))
        school=field(r,'subreddit').removeprefix('r/')
        if not pid or school not in SCHOOLS: continue
        url=field(r,'reddit_url','permalink','url')
        if url.startswith('/'): url='https://www.reddit.com'+url
        if 'reddit.com' not in url: url=f'https://www.reddit.com/comments/{pid}/'
        result.append(dict(post_id=pid,subreddit=school,title=field(r,'title'),
            post_text=field(r,'post_text','selftext','body'),author=field(r,'author'),
            created_utc=field(r,'created_utc'),num_comments=field(r,'num_comments'),
            post_score=field(r,'post_score','score'),reddit_url=url))
    return pd.DataFrame(result).drop_duplicates('post_id') if result else pd.DataFrame(columns=POST_FIELDS)


def comment_rows(df, posts):
    titles=dict(zip(posts.post_id,posts.title))
    schools=dict(zip(posts.post_id,posts.subreddit))
    result=[]
    for _,r in df.iterrows():
        cid=clean_id(field(r,'comment_id','id'))
        pid=clean_id(field(r,'post_id','link_id'))
        if not cid or pid not in titles: continue
        result.append(dict(comment_id=cid,post_id=pid,subreddit=schools[pid],
            post_title=titles[pid],comment_text=field(r,'comment_text','body','text'),
            comment_url=f'https://www.reddit.com/comments/{pid}/_/{cid}/'))
    return pd.DataFrame(result).drop_duplicates('comment_id') if result else pd.DataFrame(columns=COMMENT_FIELDS)


def existing_edits(wb, sheet_name, key, fields):
    if sheet_name not in wb.sheetnames: return {}
    ws=wb[sheet_name]
    headers={str(c.value):c.column for c in ws[1] if c.value is not None}
    if key not in headers: return {}
    output={}
    for row in range(2,ws.max_row+1):
        id_=clean(ws.cell(row,headers[key]).value)
        if id_:
            output[id_]={f:clean(ws.cell(row,headers[f]).value) for f in fields if f in headers}
    return output


def style_sheet(ws, headers, id_field, flags, widths):
    # Set the final freeze configuration exactly once. Changing it later
    # can leave duplicate <selection> entries that Excel must repair.
    ws.freeze_panes = 'A2' if ws.title == 'Instructions' else 'D2'
    pane = ws.sheet_view.pane.activePane
    ws.sheet_view.selection = [Selection(pane=pane, activeCell='A2' if ws.title == 'Instructions' else 'D2', sqref='A2' if ws.title == 'Instructions' else 'D2')]
    ws.auto_filter.ref=f'A1:{get_column_letter(len(headers))}{max(2,ws.max_row)}'
    ws.sheet_view.showGridLines=False
    for col,header in enumerate(headers,1):
        cell=ws.cell(1,col)
        cell.fill=PatternFill('solid',fgColor='16324F')
        cell.font=Font(name='Aptos',size=11,bold=True,color='FFFFFF')
        cell.alignment=Alignment(vertical='center',wrap_text=True)
        ws.column_dimensions[get_column_letter(col)].width=widths.get(header,19)
    ws.row_dimensions[1].height=34
    for i in range(2,ws.max_row+1):
        ws.row_dimensions[i].height=42
        for j in range(1,len(headers)+1):
            c=ws.cell(i,j)
            c.alignment=Alignment(vertical='top',wrap_text=True)
            c.font=Font(name='Aptos',size=10,color='253447')
            if i%2==0: c.fill=PatternFill('solid',fgColor='F2F6FA')
            if headers[j-1] in flags:
                c.fill=PatternFill('solid',fgColor='FFF0C7')
        if 'reddit_url' in headers:
            c=ws.cell(i,headers.index('reddit_url')+1)
            if clean(c.value).startswith('https://'):
                c.hyperlink=c.value
                c.font=Font(name='Aptos',color='1565C0',underline='single')
        if 'comment_url' in headers:
            c=ws.cell(i,headers.index('comment_url')+1)
            if clean(c.value).startswith('https://'):
                c.hyperlink=c.value
                c.font=Font(name='Aptos',color='1565C0',underline='single')
    for f in flags:
        if f not in headers: continue
        col=get_column_letter(headers.index(f)+1)
        dv=DataValidation(type='list',formula1='"0,1"',allow_blank=True)
        dv.error='Enter 0, 1, or leave blank until reviewed.'
        dv.errorTitle='Invalid research code'
        dv.showErrorMessage=True
        ws.add_data_validation(dv)
        dv.add(f'{col}2:{col}{max(200, ws.max_row + 50)}')


def rewrite(ws, headers, rows):
    if ws.max_row: ws.delete_rows(1,ws.max_row)
    ws.append(headers)
    for r in rows:
        ws.append([r.get(k,'') for k in headers])


def to_apa(p):
    author=clean(p.get('author'))
    if not author or author.lower() in ('[deleted]','deleted','nan','none'):
        author='[Author unavailable]'
    try:
        d=datetime.fromtimestamp(float(p.get('created_utc','')),timezone.utc)
        date=f'{d.year}, {d.strftime("%B")} {d.day}'
    except (TypeError,ValueError,OverflowError): date='n.d.'
    title=re.sub(r'\s+',' ',clean(p.get('title'))) or '[Untitled post]'
    return f'{author}. ({date}). {title} [Online forum post]. Reddit. {p.get("reddit_url", "")}'


def main():
    print('ILS Group 8 | Excel screening and coding',flush=True)
    print('Research folder:',ROOT,flush=True)
    raw_posts=read_csv('collected_posts.csv')
    raw_comments=read_csv('collected_comments.csv')
    if raw_posts.empty:
        print('Missing or empty collected_posts.csv. Run Collect_Reddit_Data.py first.')
        return
    posts=post_rows(raw_posts)
    comments=comment_rows(raw_comments,posts)
    print(f'Official collection: {len(posts)} posts; {len(comments)} comments')
    # Read decisions from existing files, but rebuild a CLEAN workbook on each run.
    # This avoids accumulating stale Excel validations, filters, and other XML.
    sources = [p for p in (WORKBOOK, REPAIRED) if p.exists()]
    sources.sort(key=lambda p: p.stat().st_mtime)
    prior_posts, prior_comments = {}, {}
    for source in sources:
        try:
            old = load_workbook(source, read_only=True, data_only=True)
            for target, sheet, key, fields in (
                (prior_posts, 'Post Screening', 'post_id', POST_EDIT),
                (prior_comments, 'Comment Coding', 'comment_id', COMMENT_EDIT)):
                for identifier, edits in existing_edits(old, sheet, key, fields).items():
                    previous = target.setdefault(identifier, {})
                    for name, value in edits.items():
                        # A blank in one workbook does not erase a saved decision in another.
                        if value != '':
                            previous[name] = value
            old.close()
            print('Read saved decisions from:', source.name)
        except Exception as exc:
            print(f'WARNING: Could not read {source.name}: {exc}')
    wb = Workbook()
    del wb['Sheet']
    post_data=[]
    for r in posts.to_dict('records'):
        r.update({k:prior_posts.get(r['post_id'],{}).get(k,'') for k in POST_EDIT})
        post_data.append(r)
    approved=[p for p in post_data if all(clean(p.get(k))=='1' for k in ['reviewed','news_related','questionable_claim_present'])]
    eligible=pd.DataFrame(approved)
    if not eligible.empty:
        eligible['_count']=pd.to_numeric(eligible.num_comments,errors='coerce').fillna(0)
        eligible=eligible.sort_values(['subreddit','_count','post_id'],ascending=[True,False,True])
        selected=eligible.groupby('subreddit',sort=False).head(TARGET).drop(columns='_count')
    else: selected=pd.DataFrame(columns=POST_FIELDS)
    selected_ids=set(selected.post_id)
    comment_data=[]
    for r in comments.to_dict('records'):
        r['included_in_selected_sample']=1 if r['post_id'] in selected_ids else 0
        r.update({k:prior_comments.get(r['comment_id'],{}).get(k,'') for k in COMMENT_EDIT})
        comment_data.append(r)
    ws=wb['Post Screening'] if 'Post Screening' in wb else wb.create_sheet('Post Screening')
    rewrite(ws,POST_FIELDS,post_data)
    style_sheet(ws,POST_FIELDS,'post_id',['reviewed','news_related','questionable_claim_present'],
        {'post_id':17,'subreddit':16,'title':46,'post_text':80,'reddit_url':55,'claim_text':65,'screening_notes':48,'author':22})
    ws=wb['Comment Coding'] if 'Comment Coding' in wb else wb.create_sheet('Comment Coding')
    rewrite(ws,COMMENT_FIELDS,comment_data)
    style_sheet(ws,COMMENT_FIELDS,'comment_id',['relevant_response']+BEHAVIORS,
        {'comment_id':17,'post_id':17,'subreddit':16,'post_title':45,'comment_text':85,'comment_url':52,'coder_notes':55,'claim_id':19})
    ws=wb['Instructions'] if 'Instructions' in wb else wb.create_sheet('Instructions',0)
    instructions=[
        ('ILS GROUP 8 | RESEARCH WORKFLOW',''),
        ('1. Collection','Run Collect_Reddit_Data.py to create collected_posts.csv and collected_comments.csv.'),
        ('2. Screening','In Post Screening, set reviewed=1 after reading the post; news_related=1 if applicable; questionable_claim_present=1 only if a disputed/conflicting factual claim is present.'),
        ('3. Exclusions','Use 0 when a criterion is absent; leave blank if not yet reviewed. Do not approve personal advice posts merely because they mention tuition.'),
        ('4. Selection','Save and CLOSE this workbook, then rerun Data_Collection.py. Up to five eligible posts per university are selected.'),
        ('5. Coding','In Comment Coding, filter included_in_selected_sample=1. Code relevant_response and each behavior as 0/1; blank means not yet coded.'),
        ('6. Quantification','Save and CLOSE the workbook; rerun the script to regenerate research_summary.csv and APA drafts.'),
        ('7. Data integrity','Never rename post_id or comment_id. Manual coding is preserved by those identifiers across reruns.'),
        ('8. Sources','Only collected_posts.csv and collected_comments.csv are used. Earlier experimental files are ignored.'),
        ('9. APA','References are drafts. Check author, title, date and URL against the original post.'),
        ('10. Excel','The workbook retains formatting, row heights, filters, and your manually entered decisions.'),
    ]
    rewrite(ws,['Step','Instructions'],[{'Step':a,'Instructions':b} for a,b in instructions])
    style_sheet(ws,['Step','Instructions'],'Step',[],{'Step':37,'Instructions':115})
    # Freeze panes were already configured in style_sheet.
    # Save to a temporary workbook first. Only replace the original after success.
    temp = ROOT / 'Research_Coding_Workbook_NEW.xlsx'
    try:
        wb.save(temp)
        # Verify the generated XLSX is readable before touching the original.
        check = load_workbook(temp, read_only=True)
        assert all(name in check.sheetnames for name in ('Instructions','Post Screening','Comment Coding'))
        check.close()
        if WORKBOOK.exists():
            backup = ROOT / 'Research_Coding_Workbook_Previous.xlsx'
            shutil.copy2(WORKBOOK, backup)
            print('Backup of previous workbook:', backup.name)
        os.replace(temp, WORKBOOK)
    except (PermissionError, OSError) as exc:
        print(f'ERROR saving workbook: {exc}')
        print('Close ALL Excel workbooks in this research folder and rerun.')
        print('Your existing workbooks have not been deleted.')
        sys.exit(1)
    selected.to_csv(ROOT/'selected_posts.csv',index=False,encoding='utf-8-sig')
    apa=pd.DataFrame([{'post_id':p['post_id'],'subreddit':p['subreddit'],'apa_7_draft':to_apa(p),'reddit_url':p['reddit_url']} for p in selected.to_dict('records')],columns=['post_id','subreddit','apa_7_draft','reddit_url'])
    apa.to_csv(ROOT/'research_apa_references.csv',index=False,encoding='utf-8-sig')
    cc=pd.DataFrame(comment_data)
    summaries=[]
    for school in SCHOOLS:
        sample=selected[selected.subreddit==school]
        subset=cc[(cc.subreddit==school)&(cc.included_in_selected_sample==1)].copy() if not cc.empty else pd.DataFrame()
        rel=subset[subset.relevant_response=='1'] if not subset.empty else pd.DataFrame()
        row={'subreddit':school,'selected_posts':len(sample),'target_posts':TARGET,'comments_available':len(subset),'relevant_comments':len(rel)}
        for b in BEHAVIORS:
            vals=rel[b].astype(str).str.strip() if not rel.empty else pd.Series(dtype=str)
            n=int(vals.isin(['0','1']).sum()); yes=int((vals=='1').sum())
            row[b+'_n']=yes; row[b+'_coded_n']=n; row[b+'_pct']=round(100*yes/n,2) if n else ''
        if not rel.empty:
            challenges=rel[(rel.challenge=='1') & (rel.evidence_provided.isin(['0','1']))]
            both=challenges[challenges.evidence_provided=='1']
            row['evidence_backed_challenge_n']=len(both)
            row['evidence_backed_challenge_pct']=round(100*len(both)/len(challenges),2) if len(challenges) else ''
            row['threads_with_correction_n']=rel[rel.correction=='1'].post_id.nunique()
        else:
            row.update(evidence_backed_challenge_n=0,evidence_backed_challenge_pct='',threads_with_correction_n=0)
        summaries.append(row)
    pd.DataFrame(summaries).to_csv(ROOT/'research_summary.csv',index=False,encoding='utf-8-sig')
    print('Workbook:',WORKBOOK.name)
    print(f'Eligible posts selected: {len(selected)} of {TARGET*len(SCHOOLS)}')
    print('Generated selected_posts.csv, research_apa_references.csv, research_summary.csv')
    print('Next: open Research_Coding_Workbook.xlsx, screen posts, save and CLOSE Excel, rerun.')

if __name__=='__main__': main()
