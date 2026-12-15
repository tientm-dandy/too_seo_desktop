"""Durable per-run SQLite checkpoint; GPT's existing six-column Excel layout."""
import hashlib,json,sqlite3,uuid
from datetime import datetime
from pathlib import Path
from engine.gpt_checker_v33 import create_excel_workbook,update_prompt_result_in_excel,SearchResult

class Checkpoint:
    def __init__(self,folder,config,resume=False):
        self.folder=Path(folder);self.folder.mkdir(parents=True,exist_ok=True)
        path=self.folder/'per_checkpoint.sqlite3'
        if path.exists() and not resume:raise ValueError('Checkpoint exists. Use Resume or choose a new output folder.')
        if resume and not path.exists():raise ValueError('No checkpoint to resume')
        self.db=sqlite3.connect(path)
        self.db.execute('PRAGMA journal_mode=WAL');self.db.execute('PRAGMA synchronous=FULL')
        self.db.execute('CREATE TABLE IF NOT EXISTS meta(key TEXT PRIMARY KEY,value TEXT)')
        self.db.execute('CREATE TABLE IF NOT EXISTS results(pid INTEGER,run INTEGER,payload TEXT,PRIMARY KEY(pid,run))')
        digest=hashlib.sha256(json.dumps(config,sort_keys=True,ensure_ascii=False).encode()).hexdigest()
        old=self.db.execute("SELECT value FROM meta WHERE key='digest'").fetchone()
        if old and old[0]!=digest:self.db.close();raise ValueError('Resume configuration differs from checkpoint')
        self.config=config
        with self.db:
            self.db.execute("INSERT OR IGNORE INTO meta VALUES('digest',?)",(digest,))
            self.db.execute("INSERT OR IGNORE INTO meta VALUES('run_id',?)",(uuid.uuid4().hex,))
        self.run_id=self.db.execute("SELECT value FROM meta WHERE key='run_id'").fetchone()[0]
    def records(self):
        return [json.loads(row[0]) for row in self.db.execute('SELECT payload FROM results ORDER BY pid,run')]
    def done(self):return {(r['pid'],r['run']) for r in self.records()}
    def put(self,record):
        record=dict(record,run_id=self.run_id,time=datetime.now().astimezone().isoformat())
        with self.db:self.db.execute('INSERT OR REPLACE INTO results VALUES(?,?,?)',(record['pid'],record['run'],json.dumps(record,ensure_ascii=False)))
    def export(self):
        path=self.folder/'PER_results.xlsx';temp=self.folder/'PER_results.pending.xlsx'
        prompts=self.config['prompts']
        wb,sheet=create_excel_workbook(temp,prompts)
        save_workbook=wb.save
        wb.save=lambda *_:None # GPT updater mutates cells; commit workbook once per checkpoint
        sheet['E1']='PER - Từ khóa bắt được';sheet['F1']='PER - Số lần từng keyword'
        raw=wb.create_sheet('RAW_CHECK')
        raw.append(['Prompt ID','Run ID','Lần check','Platform','Prompt','Kết quả','Trạng thái','Keyword','Ngân hàng (dictionary)','Ứng viên ngân hàng (cần duyệt)','Answer','Screenshot','Timestamp','Error','URL'])
        detail=wb.create_sheet('BANK_DETAIL');detail.append(['Prompt ID','Run ID','Lần check','Platform','Ngân hàng','Trạng thái'])
        rows=self.records();summary={}
        for pid in range(1,len(prompts)+1):
            results=[]
            for r in (x for x in rows if x['pid']==pid):
                status=('Xuất hiện' if r.get('matched') else 'Không xuất hiện') if r['status']=='SUCCESS' else r['status']
                results.append(SearchResult(index=(pid-1)*self.config['checks']+r['run'],prompt_index=pid,check_index=r['run'],prompt=prompts[pid-1],keywords=self.config['keywords'],matched_keywords=r.get('matched',[]),found=bool(r.get('matched')),match_count=sum(r.get('counts',{}).values()),image_url='\n'.join(r.get('images',[])),screenshot_path=None,reference_links=[],status=status,error=r.get('error',''),keyword_counts=r.get('counts',{})))
                raw.append([pid,self.run_id,r['run'],'PER',prompts[pid-1],status,r['status'],', '.join(r.get('matched',[])),', '.join(r.get('banks',[])),', '.join(r.get('candidates',[])),r.get('answer',''),'\n'.join(r.get('images',[])),r.get('time',''),r.get('error',''),r.get('url','')])
                for bank in r.get('banks',[]):
                    detail.append([pid,self.run_id,r['run'],'PER',bank,r['status']]);summary[bank]=summary.get(bank,0)+1
            update_prompt_result_in_excel(wb,sheet,temp,pid,results)
        totals=wb.create_sheet('BANK_SUMMARY');totals.append(['Ngân hàng','Số lượt SUCCESS có ngân hàng','Tổng lượt SUCCESS'])
        successes=sum(r['status']=='SUCCESS' for r in rows)
        for bank,count in sorted(summary.items()):totals.append([bank,count,successes])
        for ws in wb:
            ws.freeze_panes='A2'
            for row in ws:
                for cell in row:
                    if isinstance(cell.value,str):
                        # Treat external prompt/answer text as text, never Excel formulas.
                        cell.value=''.join(c for c in cell.value if ord(c)>=32 or c in '\n\r\t')[:32767]
                        cell.data_type='s'
        save_workbook(temp);wb.close();temp.replace(path)
        return path
    def close(self):self.db.close()
