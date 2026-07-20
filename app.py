from __future__ import annotations

import csv
import io
import random
import sqlite3
import unicodedata
import zipfile
from datetime import datetime
from pathlib import Path

import pandas as pd
import streamlit as st
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

APP_DIR = Path(__file__).resolve().parent
DB_PATH = APP_DIR / 'data' / 'questions.db'
TEMPLATES = APP_DIR / 'templates'

st.set_page_config(page_title='ExamBuilder AI', layout='wide')


def db():
    con = sqlite3.connect(DB_PATH)
    con.row_factory = sqlite3.Row
    return con


def init_db():
    DB_PATH.parent.mkdir(exist_ok=True)
    con = db()
    con.execute('''CREATE TABLE IF NOT EXISTS questions(
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        tema TEXT NOT NULL,
        idioma TEXT NOT NULL,
        pregunta TEXT NOT NULL,
        respuesta1 TEXT NOT NULL,
        respuesta2 TEXT NOT NULL,
        respuesta3 TEXT NOT NULL,
        respuesta4 TEXT NOT NULL,
        correcta INTEGER NOT NULL CHECK(correcta BETWEEN 1 AND 4),
        explicacion TEXT,
        active INTEGER NOT NULL DEFAULT 1,
        times_used INTEGER NOT NULL DEFAULT 0,
        last_used TEXT,
        created_at TEXT NOT NULL,
        UNIQUE(idioma, pregunta)
    )''')
    con.commit(); con.close()


def norm_header(x):
    x = unicodedata.normalize('NFKD', str(x or '')).encode('ascii','ignore').decode()
    return x.lower().replace(' ','').replace('_','')


def import_questions(df):
    aliases = {
        'tema':'tema','idioma':'idioma','pregunta':'pregunta',
        'respuesta1':'respuesta1','respuesta2':'respuesta2',
        'respuesta3':'respuesta3','respuesta4':'respuesta4',
        'correcta':'correcta','respuestacorrecta':'correcta',
        'explicacion':'explicacion','feedback':'explicacion'
    }
    mapping = {c: aliases[norm_header(c)] for c in df.columns if norm_header(c) in aliases}
    df = df.rename(columns=mapping)
    req = ['tema','idioma','pregunta','respuesta1','respuesta2','respuesta3','respuesta4','correcta']
    miss = [c for c in req if c not in df.columns]
    if miss: raise ValueError('Faltan columnas: ' + ', '.join(miss))
    con = db(); ins=skip=0; errors=[]
    for i,row in df.iterrows():
        try:
            correct = int(float(row['correcta']))
            if correct not in (1,2,3,4): raise ValueError('Correcta debe ser 1-4')
            vals = []
            for c in ['tema','idioma','pregunta','respuesta1','respuesta2','respuesta3','respuesta4']:
                v = '' if pd.isna(row[c]) else str(row[c]).strip()
                vals.append(v)
            if not vals[0]: vals[0]='Sin clasificar'
            if not vals[1]: vals[1]='Castellano'
            if not all(vals[2:]): raise ValueError('Pregunta o respuestas vacías')
            exp = '' if 'explicacion' not in df.columns or pd.isna(row.get('explicacion')) else str(row.get('explicacion')).strip()
            try:
                con.execute('''INSERT INTO questions
                (tema,idioma,pregunta,respuesta1,respuesta2,respuesta3,respuesta4,correcta,explicacion,created_at)
                VALUES(?,?,?,?,?,?,?,?,?,?)''', (*vals, correct, exp, datetime.now().isoformat(timespec='seconds')))
                ins += 1
            except sqlite3.IntegrityError:
                skip += 1
        except Exception as e:
            skip += 1; errors.append(f'Fila {i+2}: {e}')
    con.commit(); con.close(); return ins,skip,errors


def rows(where='', params=()):
    con=db(); sql='SELECT * FROM questions'
    if where: sql += ' WHERE ' + where
    sql += ' ORDER BY tema, idioma, id'
    out=[dict(r) for r in con.execute(sql,params).fetchall()]
    con.close(); return out


def distinct(field):
    con=db(); out=[r[0] for r in con.execute(f'SELECT DISTINCT {field} FROM questions WHERE active=1 ORDER BY {field}').fetchall()]; con.close(); return out


def add(payload):
    con=db(); con.execute('''INSERT INTO questions
    (tema,idioma,pregunta,respuesta1,respuesta2,respuesta3,respuesta4,correcta,explicacion,created_at)
    VALUES(?,?,?,?,?,?,?,?,?,?)''',(
        payload['tema'],payload['idioma'],payload['pregunta'],payload['respuesta1'],payload['respuesta2'],
        payload['respuesta3'],payload['respuesta4'],payload['correcta'],payload['explicacion'],datetime.now().isoformat(timespec='seconds')))
    con.commit(); con.close()


def update(qid,p):
    con=db(); con.execute('''UPDATE questions SET tema=?,idioma=?,pregunta=?,respuesta1=?,respuesta2=?,respuesta3=?,respuesta4=?,correcta=?,explicacion=?,active=? WHERE id=?''',(
        p['tema'],p['idioma'],p['pregunta'],p['respuesta1'],p['respuesta2'],p['respuesta3'],p['respuesta4'],p['correcta'],p['explicacion'],p['active'],qid))
    con.commit(); con.close()


def delete(qid):
    con=db(); con.execute('DELETE FROM questions WHERE id=?',(qid,)); con.commit(); con.close()


def choose(temas, idiomas, n, shuffle_answers):
    clauses=['active=1']; params=[]
    if temas:
        clauses.append('tema IN ('+','.join('?'*len(temas))+')'); params.extend(temas)
    if idiomas:
        clauses.append('idioma IN ('+','.join('?'*len(idiomas))+')'); params.extend(idiomas)
    pool=rows(' AND '.join(clauses),tuple(params))
    if n>len(pool): raise ValueError(f'Solo hay {len(pool)} preguntas disponibles.')
    out=random.sample(pool,n)
    if shuffle_answers:
        for q in out:
            opts=[q[f'respuesta{i}'] for i in range(1,5)]
            correct=opts[q['correcta']-1]
            random.shuffle(opts)
            for i,opt in enumerate(opts,1): q[f'respuesta{i}']=opt
            q['correcta']=opts.index(correct)+1
    return out


def mark_used(qs):
    con=db(); now=datetime.now().isoformat(timespec='seconds')
    for q in qs: con.execute('UPDATE questions SET times_used=times_used+1,last_used=? WHERE id=?',(now,q['id']))
    con.commit(); con.close()


def clear_body(doc):
    body=doc._element.body
    for child in list(body):
        if not child.tag.endswith('sectPr'): body.remove(child)


def add_q_doc(doc,n,q,indent=False):
    p=doc.add_paragraph(); r=p.add_run(f'{n}) {q["pregunta"]}'); r.bold=True
    for i in range(1,5):
        p=doc.add_paragraph(f'{chr(96+i)}) {q[f"respuesta{i}"]}')
        if indent: p.paragraph_format.left_indent = 24
    doc.add_paragraph()


def word_output(qs,title,kind):
    template=TEMPLATES/f'Output{kind}.docx'
    doc=Document(template) if template.exists() else Document(); clear_body(doc)
    if kind=='IEB': doc.add_paragraph('NAME:\nSURNAME:\nDATE:')
    h=doc.add_heading(title,1); h.alignment=WD_ALIGN_PARAGRAPH.CENTER
    for i,q in enumerate(qs,1): add_q_doc(doc,i,q,kind in ('IEB','ICA'))
    if kind=='FEF':
        doc.add_page_break(); doc.add_heading('SOLUCIONES',1)
        for i,q in enumerate(qs,1):
            txt=f'{i}-{chr(64+q["correcta"])}'
            if q.get('explicacion'): txt += ' — ' + q['explicacion']
            doc.add_paragraph(txt)
    b=io.BytesIO(); doc.save(b); return b.getvalue()


def excel_afi(qs):
    wb=Workbook(); ws=wb.active; ws.title='Preguntas'
    ws.append(['Pregunta','Correcta','Explicacion','Respuesta no correcta','Respuesta no correcta','Respuesta no correcta'])
    for q in qs:
        opts=[q[f'respuesta{i}'] for i in range(1,5)]
        correct=opts[q['correcta']-1]; wrong=[x for j,x in enumerate(opts,1) if j!=q['correcta']]
        ws.append([q['pregunta'],correct,q.get('explicacion',''),*wrong])
    for c in ws[1]: c.fill=PatternFill('solid',fgColor='1F4E78'); c.font=Font(color='FFFFFF',bold=True)
    for col,width in zip('ABCDEF',[60,40,60,40,40,40]): ws.column_dimensions[col].width=width
    for row in ws.iter_rows():
        for c in row: c.alignment=Alignment(wrap_text=True,vertical='top')
    b=io.BytesIO(); wb.save(b); return b.getvalue()


def excel_ieb(qs):
    wb=Workbook(); ws=wb.active; ws.title='OutputIEB'; r=1
    for q in qs:
        ws.cell(r,1,'*'); ws.cell(r,2,q['pregunta']); r+=1
        for i in range(1,5):
            ws.cell(r,2,q[f'respuesta{i}']); ws.cell(r,3,'X' if i==q['correcta'] else None); r+=1
        ws.cell(r,1,'@'); ws.cell(r,2,q.get('explicacion','')); r+=2
    ws.column_dimensions['A'].width=5; ws.column_dimensions['B'].width=95; ws.column_dimensions['C'].width=8
    for row in ws.iter_rows():
        for c in row: c.alignment=Alignment(wrap_text=True,vertical='top')
    b=io.BytesIO(); wb.save(b); return b.getvalue()


def csv_output(qs):
    s=io.StringIO(); w=csv.writer(s)
    w.writerow(['Tema','Idioma','Pregunta','Respuesta 1','Respuesta 2','Respuesta 3','Respuesta 4','Respuesta correcta','Explicación'])
    for q in qs: w.writerow([q['tema'],q['idioma'],q['pregunta'],q['respuesta1'],q['respuesta2'],q['respuesta3'],q['respuesta4'],q['correcta'],q.get('explicacion','')])
    return s.getvalue().encode('utf-8-sig')


def zip_outputs(files):
    b=io.BytesIO()
    with zipfile.ZipFile(b,'w',zipfile.ZIP_DEFLATED) as z:
        for name,data in files.items(): z.writestr(name,data)
    return b.getvalue()

init_db()
st.title('ExamBuilder AI')
st.caption('Banco de preguntas y generador de cuestionarios')
page=st.sidebar.radio('Módulo',['Inicio','Importar preguntas','Banco de preguntas','Añadir / editar','Generar cuestionario','Copias de seguridad'])

if page=='Inicio':
    allq=rows(); c1,c2,c3=st.columns(3)
    c1.metric('Preguntas',len(allq)); c2.metric('Activas',sum(q['active'] for q in allq)); c3.metric('Temas',len(set(q['tema'] for q in allq)))
    st.markdown('### Flujo\n1. Importa la plantilla.\n2. Revisa el banco.\n3. Selecciona filtros y formatos.\n4. Genera y descarga.')

elif page=='Importar preguntas':
    st.header('Importar preguntas desde Excel')
    up=st.file_uploader('Plantilla Excel',type=['xlsx'])
    if up and st.button('Importar'):
        try:
            xls=pd.ExcelFile(up); sheet='Alta' if 'Alta' in xls.sheet_names else xls.sheet_names[0]
            ins,skip,errors=import_questions(pd.read_excel(up,sheet_name=sheet))
            st.success(f'Importadas: {ins}. Omitidas: {skip}.')
            if errors: st.warning('\n'.join(errors[:20]))
        except Exception as e: st.error(str(e))
    tpl=TEMPLATES/'Aplicaciontest.xlsx'
    if tpl.exists(): st.download_button('Descargar plantilla',tpl.read_bytes(),file_name='Aplicaciontest.xlsx')

elif page=='Banco de preguntas':
    st.header('Banco de preguntas')
    temas=st.multiselect('Tema',distinct('tema')); idiomas=st.multiselect('Idioma',distinct('idioma')); txt=st.text_input('Buscar')
    clauses=[]; params=[]
    if temas: clauses.append('tema IN ('+','.join('?'*len(temas))+')'); params.extend(temas)
    if idiomas: clauses.append('idioma IN ('+','.join('?'*len(idiomas))+')'); params.extend(idiomas)
    if txt: clauses.append('(pregunta LIKE ? OR explicacion LIKE ?)'); params += [f'%{txt}%',f'%{txt}%']
    data=rows(' AND '.join(clauses),tuple(params)) if clauses else rows(); df=pd.DataFrame(data)
    if not df.empty:
        st.dataframe(df,use_container_width=True,hide_index=True)
        st.download_button('Exportar CSV filtrado',df.to_csv(index=False).encode('utf-8-sig'),file_name='banco_filtrado.csv')
    else: st.info('Sin resultados.')

elif page=='Añadir / editar':
    st.header('Añadir / editar')
    t1,t2=st.tabs(['Nueva','Editar'])
    with t1:
        with st.form('new'):
            tema=st.text_input('Tema'); idioma=st.selectbox('Idioma',['Castellano','Inglés','Otro']); pregunta=st.text_area('Pregunta')
            ans=[st.text_area(f'Respuesta {i}') for i in range(1,5)]; correcta=st.selectbox('Respuesta correcta',[1,2,3,4]); exp=st.text_area('Explicación')
            if st.form_submit_button('Guardar'):
                try: add({'tema':tema or 'Sin clasificar','idioma':idioma,'pregunta':pregunta,'respuesta1':ans[0],'respuesta2':ans[1],'respuesta3':ans[2],'respuesta4':ans[3],'correcta':correcta,'explicacion':exp}); st.success('Guardada.')
                except Exception as e: st.error(str(e))
    with t2:
        allq=rows()
        if allq:
            labels={f"{q['id']} — {q['tema']} — {q['pregunta'][:65]}":q for q in allq}; label=st.selectbox('Pregunta',list(labels)); q=labels[label]
            with st.form('edit'):
                tema=st.text_input('Tema',q['tema']); idioma=st.text_input('Idioma',q['idioma']); pregunta=st.text_area('Pregunta',q['pregunta'])
                ans=[st.text_area(f'Respuesta {i}',q[f'respuesta{i}']) for i in range(1,5)]; correcta=st.selectbox('Correcta',[1,2,3,4],index=q['correcta']-1); exp=st.text_area('Explicación',q['explicacion'] or ''); active=st.checkbox('Activa',bool(q['active']))
                c1,c2=st.columns(2); save=c1.form_submit_button('Guardar cambios'); rem=c2.form_submit_button('Eliminar')
                if save: update(q['id'],{'tema':tema,'idioma':idioma,'pregunta':pregunta,'respuesta1':ans[0],'respuesta2':ans[1],'respuesta3':ans[2],'respuesta4':ans[3],'correcta':correcta,'explicacion':exp,'active':int(active)}); st.success('Actualizada.')
                if rem: delete(q['id']); st.success('Eliminada.')
        else: st.info('Banco vacío.')

elif page=='Generar cuestionario':
    st.header('Generar cuestionario')
    temas=st.multiselect('Temas',distinct('tema')); idiomas=st.multiselect('Idiomas',distinct('idioma')); n=st.number_input('Número de preguntas',1,100,10); title=st.text_input('Título','TEST'); shuffle=st.checkbox('Mezclar respuestas',True)
    fmts=st.multiselect('Formatos',['CSV','Excel AFI','Excel IEB','Word FEF','Word IEB','Word ICA'],default=['CSV','Excel AFI','Word FEF'])
    if st.button('Generar'):
        try:
            qs=choose(temas,idiomas,int(n),shuffle); files={}
            if 'CSV' in fmts: files['Cuestionario.csv']=csv_output(qs)
            if 'Excel AFI' in fmts: files['OutputAFI.xlsx']=excel_afi(qs)
            if 'Excel IEB' in fmts: files['OutputIEB.xlsx']=excel_ieb(qs)
            if 'Word FEF' in fmts: files['OutputFEF.docx']=word_output(qs,title,'FEF')
            if 'Word IEB' in fmts: files['OutputIEB.docx']=word_output(qs,title,'IEB')
            if 'Word ICA' in fmts: files['OutputICA.docx']=word_output(qs,title,'ICA')
            mark_used(qs); st.success(f'Generadas {len(qs)} preguntas.'); st.dataframe(pd.DataFrame(qs)[['tema','idioma','pregunta']],use_container_width=True)
            for name,data in files.items(): st.download_button('Descargar '+name,data,file_name=name)
            if len(files)>1: st.download_button('Descargar todo (ZIP)',zip_outputs(files),file_name='Cuestionario_formatos.zip')
        except Exception as e: st.error(str(e))

elif page=='Copias de seguridad':
    st.header('Copias de seguridad')
    if DB_PATH.exists(): st.download_button('Descargar base de datos',DB_PATH.read_bytes(),file_name=f'questions_{datetime.now():%Y%m%d_%H%M}.db')
