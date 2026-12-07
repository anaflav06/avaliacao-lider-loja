def persist(d,sha):
    try:
        d['updated']=now(); newsha=save(d,sha); st.session_state.data=d;st.session_state.sha=newsha;return True
    except Exception:st.error('Não foi possível salvar. Preserve esta página e tente novamente. Se houver outra sessão aberta, feche-a e consulte a gestão.');return False

def admin():
    if not st.session_state.get('admin_ok'):
        with st.form('admin_login'):
            p=st.text_input('Senha administrativa',type='password');ok=st.form_submit_button('Entrar')
        if ok:
            if hmac.compare_digest(p,cfg('ADMIN_PASSWORD')):st.session_state.admin_ok=True;st.rerun()
            else:st.error('Senha inválida.')
        return
    if st.button('Sair da administração'):st.session_state.admin_ok=False;st.rerun()
    records=all_records();st.metric('Candidatos',len(records));st.metric('Concluídas',sum(bool(d.get('finished')) for d in records))
    if not records:return
    st.dataframe([{'Nome':d['name'],'Progresso':f"{count(d)}/{len(d['questions'])}",'Status':'Avaliada' if d.get('review') else 'Concluída' if d.get('finished') else 'Em andamento','Última atualização':d['updated']} for d in records],hide_index=True)
    id=st.selectbox('Selecionar avaliação',[d['id'] for d in records],format_func=lambda x:next(d['name']+' | '+d['phone'] for d in records if d['id']==x));d,sha=read(id)
    st.download_button('Baixar PDF parcial ou completo',pdf(d,True),'avaliacao_lideranca.pdf','application/pdf')
    for a in d['questions']:
        with st.expander(a['id']+' — '+a['text']):
            r=d['answers'].get(a['id'],{});st.write({k:v for k,v in r.items() if k!='Tabela'} or 'Não respondida')
            if 'Tabela' in r:st.dataframe(r['Tabela'])
    with st.form('review_'+id):
        old=d.get('review',{}); scores={}
        for i,(name,weight) in enumerate(d['modules']):scores[name]=st.number_input(name,0,weight,int(old.get('scores',{}).get(name,0)),key=id+str(i))
        obs=st.text_area('Observações',old.get('obs',''));opts=['Pendente','Aprovado','Banco de talentos','Reprovado']; status=st.selectbox('Parecer',opts,index=opts.index(old.get('status','Pendente')))
        if st.form_submit_button('Salvar avaliação da gestão'):
            d['review']={'scores':scores,'total':sum(scores.values()),'obs':obs,'status':status,'date':now()};d['updated']=now();save(d,sha);st.success('Avaliação salva.');st.rerun()
    if d.get('review'):st.metric('Nota',str(d['review']['total'])+'/100')
    with st.form('reset_'+id):
        new=st.text_input('Nova senha individual',type='password'); reopen=st.checkbox('Reabrir avaliação concluída'); ok=st.form_submit_button('Confirmar alterações')
        if ok:
            if new and len(new)<8:st.error('Use pelo menos 8 caracteres.')
            elif new or reopen:
                if new:d['auth']=password(new)
                if reopen:d['finished']=False;d['finished_at']=None;d.pop('review',None)
                d['updated']=now();save(d,sha);st.success('Alterações salvas.');st.rerun()

def candidate():
    if 'data' not in st.session_state:
        mode=st.radio('Acesso',['Iniciar nova avaliação','Continuar minha avaliação'])
        with st.form('login'):
            name=st.text_input('Nome completo') if mode.startswith('Iniciar') else ''
            phone=re.sub(r'\D','',st.text_input('Telefone com DDD'));p=st.text_input('Senha individual (mínimo 8 caracteres)',type='password')
            consent=st.checkbox('Li e concordo com o armazenamento dos meus dados e respostas para avaliação de liderança pela GDS.') if mode.startswith('Iniciar') else True
            ok=st.form_submit_button('Continuar')
        if ok:
            if len(phone) not in (10,11) or len(p)<8:st.error('Confira telefone e senha.');return
            id=ident(phone);d,sha=read(id)
            if mode.startswith('Iniciar'):
                if d:st.error('Já existe cadastro. Utilize a opção continuar.');return
                if len(name.split())<2 or not consent:st.error('Informe nome completo e confirme o aviso.');return
                d=dict(id=id,name=name.strip(),phone=phone,auth=password(p),version=VERSION,questions=copy.deepcopy(Q),modules=[[n,w] for n,w,_ in M],answers={},index=0,created=now(),finished=False,finished_at=None)
                if not persist(d,None):return
            else:
                if not d or not check(p,d['auth']):st.error('Telefone ou senha inválidos.');return
                st.session_state.data=d;st.session_state.sha=sha
            st.session_state.tick=time.monotonic();st.rerun()
        return
    d=st.session_state.data;sha=st.session_state.sha
    st.write('**Candidato(a):** '+d['name']);st.progress(count(d)/len(d['questions']),text=f"{count(d)} de {len(d['questions'])} atividades respondidas")
    if d['finished']:
        st.success('Avaliação concluída e salva.');st.download_button('Baixar PDF',pdf(d),'avaliacao_lideranca.pdf','application/pdf')
        if st.button('Sair'):logout()
        return
    a=d['questions'][d['index']]; k=a['id'];r=d['answers'].get(k,{})
    st.header(d['modules'][a['mod']][0]);st.caption('Atividade '+k+' de '+str(len(d['questions'])));st.write(a['text'].replace('$',r'\$'))
    if a['kind'] in ('copa','balcao'):st.image(visual_png(a['kind']),caption='Ilustração fictícia')
    if a['kind'].startswith('email'):
        st.subheader('✉️ Nova mensagem');
        if a['kind']=='email_anexo':st.info('📎 Acompanhamento_semanal.xlsx — anexo fictício')
    if a['kind'].startswith('chat'):st.info('💬 '+('Gestora' if a['kind']=='chat_gestora' else 'Cliente')+' — simulação de WhatsApp')
    result={}
    if a['kind']=='sheet':
        st.caption('Clique nas células para editar. Use os cabeçalhos para ordenar e a busca da tabela para localizar dados.')
        frame=st.data_editor(pd.DataFrame(r.get('Tabela',ROWS)),key='table_'+d['id']+k,hide_index=True,disabled=['Código','Cliente'],column_config={'Pagamento':st.column_config.SelectboxColumn(options=['Pago','Pendente'],required=True)},num_rows='fixed');result['Tabela']=frame.to_dict('records')
    for f in a['fields']:
        widget=st.text_input if f in ['Para','CC','Assunto','Código','Status','Responsável','Código Beta'] else st.text_area
        result[f]=widget(f,value=r.get(f,''),key=d['id']+k+f)
    c1,c2,c3=st.columns(3);prev=c1.button('Anterior',disabled=d['index']==0);next_=c2.button('Salvar e avançar',type='primary');leave=c3.button('Salvar e sair')
    if prev or next_ or leave:
        if next_ and not complete(a,result):st.warning('Preencha todos os campos antes de avançar.');return
        new=copy.deepcopy(d);result['Tempo aproximado (s)']=str(int(float(r.get('Tempo aproximado (s)',0))+min(900,max(0,time.monotonic()-st.session_state.get('tick',time.monotonic())))));new['answers'][k]=result
        if prev:new['index']-=1
        if next_:
            pending=[i for i,x in enumerate(new['questions']) if not complete(x,new['answers'].get(x['id'],{}))]
            if new['index']<len(new['questions'])-1:new['index']+=1
            elif pending:new['index']=pending[0]
            else:new['finished']=True;new['finished_at']=now()
        if persist(new,sha):
            if leave:logout()
            st.session_state.tick=time.monotonic();st.session_state.saved=True;st.rerun()
def logout():
    for k in list(st.session_state.keys()):
        if k!='admin_ok':del st.session_state[k]
    st.rerun()
def app():
    st.set_page_config(page_title='GDS | Avaliação de Liderança',layout='centered');st.title('GDS LOGÍSTICA');st.caption('Avaliação de potencial | Líder de Loja')
    try:
        for k in ['GITHUB_REPO','GITHUB_TOKEN','GITHUB_DATA_BRANCH','ID_SECRET','ADMIN_PASSWORD']:cfg(k)
        if len(cfg('ID_SECRET'))<32:raise ValueError()
    except Exception:st.error('Configuração do banco de dados indisponível. Contate a gestão.');return
    if st.session_state.pop('saved',False):st.success('Progresso salvo com sucesso.')
    mode=st.sidebar.radio('Área',['Candidata(o)','Administração'])
    try:
        if mode=='Administração':admin()
        else:
            st.caption('32 atividades • Não é necessário conhecer a operação ou instalar Office. Responda com suas próprias palavras. Salve antes de sair.');candidate()
    except Exception:st.error('Não foi possível acessar ou atualizar o banco de dados. Tente novamente ou contate a gestão.')
if __name__=='__main__':app()
