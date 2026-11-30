import streamlit as st, pandas as pd, json, re, io
from pathlib import Path
from datetime import date

BASE=Path(__file__).parent; DATA=BASE/'data'/'sponsor.xlsx'; TASKS=BASE/'tasks.json'
if not DATA.exists():
    for candidate in [BASE.parent/'risa_growth_center'/'data'/'sponsor.xlsx', BASE/'risa_growth_center'/'data'/'sponsor.xlsx']:
        if candidate.exists(): DATA=candidate; break
st.set_page_config(page_title='Growth Center',layout='wide', initial_sidebar_state='expanded')

st.markdown('''<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700&family=Manrope:wght@500;600;700;800&display=swap');
:root{--navy:#17243b;--navy2:#223453;--purple:#6654ee;--ink:#182338;--muted:#68758a;--bg:#f4f6fa;--panel:#ffffff;--line:#e4e8f0}
html,body,[class*="css"]{font-family:'DM Sans',sans-serif;color:var(--ink)}.stApp{background:#f4f6fa;color:var(--ink)}.block-container{padding-top:1.35rem;padding-bottom:2.5rem;max-width:1600px}
h1,h2,h3{font-family:'Manrope',sans-serif!important;color:#182338!important}h1{font-size:2rem!important;font-weight:800!important}h2,h3{font-weight:700!important}
p,li,label,.stMarkdown,.stText,.stCaption{color:#38465b}
[data-testid="stSidebar"]{background:#17243b;border-right:1px solid #263858}[data-testid="stSidebar"] *{color:#e8edf6}[data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p{color:#aebbd0;font-size:.8rem;letter-spacing:.08em;text-transform:uppercase}
[data-testid="stMetric"]{background:white;border:1px solid #e4e8f0;padding:16px 18px;border-radius:12px;box-shadow:0 2px 8px rgba(24,35,56,.04)}[data-testid="stMetricLabel"]{color:#68758a!important;font-weight:600;font-size:.82rem}[data-testid="stMetricValue"]{color:#17243b!important;font-family:'Manrope',sans-serif;font-weight:800}
.stButton>button,.stDownloadButton>button{border-radius:8px;border:1px solid #e0e5ef;background:white;color:#24334d;font-weight:700;transition:.15s;box-shadow:none}.stButton>button:hover,.stDownloadButton>button:hover{border-color:#6654ee;color:#6654ee;background:#f8f7ff}.stButton>button[kind="primary"]{background:#6654ee;color:white;border-color:#6654ee}
.st-key-analyst_suggestions button{color:#6654ee!important;font-weight:700!important}
.st-key-analyst_suggestions button:hover{color:#5140d8!important;background:#f3f1ff!important;border-color:#6654ee!important}
[data-testid="stDataFrame"]{border:1px solid #e4e8f0;border-radius:10px;overflow:hidden}[data-testid="stPlotlyChart"],.stChart{background:white;border:1px solid #e4e8f0;border-radius:12px;padding:8px}
[data-testid="stTabs"] button{font-family:'Manrope',sans-serif;font-weight:700;color:#35445a}hr{border-color:#e4e8f0}
[data-baseweb="input"],[data-baseweb="textarea"],[data-baseweb="select"]{background:white!important;color:#182338!important;border-color:#e0e5ef!important}
/* Force readable text in all Streamlit text areas, including Strategy Lab notes */
[data-baseweb="textarea"] textarea, textarea, div[data-baseweb="textarea"] *{color:#ffffff!important;-webkit-text-fill-color:#ffffff!important;caret-color:#ffffff!important;background-color:#2b2926!important}
[data-baseweb="textarea"] textarea::placeholder, textarea::placeholder{color:#c9c9c9!important;-webkit-text-fill-color:#c9c9c9!important;opacity:1!important}[data-baseweb="popover"]{background:white!important}[data-testid="stHeader"]{background:transparent}
/* Ensure the AI chat input remains readable in the light workspace */
[data-testid="stChatInput"]{background:#fff!important;border:1px solid #d7deea!important;border-radius:12px!important}
[data-testid="stChatInput"] [data-baseweb="textarea"], [data-testid="stChatInput"] textarea{background:#fff!important;color:#182338!important;-webkit-text-fill-color:#182338!important;caret-color:#6654ee!important}
[data-testid="stChatInput"] textarea::placeholder{color:#68758a!important;opacity:1!important;-webkit-text-fill-color:#68758a!important}
[data-testid="stChatInput"] div, [data-testid="stChatInput"] div:focus-within{background:#fff!important}
[data-testid="stChatInput"] button{color:#6654ee!important;background:#fff!important}
section[data-testid="stSidebar"]{min-width:265px!important;width:265px!important}section[data-testid="stSidebar"] .stButton>button{width:100%;text-align:left;display:block;background:transparent!important;color:#d7e1f2!important;border:1px solid transparent!important;border-radius:9px!important;padding:11px 14px!important;margin:2px 0!important;font-weight:600!important}section[data-testid="stSidebar"] .stButton>button:hover{background:#243653!important;border-color:#304565!important}section[data-testid="stSidebar"] .stButton>button[kind="primary"]{background:#2b3d5d!important;border-color:#8790ff!important;color:#fff!important;border-left:4px solid #8d80ff!important}
</style>''',unsafe_allow_html=True)
@st.cache_data
def load():
    sheets={s:pd.read_excel(DATA,sheet_name=s) for s in pd.ExcelFile(DATA).sheet_names}
    return sheets
D=load()
# Source guidance explicitly asks us to deduplicate repeated stable IDs from import retries.
for sheet,idcol in [('Sponsor interactions','interaction_id'),('Brand qualification','history_id'),('Opportunity history','history_id')]:
    if idcol in D[sheet].columns: D[sheet]=D[sheet].drop_duplicates(idcol,keep='first').copy()
brands=D['Brands']; campaigns=D['Sponsor campaigns']; interactions=D['Sponsor interactions']; qual=D['Brand qualification']; opp=D['Partner opportunities']; hist=D['Opportunity history']; targets=D['Targets']
qual['effective_at']=pd.to_datetime(qual['effective_at']); hist['effective_at']=pd.to_datetime(hist['effective_at'])
latestq=qual.sort_values('effective_at').groupby('brand_id').tail(1); latest=hist.sort_values('effective_at').groupby('opportunity_id').tail(1)
latest_target=targets.sort_values('effective_at').iloc[-1]
confirmed=latest[latest.stage.eq('partner_confirmed')]; terminal=['lost','withdrawn','partner_confirmed']; pipeline=latest[~latest.stage.isin(terminal)]
confirmed_value=confirmed.confirmed_value_inr.sum(); open_value=pipeline.proposed_value_inr.sum(); target_deals=int(latest_target.confirmed_partnerships_goal); target_qualified=int(latest_target.qualified_brands_goal); qcount=int(latestq.qualification_status.eq('qualified').sum()); gap=max(0,target_deals-len(confirmed))
qual_counts=latestq.qualification_status.value_counts().to_dict(); stage_counts=latest.stage.value_counts().to_dict()
campaign_summary=interactions.groupby('campaign_name').agg(interactions=('interaction_id','count'),unique_brands=('brand_id','nunique'),reply_events=('event_type',lambda x:(x=='replied').sum()),replying_brands=('brand_id',lambda x:interactions.loc[x.index][interactions.loc[x.index].event_type.eq('replied')].brand_id.nunique()),meeting_events=('event_type',lambda x:(x=='meeting_held').sum()),meeting_brands=('brand_id',lambda x:interactions.loc[x.index][interactions.loc[x.index].event_type.eq('meeting_held')].brand_id.nunique())).reset_index()

def read_tasks(): return json.loads(TASKS.read_text()) if TASKS.exists() else []
def save_tasks(t): TASKS.write_text(json.dumps(t,indent=2))
def add_task(title,owner,due,priority,notes,status='Not started'):
    t=read_tasks(); t.append({'title':title,'owner':owner,'due':str(due),'priority':priority,'status':status,'notes':notes}); save_tasks(t)

EXPERIMENTS=BASE/'experiments.json'
def read_experiments(): return json.loads(EXPERIMENTS.read_text()) if EXPERIMENTS.exists() else []
def save_experiments(items): EXPERIMENTS.write_text(json.dumps(items,indent=2))

st.markdown('<div style="display:flex;justify-content:space-between;align-items:center;border-bottom:1px solid #e4e8f0;padding-bottom:12px;margin-bottom:18px"><div><div style="font-size:12px;font-weight:700;color:#6654ee;letter-spacing:.13em;text-transform:uppercase">SPONSOR GROWTH</div><h1 style="margin:0;color:#17243b">Growth Center</h1><div style="color:#68758a;font-size:14px;margin-top:3px">Performance · pipeline · experiments · execution</div></div><div style="border:1px solid #e4e8f0;background:#ffffff;color:#6654ee;padding:8px 12px;border-radius:10px;font-weight:700;font-size:12px;letter-spacing:.08em">WORKSPACE</div></div>',unsafe_allow_html=True)
pages=[('Overview','◈'),('Pipeline','▤'),('Campaigns','▧'),('Execution tasks','✓'),('AI Growth Analyst','✦'),('Strategy Lab','⌁'),('Dataset explorer','▦')]
if 'nav_page' not in st.session_state: st.session_state.nav_page='Overview'
with st.sidebar:
    st.markdown('### GROWTH WORKSPACE')
    st.markdown('<div style="font-size:11px;letter-spacing:.12em;color:#9fb0ca;margin:16px 4px 8px">OVERVIEW</div>',unsafe_allow_html=True)
    for page,icon in pages:
        if page=='Execution tasks': st.markdown('<div style="font-size:11px;letter-spacing:.12em;color:#9fb0ca;margin:14px 4px 6px">SPONSOR OPERATIONS</div>',unsafe_allow_html=True)
        is_active=st.session_state.nav_page==page
        if st.button(f'{icon}   {page}',key='nav_'+page,type='primary' if is_active else 'secondary'):
            st.session_state.nav_page=page
            st.rerun()
    nav=st.session_state.nav_page

if nav=='Overview':
    st.subheader('Growth performance')
    k=st.columns(5)
    for c,(lab,val) in zip(k,[('Brands',len(brands)),('Qualified',qcount),('Open opportunities',len(pipeline)),('Confirmed deals',len(confirmed)),('Recorded value',f'₹{confirmed_value/100000:.2f}L')]): c.metric(lab,val)
    c1,c2,c3=st.columns(3); c1.metric('Partnership target',target_deals,f'{gap} short' if gap else 'met'); c2.metric('Qualified target',target_qualified,f'{qcount-target_qualified:+} vs target'); c3.metric('Open proposed pipeline',f'₹{open_value/100000:.2f}L')
    st.markdown('### Funnel / status snapshots')
    left,right=st.columns(2)
    with left: st.write('Opportunity stages'); st.bar_chart(latest.stage.value_counts())
    with right: st.write('Brand qualification'); st.bar_chart(latestq.qualification_status.value_counts())
    st.markdown('### Value by stage')
    st.bar_chart(latest.groupby('stage')[['proposed_value_inr','confirmed_value_inr']].sum())
    st.markdown('### What the data says')
    st.caption('Source import duplicates are removed using stable IDs before calculations. Opportunity and qualification figures use the latest state per entity.')
    st.write(f'- Qualification target: **{qcount} qualified vs {target_qualified} target** ({qcount-target_qualified:+}).')
    st.write(f'- Partnerships: **{len(confirmed)} confirmed vs {target_deals} target** ({gap} below target).')
    st.write(f'- Current open pipeline: **{len(pipeline)} opportunities**, **₹{open_value:,.0f}** proposed value.')
    st.markdown('### Data quality / interpretation')
    st.write('Confirmed stage and recorded confirmed value are not a cash-receipts ledger. The source pack does not record sponsor payment receipts. Campaign attribution is observational and event counts may represent repeat activity.')
    st.markdown('### Recommended immediate operating actions')
    st.write('1. Prioritize proposal/negotiation-stage opportunities and owners with stale follow-up.\n2. Inspect high-value open deals individually before forecasting.\n3. Replenish qualified pipeline while fixing the conversion gap.')

elif nav=='Pipeline':
    st.subheader('Opportunity pipeline')
    f1,f2,f3=st.columns(3)
    stage=f1.selectbox('Stage',['All']+sorted(latest.stage.unique().tolist())); owner=f2.selectbox('Owner',['All']+sorted(latest.owner_name.dropna().unique().tolist())); minv=f3.number_input('Minimum proposed value (₹)',min_value=0,value=0,step=10000)
    view=latest.merge(opp[['opportunity_id','originating_campaign_name','support_type']],on='opportunity_id',how='left')
    if stage!='All': view=view[view.stage==stage]
    if owner!='All': view=view[view.owner_name==owner]
    view=view[view.proposed_value_inr>=minv].sort_values('proposed_value_inr',ascending=False)
    st.dataframe(view[['brand_name','opportunity_name','stage','proposed_value_inr','confirmed_value_inr','owner_name','originating_campaign_name','support_type','effective_at']],use_container_width=True,hide_index=True)
    st.download_button('Download filtered pipeline CSV',view.to_csv(index=False).encode(),'pipeline.csv','text/csv')
    st.markdown('### Follow-up prioritization (heuristic)')
    rank={'proposal_sent':5,'negotiating':4,'contacted':3,'prospecting':2}
    ranked=pipeline.copy(); ranked['stage_priority']=ranked.stage.map(rank).fillna(1); ranked['priority_value']=ranked.proposed_value_inr/1000
    ranked=ranked.sort_values(['stage_priority','proposed_value_inr'],ascending=False).head(15)
    st.dataframe(ranked[['brand_name','opportunity_name','stage','proposed_value_inr','owner_name','effective_at']],use_container_width=True,hide_index=True)

elif nav=='Campaigns':
    st.subheader('Campaign management & analytics')
    st.caption('Activity is deduplicated by interaction ID. Events, responding brands and brands with meetings are different measures; campaign association is observational, not proof of causal impact.')
    st.dataframe(campaign_summary.sort_values(['meeting_events','reply_events'],ascending=False),use_container_width=True,hide_index=True)
    st.bar_chart(campaign_summary.set_index('campaign_name')[['interactions','unique_brands','reply_events','meeting_events']])
    st.markdown('### Manage campaign details')
    CAMPAIGN_OVERRIDES=BASE/'campaign_overrides.json'
    campaign_overrides=json.loads(CAMPAIGN_OVERRIDES.read_text()) if CAMPAIGN_OVERRIDES.exists() else {}
    sel=st.selectbox('Campaign',campaigns.campaign_name.tolist())
    original=campaigns[campaigns.campaign_name.eq(sel)].iloc[0]
    current=campaign_overrides.get(sel,{})
    with st.form('campaign_edit_form'):
        edited_owner=st.text_input('Owner',str(current.get('owner_name',original['owner_name'])))
        edited_objective=st.text_area('Objective',str(current.get('objective',original['objective'])))
        edited_audience=st.text_area('Audience',str(current.get('audience',original['audience'])))
        submitted_campaign=st.form_submit_button('Save campaign changes')
    if submitted_campaign:
        campaign_overrides[sel]={'owner_name':edited_owner,'objective':edited_objective,'audience':edited_audience}
        CAMPAIGN_OVERRIDES.write_text(json.dumps(campaign_overrides,indent=2)); st.success('Campaign changes saved.'); st.rerun()
    ci=interactions[interactions.campaign_name.eq(sel)]
    st.markdown('### Campaign activity')
    st.write(f'**{len(ci)} interaction records | {ci.brand_id.nunique()} unique brands | {int(ci.event_type.eq("meeting_held").sum())} meeting events**')
    st.dataframe(ci[['occurred_at','brand_name','contact_name','event_type','outcome','summary']].sort_values('occurred_at',ascending=False),use_container_width=True,hide_index=True)

elif nav=='Execution tasks':
    st.subheader('Execution tracker')
    tasks=read_tasks()
    today=date.today()
    def task_due(t):
        try: return date.fromisoformat(str(t.get('due',''))[:10])
        except Exception: return None
    overdue=[t for t in tasks if t.get('status')!='Done' and task_due(t) and task_due(t)<today]
    active=[t for t in tasks if t.get('status')!='Done']
    done=[t for t in tasks if t.get('status')=='Done']
    k1,k2,k3,k4=st.columns(4); k1.metric('Total tasks',len(tasks)); k2.metric('Active',len(active)); k3.metric('Overdue',len(overdue)); k4.metric('Completed',len(done))
    st.markdown('### Add task')
    with st.form('task_add'):
        a,b,c=st.columns(3); title=a.text_input('Task title'); owner=b.text_input('Owner'); due=c.date_input('Due date',today); d,e=st.columns(2); priority=d.selectbox('Priority',['High','Medium','Low']); status=e.selectbox('Status',['Not started','In progress','Done']); notes=st.text_area('Notes / context'); submitted=st.form_submit_button('Add task')
    if submitted and title.strip(): add_task(title,owner,due,priority,notes,status); st.rerun()
    tasks=read_tasks()
    if tasks:
        st.markdown('### Tasks')
        filt=st.selectbox('Show',['All','Active','Overdue','Completed'])
        if filt=='Active': shown=[t for t in tasks if t.get('status')!='Done']
        elif filt=='Completed': shown=[t for t in tasks if t.get('status')=='Done']
        elif filt=='Overdue': shown=[t for t in tasks if t.get('status')!='Done' and task_due(t) and task_due(t)<today]
        else: shown=tasks
        display=pd.DataFrame(shown)
        if not display.empty: st.dataframe(display,use_container_width=True,hide_index=True)
        if shown:
            idx=st.selectbox('Manage task',range(len(shown)),format_func=lambda i:shown[i]['title'])
            task=shown[idx]; actual_index=tasks.index(task)
            with st.form('task_edit'):
                et=st.text_input('Title',task.get('title','')); eo=st.text_input('Owner',task.get('owner','')); ed=date.fromisoformat(str(task.get('due',today))[:10]) if task_due(task) else today
                ed=st.date_input('Due date',ed); ep=st.selectbox('Priority',['High','Medium','Low'],index=['High','Medium','Low'].index(task.get('priority','Medium')) if task.get('priority','Medium') in ['High','Medium','Low'] else 1); es=st.selectbox('Status',['Not started','In progress','Done'],index=['Not started','In progress','Done'].index(task.get('status','Not started')) if task.get('status','Not started') in ['Not started','In progress','Done'] else 0); en=st.text_area('Notes',task.get('notes','')); save=st.form_submit_button('Save changes')
            if save:
                tasks[actual_index].update({'title':et,'owner':eo,'due':str(ed),'priority':ep,'status':es,'notes':en}); save_tasks(tasks); st.rerun()
            if st.button('Delete selected task',type='secondary'):
                tasks.pop(actual_index); save_tasks(tasks); st.rerun()
        st.download_button('Export task tracker CSV',pd.DataFrame(tasks).to_csv(index=False).encode(),'tasks.csv','text/csv')
    else: st.info('No tasks yet. Add one above or create one from an analyst recommendation.')

elif nav=='AI Growth Analyst':
    st.subheader('AI Growth Analyst')
    st.caption('Ask a question. Explore the data. Decide what to do next.')
    import os
    configured_key=os.environ.get('OPENAI_API_KEY','')
    try:
        configured_key=configured_key or st.secrets.get('OPENAI_API_KEY','')
    except Exception:
        pass
    with st.expander('Settings',expanded=False):
        api_key=st.text_input('OpenAI API key',type='password',key='analyst_api_key',value=configured_key if not st.session_state.get('analyst_api_key') else st.session_state.get('analyst_api_key'))
        model=st.text_input('Model',value='gpt-4.1-mini',key='analyst_model')
        st.caption('An API key enables flexible, free-form analysis. It is used for this session only unless configured through environment variables or Streamlit secrets.')
    api_key=st.session_state.get('analyst_api_key') or configured_key
    st.markdown(('🟢 **AI connected**' if api_key else '🟠 **Offline analyst**')+'  ·  Ask questions in the chat below')

    suggestions=[
        'What is the partnership target gap?',
        'Why are sponsorships not converting?',
        'Compare campaigns',
        'Which deals should we follow up first?',
        'What is causing the biggest loss in our sponsorship funnel?',
        'Which sponsor segments have the highest potential?',
        'How much of our target is currently covered by the pipeline?',
        'What would happen if we increased the budget for warm introductions?',
        'Why did you prioritize this experiment?',
        'What should we change if the experiment fails?',
        'Based on the latest experiment results, what should we do next?'
    ]
    with st.container(key='analyst_suggestions'):
        for start in range(0,len(suggestions),4):
            cols=st.columns(4)
            for i,q in enumerate(suggestions[start:start+4]):
                if cols[i].button(q,key='analyst_suggestion_'+str(start+i)): st.session_state.question=q

    def analyst_context():
        # Compact, live context: latest entity snapshots, aggregates, and selected records.
        stage_value=latest.groupby('stage')[['proposed_value_inr','confirmed_value_inr']].sum().reset_index()
        qualtab=pd.DataFrame({'status':list(qual_counts.keys()),'count':list(qual_counts.values())})
        interaction_counts=interactions.event_type.value_counts().rename_axis('event_type').reset_index(name='count')
        opp_detail=latest[['brand_name','opportunity_name','stage','proposed_value_inr','confirmed_value_inr','owner_name','effective_at','opportunity_id']].sort_values('proposed_value_inr',ascending=False)
        qual_detail=latestq[['brand_name','qualification_status','reason','effective_at','brand_id']].sort_values('effective_at',ascending=False)
        recent_interactions=interactions[['occurred_at','brand_name','campaign_name','channel','event_type','outcome','summary','owner_id']].sort_values('occurred_at',ascending=False).head(80)
        campaign_detail=campaigns[['campaign_name','channel','objective','audience','owner_name']]
        return {
          'context_note':'Historical/fictional CampusFest 2025 data. Treat recorded values as observations, not causal proof. Confirmed value is not a cash-receipts ledger. Event records may repeat a brand. Latest snapshots are used for opportunity and qualification status.',
          'targets':{'qualified_brands_target':target_qualified,'confirmed_partnership_target':target_deals},
          'current_snapshot':{'brands':len(brands),'contacts':len(D['Sponsor contacts']),'qualified_brands':qcount,'qualification_status_counts':qual_counts,'opportunities_total_latest':len(latest),'open_opportunities':len(pipeline),'confirmed_partnerships':len(confirmed),'target_gap':gap,'confirmed_value_inr':int(confirmed_value),'open_pipeline_proposed_value_inr':int(open_value)},
          'latest_opportunity_stage_counts':stage_counts,
          'latest_value_by_stage':stage_value.to_dict(orient='records'),
          'campaign_summary':campaign_summary.to_dict(orient='records'),
          'campaign_definitions':campaign_detail.to_dict(orient='records'),
          'interaction_event_counts':interaction_counts.to_dict(orient='records'),
          'latest_opportunities':opp_detail.to_dict(orient='records'),
          'latest_qualification_records':qual_detail.to_dict(orient='records'),
          'recent_interactions_sample':recent_interactions.to_dict(orient='records'),
          'tables_available':list(D.keys())
        }

    def local_answer(q, prior):
        ql=q.lower(); tabs=[]; response=''
        # Specific, data-backed offline analyses for the dashboard's suggested prompts.
        if any(k in ql for k in ['what is this','what does this','explain this page','how does this work','what can i ask']):
            response=('This is the Sponsorship Growth Analyst. It analyzes the loaded sponsor, qualification, interaction, campaign and opportunity records. '
                     'It can report funnel and target gaps, compare campaign activity, rank open deals, inspect industry segments and explain the proposed experiments. '
                     'Offline answers are rule-based analyses; they do not establish causality or invent missing data.')
        elif 'experiment fails' in ql or ('change' in ql and 'experiment' in ql and 'fail' in ql):
            response=('If the selected experiment misses its decision threshold after its minimum sample, do not simply spend more. Diagnose which part of the approach is weak, change one variable, and run a revised test. '
                     'Warm introductions: reassess below 15% intro-to-meeting after 20 introductions—tighten who is asked and make the introduction ask easier. Inbound form: reassess below 10% qualified submissions after 100 visits—revise audience/landing-page message and form friction. Creator referrals: reassess below 10% qualified referrals after 20 referrals—change creator fit or briefing. Outbound: reassess below 5% positive response after 100 contacts—change segment or message. Revival: reassess below 5% re-engagement after 50 contacts—refresh the offer or contact timing. These thresholds are proposed rules, not observed results.')
            tabs.append(pd.DataFrame([{'Experiment':'Warm partner/alumni introductions','Reassess / change':'<15% intro-to-meeting after 20 introductions; revise ask and introducer fit'},{'Experiment':'Partner-interest form/inbound','Reassess / change':'<10% qualified submissions after 100 visits; revise audience/message/form'},{'Experiment':'Creator/community referrals','Reassess / change':'<10% qualified referrals after 20 referrals; revise creator/brief'},{'Experiment':'High-fit outbound','Reassess / change':'<5% positive responses after 100 contacts; revise segment/message'},{'Experiment':'Past conversation revival','Reassess / change':'<5% re-engagement after 50 contacts; revise offer/timing'}]))
        elif 'latest experiment' in ql or 'experiment result' in ql:
            records=read_experiments()
            if records:
                latest_records=pd.DataFrame(records).sort_values('recorded_at')
                response=('Based on the saved experiment records, review the recommendation for each test. Scale only if the scale threshold and minimum sample are met; change the approach in the intermediate band; stop/reassess only after the minimum sample. '
                          'The latest saved records are shown below; this is the recorded threshold recommendation, not a causal conclusion.')
                tabs.append(latest_records)
            else:
                response=('No experiment outcome has been recorded in Strategy Lab yet, so there is no observed result to base a next-step decision on. '
                          'The proposed next step is to start the highest-priority test—warm partner/alumni introductions—with the ₹10,000 test budget and collect at least 20 introductions before judging it. Its proposed decision rule is: scale at ≥30% intro-to-meeting, change at 15–29%, reassess below 15%.')
        elif 'sponsor segment' in ql or 'segments' in ql or 'highest potential' in ql:
            seg=brands[['brand_id','brand_name','industry']].merge(latestq[['brand_id','qualification_status']],on='brand_id',how='left')
            seg=seg.merge(latest[['brand_id','stage','proposed_value_inr']],on='brand_id',how='left')
            seg=seg.groupby('industry',dropna=False).agg(brands=('brand_id','nunique'),qualified=('qualification_status',lambda x:(x=='qualified').sum()),engaged=('qualification_status',lambda x:(x=='engaged').sum()),open_deals=('stage',lambda x:x.isin(['prospecting','contacted','proposal_sent','negotiating']).sum()),open_value_inr=('proposed_value_inr','sum')).reset_index().sort_values(['qualified','open_value_inr'],ascending=False)
            best=seg.head(3)
            response=('Sponsor-segment potential is ranked descriptively—not as a predictive conversion score—using qualified-brand count first, then open proposed deal value. The strongest current segments are shown first in the table. '
                      'Use these as the first segments to test targeted sponsorship packages and outreach; the dataset does not prove industry-level conversion rates or segment ROI.')
            tabs.append(seg)
        elif 'budget' in ql and ('warm' in ql or 'introduction' in ql):
            response=('Warm introductions have a proposed ₹10,000 test allocation, not a validated cost-per-partnership. A larger budget would only be justified after the first sample shows that the channel is producing meetings at an acceptable rate. '
                      'The test requires 20 introductions: scale consideration at ≥30% intro-to-meeting, revise at 15–29%, and reassess below 15%. If the scale threshold is met, increase spend in a controlled increment and compare the marginal results—not just the original sample. The dataset has no measured experiment costs or causal ROI, so it cannot forecast the outcome of a larger budget.')
            tabs.append(pd.DataFrame([{'Proposed test budget ₹':10000,'Minimum sample':20,'Scale consideration':'≥30% intro-to-meeting','Change approach':'15–29%','Reassess':'<15% after 20 introductions','What a larger budget means':'Scenario only; no verified incremental ROI'}]))
        elif 'priorit' in ql and 'experiment' in ql:
            # Compare observed historical outcomes by originating opportunity source;
            # keep these descriptive and do not present them as causal experiment results.
            source_map={'Warm partner/alumni introductions':'Warm Partner Introductions',
                        'Partner-interest form/inbound':'Partner Interest Form',
                        'Creator/community referrals':'Creator Network Referrals',
                        'High-fit outbound':'Brand Leader LinkedIn',
                        'Past conversation revival':'Past Conversation Revival'}
            source_rows=[]
            opp_source= D['Partner opportunities'][['opportunity_id','originating_campaign_name']].merge(latest[['opportunity_id','stage']],on='opportunity_id',how='left')
            for bet,source in source_map.items():
                sub=opp_source[opp_source.originating_campaign_name.eq(source)]
                n=len(sub); wins=int(sub.stage.eq('partner_confirmed').sum())
                source_rows.append({'Proposed bet':bet,'Historical opportunities':n,'Partner-confirmed':wins,
                                    'Observed snapshot ratio':(f'{wins}/{n} ({wins/n:.0%})' if n else 'n/a'),
                                    'Proposed test budget ₹':{'Warm partner/alumni introductions':10000,'Partner-interest form/inbound':15000,'Creator/community referrals':15000,'High-fit outbound':20000,'Past conversation revival':5000}[bet]})
            response=('The strategy ranks the five proposed tests by modeled signed value per budget—not by historical conversion ratio. In the current scenario, past-conversation revival and inbound form are modeled as the most efficient uses of budget, followed by outbound, warm introductions and creator referrals. These are scenario estimates, not forecasts or proven ROI. Historical source outcomes (shown in the table) are a separate, small observational snapshot and are used as context; they do not override the model ranking. The allocation will be revised after actual experiment results.')
            tabs.append(pd.DataFrame(source_rows))
            tabs.append(pd.DataFrame([{'Rank':1,'Bet':'Past conversation revival','Budget ₹':5000,'Reason':'Highest modeled signed value per budget in the current scenario'},
                                      {'Rank':2,'Bet':'Partner-interest form/inbound','Budget ₹':15000,'Reason':'Second-highest modeled signed value per budget'},
                                      {'Rank':3,'Bet':'High-fit outbound','Budget ₹':20000,'Reason':'Third in modeled value-per-budget comparison'},
                                      {'Rank':4,'Bet':'Warm partner/alumni introductions','Budget ₹':10000,'Reason':'Fourth in modeled value-per-budget comparison; historical source ratio remains a separate signal'},
                                      {'Rank':5,'Bet':'Creator/community referrals','Budget ₹':15000,'Reason':'Lowest modeled signed value per budget in the current scenario'}]))
        elif any(k in ql for k in ['campaign','channel','source','reply rate','response rate']):
            response='Campaign comparison uses recorded interaction events. Reply and meeting event counts may include repeat activity; they are not unique conversions or causal attribution. The campaign table below is ranked by meeting events then reply events.'
            tabs.append(campaign_summary.sort_values(['meeting_events','reply_events'],ascending=False))
        elif any(k in ql for k in ['follow','priorit','stalled','next action','next step','rank','deal list','contact']):
            r=pipeline.copy(); r['stage_rank']=r.stage.map({'proposal_sent':5,'negotiating':4,'contacted':3,'prospecting':2}).fillna(1); r=r.sort_values(['stage_rank','proposed_value_inr'],ascending=False)
            response='Follow-up ranking is a transparent heuristic: prioritize proposal/negotiation stages, then proposed value. It is not a predictive model.'
            tabs.append(r[['brand_name','opportunity_name','stage','proposed_value_inr','owner_name','effective_at']].head(15))
        elif any(k in ql for k in ['qualif','dormant','unqualified','brand status']):
            response=f'Latest qualification snapshot: {qual_counts}. There are {qcount} qualified brands against the target of {target_qualified}.'
            tabs.append(pd.DataFrame({'status':list(qual_counts.keys()),'count':list(qual_counts.values())}))
        elif 'target' in ql and ('covered by the pipeline' in ql or 'pipeline cover' in ql or 'coverage' in ql):
            target_cover=len(confirmed)+len(pipeline)
            cover_ratio=(target_cover/target_deals if target_deals else 0)
            open_gap_cover=(len(pipeline)/gap if gap else 0)
            response=(f'The partnership target is {target_deals}. There are {len(confirmed)} confirmed partnerships ({len(confirmed)/target_deals:.0%} of target) and {len(pipeline)} open opportunities. '
                      f'If every open opportunity were to close, the count would be {target_cover}, or {cover_ratio:.0%} of target; that is a raw count scenario, not a forecast. '
                      f'The current gap is {gap}. Open proposed pipeline value is ₹{open_value:,.0f}, but value cannot be converted into target coverage without stage-specific probabilities and verified deal values.')
            tabs.append(pd.DataFrame([{'Confirmed deals':len(confirmed),'Open opportunities':len(pipeline),'Target':target_deals,'Current confirmed coverage':f'{len(confirmed)/target_deals:.1%}' if target_deals else 'n/a','Raw confirmed + open vs target (not forecast)':f'{cover_ratio:.1%}','Open proposed value ₹':int(open_value)}]))
        elif any(k in ql for k in ['pipeline coverage','covered','coverage']):
            response=(f'Confirmed partnerships: {len(confirmed)} against a target of {target_deals}; open pipeline: {len(pipeline)} deals worth ₹{open_value:,.0f} proposed value. '
                      f'The target gap is {gap}. Open proposed value is not expected revenue and should not be treated as a coverage forecast without stage conversion assumptions.')
            tabs.append(pipeline.sort_values('proposed_value_inr',ascending=False)[['brand_name','opportunity_name','stage','proposed_value_inr','owner_name']])
        elif any(k in ql for k in ['pipeline','opportun','proposal','open value','stage value']):
            sv=latest.groupby('stage')[['proposed_value_inr','confirmed_value_inr']].sum().reset_index()
            response=f'{len(pipeline)} open opportunities, with ₹{open_value:,.0f} proposed value. Open excludes confirmed, lost and withdrawn stages.'
            tabs.extend([sv,pipeline.sort_values('proposed_value_inr',ascending=False)[['brand_name','opportunity_name','stage','proposed_value_inr','owner_name']].head(15)])
        elif any(k in ql for k in ['target','gap','confirmed','cash','goal']):
            response=f'{len(confirmed)} partner-confirmed deals vs target {target_deals}; gap is {gap}. Recorded confirmed value ₹{confirmed_value:,.0f} (not a cash-receipts measure). Qualified brands {qcount} vs target {target_qualified}.'
            tabs.append(confirmed[['brand_name','opportunity_name','proposed_value_inr','confirmed_value_inr','owner_name']].sort_values('confirmed_value_inr',ascending=False))
        elif 'biggest loss' in ql or ('loss' in ql and 'funnel' in ql):
            status_table=latestq.qualification_status.value_counts().rename_axis('Qualification status').reset_index(name='Brands')
            dormant=int(latestq.qualification_status.eq('dormant').sum()); lost=int(latest.stage.eq('lost').sum()); withdrawn=int(latest.stage.eq('withdrawn').sum())
            response=(f'The largest visible drop-off is the dormant qualification pool: {dormant} of {len(latestq)} brands are currently dormant, compared with {qcount} qualified and {int(latestq.qualification_status.eq("engaged").sum())} engaged. '
                      f'At the opportunity stage, {lost} deals are marked lost and {withdrawn} withdrawn in the latest snapshot. The dataset does not contain a complete stage-by-stage cohort conversion denominator, so this identifies the largest inactive pool—not a proven causal funnel-loss point. '
                      'The practical priority is to review dormant brands for fit and reactivation potential, while separately examining lost-deal reasons where recorded.')
            tabs.extend([status_table,latest.stage.value_counts().rename_axis('Latest opportunity stage').reset_index(name='Deals')])
        elif 'why are sponsorships not converting' in ql or ('not converting' in ql and 'sponsor' in ql):
            status_table=latest.stage.value_counts().rename_axis('Latest opportunity stage').reset_index(name='Deals')
            lost_rows=latest[latest.stage.eq('lost')][['brand_name','opportunity_name','proposed_value_inr','owner_name']]
            response=(f'The snapshot shows {len(pipeline)} open opportunities and {len(confirmed)} confirmed partnerships, with {int(latest.stage.eq("lost").sum())} lost and {int(latest.stage.eq("withdrawn").sum())} withdrawn. '
                      'This is not enough to claim a single cause of non-conversion: the source data lacks a complete time-based cohort funnel and consistent loss-reason coding. '
                      'The actionable diagnosis is to inspect deals stuck in contacted/proposal/negotiating stages and standardize loss reasons, then test whether follow-up, offer fit or sponsor timing is the issue. The stage table below is the observed snapshot.')
            tabs.extend([status_table,lost_rows])
        elif any(k in ql for k in ['bottleneck','problem','diagnos','why','growth','convert']):
            stage_table=latest.stage.value_counts().rename_axis('stage').reset_index(name='latest_opportunities')
            response=(f'Current snapshot: {qcount} qualified brands vs {target_qualified} target; {len(confirmed)} confirmed partnerships vs target {target_deals} (gap {gap}); '
                      f'{len(pipeline)} open opportunities with ₹{open_value:,.0f} proposed value. The stage distribution below can identify where deals accumulate, but this snapshot alone cannot establish why conversion is low.')
            tabs.extend([stage_table,latest.groupby('stage')[['proposed_value_inr','confirmed_value_inr']].sum().reset_index()])
        elif any(k in ql for k in ['interaction','outreach','activity','meeting','reply','respond']):
            ev=interactions.event_type.value_counts().rename_axis('event_type').reset_index(name='count')
            response=f'{len(interactions):,} interaction records across {interactions.brand_id.nunique()} brands. These are activity records, not deduplicated conversion counts.'
            tabs.extend([ev,campaign_summary])
        else:
            response=(f'Based on the current snapshot: {qcount} qualified brands vs target {target_qualified}; {len(confirmed)} confirmed partnerships vs target {target_deals} (gap {gap}); '
                      f'{len(pipeline)} open opportunities worth ₹{open_value:,.0f} proposed value. I can answer specifically about qualification, campaign activity, pipeline, follow-up ranking, industry breakdown or experiment decisions. '
                      'For questions requiring causal attribution or unrecorded costs, the dataset does not contain that evidence.')
        return response,tabs

    def model_answer(q, prior):
        import urllib.request
        context=analyst_context()
        messages=[{'role':'system','content':'You are the conversational analyst inside a sponsorship-growth dashboard. Answer unfamiliar, multi-step questions as well as follow-ups using the current supplied data context and chat history. Use calculations only from supplied records; if the context is insufficient, state exactly what is missing rather than guessing. Distinguish observations, interpretations and proposed actions. The data is historical/fictional CampusFest 2025; confirmed value is not cash collected; campaign attribution is observational. If asked to create/assign a task, propose its title, owner, priority, due date and notes but do not create it; wait for explicit confirmation. Keep responses clear, actionable and concise. Data context JSON: '+json.dumps(context,default=str)}]
        messages += [{'role':m['role'],'content':m['text']} for m in prior[-8:] if m['role'] in ['user','assistant']]
        messages.append({'role':'user','content':q})
        payload={'model':model,'messages':messages,'temperature':0.2}
        req=urllib.request.Request('https://api.openai.com/v1/chat/completions',data=json.dumps(payload).encode(),headers={'Authorization':'Bearer '+api_key,'Content-Type':'application/json'},method='POST')
        with urllib.request.urlopen(req,timeout=60) as res: result=json.loads(res.read().decode())
        return result['choices'][0]['message']['content']

    if 'chat' not in st.session_state: st.session_state.chat=[]
    if 'question' in st.session_state:
        q=st.session_state.pop('question'); st.session_state.chat.append({'role':'user','text':q})
        if api_key:
            try: response=model_answer(q,st.session_state.chat[:-1]); tabs=[]
            except Exception as ex: response='Connected analyst request failed ('+str(ex)+'). Offline fallback follows.'; response2,tabs=local_answer(q,st.session_state.chat[:-1]); response+='\n\n'+response2
        else: response,tabs=local_answer(q,st.session_state.chat[:-1])
        st.session_state.chat.append({'role':'assistant','text':response,'tables':tabs}); st.rerun()
    for m in st.session_state.chat:
        with st.chat_message(m['role']):
            st.markdown(m['text'])
            for tb in m.get('tables',[]): st.dataframe(tb,use_container_width=True,hide_index=True)
    q=st.chat_input('Ask anything about sponsorship growth, data, performance or next steps…')
    if q:
        prior=st.session_state.chat.copy(); st.session_state.chat.append({'role':'user','text':q})
        if api_key:
            try: response=model_answer(q,prior); tabs=[]
            except Exception as ex: response='Connected analyst request failed ('+str(ex)+'). Offline fallback follows.'; response2,tabs=local_answer(q,prior); response+='\n\n'+response2
        else: response,tabs=local_answer(q,prior)
        st.session_state.chat.append({'role':'assistant','text':response,'tables':tabs}); st.rerun()
    if st.session_state.chat:
        last_answer=st.session_state.chat[-1]['text'] if st.session_state.chat[-1]['role']=='assistant' else ''
        if last_answer and any(word in last_answer.lower() for word in ['create a task','task proposal','proposed task','assign this']):
            st.markdown('#### Convert an analyst recommendation into a task')
            with st.form('analyst_task'):
                tt=st.text_input('Task title'); oo=st.text_input('Owner'); dd=st.date_input('Due'); pp=st.selectbox('Priority',['High','Medium','Low']); nn=st.text_area('Notes / recommendation context'); confirm_task=st.form_submit_button('Confirm and create task')
            if confirm_task and tt.strip(): add_task(tt,oo,dd,pp,nn); st.success('Task created'); st.rerun()
    if st.button('Clear conversation'): st.session_state.chat=[]; st.rerun()

elif nav=='Strategy Lab':
    st.subheader('Strategy Lab | scenario model')
    a,b,c=st.columns(3); newqual=a.slider('Base qualified-brand target',min_value=qcount,max_value=max(150,qcount),value=min(max(80,qcount),max(150,qcount))); deals=b.slider('Base confirmed-deal target',min_value=len(confirmed),max_value=max(60,len(confirmed)),value=min(max(30,len(confirmed)),max(60,len(confirmed)))); avg=c.number_input('Average deal assumption (₹)',min_value=25000,max_value=500000,value=95000,step=5000)
    d,e,f=st.columns(3); stretchq=d.slider('Stretch qualified target',min_value=newqual,max_value=max(200,newqual),value=min(max(100,newqual),max(200,newqual))); stretchdeal=e.slider('Stretch confirmed deals',min_value=deals,max_value=max(60,deals),value=min(max(36,deals),max(60,deals))); stretchavg=f.number_input('Stretch average deal (₹)',min_value=25000,max_value=500000,value=105000,step=5000)
    baseval=deals*avg; stretchval=stretchdeal*stretchavg
    st.markdown('### Sponsor acquisition funnel assumptions')
    city=st.selectbox('Tier 1 city', ['Mumbai','Delhi NCR','Bengaluru','Hyderabad','Chennai','Pune','Kolkata'])
    author_name=st.text_input('Name for Slide 1')
    z1,z2,z3,z4=st.columns(4)
    prospects=z1.number_input('Prospects to target',min_value=50,max_value=2000,value=150,step=25)
    conversation_rate=z2.slider('Prospect → conversation',10,100,50,format='%d%%')/100
    proposal_rate=z3.slider('Conversation → proposal',10,100,70,format='%d%%')/100
    close_rate=z4.slider('Proposal → signed',10,100,57,format='%d%%')/100
    collection_rate=st.slider('Signed value collected before event (assumption)',10,100,85,format='%d%%')/100
    modeled_conversations=prospects*conversation_rate; modeled_proposals=modeled_conversations*proposal_rate; modeled_signed=modeled_proposals*close_rate
    modeled_signed_value=modeled_signed*avg; modeled_cash=modeled_signed_value*collection_rate
    f1,f2,f3,f4,f5=st.columns(5)
    f1.metric('Prospects',f'{prospects:,.0f}'); f2.metric('Conversations',f'{modeled_conversations:,.1f}'); f3.metric('Proposals',f'{modeled_proposals:,.1f}'); f4.metric('Signed deals',f'{modeled_signed:,.1f}'); f5.metric('Modeled cash',f'₹{modeled_cash/100000:.2f}L')
    st.caption('Funnel rates, average deal size and pre-event collection percentage are editable assumptions, not observed source outcomes. Cash is modeled as signed value × collection assumption.')
    x,y=st.columns(2); x.metric('Base recorded-value target',f'₹{baseval/100000:.2f}L'); y.metric('Stretch target',f'₹{stretchval/100000:.2f}L')
    st.write(f'Base close-rate assumption: **{deals/max(1,75):.1%}** if 75 opportunities are created (editable assumption implicit). Stretch: **{stretchdeal/max(1,90):.1%}** if 90 opportunities.')
    bets=pd.DataFrame([{'Rank':1,'Bet':'Warm partner/alumni introductions','Budget ₹':10000,'Test window':'2 weeks','Primary metric':'Intro → meeting rate','Scale threshold':'≥30%','Change':'15–29%','Stop/reassess':'<15% after 20 intros'}, {'Rank':2,'Bet':'Partner-interest form/inbound','Budget ₹':15000,'Test window':'2 weeks','Primary metric':'Submission qualification','Scale threshold':'≥20%','Change':'10–19%','Stop/reassess':'<10% after 100 visits'}, {'Rank':3,'Bet':'Creator/community referrals','Budget ₹':15000,'Test window':'2 weeks','Primary metric':'Referral qualification','Scale threshold':'≥25%','Change':'10–24%','Stop/reassess':'<10% after 20 referrals'}, {'Rank':4,'Bet':'High-fit outbound','Budget ₹':20000,'Test window':'3 weeks','Primary metric':'Positive response rate','Scale threshold':'≥10%','Change':'5–9%','Stop/reassess':'<5% after 100 contacts'}, {'Rank':5,'Bet':'Past conversation revival','Budget ₹':5000,'Test window':'1 week','Primary metric':'Re-engagement rate','Scale threshold':'≥15%','Change':'5–14%','Stop/reassess':'<5% after 50 contacts'}])
    st.markdown('### Prioritized bets and experiment thresholds'); st.dataframe(bets,use_container_width=True,hide_index=True)
    st.metric('Test budget',f'₹{int(bets["Budget ₹"].sum()):,}')
    st.markdown('### Experiment-to-funnel allocation model')
    st.caption('Planning estimates—not observations. Each bet is translated into assumed prospect/referral volume and funnel output for comparison.')
    bet_inputs=[('Warm partner/alumni introductions',20,30),('Partner-interest form/inbound',100,20),('Creator/community referrals',20,25),('High-fit outbound',100,10),('Past conversation revival',50,15)]
    model_rows=[]
    for i,(name,volume,rate) in enumerate(bet_inputs):
        cols=st.columns([2,1,1])
        cols[0].write(f'**{name}**')
        vol=cols[1].number_input('Test volume',min_value=1,max_value=2000,value=volume,key=f'betvol{i}')
        qualified_rate=cols[2].slider('Qualified %',min_value=0,max_value=100,value=rate,key=f'betrate{i}')/100
        budget=int(bets.iloc[i]['Budget ₹'])
        estimated_qualified=vol*qualified_rate
        assumed_proposal=estimated_qualified*proposal_rate
        assumed_signed=assumed_proposal*close_rate
        expected_value=assumed_signed*avg
        model_rows.append({'Bet':name,'Budget ₹':budget,'Test volume':vol,'Qualification assumption':qualified_rate,'Est. qualified':estimated_qualified,'Est. proposals':assumed_proposal,'Est. signed':assumed_signed,'Est. signed value ₹':expected_value,'Est. value per budget ₹':expected_value/max(1,budget)})
    bet_model=pd.DataFrame(model_rows)
    st.dataframe(bet_model.style.format({'Qualification assumption':'{:.0%}','Est. qualified':'{:.1f}','Est. proposals':'{:.1f}','Est. signed':'{:.2f}','Est. signed value ₹':'₹{:,.0f}','Est. value per budget ₹':'₹{:,.1f}'}),use_container_width=True,hide_index=True)
    total_est=bet_model['Est. signed value ₹'].sum(); total_budget=bet_model['Budget ₹'].sum()
    m1,m2,m3=st.columns(3); m1.metric('Test budget',f'₹{total_budget:,.0f}'); m2.metric('Modeled signed value',f'₹{total_est:,.0f}'); m3.metric('Modeled value / budget',f'{total_est/max(1,total_budget):.1f}x')
    st.caption('Scenario comparison, not ROI or a forecast. Uses the same assumed conversation→proposal and proposal→signed rates across bets; replace these assumptions with observed experiment results.')

    st.markdown('### Record experiment results')
    st.caption('Enter observed results after a test. The app compares the KPI against the selected test threshold and minimum sample size.')
    experiment_records=read_experiments()
    threshold_specs={
        'Warm partner/alumni introductions': {'scale':30,'change':15,'min_sample':20,'metric':'Intro → meeting rate'},
        'Partner-interest form/inbound': {'scale':20,'change':10,'min_sample':100,'metric':'Submission qualification'},
        'Creator/community referrals': {'scale':25,'change':10,'min_sample':20,'metric':'Referral qualification'},
        'High-fit outbound': {'scale':10,'change':5,'min_sample':100,'metric':'Positive response rate'},
        'Past conversation revival': {'scale':15,'change':5,'min_sample':50,'metric':'Re-engagement rate'},
    }
    with st.form('experiment_result_form'):
        eb=st.selectbox('Experiment',bets['Bet'].tolist())
        spec=threshold_specs[eb]
        ev=st.number_input('Sample size / volume',min_value=0,value=0,step=1)
        ek=st.number_input(f'Observed {spec["metric"]} (%)',min_value=0.0,max_value=100.0,value=0.0,step=0.5)
        espend=st.number_input('Actual spend (₹)',min_value=0,value=0,step=1000)
        enotes=st.text_area('Result / learning')
        er_submit=st.form_submit_button('Evaluate and save result')
    if er_submit:
        if ev < spec['min_sample']:
            auto_decision='Continue test — sample below minimum'
        elif ek >= spec['scale']:
            auto_decision='Scale'
        elif ek >= spec['change']:
            auto_decision='Change'
        else:
            auto_decision='Stop / reassess'
        experiment_records.append({'experiment':eb,'recorded_at':str(date.today()),'sample_size':int(ev),'minimum_sample_required':spec['min_sample'],'observed_primary_kpi_pct':float(ek),'scale_threshold_pct':spec['scale'],'change_threshold_pct':spec['change'],'actual_spend_inr':int(espend),'threshold_recommendation':auto_decision,'notes':enotes})
        save_experiments(experiment_records); st.success(f'Result saved. Threshold recommendation: {auto_decision}'); st.rerun()
    if experiment_records:
        st.dataframe(pd.DataFrame(experiment_records),use_container_width=True,hide_index=True)
        st.download_button('Export experiment results CSV',pd.DataFrame(experiment_records).to_csv(index=False).encode(),'experiment_results.csv','text/csv')
        if st.button('Clear experiment results',type='secondary'):
            save_experiments([]); st.rerun()
    else:
        st.info('No experiment outcomes recorded yet.')
    st.download_button('Download experiment-to-funnel model CSV',bet_model.to_csv(index=False).encode(),'experiment_funnel_model.csv','text/csv')
    st.markdown('### Proposed operating cadence'); st.write('Weekly: pipeline stage, owner, next action, age and value review. Every two weeks: budget reallocation based on experiment results. Scale only after minimum sample thresholds are met.')
    st.download_button('Download strategy assumptions CSV',bets.to_csv(index=False).encode(),'strategy_bets.csv','text/csv')
    scenario={'base':{'qualified':newqual,'opportunities_assumed':75,'confirmed_deals':deals,'avg_deal_inr':avg,'value_inr':baseval,'prospects':prospects,'conversation_rate':conversation_rate,'proposal_rate':proposal_rate,'close_rate':close_rate,'collection_rate':collection_rate,'modeled_cash_inr':modeled_cash,'city':city,'name':author_name},'stretch':{'qualified':stretchq,'opportunities_assumed':90,'confirmed_deals':stretchdeal,'avg_deal_inr':stretchavg,'value_inr':stretchval},'bets':bets.to_dict(orient='records')}
    st.download_button('Download strategy scenario JSON',json.dumps(scenario,indent=2).encode(),'strategy_scenario.json','application/json')
    st.markdown('### Generate the 3-slide strategy deck from these assumptions')
    st.caption('The deck uses the current data snapshot and the scenario controls above. Assumptions are labelled as proposals.')
    def make_deck():
        from pptx import Presentation
        from pptx.util import Inches, Pt
        from pptx.dml.color import RGBColor
        prs=Presentation(); prs.slide_width= Inches(13.333); prs.slide_height= Inches(7.5)
        bg=RGBColor(32,33,36); accent=RGBColor(255,118,87); white=RGBColor(240,240,242); muted=RGBColor(160,161,168)
        def setup(slide,title,subtitle=''):
            slide.background.fill.solid(); slide.background.fill.fore_color.rgb=bg
            box=slide.shapes.add_textbox(Inches(.65), Inches(.35), Inches(12), Inches(.6)); tf=box.text_frame; tf.text=title; p=tf.paragraphs[0]; p.font.size=Pt(28); p.font.bold=True; p.font.color.rgb=accent
            line=slide.shapes.add_shape(1, Inches(.65), Inches(1.08), Inches(12), Inches(.035)); line.fill.solid(); line.fill.fore_color.rgb=accent; line.line.fill.background()
            if subtitle:
                b=slide.shapes.add_textbox(Inches(.65), Inches(1.18), Inches(12), Inches(.45)); b.text_frame.text=subtitle; b.text_frame.paragraphs[0].font.size=Pt(12); b.text_frame.paragraphs[0].font.color.rgb=muted
        def bullets(slide,items,x=.8,y=1.65,w=11.8,h=5.3,size=20):
            box=slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)); tf=box.text_frame; tf.clear(); tf.word_wrap=True
            for i,item in enumerate(items):
                p=tf.paragraphs[0] if i==0 else tf.add_paragraph(); p.text=item; p.font.size=Pt(size); p.font.color.rgb=white; p.space_after=Pt(14)
        # Slide 1: data diagnosis
        slide=prs.slides.add_slide(prs.slide_layouts[6]); setup(slide,'SPONSORSHIP GROWTH | BASELINE','Latest recorded opportunity and qualification snapshots')
        bullets(slide,[f'{author_name or "Candidate"} | {city} | CampusFest sponsorship growth',f'{len(confirmed)} partner-confirmed deals vs revised target {target_deals} ({gap} remaining); {qcount} qualified brands vs target {target_qualified}.',f'Open pipeline: {len(pipeline)} opportunities worth ₹{open_value:,.0f} proposed value.',f'Funnel assumption: {prospects:,.0f} prospects → {modeled_conversations:,.1f} conversations → {modeled_proposals:,.1f} proposals → {modeled_signed:,.1f} signed deals.',f'Modeled signed value ₹{modeled_signed_value:,.0f}; estimated pre-event cash ₹{modeled_cash:,.0f} at {collection_rate:.0%} collection assumption.',f'Recorded confirmed value ₹{confirmed_value:,.0f} is not a verified cash receipt.'],size=18)
        # Slide 2: strategy and tests
        slide=prs.slides.add_slide(prs.slide_layouts[6]); setup(slide,'GROWTH PLAN | PRIORITIZED EXPERIMENTS','Proposed test plan; thresholds are hypotheses, not observed outcomes')
        # Prioritization: rank by estimated signed value per budget from the model above.
        ranked=bet_model.sort_values('Est. value per budget ₹',ascending=False)
        model_lookup={r['Bet']:r for r in bet_model.to_dict(orient='records')}
        rationale={
          'Warm partner/alumni introductions':'Trust transfer from existing relationships; low-cost and fast to validate.',
          'Partner-interest form/inbound':'Captures self-selected interest; depends on traffic and form quality.',
          'Creator/community referrals':'Access to relevant communities; attribution and referral volume risk.',
          'High-fit outbound':'Direct targeting/control; higher effort and response uncertainty.',
          'Past conversation revival':'Low-cost reactivation of known contacts; limited dormant pool.'}
        contribution={
          'Warm partner/alumni introductions':'meeting-led pipeline',
          'Partner-interest form/inbound':'inbound qualified pipeline',
          'Creator/community referrals':'referral-led qualified pipeline',
          'High-fit outbound':'targeted prospect pipeline',
          'Past conversation revival':'reactivated pipeline'}
        items=[]
        for r in ranked.to_dict(orient='records'):
            name=r['Bet']; items.append(f"{name} | ₹{int(r['Budget ₹']):,} | {r['Test volume']} volume | model: {r['Est. signed']:.2f} signed, ₹{r['Est. signed value ₹']:,.0f} signed value (assumption) | {rationale.get(name,'')}")
        bullets(slide,items,size=14)
        # Slide 3: threshold-driven adaptation and cash targets
        slide=prs.slides.add_slide(prs.slide_layouts[6]); setup(slide,'TARGETS | TEST, LEARN, ADAPT','Targets, decision thresholds and operating response')
        decision_lines=[]
        for r in bets.to_dict(orient='records'):
            decision_lines.append(f"{r['Bet']}: scale {r['Scale threshold']}; change {r['Change']}; stop/reassess {r['Stop/reassess']}")
        bullets(slide,[f'Base: {newqual} qualified brands, {deals} signed deals × ₹{avg:,.0f} = ₹{baseval:,.0f} signed value; modeled pre-event cash ₹{baseval*collection_rate:,.0f} ({collection_rate:.0%} assumed collection).',f'Stretch: {stretchq} qualified brands, {stretchdeal} deals × ₹{stretchavg:,.0f} = ₹{stretchval:,.0f}; modeled cash ₹{stretchval*collection_rate:,.0f}.',f'Five-test budget: ₹{int(bets["Budget ₹"].sum()):,}. Prioritize/allocate using modeled signed value per budget, then validate with observed results; estimates are not forecasts.',*decision_lines,'Action: below threshold after minimum sample—stop/reassess; in change range—modify channel/message; at scale threshold—expand cautiously. Review pipeline weekly and experiment outcomes every two weeks. Dashboard tracks actuals; AI Analyst diagnoses evidence, proposes next steps and converts confirmed decisions into tasks.'],size=13)
        out=io.BytesIO(); prs.save(out); return out.getvalue()
    try:
        deckbytes=make_deck()
        st.download_button('Download generated 3-slide PPTX',deckbytes,'Sponsorship_Growth_Strategy.pptx','application/vnd.openxmlformats-officedocument.presentationml.presentation',type='primary')
    except Exception as err:
        st.error(f'Deck generation unavailable: {err}')

elif nav=='Dataset explorer':
    st.subheader('Dataset explorer')
    sheet=st.selectbox('Select table',list(D.keys()))
    df=D[sheet]; st.write(f'{len(df):,} rows | {len(df.columns)} columns'); st.dataframe(df,use_container_width=True,hide_index=True)
    st.download_button('Download table CSV',df.to_csv(index=False).encode(),f'{sheet.lower().replace(" ","_")}.csv','text/csv')
