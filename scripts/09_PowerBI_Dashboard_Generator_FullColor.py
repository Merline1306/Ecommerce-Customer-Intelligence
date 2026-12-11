"""Generate an editable Power BI project from the e-commerce Excel workbook.
Python 3.9+ standard library only. No Excel/Power BI automation dependencies.
Run: python 08_PowerBI_Dashboard_Generator.py [workbook.xlsx]
Power BI Desktop is required to open, refresh and validate the generated project.
"""
from pathlib import Path
import argparse, json, zipfile, xml.etree.ElementTree as ET, uuid, sys

BASE = 'https://developer.microsoft.com/json-schemas/fabric/item/'
R = BASE + 'report/definition/'
NAME = 'Ecommerce_Customer_Intelligence'
# M type, Tabular type
TYPES = {'s': ('type text','string'), 'i': ('Int64.Type','int64'), 'n': ('type number','double'), 'd': ('type date','dateTime'), 'b': ('type logical','boolean')}

def spec(text):
    return dict(x.rsplit(':',1) for x in text.split('|'))

SOURCES = {
 'Fact_Transactions': ('tbl_Transactions', spec('transaction_id:s|customer_id:s|purchase_date:d|recognized_revenue:n|purchase_amount:n|country:s|device_type:s|spending_segment:s|traffic_source:s|traffic_medium:s|total_quantity:i|valid_purchase_amount:b')),
 'Fact_Products': ('tbl_Products', spec('transaction_id:s|customer_id:s|purchase_date:d|product_id:s|product_name:s|category:s|subcategory:s|brand:s|product_price:n|quantity:i|product_revenue:n|country:s|device_type:s|valid_quantity:b|valid_product_revenue:b')),
 'Fact_Sessions': ('tbl_Sessions', spec('customer_id:s|session_key:s|session_date:d|country:s|device_type:s|session_duration_seconds:n|page_views:i|product_views:i|cart_additions:i|checkout_count:i|converted:i|cart_abandoned:i|shopping_behaviour:s')),
 'Customer_Segments': ('tbl_Customers', spec('customer_id:s|recency:i|frequency:i|monetary:n|average_order_value:n|RFM_score:s|customer_segment:s|cluster_label:s|PCA1:n|PCA2:n|recommended_strategy:s')),
 'Customer_Retention': ('tbl_CustomerRetention', spec('cohort_month:s|Month 0:n|Month 1:n|Month 2:n')),
 'Conversion_Funnel': ('tbl_ConversionAnalysis', spec('stage:s|sessions:i|stage_conversion_pct:n|dropoff_pct:n')),
 'Statistical_Results': ('tbl_StatisticalAnalysis', spec('Test:s|Test Statistic:n|P Value:n|Adjusted P Value:n|Effect Size Type:s|Effect Size:n|Decision:s|Business Recommendation:s')),
 'Confidence_Intervals': ('tbl_ConfidenceIntervals', spec('Metric:s|Estimate:n|Lower 95% CI:n|Upper 95% CI:n')),
 'Business_Recommendations': ('tbl_BusinessRecommendations', spec('Analysis Area:s|Finding:s|Recommendation:s')),
}

MEASURES = {
 'Total Revenue': ('SUM(Fact_Transactions[recognized_revenue])','$#,0.00'),
 'Total Orders': ('DISTINCTCOUNT(Fact_Transactions[transaction_id])','#,0'),
 'Total Customers': ('DISTINCTCOUNT(Fact_Transactions[customer_id])','#,0'),
 'Average Order Value': ('DIVIDE([Total Revenue],COUNT(Fact_Transactions[recognized_revenue]))','$#,0.00'),
 'Total Units Sold': ('CALCULATE(SUM(Fact_Products[quantity]),Fact_Products[valid_quantity]=TRUE())','#,0'),
 'Total Sessions': ('DISTINCTCOUNT(Fact_Sessions[session_key])','#,0'),
 'Page Views': ('SUM(Fact_Sessions[page_views])','#,0'),
 'Product Views': ('SUM(Fact_Sessions[product_views])','#,0'),
 'Cart Additions': ('SUM(Fact_Sessions[cart_additions])','#,0'),
 'Checkout Events': ('SUM(Fact_Sessions[checkout_count])','#,0'),
 'Converted Sessions': ('CALCULATE([Total Sessions],Fact_Sessions[converted]=1)','#,0'),
 'Conversion Rate': ('DIVIDE([Converted Sessions],[Total Sessions])','0.00%'),
 'Repeat Customers': ('COUNTROWS(FILTER(VALUES(Fact_Transactions[customer_id]),CALCULATE(DISTINCTCOUNT(Fact_Transactions[transaction_id]))>1))','#,0'),
 'Repeat Purchase Rate': ('DIVIDE([Repeat Customers],[Total Customers])','0.00%'),
 'Cart Sessions': ('CALCULATE([Total Sessions],Fact_Sessions[cart_additions]>0)','#,0'),
 'Abandoned Cart Sessions': ('CALCULATE([Total Sessions],Fact_Sessions[cart_abandoned]=1)','#,0'),
 'Cart Abandonment Rate': ('DIVIDE([Abandoned Cart Sessions],[Cart Sessions])','0.00%'),
 'Average Session Duration': ('AVERAGE(Fact_Sessions[session_duration_seconds])','0.0'),
 'Product Revenue': ('CALCULATE(SUM(Fact_Products[product_revenue]),Fact_Products[valid_product_revenue]=TRUE())','$#,0.00'),
 'Previous Month Revenue': ('CALCULATE([Total Revenue],DATEADD(Dim_Date[Date],-1,MONTH))','$#,0.00'),
 'MoM Revenue Growth': ('VAR P=[Previous Month Revenue] RETURN IF(NOT ISBLANK(P),DIVIDE([Total Revenue]-P,P))','0.00%'),
 'Segmented Customers': ('DISTINCTCOUNT(Customer_Segments[customer_id])','#,0'),
 'Segment Revenue': ('SUM(Customer_Segments[monetary])','$#,0.00'),
 'Mean Recency': ('AVERAGE(Customer_Segments[recency])','0.0'),
 'Mean Frequency': ('AVERAGE(Customer_Segments[frequency])','0.00'),
 'Mean Monetary': ('AVERAGE(Customer_Segments[monetary])','$#,0.00'),
 'At Risk Customers': ('CALCULATE([Segmented Customers],Customer_Segments[customer_segment]="At Risk")','#,0'),
 'Funnel Sessions': ('SUM(Conversion_Funnel[sessions])','#,0'),
 'Cohort Retention M0': ('DIVIDE(MAX(Customer_Retention[Month 0]),100)','0.0%'),
 'Cohort Retention M1': ('DIVIDE(MAX(Customer_Retention[Month 1]),100)','0.0%'),
 'Cohort Retention M2': ('DIVIDE(MAX(Customer_Retention[Month 2]),100)','0.0%'),
 'Adjusted P Value Total': ('SUM(Statistical_Results[Adjusted P Value])','0.000E+00'),
 'Effect Size Total': ('SUM(Statistical_Results[Effect Size])','0.000'),
}

def mstr(x): return '"'+str(x).replace('"','""')+'"'
def write(path,obj):
    path.parent.mkdir(parents=True,exist_ok=True)
    path.write_text(json.dumps(obj,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
def schema(kind,ver): return R+kind+'/'+ver+'/schema.json'
def uid(): return uuid.uuid4().hex[:20]
def literal(x): return {'expr':{'Literal':{'Value':x}}}
def mcols(cols): return '{'+','.join(mstr(c) for c in cols)+'}'
def table_schema(path):
    out={}
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if n.startswith('xl/tables/') and n.endswith('.xml'):
                t=ET.fromstring(z.read(n))
                if 'name' in t.attrib:
                    out[t.attrib['name']]={c.attrib['name'] for c in t.findall('.//{*}tableColumn')}
    for name,(src,cols) in SOURCES.items():
        if src not in out: raise ValueError(f'Missing Excel table {src}')
        if set(cols)-out[src]: raise ValueError(f'{src} missing columns {set(cols)-out[src]}')
    print('Workbook validation passed: all nine required Excel tables and selected columns found.')

def imported_table(name, cols, expression):
    columns=[]
    for c,t in cols.items():
        d={'name':c,'dataType':TYPES[t][1],'sourceColumn':c,'summarizeBy':'none'}
        if t=='d': d['formatString']='yyyy-MM-dd'
        if c in ('recognized_revenue','purchase_amount','product_price','product_revenue','monetary','average_order_value'): d['formatString']='$#,0.00'
        if c in ('P Value','Adjusted P Value'): d['formatString']='0.000E+00'
        if c in ('stage_conversion_pct','dropoff_pct'): d['formatString']='0.00"%"'
        columns.append(d)
    return {'name':name,'columns':columns,'partitions':[{'name':name,'mode':'import','source':{'type':'m','expression':expression.splitlines()}}]}

def make_model(path):
    tables=[]
    for name,(src,cols) in SOURCES.items():
        pairs='{'+','.join('{'+mstr(c)+','+TYPES[t][0]+'}' for c,t in cols.items())+'}'
        m=f'let\n    Source = Excel.Workbook(File.Contents({mstr(path)}), null, true),\n    Raw = Source{{[Item={mstr(src)},Kind="Table"]}}[Data],\n    Selected = Table.SelectColumns(Raw, {mcols(cols)}),\n    Typed = Table.TransformColumnTypes(Selected, {pairs}, "en-US")'
        if name=='Conversion_Funnel':
            m+=',\n    Ordered = Table.AddIndexColumn(Typed, "stage_order", 0, 1, Int64.Type)\nin\n    Ordered'
            cols=dict(cols,stage_order='i')
        else: m+='\nin\n    Typed'
        tables.append(imported_table(name,cols,m))
    dates='''let
    Days = List.Dates(#date(2020,11,1), 92, #duration(1,0,0,0)),
    T = Table.FromList(Days, Splitter.SplitByNothing(), {"Date"}),
    D = Table.TransformColumnTypes(T, {{"Date",type date}}),
    YM = Table.AddColumn(D,"Year Month",each Date.ToText([Date],"yyyy-MM"),type text),
    Y = Table.AddColumn(YM,"Year",each Date.Year([Date]),Int64.Type),
    MN = Table.AddColumn(Y,"Month Number",each Date.Month([Date]),Int64.Type),
    WD = Table.AddColumn(MN,"Day Name",each Date.DayOfWeekName([Date],"en-US"),type text),
    WN = Table.AddColumn(WD,"Day Number",each Date.DayOfWeek([Date],Day.Monday)+1,Int64.Type)
in WN'''
    dt=imported_table('Dim_Date',spec('Date:d|Year Month:s|Year:i|Month Number:i|Day Name:s|Day Number:i'),dates)
    dt['dataCategory']='Time'; dt['columns'][0]['isKey']=True
    next(c for c in dt['columns'] if c['name']=='Day Name')['sortByColumn']='Day Number'
    tables.append(dt)
    facts=['Fact_Transactions','Fact_Products','Fact_Sessions']
    def unique_m(key):
        combined=', '.join(f'Table.SelectColumns({f}, {{{mstr(key)}}})' for f in facts)
        return f'let\n    Combined = Table.Combine({{{combined}}}),\n    DistinctRows = Table.Distinct(Table.SelectRows(Combined, each [{key}] <> null and [{key}] <> ""))'
    for name,key in [('Dim_Country','country'),('Dim_Device','device_type')]:
        tables.append(imported_table(name,{key:'s'},unique_m(key)+'\nin DistinctRows'))
    cm=unique_m('customer_id')+''',
    J = Table.NestedJoin(DistinctRows,{"customer_id"},Customer_Segments,{"customer_id"},"Seg",JoinKind.LeftOuter),
    E = Table.ExpandTableColumn(J,"Seg",{"customer_segment","cluster_label"},{"Customer Segment","Customer Cluster"}),
    F = Table.ReplaceValue(E,null,"Not Segmented",Replacer.ReplaceValue,{"Customer Segment","Customer Cluster"})
in F'''
    tables.append(imported_table('Dim_Customer',spec('customer_id:s|Customer Segment:s|Customer Cluster:s'),cm))
    mt=imported_table('Business_Measures',{'Placeholder':'s'},'let T = #table(type table [Placeholder=text], {{"KPIs"}}) in T')
    mt['columns'][0]['isHidden']=True
    mt['measures']=[{'name':n,'expression':e,'formatString':f} for n,(e,f) in MEASURES.items()]
    tables.append(mt)
    next(c for t in tables if t['name']=='Conversion_Funnel' for c in t['columns'] if c['name']=='stage')['sortByColumn']='stage_order'
    rel=[]
    for f in facts:
        for dim,k,dk in [('Dim_Date','session_date' if f=='Fact_Sessions' else 'purchase_date','Date'),('Dim_Customer','customer_id','customer_id'),('Dim_Country','country','country'),('Dim_Device','device_type','device_type')]:
            rel.append({'name':str(uuid.uuid4()),'fromTable':f,'fromColumn':k,'toTable':dim,'toColumn':dk,'crossFilteringBehavior':'oneDirection'})
    return {'name':NAME,'compatibilityLevel':1600,'model':{'culture':'en-US','sourceQueryCulture':'en-US','defaultPowerBIDataSourceVersion':'powerBI_V3','tables':tables,'relationships':rel,'annotations':[{'name':'__PBI_TimeIntelligenceEnabled','value':'0'}]}}

def C(t,c): return ('Column',t,c)
def M(n): return ('Measure','Business_Measures',n)
def field(ref):
    k,t,n=ref; return {k:{'Expression':{'SourceRef':{'Entity':t}},'Property':n}}
def projection(ref):
    return {'field':field(ref),'queryRef':ref[1]+'.'+ref[2],'nativeQueryRef':ref[2],'active':True}

class Report:
    def __init__(self,root,model):
        self.root=root; self.pages=[]; self.count=0
        self.columns={t['name']:{c['name'] for c in t['columns']} for t in model['model']['tables']}
    def page(self,title):
        self.page_id=uid(); self.pages.append(self.page_id); self.z=0
        self.dir=self.root/'pages'/self.page_id
        write(self.dir/'page.json',{'$schema':schema('page','2.0.0'),'name':self.page_id,'displayName':title,'displayOption':'FitToPage','height':1000,'width':1600})
    def visual(self,typ,title,rect,roles,sync=None,sort=None):
        for refs in roles.values():
            for k,t,c in refs:
                assert c in (MEASURES if k=='Measure' else self.columns[t]),(t,c)
        self.z+=1; self.count+=1; v=uid(); x,y,w,h=rect
        query={'queryState':{r:{'projections':[projection(f) for f in fs]} for r,fs in roles.items()}}
        if sort: query['sortDefinition']={'sort':[{'field':field(sort[0]),'direction':sort[1]}],'isDefaultSort':False}
        container={'title':[{'properties':{'show':literal('true'),'text':literal("'"+title.replace("'","''")+"'"),'fontSize':literal('14D'),'fontColor':{'solid':{'color':literal("'#102A43'")}}}}]}
        visual={'visualType':typ,'query':query,'visualContainerObjects':container,'drillFilterOtherVisuals':True}
        if sync: visual['syncGroup']={'groupName':sync,'fieldChanges':True,'filterChanges':True}
        write(self.dir/'visuals'/v/'visual.json',{'$schema':schema('visualContainer','2.0.0'),'name':v,'position':{'x':x,'y':y,'z':self.z*1000,'width':w,'height':h,'tabOrder':self.z*1000},'visual':visual})
    def slicers(self, customer=True):
        fs=[('Month',C('Dim_Date','Year Month')),('Country',C('Dim_Country','country')),('Device',C('Dim_Device','device_type'))]
        if customer: fs.append(('Historical customer segment',C('Dim_Customer','Customer Segment')))
        for i,(title,ref) in enumerate(fs): self.visual('slicer',title,(20+i*395,18,375,125),{'Values':[ref]},sync=title)
    def cards(self,names,y=160):
        w=(1560-(len(names)-1)*15)//len(names)
        for i,n in enumerate(names): self.visual('card',n,(20+i*(w+15),y,w,120),{'Values':[M(n)]})
    def chart(self,typ,title,rect,cat,measures,sort=None):
        self.visual(typ,title,rect,{'Category':[cat],'Y':[M(m) for m in measures]},sort=sort)
    def grid(self,title,rect,refs): self.visual('tableEx',title,rect,{'Values':refs})
    def build(self):
        # Dense, colorful-style layout with more visuals per page.
        self.page('01 Executive Overview - Full Dashboard'); self.slicers(); self.cards(['Total Revenue','Total Orders','Total Customers','Average Order Value','Conversion Rate','Repeat Purchase Rate'], y=145)
        self.chart('lineChart','Daily revenue trend',(20,260,620,250),C('Dim_Date','Date'),['Total Revenue'],(C('Dim_Date','Date'),'Ascending'))
        self.chart('donutChart','Revenue by device',(655,260,300,250),C('Dim_Device','device_type'),['Total Revenue'])
        self.chart('clusteredBarChart','Top countries by revenue',(970,260,610,250),C('Dim_Country','country'),['Total Revenue'],(M('Total Revenue'),'Descending'))
        self.chart('clusteredColumnChart','Monthly revenue',(20,530,500,210),C('Dim_Date','Year Month'),['Total Revenue'],(C('Dim_Date','Year Month'),'Ascending'))
        self.chart('clusteredBarChart','Revenue by spending segment',(535,530,420,210),C('Fact_Transactions','spending_segment'),['Total Revenue'],(M('Total Revenue'),'Descending'))
        self.chart('clusteredBarChart','Revenue by traffic source',(970,530,610,210),C('Fact_Transactions','traffic_source'),['Total Revenue'],(M('Total Revenue'),'Descending'))
        self.chart('clusteredBarChart','Category revenue',(20,755,760,225),C('Fact_Products','category'),['Product Revenue'],(M('Product Revenue'),'Descending'))
        self.grid('Monthly performance',(795,755,785,225),[C('Dim_Date','Year Month'),M('Total Revenue'),M('Total Orders'),M('Average Order Value'),M('MoM Revenue Growth')])

        self.page('02 Product Intelligence - Packed View'); self.slicers(); self.cards(['Product Revenue','Total Units Sold','Average Order Value'], y=145)
        self.chart('clusteredBarChart','Category revenue',(20,260,500,240),C('Fact_Products','category'),['Product Revenue'],(M('Product Revenue'),'Descending'))
        self.chart('clusteredBarChart','Category units sold',(535,260,500,240),C('Fact_Products','category'),['Total Units Sold'],(M('Total Units Sold'),'Descending'))
        self.chart('donutChart','Revenue by brand',(1050,260,530,240),C('Fact_Products','brand'),['Product Revenue'])
        self.chart('clusteredBarChart','Subcategory revenue',(20,520,760,220),C('Fact_Products','subcategory'),['Product Revenue'],(M('Product Revenue'),'Descending'))
        self.chart('clusteredBarChart','Revenue by product device',(795,520,785,220),C('Dim_Device','device_type'),['Product Revenue'])
        self.visual('tableEx','Top products by revenue',(20,760,780,220),{'Values':[C('Fact_Products','product_name'),C('Fact_Products','category'),C('Fact_Products','brand'),M('Product Revenue')]},sort=(M('Product Revenue'),'Descending'))
        self.visual('tableEx','Top products by units',(815,760,765,220),{'Values':[C('Fact_Products','product_name'),C('Fact_Products','subcategory'),M('Total Units Sold')]},sort=(M('Total Units Sold'),'Descending'))

        self.page('03 Customer Intelligence - Full Snapshot')
        self.visual('slicer','RFM segment',(20,18,360,110),{'Values':[C('Customer_Segments','customer_segment')]})
        self.visual('slicer','K-means cluster',(395,18,360,110),{'Values':[C('Customer_Segments','cluster_label')]})
        self.visual('slicer','Recommended strategy',(770,18,420,110),{'Values':[C('Customer_Segments','recommended_strategy')]})
        self.cards(['Segmented Customers','Segment Revenue','Mean Recency','Mean Frequency','Mean Monetary','At Risk Customers'], y=140)
        self.chart('clusteredColumnChart','Customer count by RFM segment',(20,255,510,230),C('Customer_Segments','customer_segment'),['Segmented Customers'])
        self.chart('clusteredBarChart','Revenue by RFM segment',(545,255,500,230),C('Customer_Segments','customer_segment'),['Segment Revenue'],(M('Segment Revenue'),'Descending'))
        self.chart('donutChart','Customers by cluster',(1060,255,520,230),C('Customer_Segments','cluster_label'),['Segmented Customers'])
        self.chart('clusteredBarChart','Average monetary by cluster',(20,500,510,220),C('Customer_Segments','cluster_label'),['Mean Monetary'],(M('Mean Monetary'),'Descending'))
        self.chart('clusteredBarChart','Average recency by cluster',(545,500,500,220),C('Customer_Segments','cluster_label'),['Mean Recency'],(M('Mean Recency'),'Descending'))
        self.chart('clusteredBarChart','Average frequency by cluster',(1060,500,520,220),C('Customer_Segments','cluster_label'),['Mean Frequency'],(M('Mean Frequency'),'Descending'))
        self.grid('Segment strategy guide',(20,735,760,245),[C('Customer_Segments','customer_segment'),C('Customer_Segments','recommended_strategy')])
        self.grid('Cluster profile snapshot',(795,735,785,245),[C('Customer_Segments','cluster_label'),M('Segmented Customers'),M('Mean Recency'),M('Mean Frequency'),M('Mean Monetary'),M('Segment Revenue')])

        self.page('04 Retention and Customer Behavior'); self.slicers(); self.cards(['Total Customers','Repeat Customers','Repeat Purchase Rate','Average Order Value'], y=145)
        self.chart('lineChart','Repeat purchase rate by month',(20,260,500,220),C('Dim_Date','Year Month'),['Repeat Purchase Rate'],(C('Dim_Date','Year Month'),'Ascending'))
        self.chart('clusteredColumnChart','Repeat customers by device',(535,260,500,220),C('Dim_Device','device_type'),['Repeat Customers'])
        self.chart('clusteredBarChart','Customers by country',(1050,260,530,220),C('Dim_Country','country'),['Total Customers'],(M('Total Customers'),'Descending'))
        self.chart('clusteredBarChart','Revenue by customer segment',(20,495,760,220),C('Dim_Customer','Customer Segment'),['Total Revenue'],(M('Total Revenue'),'Descending'))
        self.chart('donutChart','Customers by segment',(795,495,365,220),C('Dim_Customer','Customer Segment'),['Total Customers'])
        self.chart('donutChart','Repeat vs non-repeat customer view',(1175,495,405,220),C('Dim_Device','device_type'),['Repeat Customers'])
        self.grid('Cohort retention - historical snapshot',(20,730,1560,250),[C('Customer_Retention','cohort_month'),M('Cohort Retention M0'),M('Cohort Retention M1'),M('Cohort Retention M2')])

        self.page('05 Conversion and Sessions'); self.slicers(); self.cards(['Total Sessions','Converted Sessions','Conversion Rate','Cart Abandonment Rate','Average Session Duration'], y=145)
        self.chart('clusteredColumnChart','Sessions by device',(20,260,370,220),C('Dim_Device','device_type'),['Total Sessions'])
        self.chart('clusteredColumnChart','Converted sessions by device',(405,260,370,220),C('Dim_Device','device_type'),['Converted Sessions'])
        self.chart('clusteredColumnChart','Device conversion rate',(790,260,370,220),C('Dim_Device','device_type'),['Conversion Rate'])
        self.chart('clusteredBarChart','Cart abandonment by device',(1175,260,405,220),C('Dim_Device','device_type'),['Cart Abandonment Rate'])
        self.chart('clusteredBarChart','Sessions by shopping behaviour',(20,495,500,220),C('Fact_Sessions','shopping_behaviour'),['Total Sessions'],(M('Total Sessions'),'Descending'))
        self.chart('clusteredColumnChart','Page views by device',(535,495,500,220),C('Dim_Device','device_type'),['Page Views'])
        self.chart('clusteredColumnChart','Product views by device',(1050,495,530,220),C('Dim_Device','device_type'),['Product Views'])
        self.chart('funnel','Ordered shopping funnel - fixed snapshot',(20,730,760,250),C('Conversion_Funnel','stage'),['Funnel Sessions'],(C('Conversion_Funnel','stage'),'Ascending'))
        self.grid('Funnel stage detail',(795,730,785,250),[C('Conversion_Funnel','stage'),C('Conversion_Funnel','sessions'),C('Conversion_Funnel','stage_conversion_pct'),C('Conversion_Funnel','dropoff_pct')])

        self.page('06 Statistical and Business Insights')
        self.grid('Exploratory hypothesis tests - Holm adjusted',(20,20,1560,280),[C('Statistical_Results',c) for c in ['Test','P Value','Adjusted P Value','Effect Size Type','Effect Size','Decision']])
        self.grid('95% bootstrap confidence intervals',(20,320,760,220),[C('Confidence_Intervals',c) for c in ['Metric','Estimate','Lower 95% CI','Upper 95% CI']])
        self.grid('Business recommendations',(795,320,785,220),[C('Business_Recommendations',c) for c in ['Analysis Area','Finding','Recommendation']])
        self.chart('clusteredBarChart','Adjusted p-values by test',(20,560,760,200),C('Statistical_Results','Test'),['Adjusted P Value Total'],(M('Adjusted P Value Total'),'Ascending'))
        self.chart('clusteredBarChart','Effect sizes by test',(795,560,785,200),C('Statistical_Results','Test'),['Effect Size Total'],(M('Effect Size Total'),'Descending'))
        self.grid('Confidence interval table - quick review',(20,775,1560,205),[C('Confidence_Intervals',c) for c in ['Metric','Estimate','Lower 95% CI','Upper 95% CI']])

        write(self.root/'pages'/'pages.json',{'$schema':schema('pagesMetadata','1.0.0'),'pageOrder':self.pages,'activePageName':self.pages[0]})
        write(self.root/'version.json',{'$schema':schema('versionMetadata','1.0.0'),'version':'2.0.0'})
        write(self.root/'report.json',{'$schema':schema('report','3.1.0'),'themeCollection':{'baseTheme':{'name':'CY25SU12','reportVersionAtImport':{'visual':'2.5.0','report':'3.1.0','page':'2.3.0'},'type':'SharedResources'}},'resourcePackages':[{'name':'SharedResources','type':'SharedResources','items':[{'name':'CY25SU12','path':'BaseThemes/CY25SU12.json','type':'BaseTheme'}]}],'settings':{'defaultFilterActionIsDataFilter':True}})

def main():
    p=argparse.ArgumentParser(description=__doc__); p.add_argument('workbook',nargs='?',type=Path); p.add_argument('--output',type=Path); args=p.parse_args()
    here=Path(__file__).resolve().parent
    if args.workbook: workbook=args.workbook.expanduser().resolve()
    else:
        names=['Ecommerce_Customer_Intelligence_Interactive_Repaired.xlsx','Ecommerce_Customer_Intelligence_Interactive.xlsx','Ecommerce_Customer_Intelligence.xlsx']
        workbook=next((here/n for n in names if (here/n).is_file()),None)
        if workbook is None: p.error('Place the Excel workbook next to this script or specify its path.')
    table_schema(workbook)
    output=(args.output or here/'PowerBI').resolve()
    if output.exists() and any(output.iterdir()):
        p.error(f'{output} is not empty. Choose --output PowerBI_v2 to avoid overwriting existing work.')
    report=output/(NAME+'.Report'); sm=output/(NAME+'.SemanticModel')
    model=make_model(workbook)
    write(sm/'definition.pbism',{'$schema':BASE+'semanticModel/definitionProperties/1.0.0/schema.json','version':'1.0','settings':{}})
    write(sm/'model.bim',model)
    write(report/'definition.pbir',{'$schema':BASE+'report/definitionProperties/2.0.0/schema.json','version':'4.0','datasetReference':{'byPath':{'path':'../'+sm.name}}})
    r=Report(report/'definition',model); r.build()
    write(output/(NAME+'.pbip'),{'$schema':'https://developer.microsoft.com/json-schemas/fabric/pbip/pbipProperties/1.0.0/schema.json','version':'1.0','artifacts':[{'report':{'path':report.name}}],'settings':{'enableAutoRecovery':True}})
    (output/'.gitignore').write_text('**/.pbi/localSettings.json\n**/.pbi/cache.abf\n',encoding='utf-8')
    (output/'README.txt').write_text('Open the .pbip in current Power BI Desktop, refresh, approve local file access if prompted, validate KPIs against Excel, and Save As PBIX.\nHistorical dataset: November 2020 to January 2021, not live.\nRFM, cohorts, funnel and statistical results are fixed snapshots; shared slicers affect fact measures only.\nSource Excel workbook: '+str(workbook)+'\nIf moving the source workbook, rerun generator with its new path in a new output folder.\n',encoding='utf-8')
    print(f'Created {len(model["model"]["tables"])} tables, {len(model["model"]["relationships"])} relationships, {len(MEASURES)} measures, {len(r.pages)} pages and {r.count} visuals.')
    print('Open:',output/(NAME+'.pbip'))
    print('Generation complete. Desktop refresh and visual validation are still required.')
if __name__=='__main__':
    main()
