import os, json
import numpy as np, pandas as pd
import matplotlib.pyplot as plt
from scipy import stats
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION

BASE=os.path.dirname(os.path.abspath(__file__))
DATA=os.path.join(BASE,'hr_cleaned_dataset.csv')
OUT=os.path.join(BASE,'outputs'); os.makedirs(OUT,exist_ok=True)
df=pd.read_csv(DATA)
# Ensure numeric types and parse dates for reproducibility
num=['age','tenure_months','annual_salary_inr','performance_rating','employee_satisfaction','attendance_pct']
for c in num: df[c]=pd.to_numeric(df[c],errors='coerce')
df['hire_date']=pd.to_datetime(df['hire_date'],errors='coerce')

# Descriptive summaries
vars_=['age','tenure_months','annual_salary_inr','performance_rating','employee_satisfaction','attendance_pct']
desc=df[vars_].agg(['count','mean','median','std','var','min','max']).T
q=df[vars_].quantile([.25,.75]).T.rename(columns={.25:'Q1',.75:'Q3'})
desc=desc.join(q); desc['IQR']=desc['Q3']-desc['Q1']

depart=df.groupby('department').agg(employee_count=('employee_id','count'),avg_performance=('performance_rating','mean'),avg_satisfaction=('employee_satisfaction','mean'),avg_attendance=('attendance_pct','mean'),avg_salary=('annual_salary_inr','mean'),avg_tenure_months=('tenure_months','mean')).reset_index()
status=df['employment_status'].value_counts().rename_axis('employment_status').reset_index(name='count')

corr=df[['performance_rating','employee_satisfaction','attendance_pct','tenure_months','annual_salary_inr','age']].corr(method='pearson')
# Pearson tests against performance
cor_tests=[]
for x in ['employee_satisfaction','attendance_pct','tenure_months','annual_salary_inr','age']:
    r,p=stats.pearsonr(df['performance_rating'],df[x])
    cor_tests.append({'variable':'performance_rating vs '+x,'pearson_r':r,'p_value':p,'n':len(df)})
cor_tests=pd.DataFrame(cor_tests)
# Welch t-test: performance by overtime status
no=df.loc[df.overtime.str.strip().str.lower()=='no','performance_rating'].dropna()
yes=df.loc[df.overtime.str.strip().str.lower()=='yes','performance_rating'].dropna()
t_stat,t_p=stats.ttest_ind(no,yes,equal_var=False)
# One-way ANOVA performance across departments
groups=[g['performance_rating'].dropna().values for _,g in df.groupby('department')]
f_stat,f_p=stats.f_oneway(*groups)
# Chi-square association between employment status and overtime
ct=pd.crosstab(df['employment_status'],df['overtime'])
chi2,chi_p,chi_dof,chi_exp=stats.chi2_contingency(ct)
# Outlier fences for numerical variables
out=[]
for c in vars_:
    q1,q3=df[c].quantile([.25,.75]); iqr=q3-q1
    lo,hi=q1-1.5*iqr,q3+1.5*iqr
    n=int(((df[c]<lo)|(df[c]>hi)).sum())
    out.append({'variable':c,'lower_fence':lo,'upper_fence':hi,'potential_outliers':n})
out=pd.DataFrame(out)

# Charts
plt.figure(figsize=(8,5)); plt.hist(df['performance_rating'],bins=12,edgecolor='black'); plt.title('Distribution of Employee Performance Ratings'); plt.xlabel('Performance rating (1–5)'); plt.ylabel('Number of employees'); plt.tight_layout(); plt.savefig(os.path.join(OUT,'performance_histogram.png'),dpi=160); plt.close()
plt.figure(figsize=(8,5)); plt.boxplot([df.loc[df.overtime=='No','performance_rating'],df.loc[df.overtime=='Yes','performance_rating']],tick_labels=['No overtime','Overtime']); plt.title('Performance Rating by Overtime Status'); plt.ylabel('Performance rating'); plt.tight_layout(); plt.savefig(os.path.join(OUT,'performance_overtime_boxplot.png'),dpi=160); plt.close()
plt.figure(figsize=(8,5)); plt.scatter(df['employee_satisfaction'],df['performance_rating'],alpha=.6); z=np.polyfit(df['employee_satisfaction'],df['performance_rating'],1); xx=np.linspace(df.employee_satisfaction.min(),df.employee_satisfaction.max(),100); plt.plot(xx,np.poly1d(z)(xx)); plt.title('Employee Satisfaction vs Performance'); plt.xlabel('Satisfaction score (1–5)'); plt.ylabel('Performance rating (1–5)'); plt.tight_layout(); plt.savefig(os.path.join(OUT,'satisfaction_performance_scatter.png'),dpi=160); plt.close()
plt.figure(figsize=(9,5)); dep=depart.sort_values('avg_performance'); plt.bar(dep.department,dep.avg_performance); plt.title('Average Performance Rating by Department'); plt.xlabel('Department'); plt.ylabel('Average performance rating'); plt.xticks(rotation=25,ha='right'); plt.tight_layout(); plt.savefig(os.path.join(OUT,'department_performance.png'),dpi=160); plt.close()

# Excel export with detailed output tabs
xlsx=os.path.join(BASE,'HR_Statistical_Analysis_Outputs.xlsx')
with pd.ExcelWriter(xlsx,engine='openpyxl') as w:
    df.to_excel(w,index=False,sheet_name='Analyzed_Data')
    desc.to_excel(w,sheet_name='Descriptive_Statistics')
    depart.to_excel(w,index=False,sheet_name='Department_Summary')
    corr.to_excel(w,sheet_name='Correlation_Matrix')
    cor_tests.to_excel(w,index=False,sheet_name='Correlation_Tests')
    pd.DataFrame([{'test':'Welch independent samples t-test: performance by overtime','statistic':t_stat,'p_value':t_p,'group_no_n':len(no),'group_yes_n':len(yes),'group_no_mean':no.mean(),'group_yes_mean':yes.mean()}, {'test':'One-way ANOVA: performance across departments','statistic':f_stat,'p_value':f_p,'group_no_n':np.nan,'group_yes_n':np.nan,'group_no_mean':np.nan,'group_yes_mean':np.nan}, {'test':'Chi-square: employment status x overtime','statistic':chi2,'p_value':chi_p,'group_no_n':np.nan,'group_yes_n':np.nan,'group_no_mean':np.nan,'group_yes_mean':np.nan}]).to_excel(w,index=False,sheet_name='Inferential_Tests')
    ct.to_excel(w,sheet_name='Status_Overtime_Crosstab')
    out.to_excel(w,index=False,sheet_name='Outlier_Screening')
    status.to_excel(w,index=False,sheet_name='Employment_Status')

# Build Word report
doc=Document(); sec=doc.sections[0]; sec.top_margin=Inches(.65); sec.bottom_margin=Inches(.65)
styles=doc.styles; styles['Normal'].font.name='Arial'; styles['Normal'].font.size=Pt(10)
for s in ['Title','Heading 1','Heading 2']:
    styles[s].font.name='Arial'
p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
r=p.add_run('HR DATA STATISTICAL ANALYSIS REPORT'); r.bold=True; r.font.size=Pt(20)
p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.add_run('Week 3 Project | Descriptive and Inferential Statistics').italic=True
p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.add_run('Dataset: Simulated HR employee dataset | Final sample: 300 records')

def heading(t,l=1): doc.add_heading(t,level=l)
def para(t): doc.add_paragraph(t)
def add_table(data, maxrows=30):
    data=data.head(maxrows)
    tab=doc.add_table(rows=1, cols=len(data.columns)); tab.style='Light Shading Accent 1'
    for j,c in enumerate(data.columns): tab.rows[0].cells[j].text=str(c)
    for _,row in data.iterrows():
        cells=tab.add_row().cells
        for j,v in enumerate(row):
            if isinstance(v,(float,np.floating)): cells[j].text=f'{v:,.3f}'
            else: cells[j].text=str(v)
    return tab

heading('1. Executive Summary')
para(f'This report analyzes {len(df)} synthetic employee records to identify patterns in performance, satisfaction, attendance, tenure and compensation. The average performance rating is {df.performance_rating.mean():.2f}/5, average satisfaction is {df.employee_satisfaction.mean():.2f}/5, and average attendance is {df.attendance_pct.mean():.2f}%. Pearson correlation tests, a Welch independent-samples t-test, one-way ANOVA and a chi-square test were used to explore relationships and group differences. The dataset is simulated for learning purposes; findings should not be treated as evidence about a real organization or used for actual employment decisions.')
heading('2. Objectives and Questions')
for x in ['Describe central tendency, spread and distribution of key HR measures.','Compare average performance and workforce indicators across departments.','Test whether performance is associated with satisfaction, attendance, tenure, salary and age.','Test whether performance differs by overtime status and department.','Translate statistical findings into practical, cautious HR recommendations.']: doc.add_paragraph(x,style='List Bullet')
heading('3. Dataset and Preparation')
para('The analysis uses the Week 1 cleaned file hr_cleaned_dataset.csv. It contains 300 unique employee records and 13 columns: employee ID, department, job title, job level, age, tenure in months, hire date, annual salary in INR, performance rating, employee satisfaction, attendance percentage, overtime and employment status. Week 1 documented 313 raw records reduced to 300 cleaned records after duplicate handling, standardization, type conversion, range validation and missing-value treatment. The Week 1 report records zero missing values in the cleaned dataset. This dataset is synthetic, not real employee data.')
para('Before analysis, numeric columns were explicitly converted to numeric types and hire_date was parsed as a date. The analysis retained the existing cleaned values and did not re-impute or alter employee measures. Each statistical test used available valid observations; the main dataset has 300 rows.')
heading('4. Methodology and Rationale')
for x in ['Descriptive statistics: mean and median describe typical values; standard deviation, variance, quartiles and interquartile range describe variability and spread.','Histograms and box plots show distribution, skew and potential extreme values; scatter plots help inspect linear relationships.','Pearson correlation measures direction and strength of linear association between continuous/numeric measures. It does not establish causation.','Welch independent-samples t-test compares mean performance for overtime and non-overtime groups without assuming equal variances.','One-way ANOVA compares mean performance across departments. A significant result would indicate that at least one department mean differs; post-hoc testing would then be needed to identify which groups differ.','Chi-square test of independence checks whether overtime category and employment status are associated. Expected cell counts should be checked when interpreting this test.','Potential outliers are screened using the 1.5 × IQR rule. A flagged value is not automatically an error and should be reviewed in context.']: doc.add_paragraph(x,style='List Bullet')
heading('5. Descriptive Statistical Results')
show=desc.reset_index().rename(columns={'index':'measure'})[['measure','count','mean','median','std','min','Q1','Q3','max','IQR']]
add_table(show)
para(f'Key averages: performance {df.performance_rating.mean():.2f}/5; satisfaction {df.employee_satisfaction.mean():.2f}/5; attendance {df.attendance_pct.mean():.2f}%; tenure {df.tenure_months.mean():.1f} months; annual salary ₹{df.annual_salary_inr.mean():,.0f}. The median annual salary is ₹{df.annual_salary_inr.median():,.0f}. The mean and median are both reported because a difference between them can indicate skew or the influence of extreme observations.')
heading('6. Visual Analysis')
for title,img,txt in [
('6.1 Performance rating distribution','performance_histogram.png','The histogram displays the frequency of performance scores. The ratings are concentrated around the mid-to-upper portion of the 1–5 scale; the mean and median are shown in the descriptive table.'),
('6.2 Performance by overtime status','performance_overtime_boxplot.png','The box plot compares medians, interquartile ranges and potential outliers between employees recorded as working overtime and those not recorded as working overtime.'),
('6.3 Satisfaction and performance','satisfaction_performance_scatter.png','The scatter plot examines whether higher satisfaction scores tend to accompany higher performance ratings. The fitted line summarizes the direction of the linear trend, while the correlation test quantifies its strength.'),
('6.4 Department comparison','department_performance.png','The bar chart compares average performance across departments. Department averages should be interpreted alongside department sample sizes.')]:
    heading(title,2); doc.add_picture(os.path.join(OUT,img),width=Inches(6.2)); para(txt)
heading('7. Department-Level Summary')
add_table(depart.round(2))
heading('8. Inferential Statistical Tests')
heading('8.1 Pearson correlation with performance',2)
add_table(cor_tests)
for _,r in cor_tests.iterrows():
    strength='weak' if abs(r.pearson_r)<.3 else ('moderate' if abs(r.pearson_r)<.5 else 'strong')
    direction='positive' if r.pearson_r>0 else 'negative'
    sig='statistically significant' if r.p_value<.05 else 'not statistically significant'
    para(f"{r['variable']}: r = {r.pearson_r:.3f}, p = {r.p_value:.4f}. This is a {strength} {direction} linear association and is {sig} at the 5% level.")
heading('8.2 Welch t-test: performance and overtime',2)
para(f'Employees without overtime: n={len(no)}, mean performance={no.mean():.3f}; employees with overtime: n={len(yes)}, mean performance={yes.mean():.3f}. Welch t={t_stat:.3f}, p={t_p:.4f}. '+('The difference is statistically significant at α=0.05.' if t_p<.05 else 'The difference is not statistically significant at α=0.05.'))
heading('8.3 One-way ANOVA: performance across departments',2)
para(f'F={f_stat:.3f}, p={f_p:.4f}, with {df.department.nunique()} department groups. '+('At least one department mean differs statistically at α=0.05; a post-hoc test is required to locate the difference.' if f_p<.05 else 'The test does not provide sufficient evidence of a difference in mean performance across departments at α=0.05.'))
heading('8.4 Chi-square: employment status and overtime',2)
para('Contingency table:'); add_table(ct.reset_index())
para(f'χ²={chi2:.3f}, degrees of freedom={chi_dof}, p={chi_p:.4f}. '+('There is evidence of an association between employment status and overtime category at α=0.05.' if chi_p<.05 else 'There is not sufficient evidence of an association between employment status and overtime category at α=0.05.'))
heading('9. Potential Outlier Screening')
add_table(out)
para('The 1.5 × IQR rule flags observations outside the conventional fences. These are screening flags only. Since the dataset is synthetic and the Week 1 cleaning already applied validation rules, flagged values should be reviewed rather than deleted automatically.')
heading('10. Key Findings and HR Recommendations')
# generate concise data-aware findings
best=depart.loc[depart.avg_performance.idxmax()]; low=depart.loc[depart.avg_performance.idxmin()]
para(f'1. The overall mean performance rating is {df.performance_rating.mean():.2f}/5, providing a baseline for future monitoring.')
para(f'2. Average satisfaction is {df.employee_satisfaction.mean():.2f}/5. HR can use periodic pulse surveys and manager check-ins to understand drivers of engagement, without assuming satisfaction alone causes performance.')
para(f'3. Average attendance is {df.attendance_pct.mean():.2f}%. Attendance should be interpreted with leave policies, approved absences and role context rather than as a standalone productivity measure.')
para(f'4. {best.department} has the highest observed department average performance ({best.avg_performance:.2f}), while {low.department} has the lowest ({low.avg_performance:.2f}). Review team size, role mix and rating practices before comparing departments or setting targets.')
para('5. Review overtime distribution and workload planning. The t-test result should be considered together with employee wellbeing and operational requirements; overtime is not itself a measure of productivity.')
para('6. Use the correlation results to prioritize further investigation. Correlation does not prove causation, and the synthetic cross-sectional data cannot establish that changing one factor will change performance.')
heading('11. Limitations')
for x in ['The dataset is simulated and may not represent actual workforce behavior.','The data are cross-sectional; time trends and cause-and-effect relationships cannot be established.','Performance and satisfaction scores are bounded rating scales; Pearson correlation treats them as numeric and should be interpreted cautiously.','Department sizes and job mixes may differ, affecting comparisons.','No post-hoc ANOVA test or causal model was conducted.','The dataset has no documented sampling frame; statistical generalization beyond this dataset is not justified.']: doc.add_paragraph(x,style='List Bullet')
heading('12. Conclusion')
para('This project demonstrates an end-to-end HR statistical workflow using descriptive summaries, visual exploration, correlation analysis and group-comparison tests. It identifies patterns that can guide questions for HR teams, such as employee engagement, workload, attendance and departmental performance. The results are exploratory and should support further investigation—not automatic employee evaluation, promotion, compensation or disciplinary decisions.')
heading('13. Reproducibility and Files')
para('Run the analysis script in the same folder as hr_cleaned_dataset.csv. Required packages: pandas, numpy, matplotlib, scipy, openpyxl and python-docx. The script regenerates the charts and HR_Statistical_Analysis_Outputs.xlsx. The Word report contains the methods, outputs, visualizations, interpretation and limitations.')
para('Prepared as a Week 3 learning project. Dataset source: Week 1 simulated HR dataset created for this internship exercise.')
report=os.path.join(BASE,'Week3_HR_Statistical_Analysis_Report.docx'); doc.save(report)
# machine-readable summary
summary={'n':len(df),'performance_mean':float(df.performance_rating.mean()),'satisfaction_mean':float(df.employee_satisfaction.mean()),'attendance_mean':float(df.attendance_pct.mean()),'tenure_mean_months':float(df.tenure_months.mean()),'salary_mean_inr':float(df.annual_salary_inr.mean()),'welch_t':float(t_stat),'welch_p':float(t_p),'anova_f':float(f_stat),'anova_p':float(f_p),'chi_square':float(chi2),'chi_square_p':float(chi_p)}
with open(os.path.join(BASE,'analysis_summary.json'),'w') as f: json.dump(summary,f,indent=2)
print(json.dumps(summary,indent=2)); print('Created:',report,xlsx)
