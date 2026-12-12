from docx import Document
from docx.shared import Pt,RGBColor,Inches
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from pathlib import Path
import os,pandas as pd
os.chdir(Path(__file__).resolve().parent)
doc=Document()
s=doc.sections[0];s.page_height=Inches(11.69);s.page_width=Inches(8.27);s.left_margin=s.right_margin=Inches(.8);s.top_margin=s.bottom_margin=Inches(.8)
norm=doc.styles['Normal'];norm.font.name='Liberation Serif';norm.font.size=Pt(12);norm.paragraph_format.space_after=Pt(7);norm.paragraph_format.line_spacing=1.08
def accent(p,t):
 r=p.add_run(t);r.font.name='Liberation Sans';r.bold=True;r.font.size=Pt(9);r.font.color.rgb=RGBColor.from_string('245471')
accent(s.header.paragraphs[0],'BSE 06     /     PROJECT 921                                      DEVELOPMENT REVIEW     /     FIVE FOLDS')
accent(s.footer.paragraphs[0],'INDUSTRIAL IOT      /      FAILURE STATUS                                            HOLDOUT RESERVED')
def title(t):
 a=doc.add_paragraph();r=a.add_run(t);r.bold=True;r.font.size=Pt(25)
def h(t):
 a=doc.add_heading(t,level=2);a.paragraph_format.space_before=Pt(7);a.paragraph_format.space_after=Pt(4)
def table(rows):
 a=doc.add_table(rows=0,cols=len(rows[0]))
 for i,row in enumerate(rows):
  for c,t in zip(a.add_row().cells,row):
   bg=OxmlElement('w:shd');bg.set(qn('w:fill'),'1F3B57' if not i else ('E8EEF5' if i%2 else 'F6F9FB'));c._tc.get_or_add_tcPr().append(bg)
   p=c.paragraphs[0];p.paragraph_format.space_before=Pt(4);p.paragraph_format.space_after=Pt(4)
   r=p.add_run(str(t));r.font.size=Pt(10.5);r.bold=not i
   if not i:r.font.color.rgb=RGBColor.from_string('FFFFFF')
p=doc.add_paragraph
title('Failure status classification')
p('Both default classifiers predicted all 800 development observations correctly out of fold. Two inputs also reproduce every development label. Confirm how the dataset defines failure before treating these scores as evidence of predictive performance.')
h('1   Data and label provenance')
p('The two raw tables match across 1,000 observations. The workbook legend in Data!K9:L10 defines 0 as Failure (546 rows) and 1 as No Failure (454 rows). Maintenance status describes a separate field. Its category named “Failure” can appear alongside a No Failure target.')
p('The user confirmed independent observations and the availability of all seven inputs before prediction. That timing still leaves open whether someone calculated the target directly from the predictors.')
h('2   What the development data show')
p('Code 0 appears exactly when the fuzzy PID output is at least 0.70 and maintenance status is either Normal or Warning. This rule emerged during review of the development data. It has no independent test score.')
doc.add_picture('output/Figures/label_check.png',width=Inches(6.42))
p('Figure 1. Each circle represents a recorded combination. Its area scales with the number of rows. The dashed line separates observed outputs of 0.69 and 0.70. All 76 development rows with maintenance status “Failure” have target code 1.').runs[0].italic=True
doc.add_page_break()
title('Validation design and results')
h('3   Corrections to the supplied implementation')
p('The supplied script loads a breast cancer example and optimizes accuracy. This run uses the industrial workbook, the documented failure class and default models as references. The row identifier and target never enter the predictors. Six numeric inputs pass through unchanged. One-hot encoding of maintenance status yields three indicators, fitted separately inside each training fold.')
p('The stratified split reserves 200 observations for final testing. Seed 42 fixes both the split and the five development folds. Each fold trains on 640 rows and validates on 160. Every development record receives one out-of-fold prediction per model.')
h('4   Default model comparison')
r=pd.concat([pd.read_csv('output/'+m+'_folds.csv') for m in ['HGBC','RFC']])
v=r[r.part=='Validation']
table([['Model','Fold 1','Fold 2','Fold 3','Fold 4','Fold 5','Mean ± SD']]+[[m]+[f'{x:.3f}' for x in g.f1]+[f'{g.f1.mean():.2f} ± {g.f1.std():.2f}'] for m,g in v.groupby('model')])
p('Table 1. Failure-class F1 for histogram gradient boosting (HGBC) and random forest (RFC). SD is the sample standard deviation across folds.').runs[0].italic=True
p('Accuracy, precision, recall, ROC AUC and Matthews correlation coefficient were also 1.000 in every validation fold. Both models identified all 437 failures and all 363 non-failures. The zero training–validation gap cannot rule out a target constructed from the inputs.')
p('Measured fold wall times totalled '+', '.join(f'{g.wall_s.sum():.3f} seconds for {m}' for m,g in v.groupby('model'))+'. These timings cover transformations, fitting, prediction and metrics. They exclude disk access and the initial preprocessing fit.')
h('5   Decision before optimization')
p('Obtain the target-generation rule or event records. If the label comes from the two inputs, report the seven-input experiment as rule reconstruction. A separate experiment could exclude both fields and use the same five development folds, as shown in the input comparison.')
p('The current F1 score leaves no room for improvement. All paired F1 differences are zero, so a Wilcoxon test cannot rank the baselines. ROA, POA, Dempster–Shafer fusion, holdout ROC curves, FAST and ANOVA remain pending.')
h('6   Verification')
p('An independent calculation checked the 8,000 default training and validation predictions, including the class order, row alignment, confusion counts and score concordance. See the workbook and verification log for the underlying records.')
doc.add_page_break()
title('Regularization and validation gaps')
p('We compared five capacity limits per classifier against the defaults on the same development folds. Every run retained all seven predictors. The holdout stayed reserved. CV accuracy is the mean of the five validation accuracies. Gap means training accuracy minus validation accuracy in percentage points.')
from verify import model_names
from decimal import Decimal, ROUND_HALF_UP
def pct(v):
    return str((Decimal(str(round(v*100,10)))).quantize(Decimal("0.01"),rounding=ROUND_HALF_UP))+"%"
grid=[['Model','Train','CV','Mean gap','Max gap','CV F1']]
for m in model_names()[:12]:
    rec=pd.read_csv('output/'+m+'_folds.csv')
    t=rec[rec.part=='Train'].set_index('fold')
    v=rec[rec.part=='Validation'].set_index('fold')
    g=(t.accuracy-v.accuracy)*100
    grid.append([m.replace('_',' '),pct(t.accuracy.mean()),pct(v.accuracy.mean()),f'{g.mean():.2f}',f'{g.max():.2f}',f'{v.f1.mean():.2%}'])
table(grid)
h('What the balanced split constraint means')
p('Both ensembles use depth-one trees with at least 45% of training mass in each child. HGBC requires 288 of the 640 training observations per leaf with L2 regularization of 10. RFC uses a minimum weighted leaf fraction of 0.45 and 100 trees. These settings restrict the splits without resampling the classes.')
p('We highlighted these two runs after inspecting development scores because the user requested the 80–90% range. Fold 3 had the largest gap for both models. Training accuracy reached 89.53% and validation accuracy was 82.50%. This constraint reduces predictive accuracy. There is no evidence that it improves generalization over the default models.')
h('Interpretation')
p('All configurations appear in Data.xlsx. The development comparison is exploratory. The exact two-input rule still needs a provenance check. No final test or combined train and test result is available.')
doc.add_page_break()
title('Which inputs drive the scores?')
p('We removed maintenance status, fuzzy PID output and then both together. Each comparison kept the same 800 development rows, validation assignments, random seeds and classifier settings. The first two rows in each block use all seven predictors.')
for suffix,label in [('',"Default settings"),('_Balanced',"Depth 1 and 45% minimum leaf mass")]:
    h(label)
    grid=[['Excluded','Model','Train','CV','Gap (pp)','CV AUC']]
    for code,omitted in [('',"None"),('_NoStatus',"Status"),('_NoPID',"PID output"),('_Neither',"Both")]:
        for family in ("HGBC","RFC"):
            f=pd.read_csv('output/'+family+suffix+code+'_folds.csv')
            a=f[f.part=='Train'].accuracy.mean()
            b=f[f.part=='Validation']
            grid.append([omitted,family,pct(a),pct(b.accuracy.mean()),f'{100*(a-b.accuracy.mean()):.2f}',pct(b.auc.mean())])
    table(grid)
h('What the comparisons show')
p('Removing PID output reduces default validation accuracy by about 39–43 percentage points, while training accuracy remains 100%. Removing both variables yields little discrimination. The majority-class reference is 54.63% accuracy.')
p('Small gaps can also reflect underfitting. With maintenance status retained and PID output removed, the constrained forest predicts failure for every validation record. It has zero mean accuracy gap and misses every non-failure. Confirm the target definition before using these predictors for a prospective study.')
doc.save('report.docx')
