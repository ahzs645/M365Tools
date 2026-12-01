import { test } from "node:test";
import assert from "node:assert/strict";
import { actionable, parseExport, previewRows, sameState, format } from "../src/modules/planner/sync/core.ts";
import { fromJiraCsv } from "../src/modules/planner/sync/jira-csv.ts";
import { originalBuckets, presetBuckets, transformedBuckets } from "../src/modules/planner/sync/preset.ts";
import { planCombinedLabels } from "../src/modules/planner/sync/labels.ts";
import { datePreview } from "../src/modules/planner/sync/dates.ts";
import { summarizeExclusions } from "../src/modules/planner/sync/exclusions.ts";
import { leadershipView } from "../src/modules/planner/sync/leadership.ts";
import { summarizeImport } from "../src/modules/planner/sync/review-summary.ts";
import type {
  JiraExportTask,
  PlannerBoard,
  PlannerTask,
  PreviewRow,
  SyncRecords
} from "../src/modules/planner/sync/types.ts";

const source = {origin:'https://jira.example.com',projectId:'123',projectKey:'DEMO',projectName:'Demo'};
const original: JiraExportTask = {issueId:'456',key:'DEMO-1',title:'Original title',bucket:'Implementation',
  issueUrl:'https://jira.example.com/browse/DEMO-1',subtask:false,sourceUpdated:'2026-11-30T17:50:00Z'};
const exported = (changes: Partial<JiraExportTask>) => parseExport({format,source,tasks:[{...original,...changes}]});
const board: PlannerBoard = {tasks:[],buckets:[{id:'bucket-1',name:'Implementation'},{id:'bucket-2',name:'Paused'}]};
const row = (changes: Partial<JiraExportTask>, destination: PlannerBoard, records: SyncRecords = {}) => previewRows(exported(changes),destination,records)[0];

test('updates the same destination task and reports a repeated export as unchanged', () => {
  const first = row({},board);
  assert.equal(first.action,'create');
  assert.equal(first.desired.title,'Original title');
  const records = {'456':{taskId:'task-1',state:first.desired,sourceUpdated:original.sourceUpdated}};
  const destination = {...board,tasks:[{id:'task-1',name:first.desired.title,bucketId:'bucket-1',notes:first.desired.notes}]};
  assert.equal(row({},destination,records).action,'unchanged');
  const revised = row({title:'Revised title',bucket:'Paused',sourceUpdated:'2026-11-30T18:00:00Z'},destination,records);
  assert.equal(revised.action,'update');
  assert.equal(revised.taskId,'task-1');
  assert.equal(revised.desired.bucket,'Paused');
});

test('strips a Jira key prefix from both task and checklist titles', () => {
  assert.equal(exported({title:'[DEMO-1] Go-Live'}).tasks[0].title,'Go-Live');
  assert.equal(exported({title:'[DEMO-1] Go-Live',subtask:true,parentIssueId:'123'}).tasks[0].title,'Go-Live');
});

test('an edited static export renames existing cards and checklist items with stable IDs', () => {
  const child = {...original,issueId:'457',key:'DEMO-2',issueUrl:'https://jira.example.com/browse/DEMO-2',
    title:'Original checklist step',subtask:true,parentIssueId:'456',status:'Done',complete:true};
  const snapshot = {format,source,tasks:[original,child]};
  const parsed = parseExport(snapshot);
  const parent = {id:'card-1',name:original.title,bucketId:'bucket-1',notes:parsed.tasks[0].notes};
  const checklist = {id:'step-1',taskId:parent.id,name:child.title,completed:true};
  const destination = {...board,tasks:[parent],checklists:[checklist]};
  const records = {
    '456':{taskId:parent.id,state:{title:parent.name,bucket:'Implementation',notes:parent.notes},sourceUpdated:original.sourceUpdated},
    '457':{kind:'checklist' as const,checklistId:checklist.id,state:{title:checklist.name,parentId:parent.id,complete:true},sourceUpdated:child.sourceUpdated},
  };
  const edited = structuredClone(snapshot);
  edited.tasks[0].title = 'Edited card';
  edited.tasks[1].title = 'Edited checklist step';
  const [card,step] = previewRows(parseExport(edited),destination,records);
  assert.equal(card.action,'update');
  assert.equal(card.taskId,parent.id);
  assert.equal(card.before?.title,original.title);
  assert.equal(step.action,'checklistUpdate');
  assert.equal(step.checklistId,checklist.id);
  assert.equal(step.before?.title,child.title);
  assert.equal(step.desired.complete,true);
});

test('imports escaped Jira descriptions and preserves them when an older export omits the field', () => {
  const rich = exported({description:'Line one\n<script>Unsafe</script> & text'});
  const [task] = rich.tasks;
  assert.match(task.notes,/<strong>Jira description<\/strong>/);
  assert.match(task.notes,/Line one<br>&lt;script&gt;Unsafe&lt;\/script&gt; &amp; text/);
  assert(!task.notes.includes('<script>'));
  const card = {id:'card-1',name:task.title,bucketId:'bucket-1',notes:task.notes};
  const destination = {...board,tasks:[card]};
  const records = {'456':{taskId:card.id,state:{title:card.name,bucket:'Implementation',notes:card.notes},sourceUpdated:task.sourceUpdated}};
  assert.equal(row({},destination,records).action,'unchanged');
  assert.equal(row({description:''},destination,records).action,'update');
  assert(!row({description:''},destination,records).desired.notes!.includes('Jira description'));
  const pending = {...records['456'].state!,notes:task.notes.replace('Line one','Project&#39;s work')};
  assert(sameState(pending,{...pending,notes:pending.notes.replace('&#39;',"'")}));
});

test('plans native dates from Jira planned values and leaves missing dates alone', () => {
  const destination = {...board,tasks:[{id:'CARD-1',name:original.title,start:'2026-01-01T16:00:00Z',finish:null}]};
  const records = {'456':{taskId:'card-1',sourceUpdated:original.sourceUpdated}};
  const plan = (fields: Partial<JiraExportTask>) => datePreview([{...original,...fields}],destination,records)[0];
  const dueOnly = plan({plannedDue:'15/Jan/26',actualFinish:'2026-01-20'});
  assert.equal(dueOnly.action,'update');
  assert.deepEqual(dueOnly.jira,{start:null,finish:'2026-01-15'});
  assert.deepEqual(dueOnly.desired,{start:'2026-01-01',finish:'2026-01-15'});
  assert.equal(plan({actualFinish:'2026-01-20'}).action,'skipped');
  assert.equal(plan({plannedStart:'2026-02-31'}).action,'conflict');
});

test('reports meeting and opt-out exclusions with current Planner copies and leaves title-only matches eligible', () => {
  assert.equal(row({title:'Vendor meeting and configuration'},board).action,'create');
  assert.equal(row({category:' Meetings ',status:'Done',complete:true},board).exclusion,'meeting-category');
  assert.equal(row({labels:['project',' MEETING ']},board).exclusion,'meeting-label');
  assert.equal(row({labels:['meetings']},board).action,'excluded');
  assert.equal(row({labels:['exclude-from-planner-follow-up']},board).action,'create');

  const task = {id:'CARD-1',name:original.title,bucketId:'bucket-1',notes:exported({}).tasks[0].notes};
  const destination = {...board,tasks:[task,{id:'legacy-child',parentId:'card-1'} as PlannerTask],
    checklists:[{id:'step-1',taskId:'card-1',name:'Step',completed:true}]};
  const records = {'456':{taskId:'card-1'}};
  const excluded = row({labels:[' EXCLUDE-FROM-PLANNER ']},destination,records);
  assert.equal(excluded.action,'excluded');
  assert.equal(excluded.exclusion,'exclusion-label');
  assert.equal(actionable(excluded),false);
  assert.deepEqual(excluded.existingCards,[{taskId:'CARD-1',title:task.name,bucket:'Implementation',checklistItems:1,nativeSubtasks:1}]);
  assert.deepEqual(summarizeExclusions([excluded]),{count:1,existingCards:1});
  assert.deepEqual(row({labels:['exclude-from-planner']},destination).existingCards,excluded.existingCards);
});

test('the popup summary counts import actions and flags exclusions already on the plan', () => {
  const ready = row({},board);
  const blocked: PreviewRow = {...ready,action:'conflict',reason:'Review an existing Planner match.'};
  const excluded: PreviewRow = {...ready,action:'excluded',reason:'Jira Meetings category',existingCards:[{taskId:'meeting-1'}]};
  const result = summarizeImport([ready,blocked,excluded]);
  assert.equal(result.newCards,1);
  assert.equal(result.needsReview,1);
  assert.deepEqual(result.exclusions,{count:1,existingCards:1});
  assert.deepEqual(result.examples.map(item => item.description),['Create Planner card',blocked.reason,excluded.reason]);
});

test('the leadership view lists only its two native buckets while reporting meetings that remain', () => {
  const buckets = [{id:'A',name:'In Progress'},{id:'B',name:'Review and Assessment'},{id:'C',name:'Meetings'}];
  const tasks = [{id:'1',name:'Work',bucketId:'a',start:'2026-11-30T16:00:00Z',finish:'2026-12-04T23:00:00Z'},
    {id:'2',name:'Review',bucketId:'B'},{id:'3',name:'Meeting',bucketId:'C'}];
  const view = leadershipView({buckets,tasks});
  assert.deepEqual(view.cards.map(card => card.id),['1','2']);
  assert.equal(view.cards[0].start,'2026-11-30');
  assert.deepEqual(view.meetingCards,[{id:'3',title:'Meeting'}]);
});

test('excluded parents block checklist changes and missing parents require a review', () => {
  const child = {...original,issueId:'457',key:'DEMO-2',issueUrl:'https://jira.example.com/browse/DEMO-2',
    title:'Checklist step',subtask:true,parentIssueId:'456'};
  const checklist = {id:'step-1',taskId:'card-1',name:'Existing step',completed:true};
  const destination = {...board,tasks:[{id:'card-1',name:'Parent',bucketId:'bucket-1'}],checklists:[checklist]};
  const records = {'456':{taskId:'card-1'},'457':{kind:'checklist' as const,checklistId:'step-1'}};
  const review = (tasks: JiraExportTask[]) => previewRows(parseExport({format,source,tasks}),destination,records);
  const [parent,step] = review([child,{...original,category:'Meetings'}]);
  assert.equal(parent.action,'excluded');
  assert.equal(step.action,'excluded');
  assert.equal(step.exclusion,'excluded-parent');
  assert.equal(step.checklistId,checklist.id);
  assert(review([child]).every(item=>item.action==='conflict'));
  assert.equal(review([{...child,labels:['exclude-from-planner']}])[0].action,'excluded');
});

test('CSV exclusions also block planned dates and label writes', () => {
  const headers = 'Issue key,Issue id,Issue Type,Summary,Status,Updated,Custom field (Category),Labels,Due date';
  const csv = headers + '\nDEMO-1,456,Task,Coordination,To Do,2026-11-30T18:00:00Z,Operational,exclude-from-planner,2026-12-04\n';
  const file = fromJiraCsv(csv,source.origin,source.projectId,'UTC');
  const linked = {'456':{taskId:'card-1'}};
  const destination = {...board,tasks:[{id:'card-1',name:'Coordination',bucketId:'bucket-1'}]};
  assert.equal(previewRows(parseExport(file),destination,linked)[0].action,'excluded');
  assert.equal(datePreview(file.tasks,destination,linked)[0].action,'excluded');
  const inventory = {labels:[{id:'label-1',text:''},{id:'label-2',text:'Operational'}],
    associations:[{id:'assoc-1',labelId:'label-2',taskId:'card-1'}]};
  const labelReview = planCombinedLabels(file.tasks,inventory,linked,{'456':{'label-2':'assoc-1'}});
  assert.equal(labelReview.rows[0].action,'excluded');
  assert.equal(labelReview.rows[0].remove,undefined);
  assert.deepEqual(labelReview.definitions,[]);
});

test('merges Jira label sources, prioritizes EMR and work categories, and reports overflow', () => {
  const tasks = [{...original,category:'Implementation',emr:['MOIS'],labels:['mois','up-next','DEMO-planner-sync-qa','Project']},
    {...original,issueId:'457',category:'Closed',emr:['mois'],labels:['Project']},
    {...original,issueId:'458',subtask:true,labels:['Checklist-only label']}];
  const inventory = {labels:[{id:'1',text:''},{id:'2',text:''},{id:'3',text:'Retained'}],associations:[]};
  const records = {'456':{taskId:'A'},'457':{taskId:'B'}};
  const result = planCombinedLabels(tasks,inventory,records);
  assert.deepEqual(result.definitions.map(item => item.name),['MOIS','Implementation']);
  assert.deepEqual(result.rows.map(row => row.labels),[['MOIS','Implementation'],['MOIS']]);
  assert.equal(result.totalValues,6);
  assert.equal(result.overflow.find(item => item.name === 'Project')?.reason,'No available Planner label slot');
  assert.equal(result.overflow.find(item => item.name === 'Closed')?.reason,'Existing workflow or source category');
});

test('keeps manual label assignments and only removes associations owned by the sync', () => {
  const task = {...original,emr:['MOIS']};
  const labels = [{id:'1',text:'MOIS'},{id:'2',text:'Operational'},{id:'3',text:'Manual'}];
  const associations = [{id:'a',labelId:'1',taskId:'A'},{id:'b',labelId:'2',taskId:'A'},{id:'c',labelId:'3',taskId:'A'}];
  const records = {'456':{taskId:'A'}};
  const owned = {'456':{'2':'b','3':'another association'}};
  const [row] = planCombinedLabels([task],{labels,associations},records,owned).rows;
  assert.deepEqual(row.add,[]);
  assert.deepEqual(row.remove,[{labelId:'2',associationId:'b',name:'Operational'}]);
  const [again] = planCombinedLabels([task],{labels,associations:associations.filter(item => item.id !== 'b')},records,owned).rows;
  assert.equal(again.action,'unchanged');
});

test('preserves independently edited tasks and checks uncertain create outcomes', () => {
  const first = row({},board);
  const records = {'456':{taskId:'task-1',state:first.desired,sourceUpdated:original.sourceUpdated}};
  const handEdited = {...board,tasks:[{id:'task-1',name:'[DEMO-1] Planner edit',bucketId:'bucket-1',notes:first.desired.notes}]};
  assert.equal(row({bucket:'Paused'},handEdited,records).action,'conflict');
  const editedNotes = {...board,tasks:[{id:'task-1',name:first.desired.title,bucketId:'bucket-1',notes:'Existing Planner notes'}]};
  assert.equal(row({bucket:'Paused'},editedNotes,records).action,'conflict');
  const pending = {'456':{pending:first.desired,sourceUpdated:original.sourceUpdated}};
  assert.equal(row({},board,pending).action,'conflict');
  const created = {...board,tasks:[{id:'task-1',name:first.desired.title,bucketId:'bucket-1',notes:first.desired.notes}]};
  assert.equal(row({},created,pending).action,'recover');
  assert.equal(row({},created).action,'conflict');
});

test('native Jira CSV and sync JSON use the same built-in preset', () => {
  const headers = 'Issue key,Issue id,Project key,Issue Type,Summary,Status,Updated,Custom field (Category),Custom field (EMR),Labels,Labels';
  const csv = headers + '\r\nDEMO-1,456,DEMO,Task,"Jira, ""Title""",Paused,30/Nov/26 9:50 AM,Implementation,MOIS,up-next,Example\r\n';
  const exportFile = parseExport(fromJiraCsv(csv,source.origin,source.projectId,'America/Vancouver'));
  const [task] = exportFile.tasks;
  assert.equal(task.issueId,'456');
  assert.equal(task.title,'Jira, "Title"');
  assert.equal(task.bucket,'Paused');
  assert.equal(parseExport(fromJiraCsv(csv,source.origin,source.projectId,'-08:00')).tasks[0].sourceUpdated,'2026-11-30T17:50:00.000Z');
  assert.equal(parseExport(fromJiraCsv(csv,source.origin,source.projectId,'UTC')).tasks[0].sourceUpdated,'2026-11-30T09:50:00.000Z');
  assert.match(task.notes,/EMR: MOIS/);
  assert.match(task.notes,/Jira labels: up-next, Example/);
  assert.deepEqual(presetBuckets,[...new Set([...transformedBuckets,...originalBuckets])]);
});

test('CSV resolves a subtask parent to the Jira issue ID', () => {
  const csv = 'Issue key,Issue id,Issue Type,Summary,Status,Updated,Parent key\n' +
    'DEMO-1,456,Task,Parent,To Do,2026-11-30T18:00:00Z,\n' +
    'DEMO-2,457,Sub-task,Checklist step,Done,2026-11-30T18:00:00Z,DEMO-1\n';
  const [,item] = parseExport(fromJiraCsv(csv,source.origin,source.projectId)).tasks;
  assert.equal(item.parentIssueId,'456');
  assert.equal(item.complete,true);
});

test('rejects mismatched source URLs, duplicate keys and incomplete exports', () => {
  assert.throws(() => exported({issueUrl:'https://another.example.com/browse/DEMO-1'}),/Invalid or duplicate/);
  assert.throws(() => parseExport({format,source,tasks:[original,original]}),/Invalid or duplicate/);
  assert.throws(() => parseExport({format,source,tasks:[original],nextPageToken:'more'}),/complete Jira/);
  assert.equal(row({subtask:true},board).action,'skipped');
});

test('stages native checklist entries after their parent and keeps stable item IDs', () => {
  const child = {...original,issueId:'457',key:'DEMO-2',issueUrl:'https://jira.example.com/browse/DEMO-2',title:'Checklist step',
    bucket:'Done',subtask:true,complete:true,parentIssueId:original.issueId};
  const snapshot = parseExport({format,source,tasks:[child,original]});
  const [parent,deferred] = previewRows(snapshot,board,{});
  assert.equal(parent.action,'create');
  assert.equal(deferred.action,'deferred');
  const parentTask = {id:'PARENT-1',name:parent.desired.title,bucketId:'bucket-1',notes:parent.desired.notes};
  const records = {'456':{taskId:'PARENT-1',state:parent.desired,sourceUpdated:original.sourceUpdated}};
  const destination = {...board,tasks:[parentTask]};
  const [,create] = previewRows(snapshot,destination,records);
  assert.equal(create.action,'checklistCreate');
  assert.equal(create.desired.parentId,'parent-1');
  assert.equal(create.desired.complete,true);
  const pending = {...records,'457':{kind:'checklist' as const,pending:create.desired,beforeIds:[],sourceUpdated:child.sourceUpdated}};
  const entry = {id:'child-1',name:create.desired.title,taskId:'PARENT-1',completed:true};
  const withChecklist = {...destination,checklists:[entry]};
  assert.equal(previewRows(snapshot,withChecklist,pending)[1].action,'checklistRecover');
  const verified = {...records,'457':{kind:'checklist' as const,checklistId:'child-1',state:create.desired,sourceUpdated:child.sourceUpdated}};
  assert.equal(previewRows(snapshot,withChecklist,verified)[1].action,'unchanged');
  const updated = parseExport({format,source,tasks:[{...child,complete:false,sourceUpdated:'2026-11-30T18:20:00Z'},original]});
  assert.equal(previewRows(updated,withChecklist,verified)[1].action,'checklistUpdate');
});
