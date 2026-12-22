// Project public media references onto run/task folders. Frozen sources stay intact.
import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';

const read=file=>JSON.parse(fs.readFileSync(file,'utf8'));
const digest=file=>crypto.createHash('sha256').update(fs.readFileSync(file)).digest('hex');
const write=(file,value)=>fs.writeFileSync(file,typeof value==='string'?value:JSON.stringify(value,null,2)+'\n');
const md=value=>String(value??'').replace(/[\\|\[\]<>`*_]/g,'\\$&').replaceAll('\n',' ');
const safe=value=>typeof value==='string'&&/^[a-zA-Z0-9][a-zA-Z0-9._-]*$/.test(value)&&!value.includes('..');
export const scriptJson=value=>JSON.stringify(value).replace(/[<>&\u2028\u2029]/g,c=>`\\u${c.charCodeAt(0).toString(16).padStart(4,'0')}`);

export function copyPublicationFile(source, target) {
  if (process.platform === 'darwin' && source.endsWith('.mp4')) {
    // macOS Node can fall back to a full byte copy even on the same APFS volume.
    // Use the native clone path before copying gigabytes of reviewed media.
    try {
      execFileSync('/bin/cp', ['-c', source, target], {stdio: 'ignore'});
      return;
    } catch (error) {
      if (error.status !== 1) throw error;
    }
  }
  fs.copyFileSync(source, target, fs.constants.COPYFILE_FICLONE);
}

export function writeRunMediaIndex({root,entries}){
  write(path.join(root,'media-index.jsonl'),entries.map(e=>JSON.stringify(e)).join('\n')+'\n');
  let text='# Reviewed media by configuration and task\n\n[Configuration catalogue](CONFIGURATIONS.md) · [Machine-readable media index](media-index.jsonl)\n\nAll media files live in `runs/<configuration>/tasks/<task>/`. There are no root screenshot/video pools. Original hash-named paths are retained only as provenance in the index and frozen snapshot.\n';
  for(const [kind,title] of [['screenshot','Screenshots'],['recording','Recordings']]){
    const rows=entries.filter(e=>e.kind===kind);
    text+=`\n## ${title}\n\n${rows.length} task references · ${new Set(rows.map(e=>e.sha256)).size} unique reviewed files.\n\n| Configuration | Task | Target | File |\n| --- | --- | --- | --- |\n${rows.map(e=>`| ${md(e.configuration_label)} | [${md(e.task_id)}](${e.task_page}) | ${md(e.target||'Redacted viewing copy')} | [${kind==='screenshot'?'Screenshot':'Video'}](${e.file}) |`).join('\n')}\n`;
  }
  write(path.join(root,'MEDIA.md'),text);
}

export function relocatePublicationMedia({root}){
  root=fs.realpathSync(root);
  const frozen=read(path.join(root,'results.json')),before=structuredClone(frozen),sourceHash=digest(path.join(root,'results.json'));
  const profiles=new Map(fs.readFileSync(path.join(root,'configurations.jsonl'),'utf8').trim().split('\n').map(line=>{const p=JSON.parse(line);return [p.id,p];}));
  const sidecar=fs.readFileSync(path.join(root,'recordings.js'),'utf8'),prefix='window.ATOMIC_PUBLIC_RECORDINGS=';
  if(!sidecar.startsWith(prefix)||!sidecar.endsWith(';\n'))throw Error('Invalid recording sidecar');
  const recordings=JSON.parse(sidecar.slice(prefix.length,-2)),rows=new Map(),bases=new Map(),entries=[];
  const verify=(legacy,local,sha)=>{
    if(!/^(?:assets\/[a-f0-9]{64}\.png|recordings\/[a-f0-9]{64}\.mp4)$/.test(legacy))throw Error('Unsafe legacy media path');
    for(const file of [legacy,local]){const full=path.join(root,file);if(!fs.existsSync(full)||fs.lstatSync(full).isSymbolicLink()||digest(full)!==sha)throw Error(`Run media checksum mismatch: ${file}`);}
  };
  // Preflight every association before changing references or deleting any copy.
  for(const row of frozen.results){
    const config=profiles.get(row.configurationId);if(!config||!safe(config.slug)||!safe(row.taskId))throw Error('Unsafe or unknown run/task folder');
    const base=`runs/${config.slug}/tasks/${row.taskId}`;bases.set(row.id,base);
    for(const [i,image] of (row.images||[]).entries()){
      const local=`${base}/artifacts/screenshots/${String(i+1).padStart(2,'0')}-${image.kind==='chart'?'chart':'range'}.png`;
      verify(image.file,local,image.sha256);
      entries.push({configuration_id:row.configurationId,configuration_label:config.label,task_id:row.taskId,result_id:row.id,kind:'screenshot',file:local,legacy_file:image.file,sha256:image.sha256,target:[image.kind,image.sheetName,image.range,image.chartName].filter(Boolean).join(' · '),task_page:`${base}/README.md`});
      image.file=local;
    }
    const recording=recordings.results?.[row.id];
    if(recording?.status==='included'){
      if(recording.sourceResultHash!==row.sourceResultHash)throw Error('Recording source binding differs');
      const local=`${base}/recording.mp4`;verify(recording.file,local,recording.sha256);
      entries.push({configuration_id:row.configurationId,configuration_label:config.label,task_id:row.taskId,result_id:row.id,kind:'recording',file:local,legacy_file:recording.file,sha256:recording.sha256,task_page:`${base}/README.md`});
      recording.file=local;
    }
    rows.set(row.id,row);
  }
  const strip=data=>({...data,results:data.results.map(r=>({...r,images:(r.images||[]).map(({file,...image})=>image)}))});
  assert.deepEqual(strip(frozen),strip(before),'Only image file references may change in public result rows');
  const indexed=new Set(entries.map(e=>e.legacy_file)),removed=[];
  for(const dir of ['assets','recordings'])if(fs.existsSync(path.join(root,dir))){
    for(const item of fs.readdirSync(path.join(root,dir),{withFileTypes:true})){
      const file=`${dir}/${item.name}`;
      if(!item.isFile()||fs.lstatSync(path.join(root,file)).isSymbolicLink()||(!indexed.has(file)&&!['README.md','index.jsonl'].includes(item.name)))throw Error(`Unexpected root media file: ${file}`);
      removed.push(file);
    }
  }
  const rewriteTabular=file=>{
    const original=fs.readFileSync(file,'utf8').trim().split('\n').map(JSON.parse);
    const projected=original.map(tab=>{const row=rows.get(tab.id);if(!row)throw Error('Unknown tabular result');return {...tab,screenshots:row.images.map(i=>i.file),recording_file:recordings.results?.[row.id]?.status==='included'?recordings.results[row.id].file:null};});
    assert.deepEqual(projected.map(({screenshots,recording_file,...r})=>r),original.map(({screenshots,recording_file,...r})=>r),'Non-media tabular results changed');
    write(file,projected.map(r=>JSON.stringify(r)).join('\n')+'\n');
  };
  write(path.join(root,'results.json'),frozen);
  write(path.join(root,'data.js'),`window.ATOMIC_PUBLIC_RESULTS=${scriptJson(frozen)};\n`);
  write(path.join(root,'recordings.js'),`${prefix}${scriptJson(recordings)};\n`);
  rewriteTabular(path.join(root,'results.jsonl'));
  for(const config of profiles.values())rewriteTabular(path.join(root,config.results_file));
  for(const row of frozen.results){
    const base=bases.get(row.id),metaFile=path.join(root,base,'metadata.json'),meta=read(metaFile);
    meta.result=row;meta.recording_file=recordings.results?.[row.id]?.status==='included'?recordings.results[row.id].file:null;write(metaFile,meta);
    const reviewFile=path.join(root,base,'artifact-review.json'),review=read(reviewFile);
    review.media=entries.filter(e=>e.result_id===row.id).map(e=>({kind:e.kind,file:path.posix.relative(base,e.file),sha256:e.sha256,sourceResultHash:row.sourceResultHash}));write(reviewFile,review);
  }
  writeRunMediaIndex({root,entries});
  for(const dir of ['assets','recordings'])if(fs.existsSync(path.join(root,dir)))fs.rmSync(path.join(root,dir),{recursive:true});
  const report={schemaVersion:'atomic-public-media-layout/v1',layout:'runs/<configuration>/tasks/<task>',screenshots:entries.filter(e=>e.kind==='screenshot').length,recordings:entries.filter(e=>e.kind==='recording').length,removedRootFiles:removed.length,
    sourceResultsSha256:sourceHash,projectedResultsSha256:digest(path.join(root,'results.json')),sourceAndHistoricalResultsModified:false,scoresTimingAndNonMediaFieldsUnchanged:true,
    archivedSnapshot:'snapshot/',legacyPathMapping:'media-index.jsonl'};
  write(path.join(root,'media-layout.json'),report);return report;
}
