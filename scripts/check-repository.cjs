// Check the public Git index, not ignored private operator files. Findings
// contain only a file/line/rule; credential values are never printed.
const path=require('node:path'),{execFileSync,spawnSync}=require('node:child_process');
const root=path.resolve(__dirname,'..');
const entries=execFileSync('git',['ls-files','--stage','-z'],{cwd:root,encoding:'utf8'}).split('\0').filter(Boolean).map(line=>{
 const match=line.match(/^(100644|100755) ([a-f0-9]+) 0\t(.+)$/);
 if(!match)throw new Error('Unexpected or unmerged Git entry');
 return {hash:match[2],file:match[3]};
});
const blobs=execFileSync('git',['cat-file','--batch'],{cwd:root,input:entries.map(e=>e.hash+'\n').join(''),maxBuffer:128*1024*1024});
let offset=0;
const publicWorker=/^cloudflare\/(?:README\.md|wrangler\.example\.jsonc|src\/(?:worker|mail|sluz)\.js|web\/(?:index\.html|survey\.js|survey\.css)|assets\/fonts\/(?:Geist-Variable\.woff2|Geist-OFL\.txt)|migrations\/(?:0001_assessment|0002_mail|0003_invitations|0004_email_policy)\.sql|test\/invitations\.cjs)$/;
const privatePath=/(^|\/)(?:cloudflare|issue-handler|node_modules|builds|\.wrangler|\.cloudflare-private|\.cloudflare-test|\.ui-polish-smoke|\.smoke-user-data|\.kristall-check)(\/|$)|^scripts\/cloudflare-|^test\/cloudflare.*\.test\.js$|^docs\/cloudflare-deployment\.md$|(^|\/)\.env(?:\.|$)|\.(?:env|repetierer|pem|key|pfx|p12|sqlite|db)$/i;
const rules=[
 ['private-key',/-----BEGIN (?:RSA |EC |DSA |OPENSSH )?PRIVATE KEY-----/g],
 ['github-token',/\b(?:gh[pousr]_[A-Za-z0-9_]{20,}|github_pat_[A-Za-z0-9_]{40,})\b/g],
 ['assessment-token',/\brt_[A-Za-z0-9_-]{43}\b/g],
 ['smtp-token',/\b(?:xsmtpsib|xkeysib)-[A-Za-z0-9_-]{20,}\b/g],
 ['aws-access-key',/\b(?:AKIA|ASIA)[A-Z0-9]{16}\b/g],
 ['credential-url',/https?:\/\/[^\s/@:]+:[^\s/@]+@/g]
];
const findings=[];
for(const {file,hash} of entries){
 if(privatePath.test(file) && !publicWorker.test(file))findings.push({file,rule:'private-file-tracked'});
 if(/(^|\/)(?:settings|backup|migrations|unterrichtssessions|mitmachnoten|(?:analytics|report)-config\.local)\.json$/i.test(file) || /\.(?:sqlite|db)(?:-.*)?$/i.test(file) || (/\.(?:xlsx|xls|csv)$/i.test(file) && file!=='Excel Template.xlsx'))findings.push({file,rule:'runtime-or-personal-data-tracked'});
 const end=blobs.indexOf(10,offset);
 const [id,type,size]=blobs.toString('ascii',offset,end).split(' ');
 if(id!==hash||type!=='blob')throw new Error('Git index could not be scanned');
 const buffer=blobs.subarray(end+1,end+1+Number(size));
 offset=end+2+Number(size);
 if(buffer.includes(0))continue;
 const text=buffer.toString('utf8');
 for(const [rule,pattern] of rules)for(const match of text.matchAll(pattern))findings.push({file,line:text.slice(0,match.index).split('\n').length,rule});
}
for(const file of ['.env.production','operator.env','credentials.repetierer','settings.json','backup.json','unterrichtssessions.json','cloudflare/wrangler.jsonc','cloudflare/.dev.vars','cloudflare/src/credentials.js','cloudflare/.wrangler/state/db.sqlite','scripts/cloudflare-teacher.js','test/cloudflareE2E.test.js','builds/old-build.exe']){
 if(spawnSync('git',['check-ignore','--no-index','--quiet','--',file],{cwd:root}).status!==0)findings.push({file,rule:'private-path-not-ignored'});
}
if(findings.length){console.error(JSON.stringify(findings,null,2));process.exitCode=1;}
else console.log(`REPOSITORY_CHECK_PASS: ${entries.length} indexed files, private configuration/credentials ignored, no high-confidence credential literals`);
