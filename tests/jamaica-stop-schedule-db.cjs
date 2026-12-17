const test=require('node:test'),a=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path');
const {PGlite}=require(process.env.PGLITE_PATH||'@electric-sql/pglite');
test('Schedule one Jamaica stop: complete membership, conservation of SAP, revision, and historic evidence',async()=>{
 const db=new PGlite(),uid='00000000-0000-0000-0000-000000000001';
 try{
  await db.exec(`create role anon; create role authenticated;create schema auth;
     create function auth.uid() returns uuid language sql stable as $$select nullif(current_setting('request.jwt.claim.sub',true),'')::uuid$$;
     create table public.tms_user_profiles(auth_user_id uuid,activo boolean,rol text,email text);
     insert into public.tms_user_profiles values ('${uid}',true,'Admin','qa@example.invalid');`);
  for(const file of ['20261216191500_jamaica_dispatch','20261216201000_jamaica_dispatch_control','20261217150100_jamaica_schedule_stop'])
   await db.exec(fs.readFileSync(path.join(__dirname,'../supabase/migrations',file+'.sql'),'utf8'));
  await db.exec(`insert into tms_jamaica.allowed_users(auth_user_id) values ('${uid}') on conflict do nothing; set role authenticated;`);
  const auth=async u=>db.query("select set_config('request.jwt.claim.sub',$1,false)",[u]);
  const key=(l,extras={})=>({country:'JM',warehouse:'JM500',customerId:'001',customer:'Demo',address:'A',order:'P',line:l,material:'SKU'+l,quantity:10,sourcePending:10,delivered:null,unit:'UND',date:'',shipDate:'2026-12-16',route:'',truck:'',trip:'',...extras});
  const save=async(rev,op,rows)=>(await db.query('select public.tms_jm_dispatch_save($1::bigint,$2,$3::jsonb) as j',[rev,op,JSON.stringify(rows)])).rows[0].j;
  const read=async()=>(await db.query('select public.tms_jm_dispatch_read() as j')).rows[0].j;
  await a.rejects(save(0,'import',[key('1')]),e=>e.code==='42501');await auth(uid);
  const r1=key('1',{sourcePending:7}),r2=key('2'),delivered=key('3',{date:'2026-12-20',delivered:4,sourcePending:6});
  const move=(r,date='2026-12-18')=>({...r,date});
  a.equal((await save(0,'import',[r1,r2,delivered])).revision,1);
  await a.rejects(save(1,'schedule_stop',[move(r1)]),/no está completa/);
  await a.rejects(save(1,'schedule_stop',[move(r1),move(r1)]),/no está completa/);
  await a.rejects(save(0,'schedule_stop',[move(r1),move(r2)]),e=>e.code==='40001');
  await a.rejects(save(1,'schedule_stop',[move(r1,delivered.date),move(r2,delivered.date)]),/destino ya tiene/);
  a.equal((await save(1,'schedule_stop',[move(r1),move(r2)])).moved,2);
  a.deepEqual((await read()).rows.filter(r=>r.line!=='3').map(r=>[r.date,r.shipDate,r.sourcePending,r.delivered]),[['2026-12-18','2026-12-16',7,null],['2026-12-18','2026-12-16',10,null]]);
  await a.rejects(save(2,'schedule_stop',[move(r1,'2026-12-19'),move(r2,'2026-12-19')]),/control o cantidades/);
  a.equal((await save(2,'schedule_stop',[move(r1),move(r2)])).moved,0);
  a.equal((await read()).revision,2);
 }finally{await db.close();}
});
