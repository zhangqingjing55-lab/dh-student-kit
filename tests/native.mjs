// Run this developer test from a clean test workspace with isolated home paths.
// DH_NODE_MODULES points to the node_modules containing the pinned official CLI.
import {createRequire} from 'node:module'
import {join} from 'node:path'
import {pathToFileURL} from 'node:url'
import assert from 'node:assert/strict'
import {existsSync} from 'node:fs'
const env=process.env
assert(env.DSH_HOME && env.DSH_AGENTS_HOME && env.DH_NODE_MODULES)
const resolve=createRequire(join(env.DH_NODE_MODULES,'../package.json'))
const mod=n=>import(pathToFileURL(resolve.resolve('@deepseek-ai/'+n)))
assert.equal(resolve('@deepseek-ai/dsh/package.json').version,'0.4.0-rc.2')
const {Context}=await mod('cordis')
const {default:Registry,isModelInvocable,isUserInvocable}=await mod('dsh-skill')
const {loadBaselineInstructions}=await mod('dsh-agent-instructions')
const ctx=new Context()
try {
  await ctx.plugin(Registry)
  await ctx.plugin(await mod('dsh-skill-filesystem'),{watch:false})
  await ctx.plugin(await mod('dsh-skill-office'),{pythonEnvironment:'workspace-dependencies'})
  const cwd=process.cwd()
  const rules=await loadBaselineInstructions({cwd,maxBytes:65536})
  const catalog=await ctx.skills.list({cwd})
  const extra=process.argv[2]==='installed'?['ppt-visual','study-assistant']:[]
  assert.deepEqual(catalog.map(s=>s.name).sort(),['office',...extra])
  for(const name of extra){
    assert(rules.text.includes(name))
    const skill=await ctx.skills.get(name,{cwd})
    assert(isModelInvocable(skill) && !isUserInvocable(skill))
    assert(skill.content.length>250 && skill.description.length<500)
    if(name==='ppt-visual') for(const file of ['visuals.py','check_pptx.py'])
      assert(existsSync(join(skill.resourceBase.path,'scripts',file)))
  }
  if(!extra.length) assert(!rules?.text?.includes('dh-student-kit begin'))
  const office=await ctx.skills.get('office',{cwd})
  assert.equal(office.source,'bundled')
  assert(office.content.includes('load_workspace_dependencies'))
  console.log('DH registry OK',catalog.map(s=>s.name), 'rules bytes',Buffer.byteLength(rules?.text??''))
} finally { await ctx.fiber.dispose() }
