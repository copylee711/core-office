import { chromium } from 'playwright'
import { pathToFileURL } from 'node:url'
import { resolve } from 'node:path'
import { readFile, copyFile, mkdtemp, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import assert from 'node:assert/strict'

const base='docs/word-tree'
const clean=await mkdtemp(resolve(tmpdir(),'word-index-'))
const browser=await chromium.launch({channel:process.env.BROWSER_CHANNEL||'chrome'})
try{
 const page=await browser.newPage()
 const errors=[]
 page.on('pageerror',e=>errors.push(e.message))
 for(const name of ['explorer.html','records.js'])await copyFile(resolve(base,name),resolve(clean,name))
 const count=(await readFile(resolve(base,'core.tsv'),'utf8')).trim().split('\n').length-1
 for(const folder of [clean,base]){
  await page.goto(pathToFileURL(resolve(folder,'explorer.html')).href)
  assert.equal(await page.locator('article').count(),count)
  const query=page.getByRole('searchbox')
  const filter=page.locator('#filter')
  await filter.selectOption({label:'待核'})
  assert.ok(await page.locator('article').count()<count)
  await filter.selectOption({index:0})
  await query.fill('N08')
  assert.equal(await page.locator('article').count(),1)
  if(folder===base&&await page.locator('img').count()){
   await page.waitForFunction(()=>Array.from(document.images).every(i=>i.naturalWidth>0),null,{timeout:5000})
  }
  for(const [i,q] of [[1,'Insert-12'],[2,'更新目录'],[3,'.uno:SplitCell']]){
   await page.locator('nav button').nth(i).click()
   await query.fill(q)
   assert.ok(await page.locator('article').count()>0,q)
  }
  await page.locator('nav button').first().click()
  for(const width of [1440,390]){
   await page.setViewportSize({width,height:844})
   assert.equal(await page.locator('article').count(),count)
   assert.ok(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth))
  }
 }
 assert.deepEqual(errors,[])
 console.log(count,'Core nodes, four sources, clean and local file views passed')
}finally{
 await browser.close()
 await rm(clean,{recursive:true,force:true})
}
