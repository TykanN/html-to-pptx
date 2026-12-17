const fs = require('node:fs'),path=require('node:path'),os=require('node:os')
function dependency(name){try{return require.resolve(name)}catch{return null}}
function chromiumPath(){
 const override=process.env.PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH
 if(override)return override
 let pw
 try{pw=require('playwright').chromium}catch{return null}
 const own=pw.executablePath()
 const cache=process.env.PLAYWRIGHT_BROWSERS_PATH||path.join(os.homedir(),process.platform==='darwin'?'Library/Caches/ms-playwright':process.platform==='win32'?'AppData/Local/ms-playwright':'.cache/ms-playwright')
 const rev=own.match(/chromium-(\d+)/)?.[1]
 const candidates=[own]
 if(rev)for(const f of ['chrome-mac/headless_shell','chrome-linux/headless_shell','chrome-win/headless_shell.exe','chrome-headless-shell-mac-arm64/chrome-headless-shell','chrome-headless-shell-mac-x64/chrome-headless-shell','chrome-headless-shell-linux64/chrome-headless-shell'])
  candidates.unshift(path.join(cache,'chromium_headless_shell-'+rev,f))
 if(fs.existsSync(cache)){
  for(const dir of fs.readdirSync(cache).filter(d=>/^chromium_headless_shell-\d+$/.test(d)).sort((a,b)=>b.localeCompare(a,undefined,{numeric:true})))
   for(const sub of ['chrome-mac/headless_shell','chrome-linux/headless_shell','chrome-win/headless_shell.exe','chrome-headless-shell-mac-arm64/chrome-headless-shell','chrome-headless-shell-mac-x64/chrome-headless-shell','chrome-headless-shell-linux64/chrome-headless-shell'])
    candidates.push(path.join(cache,dir,sub))
 }
 return candidates.find(p=>fs.existsSync(p))||null
}
if(require.main===module)console.log(JSON.stringify({node:process.version,playwright:dependency('playwright'),chromium:chromiumPath(),artifact:dependency('@oai/artifact-tool')}))
module.exports={chromiumPath,dependency}

