const fs=require('fs'),vm=require('vm'),assert=require('assert')
const els={},get=id=>els[id]??={style:{},classList:{toggle(){}},scrollIntoView(){}}
const env={document:{getElementById:get,querySelector:get,querySelectorAll:()=>[],documentElement:{}},window:{scrollTo(){}},assert,console}
vm.runInNewContext(fs.readFileSync('static/app.js','utf8')+'\n'+fs.readFileSync('tests/cases.js','utf8'),env)
