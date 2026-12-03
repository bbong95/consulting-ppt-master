// Run in an authorized connected local development environment after `npm install --save-exact three@0.180.0 esbuild@0.25.10`.
// The input HTML stays offline; the generated output embeds the official Three.js bundle.
import {build} from 'esbuild';import {readFile,writeFile} from 'node:fs/promises';
const [input,output]=process.argv.slice(2);if(!input||!output)throw Error('Usage: node bundle-three.mjs input.html output.html');
const result=await build({stdin:{contents:'import * as THREE from "three";window.THREE=THREE;',resolveDir:process.cwd()},bundle:true,write:false,minify:true,format:'iife',legalComments:'inline'});let doc=await readFile(input,'utf8');const marker='<!-- THREE_BUNDLE_PLACEHOLDER -->';if(!doc.includes(marker))throw Error('Missing bundle marker');const js=result.outputFiles[0].text.replace(/<\/script/gi,'<\\/script');doc=doc.replace(marker,`<script>${js}</script>`);await writeFile(output,doc);console.log('Embedded Three.js; run browser QA before use.');
