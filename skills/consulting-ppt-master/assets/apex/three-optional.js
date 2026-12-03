/* Actual Three.js adapter; requires a separately installed, locally bundled Three.js runtime. No network loading. */
window.apexThree=function(canvas){
 const T=window.THREE;if(!T||!T.WebGLRenderer)return null;
 let renderer;try{renderer=new T.WebGLRenderer({canvas,antialias:true,alpha:true});}catch(e){return null;}
 const scene=new T.Scene(), camera=new T.PerspectiveCamera(36,1,.1,100), group=new T.Group();scene.add(group);scene.add(new T.AmbientLight(0xc7eacc,1.1));const light=new T.DirectionalLight(0xe9ffac,2.2);light.position.set(3,8,7);scene.add(light);const rim=new T.DirectionalLight(0x68a8b8,1.7);rim.position.set(-5,2,-5);scene.add(rim);
 [-2.1,2.1].forEach((x,i)=>{for(let j=0;j<3;j++){const geom=new T.BoxGeometry(2.7,.35,1.75);const mat=new T.MeshStandardMaterial({color:j===2?0xcfee48:0x295a48,roughness:.42,metalness:.28});const m=new T.Mesh(geom,mat);m.position.set(x,j*1.05-.8,0);group.add(m);const edge=new T.LineSegments(new T.EdgesGeometry(geom),new T.LineBasicMaterial({color:0x8eaf99,transparent:true,opacity:.55}));edge.position.copy(m.position);group.add(edge);}});
 for(let j=0;j<3;j++){const g=new T.BufferGeometry().setFromPoints([new T.Vector3(-.75,j*1.05-.8,0),new T.Vector3(.75,j*1.05-.8,0)]);group.add(new T.Line(g,new T.LineBasicMaterial({color:0xcfee48})));}
 let yaw=.28;return {kind:'Three.js '+T.REVISION,draw(a){yaw=a;const w=Math.max(2,canvas.clientWidth),h=Math.max(2,canvas.clientHeight);renderer.setPixelRatio(Math.min(devicePixelRatio,2));renderer.setSize(w,h,false);camera.aspect=w/h;camera.position.set(Math.sin(yaw)*10,5.2,Math.cos(yaw)*10);camera.lookAt(0,.2,0);camera.updateProjectionMatrix();renderer.render(scene,camera);},dispose(){renderer.dispose();}};
};
