import test from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
for(const kind of ['visitor-center','portal','scanner','reception','identity-camera','mantrap-trim','parking-detail'])test(kind+' GLB has finite normalized geometry and bounded draw calls',()=>{
 const file=readFileSync(new URL('../assets/blender/campus/'+kind+'.glb',import.meta.url));
 assert.equal(file.readUInt32LE(0),0x46546c67);assert.equal(file.readUInt32LE(4),2);assert.equal(file.readUInt32LE(8),file.length);
 const length=file.readUInt32LE(12),data=JSON.parse(file.subarray(20,20+length).toString()),binary=file.subarray(28+length);
 assert.ok(data.meshes.length<=5);assert.ok(file.length<1024*1024);
 for(const mesh of data.meshes)for(const primitive of mesh.primitives){
  const accessor=data.accessors[primitive.attributes.POSITION],view=data.bufferViews[accessor.bufferView];
  assert.equal(accessor.componentType,5126);assert.equal(accessor.type,'VEC3');
  for(let i=0;i<accessor.count;i++)for(let j=0;j<3;j++){
   const v=binary.readFloatLE((view.byteOffset||0)+(accessor.byteOffset||0)+i*(view.byteStride||12)+j*4);
   assert.ok(Number.isFinite(v));assert.ok(Math.abs(v)<1.2,'normalized coordinate out of bounds');
  }
 }
});
