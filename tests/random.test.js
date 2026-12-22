const assert = require('assert');
const R = require('../addon/js/random.js');
let seed = 42;
const rng = () => { seed = (seed * 1103515245 + 12345) % 2147483648; return seed / 2147483648; };
let n = 0;
function t(name, fn) { fn(); n++; console.log('ok -', name); }

t('边界含两端且不越界', () => {
  const r = R.generate({min:'1.00',max:'1.10',decimals:2,count:5000,allowRepeat:true}, rng);
  r.values.forEach(v => assert(v >= 1 && v <= 1.10, v));
  assert(r.texts.includes('1.00') && r.texts.includes('1.10'));
});
t('末尾0保留', () => {
  const r = R.generate({min:'3.5',max:'3.5',decimals:2,count:3,allowRepeat:true}, rng);
  assert.deepStrictEqual(r.texts, ['3.50','3.50','3.50']);
});
t('0位小数整数', () => {
  const r = R.generate({min:'1',max:'6',decimals:0,count:200,allowRepeat:true}, rng);
  r.texts.forEach(s => assert(/^[1-6]$/.test(s), s));
});
t('步长0.05', () => {
  const r = R.generate({min:'1.00',max:'2.00',decimals:2,count:500,useStep:true,step:'0.05',allowRepeat:true}, rng);
  r.values.forEach(v => assert(Math.abs(((v-1)/0.05) - Math.round((v-1)/0.05)) < 1e-9, v));
});
t('步长不整除最大值时不越界', () => {
  const r = R.generate({min:'0',max:'1.00',decimals:2,count:500,useStep:true,step:'0.30',allowRepeat:true}, rng);
  r.texts.forEach(s => assert(['0.00','0.30','0.60','0.90'].includes(s), s));
});
t('不重复', () => {
  const r = R.generate({min:'1',max:'100',decimals:0,count:100,allowRepeat:false}, rng);
  assert.strictEqual(new Set(r.texts).size, 100);
});
t('不重复候选不足报错', () => {
  assert.throws(() => R.generate({min:'1',max:'3',decimals:0,count:4,allowRepeat:false}, rng), /只有 3 个可选值/);
});
t('min>max报错', () => assert.throws(() => R.generate({min:'5',max:'1',decimals:0,count:1,allowRepeat:true}, rng), /最小值不能大于最大值/));
t('步长与小数位不兼容报错', () => assert.throws(() => R.generate({min:'1',max:'2',decimals:1,count:1,useStep:true,step:'0.05',allowRepeat:true}, rng), /不兼容/));
t('步长<=0报错', () => assert.throws(() => R.generate({min:'1',max:'2',decimals:2,count:1,useStep:true,step:'0',allowRepeat:true}, rng), /步长必须大于 0/));
t('数量上限', () => assert.throws(() => R.generate({min:'1',max:'2',decimals:0,count:10001,allowRepeat:true}, rng), /最多生成 10000/));
t('负数范围', () => {
  const r = R.generate({min:'-1.5',max:'-0.5',decimals:1,count:200,allowRepeat:true}, rng);
  r.values.forEach(v => assert(v >= -1.5 && v <= -0.5, v));
  r.texts.forEach(s => assert(/^-\d\.\d$/.test(s), s));
});
t('最小值小数位超限报错', () => assert.throws(() => R.generate({min:'1.005',max:'2',decimals:2,count:1,allowRepeat:true}, rng), /无法按当前小数位精确生成/));
console.log(n + ' random tests passed');
