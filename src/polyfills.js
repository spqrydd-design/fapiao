// 给较旧的手机浏览器补上 pdf.js 用到、但它自己没带的新功能（iOS 17.4 以下、Chromium 119 以下没有）。
// 只在浏览器缺这个功能时才补，新浏览器什么都不改。
if (typeof Promise.withResolvers !== 'function') {
  Promise.withResolvers = function withResolvers() {
    let resolve, reject;
    const promise = new this((res, rej) => { resolve = res; reject = rej; });
    return { promise, resolve, reject };
  };
}
if (typeof Promise.try !== 'function') {
  Promise.try = function (fn, ...args) {
    return new this(resolve => resolve(fn(...args)));
  };
}
for (const C of [Array, Int8Array, Uint8Array, Uint8ClampedArray, Int16Array, Uint16Array, Int32Array, Uint32Array, Float32Array, Float64Array]) {
  if (typeof C.prototype.findLast !== 'function') {
    Object.defineProperty(C.prototype, 'findLast', {
      configurable: true, writable: true,
      value(fn, thisArg) { for (let i = this.length - 1; i >= 0; i--) if (fn.call(thisArg, this[i], i, this)) return this[i]; return undefined; },
    });
  }
  if (typeof C.prototype.findLastIndex !== 'function') {
    Object.defineProperty(C.prototype, 'findLastIndex', {
      configurable: true, writable: true,
      value(fn, thisArg) { for (let i = this.length - 1; i >= 0; i--) if (fn.call(thisArg, this[i], i, this)) return i; return -1; },
    });
  }
}
if (typeof ArrayBuffer.prototype.transferToFixedLength !== 'function') {
  Object.defineProperty(ArrayBuffer.prototype, 'transferToFixedLength', {
    configurable: true, writable: true,
    value(len = this.byteLength) { const out = new Uint8Array(len); out.set(new Uint8Array(this, 0, Math.min(len, this.byteLength))); return out.buffer; },
  });
}
if (typeof globalThis.structuredClone !== 'function') {
  // 只用来复制简单数据；pdf.js 在这里用到的都是普通对象/数组
  globalThis.structuredClone = v => (v === undefined ? v : JSON.parse(JSON.stringify(v)));
}
