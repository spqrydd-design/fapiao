// pdf.js 的后台线程：先补上旧浏览器缺的功能，再加载 pdf.js 自己的后台程序
import './polyfills.js';
import '../vendor/pdfjs/pdf.worker.min.mjs';
