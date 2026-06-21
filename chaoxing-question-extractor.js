// ==UserScript==
// @name         超星学习通作业题目提取工具
// @namespace    http://tampermonkey.net/
// @version      1.8
// @description  提取超星学习通作业题目
// @author       Assistant
// @match        *://*.chaoxing.com/mooc-ans/mooc2/work/view*
// @match        *://*.chaoxing.com/exam-ans*
// @match        *://mooc1.chaoxing.com/exam-ans*
// @grant        none
// @require      https://unpkg.com/docx@7.8.2/build/index.js
// @require      https://unpkg.com/file-saver@2.0.5/dist/FileSaver.min.js
// ==/UserScript==

(function() {
    'use strict';

    // === 基础工具函数 ===
    function waitForElement(selector, timeout = 10000) {
        return new Promise((resolve, reject) => {
            const startTime = Date.now();
            function check() {
                const element = document.querySelector(selector);
                if (element) resolve(element);
                else if (Date.now() - startTime > timeout) reject(new Error(`元素 ${selector} 未找到`));
                else setTimeout(check, 100);
            }
            check();
        });
    }

    // === 数据结构 ===
    class ImageInfo {
        constructor(src, alt = '', width = '', height = '') {
            this.src = src; this.alt = alt; this.width = width; this.height = height;
        }
    }

    class Question {
        constructor() {
            this.type = ''; this.number = ''; this.content = ''; this.contentImages = [];
            this.options = []; this.optionImages = [];
            this.myAnswer = ''; this.correctAnswer = ''; this.score = '';
            this.isCorrect = false; this.analysis = ''; this.analysisImages = [];
        }
    }

    // === 题目解析器 ===
    class QuestionParser {
        constructor() { this.questions = []; }

        parseAllQuestions() {
            this.questions = [];
            document.querySelectorAll('.questionLi').forEach((container, index) => {
                try {
                    const q = this.parseQuestion(container, index + 1);
                    if (q) this.questions.push(q);
                } catch (e) { console.error(e); }
            });
            return this.questions;
        }

        extractImages(element) {
            const images = [];
            if (!element) return images;
            element.querySelectorAll('img').forEach(img => {
                const src = img.getAttribute('src') || img.getAttribute('data-original');
                if (src) images.push(new ImageInfo(src, img.alt, img.width, img.height));
            });
            return images;
        }

        getTextContent(element) {
            if (!element) return '';
            const cloned = element.cloneNode(true);
            cloned.querySelectorAll('img').forEach((img, i) => {
                const span = document.createElement('span');
                span.textContent = `[图片${i + 1}]`;
                img.parentNode.replaceChild(span, img);
            });
            return cloned.textContent.replace(/\s+/g, ' ').trim();
        }

        parseQuestion(container, index) {
            const q = new Question();
            const titleEl = container.querySelector('.mark_name');
            if (titleEl) {
                const text = titleEl.textContent.trim();
                // 兼容全角/半角括号，并对常见题型做关键词兜底
                const typeMatch = text.match(/[(（]\s*(.*?题)\s*[)）]/);
                const numMatch = text.match(/^(\d+)\s*[.．、]/);
                if (typeMatch) {
                    q.type = typeMatch[1];
                } else {
                    const keyword = ['单选', '多选', '判断', '填空', '简答', '论述', '名词解释'].find(k => text.includes(k));
                    q.type = keyword ? keyword + '题' : '未知题型';
                }
                q.number = numMatch ? numMatch[1] : index.toString();
            }

            const contentEl = container.querySelector('.qtContent');
            if (contentEl) {
                q.content = this.getTextContent(contentEl);
                q.contentImages = this.extractImages(contentEl);
            }

            container.querySelectorAll('.mark_letter li, .qtDetail li').forEach((opt, i) => {
                const text = this.getTextContent(opt);
                if (text) {
                    q.options.push(text);
                    const imgs = this.extractImages(opt);
                    if (imgs.length) q.optionImages.push({ optionIndex: i, images: imgs });
                }
            });

            const getAns = (sel) => {
                const arr = [];
                container.querySelectorAll(sel).forEach(el => {
                    const t = el.textContent.replace(/\s+/g, ' ').trim();
                    if(t) arr.push(t);
                });
                return arr.join(',');
            };

            q.myAnswer = getAns('.stuAnswerContent');
            q.correctAnswer = getAns('.rightAnswerContent');
            
            const cleanAns = (ans) => ans.replace(/正确答案[:：]\s*/g, '').replace(/我的答案[:：]\s*/g, '').trim();
            q.myAnswer = cleanAns(q.myAnswer);
            q.correctAnswer = cleanAns(q.correctAnswer);

            const analysisEl = container.querySelector('.qtAnalysis');
            if (analysisEl) {
                q.analysis = this.getTextContent(analysisEl);
                q.analysisImages = this.extractImages(analysisEl);
            }
            const scoreEl = container.querySelector('.totalScore i');
            if (scoreEl) q.score = scoreEl.textContent.trim();
            q.isCorrect = !!container.querySelector('.marking_dui');

            return q;
        }

        getWorkTitle() {
            const el = document.querySelector('.mark_title');
            return el ? el.textContent.replace(/\s+/g, ' ').trim() : '作业题目';
        }

        getStatistics() {
            const stats = { totalQuestions: this.questions.length, correctCount: 0, totalScore: '0', maxScore: '0', totalImages: 0 };
            stats.correctCount = this.questions.filter(q => q.isCorrect).length;
            this.questions.forEach(q => stats.totalImages += (q.contentImages.length + q.analysisImages.length));
            return stats;
        }
    }

    // === Word 生成器 ===
    class WordGenerator {
        constructor() {
            this.docx = window.docx;
            this.saveAs = window.saveAs || saveAs;
            this.imageCache = new Map();
        }

        async downloadImage(url) {
            if (this.imageCache.has(url)) return this.imageCache.get(url);
            try {
                const res = await fetch(url);
                const blob = await res.blob();
                this.imageCache.set(url, blob);
                return blob;
            } catch (e) { return null; }
        }

        // 答案转换逻辑
        convertAnswerToLetter(answer, options, type) {
            if (!answer) return " ";
            answer = answer.trim();

            if (type.includes('判断')) {
                // 考试宝也识别“对/错”，这里为了统一我们转为对错汉字，或者保留 A/B
                if (['对', '正确', '√', 'True'].some(k => answer.includes(k))) return '对';
                if (['错', '错误', '×', 'False'].some(k => answer.includes(k))) return '错';
                if (answer === 'A') return '对';
                if (answer === 'B') return '错';
            }

            if (/^[A-Z\s,]+$/.test(answer) && answer.length < 10) return answer;

            if (options && options.length > 0) {
                const ansParts = answer.split(/[,，;；]/);
                const matchedLetters = [];
                for (let part of ansParts) {
                    part = part.trim();
                    if (!part) continue;
                    let foundIndex = -1;
                    for (let i = 0; i < options.length; i++) {
                        let optContent = options[i].replace(/^[A-Z][\.\s、]\s*/, '').trim();
                        if (optContent === part || (optContent.length > 2 && optContent.includes(part)) || (part.length > 2 && part.includes(optContent))) {
                            foundIndex = i;
                            break;
                        }
                    }
                    if (foundIndex !== -1) matchedLetters.push(String.fromCharCode(65 + foundIndex));
                    else matchedLetters.push(part);
                }
                if (matchedLetters.length > 0) {
                    if (matchedLetters.every(l => /^[A-Z]$/.test(l))) return matchedLetters.sort().join('');
                    return matchedLetters.join(',');
                }
            }
            return answer;
        }

        async createImagesParagraphs(images) {
            const paragraphs = [];
            for (const img of images) {
                try {
                    const blob = await this.downloadImage(img.src);
                    if (blob) {
                        paragraphs.push(new this.docx.Paragraph({
                            children: [new this.docx.ImageRun({ data: blob, transformation: { width: 300, height: 200 } })],
                            alignment: this.docx.AlignmentType.CENTER
                        }));
                    }
                } catch (e) {}
            }
            return paragraphs;
        }

        // === 考试宝专用格式生成器 ===
        async generateKaoshibaoWord(questions, title) {
            const children = [];

            // 1. 题目归类
            const groups = {
                single: { name: '单选题', items: [] },
                multi:  { name: '多选题', items: [] },
                judge:  { name: '判断题', items: [] },
                fill:   { name: '填空题', items: [] },
                other:  { name: '其他题', items: [] }
            };

            questions.forEach(q => {
                if (q.type.includes('单选')) groups.single.items.push(q);
                else if (q.type.includes('多选')) groups.multi.items.push(q);
                else if (q.type.includes('判断')) groups.judge.items.push(q);
                else if (q.type.includes('填空')) groups.fill.items.push(q);
                else groups.other.items.push(q);
            });

            // 2. 遍历分组生成内容
            const sectionOrder = ['single', 'multi', 'judge', 'fill', 'other'];
            
            // 标题
            children.push(new this.docx.Paragraph({
                children: [new this.docx.TextRun({ text: title, bold: true, size: 32 })],
                alignment: this.docx.AlignmentType.CENTER,
                spacing: { after: 400 }
            }));

            for (const key of sectionOrder) {
                const group = groups[key];
                if (group.items.length === 0) continue;

                // 题型大标题 (例如：一、单选题)
                children.push(new this.docx.Paragraph({
                    children: [new this.docx.TextRun({ text: group.name, bold: true, size: 28 })],
                    spacing: { before: 300, after: 200 }
                }));

                // 遍历该类型下的题目
                for (let i = 0; i < group.items.length; i++) {
                    const q = group.items[i];
                    let rawAnswer = q.correctAnswer || q.myAnswer || " ";
                    let finalAnswer = this.convertAnswerToLetter(rawAnswer, q.options, q.type);

                    // 考试宝格式：填空题不能用横线，用括号
                    let cleanContent = q.content;
                    if (key === 'fill') {
                        cleanContent = cleanContent.replace(/_+/g, '（）'); // 将下划线替换为全角括号
                    }

                    // 1. 题目行 (序号. 题目内容)
                    // 注意：不再包含答案，答案要换行
                    children.push(new this.docx.Paragraph({
                        children: [
                            new this.docx.TextRun({
                                text: `${i + 1}. ${cleanContent}`, // 重新编号，从1开始
                                bold: true
                            })
                        ],
                        spacing: { before: 100, after: 60 }
                    }));

                    // 图片
                    if (q.contentImages.length > 0) {
                        const imgs = await this.createImagesParagraphs(q.contentImages);
                        children.push(...imgs);
                    }

                    // 2. 选项行
                    if (q.options.length > 0) {
                        for (let j = 0; j < q.options.length; j++) {
                            // 确保选项以 A. 或 A、开头
                            let optText = q.options[j].trim();
                            // 如果选项原本没有字母（比如直接是内容），或者格式不对，强制修正
                            // 这里简单处理：如果选项不以 "A." "A、" 开头，就加上
                            const letter = String.fromCharCode(65 + j);
                            if (!/^[A-Z][\.\、]/.test(optText)) {
                                // 移除可能存在的 "A " 或 "(A)"
                                optText = optText.replace(/^(\([A-Z]\)|[A-Z]\s)/, '').trim();
                                optText = `${letter}. ${optText}`;
                            }

                            children.push(new this.docx.Paragraph({
                                children: [ new this.docx.TextRun({ text: optText }) ],
                                indent: { left: 0 },
                                spacing: { after: 0, line: 240 }
                            }));
                        }
                    }

                    // 3. 答案行 (必须另起一行，格式：答案：A)
                    children.push(new this.docx.Paragraph({
                        children: [
                            new this.docx.TextRun({
                                text: `答案：${finalAnswer}`,
                                bold: true,
                                color: "FF0000"
                            })
                        ],
                        spacing: { before: 60, after: 100 }
                    }));

                    // 4. 解析 (可选，考试宝支持)
                    if (q.analysis) {
                        children.push(new this.docx.Paragraph({
                            children: [ new this.docx.TextRun({ text: `解析：${q.analysis}`, color: "888888", size: 20 }) ]
                        }));
                    }
                    
                    // 题与题之间空一行
                    children.push(new this.docx.Paragraph({ text: "" }));
                }
            }

            return new this.docx.Document({
                sections: [{ properties: {}, children: children }]
            });
        }

        async downloadWord(doc, filename) {
            try {
                const blob = await this.docx.Packer.toBlob(doc);
                saveAs(blob, `${filename}.docx`);
                return true;
            } catch (e) { return false; }
        }
    }

    // === UI 界面 ===
    class ExtractorUI {
        constructor() {
            this.parser = new QuestionParser();
            this.wordGenerator = new WordGenerator();
        }

        createUI() {
            const div = document.createElement('div');
            div.id = 'cx-tool-ui';
            div.innerHTML = `
                <style>
                    #cx-tool-ui { position: fixed; top: 100px; right: 20px; width: 300px; background: white; padding: 20px; border-radius: 8px; box-shadow: 0 4px 12px rgba(0,0,0,0.15); z-index: 99999; display: none; font-family: sans-serif; }
                    #cx-tool-ui.show { display: block; }
                    .cx-btn { display: block; width: 100%; padding: 10px; margin: 8px 0; border: none; border-radius: 4px; color: white; cursor: pointer; font-size: 14px; text-align: left; padding-left: 20px;}
                    .btn-blue { background: #409EFF; text-align: center; padding-left: 0; } 
                    .btn-orange { background: #E6A23C; } .btn-orange:hover { background: #ebb563; }
                    .btn-purple { background: #6f42c1; } .btn-purple:hover { background: #8359d1; }
                    .btn-green { background: #67C23A; } .btn-green:hover { background: #85ce61; }
                    .cx-close { position: absolute; top: 10px; right: 10px; cursor: pointer; color: #999; }
                    .cx-tip { font-size: 12px; color: #999; margin-bottom: 5px; }
                </style>
                <div class="cx-close" onclick="document.getElementById('cx-tool-ui').classList.remove('show')">✕</div>
                <h3 style="margin-top:0">题目提取 v1.8</h3>
                <div id="cx-msg" style="color:#67C23A;font-size:12px;height:20px;"></div>

                <div class="cx-tip">👇 自动解析题目并导出 (自动分类/答案换行)</div>
                <button class="cx-btn btn-blue" onclick="window.cxTool.exportDefault()">
                    导出默认格式
                </button>
            `;
            document.body.appendChild(div);
            
            const floatBtn = document.createElement('div');
            floatBtn.innerHTML = '📝';
            floatBtn.style.cssText = 'position:fixed;bottom:100px;right:20px;width:50px;height:50px;background:#E6A23C;color:white;border-radius:50%;text-align:center;line-height:50px;font-size:24px;cursor:pointer;z-index:99998;box-shadow:0 2px 10px rgba(0,0,0,0.2);';
            floatBtn.onclick = () => document.getElementById('cx-tool-ui').classList.add('show');
            document.body.appendChild(floatBtn);
        }

        // 解析题目 + 导出默认格式（合并为一步）
        async exportDefault() {
            this.msg('正在解析...');
            try {
                this.questions = this.parser.parseAllQuestions();
                if(!this.questions.length) throw new Error('未找到题目');
                this.msg(`解析成功: ${this.questions.length}题，正在生成文档...`);

                const title = this.parser.getWorkTitle();
                const doc = await this.wordGenerator.generateKaoshibaoWord(this.questions, title);
                await this.wordGenerator.downloadWord(doc, title);
                this.msg('下载成功!');
            } catch(e) {
                this.msg('导出失败: ' + e.message, 'red');
            }
        }

        msg(txt, color='#67C23A') {
            const el = document.getElementById('cx-msg');
            el.style.color = color;
            el.textContent = txt;
        }

        init() {
            const check = setInterval(() => {
                if(window.docx && window.saveAs) {
                    clearInterval(check);
                    this.createUI();
                    window.cxTool = this;
                    console.log('Chaoxing Tool Loaded');
                }
            }, 500);
        }
    }

    new ExtractorUI().init();
})();