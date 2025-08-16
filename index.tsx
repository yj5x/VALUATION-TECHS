/**
 * @license
 * Copyright 2025 Google LLC
 * SPDX-License-Identifier: Apache-2.0
 */

import { GoogleGenAI, Type } from "@google/genai";
import * as XLSX from 'xlsx';
import { uploadDataToGoogleSheet } from "./google-api-handler";

const ai = new GoogleGenAI({ apiKey: process.env.API_KEY });

// --- DOM Elements (Audit Page) ---
const pageAudit = document.getElementById('page-audit') as HTMLDivElement;
const navAudit = document.getElementById('nav-audit') as HTMLAnchorElement;
const dropZone = document.getElementById('drop-zone') as HTMLDivElement;
const fileInput = document.getElementById('file-input') as HTMLInputElement;
const fileNameDisplay = document.getElementById('file-name') as HTMLParagraphElement;
const analyzeButton = document.getElementById('analyze-button') as HTMLButtonElement;
const uploadContainer = document.getElementById('upload-container') as HTMLDivElement;
const loadingContainer = document.getElementById('loading-container') as HTMLDivElement;
const resultsContainer = document.getElementById('results-container') as HTMLDivElement;
const loadingMessage = document.getElementById('loading-message') as HTMLParagraphElement;

// --- DOM Elements (Verification Page) ---
const pageVerify = document.getElementById('page-verify') as HTMLDivElement;
const navVerify = document.getElementById('nav-verify') as HTMLAnchorElement;
const verifyDropZone = document.getElementById('verify-drop-zone') as HTMLDivElement;
const verifyFileInput = document.getElementById('verify-file-input') as HTMLInputElement;
const verifyFileNameDisplay = document.getElementById('verify-file-name') as HTMLParagraphElement;
const verifyButton = document.getElementById('verify-button') as HTMLButtonElement;
const verifyUploadContainer = document.getElementById('verify-upload-container') as HTMLDivElement;
const verifyLoadingContainer = document.getElementById('verify-loading-container') as HTMLDivElement;
const verifyResultsContainer = document.getElementById('verify-results-container') as HTMLDivElement;
const verifyLoadingMessage = document.getElementById('verify-loading-message') as HTMLParagraphElement;

// --- DOM Elements (Static Pages) ---
const pageJoin = document.getElementById('page-join') as HTMLDivElement;
const pageRequest = document.getElementById('page-request') as HTMLDivElement;
const navJoin = document.getElementById('nav-join') as HTMLAnchorElement;
const navRequest = document.getElementById('nav-request') as HTMLAnchorElement;
const openJoinFormBtn = document.getElementById('open-join-form-btn') as HTMLButtonElement;
const openRequestFormBtn = document.getElementById('open-request-form-btn') as HTMLButtonElement;

// --- App State ---
let selectedFiles: File[] = [];
let selectedVerifyFiles: File[] = [];
const allPages = [pageAudit, pageVerify, pageJoin, pageRequest];
const allNavLinks = [navAudit, navVerify, navJoin, navRequest];

// --- Mappings and Schema for AI (Audit) ---
const RESULTS_MAP: Record<string, string> = {
  evaluatorName: 'اسم المقيم',
  membershipNumber: 'رقم العضوية',
  membershipCategory: 'فئة العضوية',
  licenseNumber: 'رقم الترخيص',
  evaluatorEmail: 'البريد الإلكتروني للمقيم',
  ownerName: 'اسم مالك العقار',
  evaluationPurpose: 'الغرض من التقييم',
  propertyType: 'نوع العقار',
  propertyArea: 'مساحة العقار',
  propertyCity: 'مدينة العقار',
  propertyDistrict: 'الحي',
  planNumber: 'رقم المخطط',
  deedNumber: 'رقم الصك',
  landUse: 'استخدام الأرض',
  marketValue: 'القيمة السوقية للعقار',
  propertyCoordinates: 'إحداثيات العقار',
  restrictions: 'القيود',
};
const IMAGE_DATA_MAP: Record<string, string> = {
  deedImage: 'صورة الصك',
  licenseImage: 'صورة الترخيص',
  membershipImage: 'صورة العضوية',
  propertyExteriorImage: 'صورة للعقار خارجية',
  propertyInteriorImage: 'صورة للعقار داخلية',
  siteAerialImage: 'صورة جوية للموقع',
};
const SINGLE_PROPERTY_SCHEMA = {
  type: Type.OBJECT,
  properties: {
    evaluatorName: { type: Type.STRING, description: "اسم المقيّم الكامل كما هو مكتوب في التقرير" },
    membershipNumber: { type: Type.STRING, description: 'رقم عضوية المقيّم' },
    membershipCategory: { type: Type.STRING, description: 'فئة عضوية المقيّم' },
    licenseNumber: { type: Type.STRING, description: 'رقم ترخيص المقيّم' },
    evaluatorEmail: { type: Type.STRING, description: 'البريد الإلكتروني للمقيّم' },
    propertyType: { type: Type.STRING, description: 'نوع العقار المقدم في التقرير' },
    propertyArea: { type: Type.STRING, description: 'مساحة العقار. قم بتوحيد الوحدة إلى "م2" مع استخدام الأرقام العربية الغربية (0-9). على سبيل المثال: "150 م2"' },
    propertyCity: { type: Type.STRING, description: 'مدينة العقار' },
    propertyDistrict: { type: Type.STRING, description: 'حي العقار' },
    planNumber: { type: Type.STRING, description: 'رقم المخطط' },
    propertyCoordinates: { type: Type.STRING, description: 'إحداثيات العقار (خطوط الطول والعرض)' },
    ownerName: { type: Type.STRING, description: 'اسم مالك العقار' },
    evaluationPurpose: { type: Type.STRING, description: 'الغرض من التقييم' },
    marketValue: { type: Type.STRING, description: 'القيمة السوقية الإجمالية للعقار بالعملة' },
    deedNumber: { type: Type.STRING, description: 'رقم صك الملكية' },
    landUse: { type: Type.STRING, description: 'استخدام الأرض المحدد في الصك أو التقرير' },
    restrictions: { type: Type.STRING, description: 'أي قيود أو شروط مفروضة على العقار' },
    deedImage: { type: Type.STRING, description: "صف بإيجاز محتوى صورة صك الملكية. إذا لم يتم العثور عليها، أرجع النص الحرفي 'غير موجود'."},
    licenseImage: { type: Type.STRING, description: "صف بإيجاز محتوى صورة ترخيص المقيّم. إذا لم يتم العثور عليها، أرجع النص الحرفي 'غير موجود'."},
    membershipImage: { type: Type.STRING, description: "صف بإيجاز محتوى صورة شهادة عضوية المقيّم. إذا لم يتم العثور عليها، أرجع النص الحرفي 'غير موجود'."},
    propertyExteriorImage: { type: Type.STRING, description: "صف بإيجاز محتوى الصورة الفوتوغرافية الخارجية للعقار. إذا لم يتم العثور عليها، أرجع النص الحرفي 'غير موجود'." },
    propertyInteriorImage: { type: Type.STRING, description: "صف بإيجاز محتوى الصورة الفوتوغرافية الداخلية للعقار. إذا لم يتم العثور عليها، أرجع النص الحرفي 'غير موجود'." },
    siteAerialImage: { type: Type.STRING, description: "صف بإيجاز محتوى الصورة الجوية لموقع العقار. إذا لم يتم العثور عليها، أرجع النص الحرفي 'غير موجود'." },
  },
  required: [...Object.keys(RESULTS_MAP), ...Object.keys(IMAGE_DATA_MAP)]
};
const RESPONSE_SCHEMA = { type: Type.ARRAY, items: SINGLE_PROPERTY_SCHEMA };

// --- Mappings and Schema for AI (Verification) ---
const PROFESSIONAL_REQUIREMENTS: Record<string, string> = {
    valuerIdentity: "هوية وصفة المقيم وتوقيعه",
    valuationDate: "تاريخ التقييم وتاريخ المعاينة",
    reportObjective: "الهدف من التقرير ونطاق العمل",
    clientIdentity: "هوية العميل والجهات المستخدمة للتقرير",
    propertyRights: "الحقوق العقارية موضوع التقييم",
    propertyDescription: "وصف تفصيلي للعقار ومكوناته",
    analysisMethod: "أسلوب التقييم المستخدم والأساس المنطقي",
    finalValue: "القيمة النهائية للعقار والتوصيات",
};
const REGULATORY_REQUIREMENTS: Record<string, string> = {
    complianceStatement: "إقرار الالتزام بمعايير التقييم الدولية",
    independenceStatement: "إقرار عدم وجود مصلحة شخصية للمقيم",
    taqeemStandards: "الإشارة إلى الالتزام بأنظمة الهيئة السعودية للمقيمين",
    highestBestUse: "تحليل أعلى وأفضل استخدام للعقار",
    marketAnalysis: "تحليل السوق العقاري ذي الصلة",
    deedInfo: "بيانات الصك أو الوثيقة الرسمية للعقار",
    propertyBoundaries: "حدود وأطوال العقار وموقعه",
    assumptions: "الافتراضات والظروف المقيدة للتقييم",
};
const verificationSchemaProperties: Record<string, { type: Type, description: string }> = {};
[...Object.keys(PROFESSIONAL_REQUIREMENTS), ...Object.keys(REGULATORY_REQUIREMENTS)].forEach(key => {
    verificationSchemaProperties[key] = {
        type: Type.STRING,
        description: `هل هذا البند موجود؟ أجب بـ "موجود" أو "غير موجود" فقط.`
    };
});
const SINGLE_VERIFICATION_SCHEMA = {
    type: Type.OBJECT,
    properties: verificationSchemaProperties,
    required: Object.keys(verificationSchemaProperties)
};
const VERIFICATION_RESPONSE_SCHEMA = { type: Type.ARRAY, items: SINGLE_VERIFICATION_SCHEMA };


// --- Navigation Handling ---
function showPage(pageToShow: HTMLElement) {
    allPages.forEach(page => page.classList.toggle('hidden', page !== pageToShow));
    const linkId = `nav-${pageToShow.id.split('-')[1]}`;
    allNavLinks.forEach(link => link.classList.toggle('active', link.id === linkId));
    window.scrollTo(0, 0);
}
navAudit.addEventListener('click', (e) => { e.preventDefault(); showPage(pageAudit); });
navVerify.addEventListener('click', (e) => { e.preventDefault(); showPage(pageVerify); });
navJoin.addEventListener('click', (e) => { e.preventDefault(); showPage(pageJoin); });
navRequest.addEventListener('click', (e) => { e.preventDefault(); showPage(pageRequest); });


// --- Form Handlers ---
openJoinFormBtn.addEventListener('click', () => {
    window.open('https://docs.google.com/forms/d/17xmxX50GNl2wpcL77krNnWvCT04rJnf9fkQo9oWj2QE/prefill', '_blank');
});
openRequestFormBtn.addEventListener('click', () => {
    window.open('https://docs.google.com/forms/d/e/1FAIpQLSfx3sQi4_ISGhePJBggfEyyHW5kWOcYngDEyBi4tTRFhdLhzg/viewform?usp=header', '_blank');
});

// --- General Helper Functions ---
function fileToGenerativePart(file: File) {
    return new Promise<{ inlineData: { data: string; mimeType: string } }>((resolve, reject) => {
        const reader = new FileReader();
        reader.readAsDataURL(file);
        reader.onload = () => {
            const base64Data = (reader.result as string).split('base64,')[1];
            resolve({
                inlineData: {
                    data: base64Data,
                    mimeType: file.type,
                },
            });
        };
        reader.onerror = (err) => reject(err);
    });
}
function filterPDFFiles(files: FileList | null): File[] {
    if (!files) return [];
    return Array.from(files).filter(file => {
        if (file.type !== 'application/pdf') {
            alert(`الملف '${file.name}' ليس من نوع PDF وسيتم تجاهله.`);
            return false;
        }
        return true;
    });
}


// --- File Handling and Analysis (AUDIT) ---
dropZone.addEventListener('click', () => fileInput.click());
dropZone.addEventListener('dragover', (e) => { e.preventDefault(); dropZone.classList.add('dragover'); });
dropZone.addEventListener('dragleave', () => dropZone.classList.remove('dragover'));
dropZone.addEventListener('drop', (e) => { e.preventDefault(); dropZone.classList.remove('dragover'); handleFiles(e.dataTransfer?.files); });
fileInput.addEventListener('change', (e) => handleFiles((e.target as HTMLInputElement).files));
analyzeButton.addEventListener('click', () => { if (selectedFiles.length > 0) startAnalysis(selectedFiles); });

function handleFiles(files: FileList | null) {
    selectedFiles = filterPDFFiles(files);
    if (selectedFiles.length > 0) {
        fileNameDisplay.textContent = `${selectedFiles.length} ملفات تم اختيارها`;
        analyzeButton.disabled = false;
    } else {
        fileNameDisplay.textContent = '';
        analyzeButton.disabled = true;
    }
    resultsContainer.innerHTML = '';
    resultsContainer.classList.add('hidden');
}

function setUIState(state: 'upload' | 'loading' | 'results', page: 'audit' | 'verify') {
    const containers = {
        audit: { upload: uploadContainer, loading: loadingContainer, results: resultsContainer },
        verify: { upload: verifyUploadContainer, loading: verifyLoadingContainer, results: verifyResultsContainer }
    };
    const target = containers[page];
    target.upload.classList.toggle('hidden', state !== 'upload');
    target.loading.classList.toggle('hidden', state !== 'loading');
    target.results.classList.toggle('hidden', state !== 'results');
}

async function startAnalysis(files: File[]) {
    setUIState('loading', 'audit');
    resultsContainer.innerHTML = '';
    const allAnalysisResults: { file: File, reports: any[], error?: string }[] = [];
    let allReportsForSheet: any[] = [];

    for (let i = 0; i < files.length; i++) {
        const file = files[i];
        loadingMessage.textContent = `جاري تحليل الملف ${i + 1} من ${files.length}: ${file.name}...`;
        try {
            const result = await analyzeSinglePdf(file);
            allAnalysisResults.push({ file, ...result });
            if (result.reports) {
                allReportsForSheet.push(...result.reports);
            }
        } catch (error) {
            const errorMessage = error instanceof Error ? error.message : String(error);
            console.error(`Error analyzing file ${file.name}:`, error);
            allAnalysisResults.push({ file, reports: [], error: errorMessage });
        }
    }

    renderAllResults(allAnalysisResults);
    setUIState('results', 'audit');

    if (allReportsForSheet.length > 0) {
        const statusElement = document.getElementById('google-sheets-status');
        if (statusElement) {
            const allHeadersMap = { ...RESULTS_MAP, ...IMAGE_DATA_MAP };
            const requirementKeys = Object.keys(allHeadersMap);
            const totalRequirements = requirementKeys.length;
            allReportsForSheet.forEach(report => {
                const metCount = requirementKeys.reduce((acc, key) => {
                    const value = report[key];
                    return (value && value !== 'غير موجود') ? acc + 1 : acc;
                }, 0);
                report.requirementsMet = `${metCount}/${totalRequirements}`;
            });
            const headersForSheet = { ...allHeadersMap, requirementsMet: 'إتمام المتطلبات' };
            uploadDataToGoogleSheet(allReportsForSheet, headersForSheet).then(message => {
                statusElement.textContent = message;
            });
        }
    }
}

async function analyzeSinglePdf(file: File): Promise<{ reports: any[] }> {
    const filePart = await fileToGenerativePart(file);
    const aiResponse = await ai.models.generateContent({
        model: "gemini-2.5-flash",
        contents: [
            {
                parts: [
                    { text: "أنت خبير في تحليل تقارير التقييم العقاري باللغة العربية. مهمتك هي تحليل ملف PDF المرفق بدقة واستخراج جميع تقارير العقارات الموجودة فيه. يجب أن يكون تحليلك متسقًا وحتميًا؛ لنفس الملف، يجب أن تُرجع دائمًا نفس النتيجة تمامًا. أرجع النتائج كمصفوفة (array) من كائنات JSON، حيث يمثل كل كائن تقريراً واحداً. ابحث بدقة عن البريد الإلكتروني للمقيّم واستخرجه. إذا كانت معلومة غير موجودة، أرجع قيمة 'غير موجود'. بالنسبة للصور المطلوبة، صف محتوى كل صورة بإيجاز في الحقل المخصص لها. إذا لم تجد صورة معينة، أرجع القيمة 'غير موجود' في حقلها. ملاحظة هامة: تأكد من أن جميع الأرقام المكتوبة في المخرجات (مثل أرقام الهواتف، القيم، المساحات) تستخدم الأرقام العربية الغربية (0, 1, 2, 3, 4, 5, 6, 7, 8, 9)." },
                    filePart
                ]
            }
        ],
        config: {
            responseMimeType: "application/json",
            responseSchema: RESPONSE_SCHEMA,
            temperature: 0,
        },
    });
    const resultJson = JSON.parse(aiResponse.text.trim());
    if (!Array.isArray(resultJson)) throw new Error("AI response is not an array.");
    return { reports: resultJson };
}


// --- UI Rendering (AUDIT) ---
function createMapLink(coords: string): string | null {
    if (!coords || typeof coords !== 'string' || coords.toLowerCase() === 'غير موجود') return null;
    const numbers = coords.match(/-?\d+\.?\d*/g);
    if (numbers && numbers.length >= 2) {
        return `https://www.google.com/maps?q=${numbers[0]},${numbers[1]}`;
    }
    return null;
}

function renderAllResults(results: { file: File, reports: any[], error?: string }[]) {
    resultsContainer.innerHTML = '';
    const allReports = results.flatMap(r => r.reports);
    const mainTitle = document.createElement('h2');
    mainTitle.textContent = `نتائج التحليل لـ ${results.length} ملفات`;
    resultsContainer.appendChild(mainTitle);
    if (allReports.length > 0) {
        const actionBar = document.createElement('div');
        actionBar.className = 'action-bar';
        const downloadButton = document.createElement('button');
        downloadButton.textContent = `تنزيل كل التقارير (${allReports.length}) كـ Excel`;
        downloadButton.className = 'btn-primary';
        downloadButton.onclick = () => downloadReportAsXLSX(allReports);
        actionBar.appendChild(downloadButton);
        resultsContainer.appendChild(actionBar);
        const sheetsStatus = document.createElement('p');
        sheetsStatus.id = 'google-sheets-status';
        sheetsStatus.className = 'google-sheets-status';
        resultsContainer.appendChild(sheetsStatus);
    }
    results.forEach(result => {
        const fileResultContainer = document.createElement('div');
        fileResultContainer.className = 'file-result-container';
        const fileTitle = document.createElement('h3');
        fileTitle.className = 'file-result-title';
        fileTitle.textContent = `نتائج الملف: ${result.file.name}`;
        fileResultContainer.appendChild(fileTitle);
        if (result.error) {
            const errorP = document.createElement('p');
            errorP.className = 'error-message';
            errorP.textContent = `فشل تحليل الملف: ${result.error}`;
            fileResultContainer.appendChild(errorP);
        } else {
            renderReportsForFile(fileResultContainer, result.reports);
        }
        resultsContainer.appendChild(fileResultContainer);
    });
}

function renderReportsForFile(container: HTMLElement, reports: any[]) {
    if (reports.length === 0) {
        const noReportsP = document.createElement('p');
        noReportsP.textContent = 'لم يتم العثور على تقارير في هذا الملف.';
        container.appendChild(noReportsP);
        return;
    }

    const allHeadersMap = { ...RESULTS_MAP, ...IMAGE_DATA_MAP };
    const requirementKeys = Object.keys(allHeadersMap);
    const totalRequirements = requirementKeys.length;

    reports.forEach((reportData, index) => {
        const accordion = document.createElement('details');
        accordion.className = 'report-accordion';
        if (index === 0) accordion.open = true;

        const summary = document.createElement('summary');
        summary.textContent = `تقرير ${index + 1}: ${reportData.propertyType || 'عقار'} في ${reportData.propertyCity || 'مدينة غير محددة'}`;
        accordion.appendChild(summary);

        const content = document.createElement('div');
        content.className = 'report-content';

        const metCount = requirementKeys.reduce((acc, key) => {
            const value = reportData[key];
            return (value && value.trim() !== 'غير موجود') ? acc + 1 : acc;
        }, 0);
        const percentage = totalRequirements > 0 ? (metCount / totalRequirements) * 100 : 0;

        const requirementsSummary = document.createElement('div');
        requirementsSummary.className = 'requirements-summary';
        requirementsSummary.innerHTML = `
            <div class="requirements-label">
                <strong>إتمام المتطلبات</strong>
                <span>${metCount} / ${totalRequirements}</span>
            </div>
            <div class="progress-bar">
                <div class="progress-bar-fill" style="width: ${percentage}%;"></div>
            </div>
        `;
        content.appendChild(requirementsSummary);

        const infoTitle = document.createElement('h4');
        infoTitle.textContent = 'نتائج التدقيق';
        content.appendChild(infoTitle);

        const mainGrid = document.createElement('div');
        mainGrid.className = 'results-grid';
        
        for (const key in RESULTS_MAP) {
            if (Object.prototype.hasOwnProperty.call(RESULTS_MAP, key)) {
                const item = document.createElement('div');
                item.className = 'result-item';
                const value = reportData[key] || 'غير موجود';
                
                let valueContent: string;
                if (value === 'غير موجود') {
                    valueContent = `<span class="value-not-found">${value}</span>`;
                } else if (key === 'propertyCoordinates') {
                    const mapLink = createMapLink(value);
                    valueContent = mapLink ? `<a href="${mapLink}" target="_blank" rel="noopener noreferrer">${value}</a>` : value;
                } else {
                    valueContent = value;
                }

                item.innerHTML = `
                    <div class="label">${RESULTS_MAP[key]}</div>
                    <div class="value">${valueContent}</div>
                `;
                mainGrid.appendChild(item);
            }
        }
        content.appendChild(mainGrid);

        const imagesTitle = document.createElement('h4');
        imagesTitle.textContent = 'المستندات المصورة';
        content.appendChild(imagesTitle);

        const imageGrid = document.createElement('div');
        imageGrid.className = 'document-image-grid';
        
        for (const key in IMAGE_DATA_MAP) {
            if (Object.prototype.hasOwnProperty.call(IMAGE_DATA_MAP, key)) {
                const value = reportData[key]; // This will be the description or 'غير موجود'
                const item = document.createElement('div');
                item.className = 'document-image-item';

                const label = document.createElement('div');
                label.className = 'label';
                label.textContent = IMAGE_DATA_MAP[key];
                item.appendChild(label);
                
                const statusDiv = document.createElement('div');

                if (value && value.trim() !== 'غير موجود') {
                    statusDiv.className = 'image-status-found';
                    
                    const statusText = document.createElement('span');
                    statusText.textContent = 'موجود';
                    statusDiv.appendChild(statusText);

                    const descriptionP = document.createElement('p');
                    descriptionP.className = 'image-description';
                    // Adding quotes for clarity
                    descriptionP.textContent = `"${value}"`;
                    statusDiv.appendChild(descriptionP);
                } else {
                    statusDiv.className = 'image-status-not-found';
                    statusDiv.textContent = 'غير موجود';
                }
                item.appendChild(statusDiv);
                
                imageGrid.appendChild(item);
            }
        }
        content.appendChild(imageGrid);

        accordion.appendChild(content);
        container.appendChild(accordion);
    });
}

// --- Data Export (AUDIT) ---
function downloadReportAsXLSX(reports: any[]) {
    if (reports.length === 0) return;
    
    const allHeadersMap: Record<string, string> = { ...RESULTS_MAP, ...IMAGE_DATA_MAP };
    const requirementKeys = Object.keys(allHeadersMap);
    const totalRequirements = requirementKeys.length;
    const excelHeadersWithCount = { ...allHeadersMap, requirementsMet: 'إتمام المتطلبات' };

    const dataForSheet = reports.map(report => {
        const metCount = requirementKeys.reduce((acc, key) => {
            const value = report[key];
            return (value && value !== 'غير موجود') ? acc + 1 : acc;
        }, 0);

        const row: Record<string, any> = {};
        for (const key in excelHeadersWithCount) {
            const header = excelHeadersWithCount[key as keyof typeof excelHeadersWithCount];
            let value: any;
            if (key === 'requirementsMet') value = `${metCount}/${totalRequirements}`;
            else value = report[key] || 'غير موجود';
            row[header] = value;
        }
        return row;
    });

    const worksheet = XLSX.utils.json_to_sheet(dataForSheet, { header: Object.values(excelHeadersWithCount) });
    if (dataForSheet.length > 0) {
        const headerKeys = Object.keys(dataForSheet[0]);
        const colWidths = headerKeys.map(header => {
            let maxLength = header.length;
            for (const row of dataForSheet) {
                const cellValue = row[header];
                const cellLength = cellValue ? String(cellValue).length : 0;
                if (cellLength > maxLength) maxLength = cellLength;
            }
            return { wch: maxLength + 2 };
        });
        worksheet['!cols'] = colWidths;
    }
    
    if (!worksheet['!props']) worksheet['!props'] = {};
    worksheet['!props'].RTL = true;
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'تقارير التدقيق');
    XLSX.writeFile(workbook, "valuation_audit_report.xlsx", { bookType: 'xlsx', type: 'binary' });
}


// --- File Handling and Analysis (VERIFICATION) ---
verifyDropZone.addEventListener('click', () => verifyFileInput.click());
verifyDropZone.addEventListener('dragover', (e) => { e.preventDefault(); verifyDropZone.classList.add('dragover'); });
verifyDropZone.addEventListener('dragleave', () => verifyDropZone.classList.remove('dragover'));
verifyDropZone.addEventListener('drop', (e) => { e.preventDefault(); verifyDropZone.classList.remove('dragover'); handleVerifyFiles(e.dataTransfer?.files); });
verifyFileInput.addEventListener('change', (e) => handleVerifyFiles((e.target as HTMLInputElement).files));
verifyButton.addEventListener('click', () => { if (selectedVerifyFiles.length > 0) startVerificationAnalysis(selectedVerifyFiles); });

function handleVerifyFiles(files: FileList | null) {
    selectedVerifyFiles = filterPDFFiles(files);
    if (selectedVerifyFiles.length > 0) {
        verifyFileNameDisplay.textContent = `${selectedVerifyFiles.length} ملفات تم اختيارها`;
        verifyButton.disabled = false;
    } else {
        verifyFileNameDisplay.textContent = '';
        verifyButton.disabled = true;
    }
    verifyResultsContainer.innerHTML = '';
    verifyResultsContainer.classList.add('hidden');
}

async function startVerificationAnalysis(files: File[]) {
    setUIState('loading', 'verify');
    verifyResultsContainer.innerHTML = '';
    const allVerificationResults: { file: File, reports: any[], error?: string }[] = [];

    for (let i = 0; i < files.length; i++) {
        const file = files[i];
        verifyLoadingMessage.textContent = `جاري التحقق من الملف ${i + 1} من ${files.length}: ${file.name}...`;
        try {
            const result = await analyzeSinglePdfForVerification(file);
            allVerificationResults.push({ file, ...result });
        } catch (error) {
            const errorMessage = error instanceof Error ? error.message : String(error);
            console.error(`Error verifying file ${file.name}:`, error);
            allVerificationResults.push({ file, reports: [], error: errorMessage });
        }
    }

    renderAllVerificationResults(allVerificationResults);
    setUIState('results', 'verify');
}

async function analyzeSinglePdfForVerification(file: File): Promise<{ reports: any[] }> {
    const filePart = await fileToGenerativePart(file);
    const promptText = `أنت خبير محترف في تدقيق تقارير التقييم العقاري في المملكة العربية السعودية ومتخصص في معايير الهيئة السعودية للمقيمين المعتمدين (تقييم). مهمتك هي تحليل ملف PDF المرفق والتحقق من وجود المتطلبات المهنية والنظامية. لكل متطلب في الهيكل المطلوب، تحقق من وجوده في التقرير وأجب بـ "موجود" أو "غير موجود" فقط. لا تقدم أي شروحات إضافية. كن دقيقاً جداً. أرجع النتائج كمصفوفة (array) من كائنات JSON، حيث يمثل كل كائن تقريراً واحداً تم العثور عليه في الملف.`;

    const aiResponse = await ai.models.generateContent({
        model: "gemini-2.5-flash",
        contents: [{ parts: [{ text: promptText }, filePart] }],
        config: {
            responseMimeType: "application/json",
            responseSchema: VERIFICATION_RESPONSE_SCHEMA,
            temperature: 0,
        },
    });

    const resultJson = JSON.parse(aiResponse.text.trim());
    if (!Array.isArray(resultJson)) throw new Error("AI response is not an array.");
    return { reports: resultJson };
}

// --- UI Rendering (VERIFICATION) ---
function renderAllVerificationResults(results: { file: File, reports: any[], error?: string }[]) {
    verifyResultsContainer.innerHTML = '';
    const allReports = results.flatMap(r => r.reports.map((report, index) => ({...report, fileName: r.file.name, reportIndex: index + 1})));

    const mainTitle = document.createElement('h2');
    mainTitle.textContent = `نتائج التحقق لـ ${results.length} ملفات`;
    verifyResultsContainer.appendChild(mainTitle);

    if (allReports.length > 0) {
        const actionBar = document.createElement('div');
        actionBar.className = 'action-bar';
        const downloadButton = document.createElement('button');
        downloadButton.textContent = `تنزيل كل نتائج التحقق (${allReports.length}) كـ Excel`;
        downloadButton.className = 'btn-primary';
        downloadButton.onclick = () => downloadVerificationAsXLSX(allReports);
        actionBar.appendChild(downloadButton);
        verifyResultsContainer.appendChild(actionBar);
    }
    
    results.forEach(result => {
        const fileResultContainer = document.createElement('div');
        fileResultContainer.className = 'file-result-container';
        
        const fileTitle = document.createElement('h3');
        fileTitle.className = 'file-result-title';
        fileTitle.textContent = `نتائج التحقق للملف: ${result.file.name}`;
        fileResultContainer.appendChild(fileTitle);
        
        if (result.error) {
            const errorP = document.createElement('p');
            errorP.className = 'error-message';
            errorP.textContent = `فشل التحقق من الملف: ${result.error}`;
            fileResultContainer.appendChild(errorP);
        } else {
            renderVerificationReportsForFile(fileResultContainer, result.reports);
        }
        
        verifyResultsContainer.appendChild(fileResultContainer);
    });
}

function renderVerificationReportsForFile(container: HTMLElement, reports: any[]) {
    if (reports.length === 0) {
        const noReportsP = document.createElement('p');
        noReportsP.textContent = 'لم يتم العثور على تقارير قابلة للتحقق في هذا الملف.';
        container.appendChild(noReportsP);
        return;
    }

    reports.forEach((reportData, index) => {
        const accordion = document.createElement('details');
        accordion.className = 'report-accordion';
        if (index === 0) accordion.open = true;

        const summary = document.createElement('summary');
        summary.textContent = `تقرير التحقق ${index + 1}`;
        accordion.appendChild(summary);

        const content = document.createElement('div');
        content.className = 'report-content';

        // Professional Requirements
        const profTitle = document.createElement('h4');
        profTitle.className = 'verification-section-title';
        profTitle.textContent = 'المتطلبات المهنية';
        content.appendChild(profTitle);
        const profList = document.createElement('ul');
        profList.className = 'verification-checklist';
        for(const key in PROFESSIONAL_REQUIREMENTS) {
            const li = document.createElement('li');
            li.className = 'verification-item';
            const status = reportData[key] === 'موجود' ? 'present' : 'not-present';
            li.innerHTML = `
                <span class="verification-status status-${status}">${status === 'present' ? '✓' : '✗'}</span>
                <span class="verification-text">${PROFESSIONAL_REQUIREMENTS[key]}</span>
            `;
            profList.appendChild(li);
        }
        content.appendChild(profList);
        
        // Regulatory Requirements
        const regTitle = document.createElement('h4');
        regTitle.className = 'verification-section-title';
        regTitle.textContent = 'المتطلبات النظامية';
        content.appendChild(regTitle);
        const regList = document.createElement('ul');
        regList.className = 'verification-checklist';
        for(const key in REGULATORY_REQUIREMENTS) {
            const li = document.createElement('li');
            li.className = 'verification-item';
            const status = reportData[key] === 'موجود' ? 'present' : 'not-present';
            li.innerHTML = `
                <span class="verification-status status-${status}">${status === 'present' ? '✓' : '✗'}</span>
                <span class="verification-text">${REGULATORY_REQUIREMENTS[key]}</span>
            `;
            regList.appendChild(li);
        }
        content.appendChild(regList);

        accordion.appendChild(content);
        container.appendChild(accordion);
    });
}

// --- Data Export (VERIFICATION) ---
function downloadVerificationAsXLSX(reports: any[]) {
    if (reports.length === 0) return;

    const allHeadersMap = { ...PROFESSIONAL_REQUIREMENTS, ...REGULATORY_REQUIREMENTS };
    const dataForSheet = reports.map(report => {
        const row: Record<string, any> = {
            'اسم الملف': report.fileName,
            'رقم التقرير': report.reportIndex,
        };
        for(const key in allHeadersMap) {
            const header = allHeadersMap[key];
            row[header] = report[key] || 'غير موجود';
        }
        return row;
    });

    const headers = ['اسم الملف', 'رقم التقرير', ...Object.values(allHeadersMap)];
    const worksheet = XLSX.utils.json_to_sheet(dataForSheet, { header: headers });

    const colWidths = headers.map(header => ({ wch: Math.max(header.length, 20) }));
    worksheet['!cols'] = colWidths;
    if (!worksheet['!props']) worksheet['!props'] = {};
    worksheet['!props'].RTL = true;

    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'نتائج التحقق');
    XLSX.writeFile(workbook, "verification_checklist_report.xlsx", { bookType: 'xlsx', type: 'binary' });
}