/**
 * docx-gen.js
 * Browser-side .docx template filling and generation using docx.js (CDN).
 * Mirrors the Python _fill_template logic.
 */

/**
 * Map of placeholder tokens to record field keys.
 * Must match both Python and the Template Creator.
 */
const PLACEHOLDER_MAP = {
    '{{NAME}}':         'name',
    '{{PPR}}':          'ppr',
    '{{CIN}}':          'cin',
    '{{GRADE}}':        'grade',
    '{{RECRUIT_DATE}}': 'recruit_date',
    '{{DISCIPLINE}}':   'discipline',
    '{{DATE}}':         '__today__',
};

/**
 * Get today's date in DD/MM/YYYY format
 */
function todayFormatted() {
    const now = new Date();
    const d = String(now.getDate()).padStart(2, '0');
    const m = String(now.getMonth() + 1).padStart(2, '0');
    const y = now.getFullYear();
    return `${d}/${m}/${y}`;
}

/**
 * Build a replacements map for a given record
 */
function buildReplacements(record) {
    const today = todayFormatted();
    const result = {};
    for (const [placeholder, field] of Object.entries(PLACEHOLDER_MAP)) {
        result[placeholder] = field === '__today__' ? today : (String(record[field] || ''));
    }
    return result;
}

/**
 * Replace all occurrences of a string in another string
 */
function replaceAll(str, find, replace) {
    return str.split(find).join(replace);
}

/**
 * Fill a .docx template with data from a personnel record.
 * Uses PizZip + docxtemplater for reliable .docx manipulation.
 *
 * @param {ArrayBuffer} templateBuffer - The .docx file contents
 * @param {Object} record - Personnel record
 * @returns {Blob} - The filled .docx as a Blob
 */
export async function fillTemplate(templateBuffer, record) {
    // Support both CDN naming conventions (capital vs lowercase)
    const DT = typeof Docxtemplater !== 'undefined' ? Docxtemplater
             : typeof docxtemplater !== 'undefined' ? docxtemplater
             : null;
    if (typeof PizZip === 'undefined' || !DT) {
        throw new Error('docxtemplater library not loaded. Check CDN links.');
    }

    const zip  = new PizZip(templateBuffer);
    const doc  = new DT(zip, {
        paragraphLoop: true,
        linebreaks: true,
        delimiters: { start: '{{', end: '}}' },
    });

    const today = todayFormatted();
    const data = {
        NAME:         record.name         || '',
        PPR:          String(record.ppr   || ''),
        CIN:          record.cin          || '',
        GRADE:        record.grade        || '',
        RECRUIT_DATE: record.recruit_date || '',
        DISCIPLINE:   record.discipline   || '',
        DATE:         today,
    };

    doc.setData(data);

    try {
        doc.render();
    } catch (err) {
        const message = err.properties && err.properties.errors
            ? err.properties.errors.map(e => e.message).join(', ')
            : String(err);
        throw new Error(`Template rendering failed: ${message}`);
    }

    const out = doc.getZip().generate({
        type: 'blob',
        mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        compression: 'DEFLATE',
    });

    return out;
}

/**
 * Download a Blob as a file
 */
export function downloadBlob(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a   = document.createElement('a');
    a.href     = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 1000);
}

/**
 * Generate a document for a single person and trigger download.
 *
 * @param {ArrayBuffer} templateBuffer
 * @param {Object} record
 * @param {string} templateName - Base name for the output file (without .docx)
 */
export async function generateForPerson(templateBuffer, record, templateName) {
    const blob     = await fillTemplate(templateBuffer, record);
    const filename = `${templateName}_${record.ppr}.docx`;
    downloadBlob(blob, filename);
    return filename;
}

/**
 * Batch generate documents for all personnel records.
 *
 * @param {ArrayBuffer} templateBuffer
 * @param {Array} personnelList
 * @param {string} templateName
 * @param {Function} onProgress - (current, total, name) => void
 * @param {Function} isCancelled - () => boolean
 * @returns {{ count: number, errors: Array }}
 */
export async function batchGenerate(templateBuffer, personnelList, templateName, onProgress, isCancelled) {
    let count  = 0;
    const errors = [];
    const total  = personnelList.length;

    // We generate as a zip for batch
    if (typeof JSZip === 'undefined') {
        // Fallback: generate individually
        for (let i = 0; i < total; i++) {
            if (isCancelled && isCancelled()) break;
            const rec = personnelList[i];
            if (onProgress) onProgress(i, total, rec.name);
            try {
                await generateForPerson(new Uint8Array(templateBuffer).buffer, rec, templateName);
                count++;
            } catch (e) {
                errors.push(`PPR ${rec.ppr}: ${e.message}`);
            }
            // Small yield to keep UI responsive
            await new Promise(r => setTimeout(r, 0));
        }
    } else {
        // Preferred: package all into one zip download
        const jszip = new JSZip();
        for (let i = 0; i < total; i++) {
            if (isCancelled && isCancelled()) break;
            const rec = personnelList[i];
            if (onProgress) onProgress(i, total, rec.name);
            try {
                const blob     = await fillTemplate(new Uint8Array(templateBuffer).buffer, rec);
                const filename = `${templateName}_${rec.ppr}.docx`;
                jszip.file(filename, blob);
                count++;
            } catch (e) {
                errors.push(`PPR ${rec.ppr}: ${e.message}`);
            }
            await new Promise(r => setTimeout(r, 0));
        }

        if (count > 0) {
            const zipBlob = await jszip.generateAsync({ type: 'blob', compression: 'DEFLATE' });
            downloadBlob(zipBlob, `${templateName}_batch.zip`);
        }
    }

    return { count, errors };
}

/**
 * Extract text content from a .docx ArrayBuffer (for template preview)
 * Uses PizZip to read the raw XML and extract paragraph text.
 *
 * @param {ArrayBuffer} buffer
 * @returns {string[]} Array of paragraph text strings
 */
export function extractDocxText(buffer) {
    if (typeof PizZip === 'undefined') return ['PizZip not loaded'];

    try {
        const zip      = new PizZip(buffer);
        const xmlFile  = zip.files['word/document.xml'];
        if (!xmlFile) return ['Could not read document.xml'];

        const xmlStr = xmlFile.asText();
        const parser = new DOMParser();
        const xmlDoc = parser.parseFromString(xmlStr, 'application/xml');

        const paragraphs = xmlDoc.querySelectorAll('p');
        const texts = [];
        paragraphs.forEach(para => {
            // Collect all text runs within this paragraph
            const runs = para.querySelectorAll('t');
            const text = Array.from(runs).map(r => r.textContent).join('');
            if (text.trim()) texts.push(text);
        });

        return texts;
    } catch (e) {
        return [`Error reading document: ${e.message}`];
    }
}

/**
 * Find all {{PLACEHOLDER}} patterns in an array of text lines.
 * Returns a Set of placeholder strings.
 *
 * @param {string[]} lines
 * @returns {Set<string>}
 */
export function findPlaceholders(lines) {
    const found  = new Set();
    const pattern = /\{\{([^}]+)\}\}/g;
    for (const line of lines) {
        let m;
        while ((m = pattern.exec(line)) !== null) {
            found.add(`{{${m[1]}}}`);
        }
    }
    return found;
}

/**
 * Create a new .docx from plain text content (for Template Creator save).
 * Uses docxtemplater to create from scratch.
 *
 * @param {string} content - Text content with {{PLACEHOLDERS}}
 * @param {string} templateName - Name for the file
 * @returns {Blob}
 */
export async function createTemplateFromText(content, templateName) {
    if (typeof docx === 'undefined') {
        throw new Error('docx library not loaded');
    }

    const lines = content.split('\n');
    const children = lines.map(line => {
        return new docx.Paragraph({
            children: [new docx.TextRun(line)],
        });
    });

    const doc = new docx.Document({
        sections: [{
            properties: {},
            children,
        }],
    });

    const blob = await docx.Packer.toBlob(doc);
    return blob;
}
