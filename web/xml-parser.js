/**
 * XML parser for the Taalim HR export.
 *
 * Translation policy:
 *   - The XML's <LA_…> Arabic labels for cadre / function / discipline /
 *     position / cadre / nation / cycle / statut / etc. are deliberately
 *     left empty in the source file. The single source of Arabic truth
 *     for those fields is `translations.js`, so AR/F toggling and
 *     future terminology changes only require editing that one file.
 *   - <NOMA> / <PRENOMA> remain in the XML because they are personal
 *     Arabic transliterations of names, not classification labels.
 */

import {
    translateGrade, translateFunction, translateDiscipline,
    translatePosition, translateFunctionCode,
} from './translations.js';

const NS = 'http://tempuri.org/DsAgentExport.xsd';

function getText(el, tag) {
    const child = el.getElementsByTagNameNS(NS, tag)[0];
    return (child && child.textContent) ? child.textContent.trim() : '';
}

/**
 * Build lookup tables from reference elements in the XML.
 *
 *  Only the FR labels (LL_*) are kept; the LA_* labels are ignored by
 *  design — translations.js owns the Arabic side for every field except
 *  the personal name.
 *
 * Returns: { GRADE, FONC, DISCIP, POSITION, FONC_FLAGS }
 */
export function buildLookups(root) {
    const lookups = {
        GRADE: {}, FONC: {}, DISCIP: {}, POSITION: {},
        FONC_FLAGS: {},
    };

    const mappings = [
        { rType: 'R_GRADE',    dictKey: 'GRADE',    codeTag: 'CD_GRADE',    labelFr: 'LL_GRADE'    },
        { rType: 'R_FONCT',    dictKey: 'FONC',     codeTag: 'CD_Fonc',     labelFr: 'LL_FONCT'    },
        { rType: 'R_Discip',   dictKey: 'DISCIP',   codeTag: 'CD_Discip',   labelFr: 'LL_DISCIP'   },
        { rType: 'R_Position', dictKey: 'POSITION', codeTag: 'CD_Position', labelFr: 'LL_POSITION' },
    ];

    for (const { rType, dictKey, codeTag, labelFr } of mappings) {
        const items = root.getElementsByTagNameNS(NS, rType);
        for (const item of items) {
            const code = getText(item, codeTag);
            const fr   = getText(item, labelFr);
            if (code && fr) lookups[dictKey][code] = fr;

            if (rType === 'R_FONCT' && code) {
                const flag = getText(item, 'Flag');
                if (flag) lookups.FONC_FLAGS[code] = flag;
            }
        }
    }

    return lookups;
}

function getCategory(funcFlag) {
    if (funcFlag === 'E' || funcFlag === 'EN') return 'Teacher';
    if (funcFlag === 'A' || funcFlag === 'AP' || funcFlag === 'I') return 'Administration';
    if (funcFlag === 'S') return 'Support';
    return 'Other';
}

function formatDate(day, month, year) {
    if (!day && !month && !year) return '';
    return `${day || '??'}/${month || '??'}/${year || '????'}`;
}

function formatISODate(dateStr) {
    if (!dateStr) return '';
    const raw = dateStr.split('T')[0];
    if (!raw) return '';
    try {
        const [y, m, d] = raw.split('-');
        return `${d}/${m}/${y}`;
    } catch {
        return raw;
    }
}

/**
 * Parse all personnel records.
 *
 *   - nameAr is the only Arabic value sourced from the XML (via NOMA/
 *     PRENOMA, the personal Arabic transliteration).
 *   - gradeAr / functionAr / disciplineAr / positionAr come exclusively
 *     from translations.js. The XML's LA_* for those fields is assumed
 *     empty by policy.
 */
export function parsePersonnel(root, lookups, localEdits = {}) {
    const personnel = [];
    const nodes = root.getElementsByTagNameNS(NS, 'DATAIDENTIFPERSONNEL');

    for (const p of nodes) {
        const ppr    = getText(p, 'PPR');
        const nom    = getText(p, 'NOML');
        const prenom = getText(p, 'PRENOML');
        const fullName = (prenom && nom) ? `${prenom} ${nom}` : (nom || prenom || '');

        const nomAr    = getText(p, 'NOMA');
        const prenomAr = getText(p, 'PRENOMA');
        const fullNameAr = (prenomAr && nomAr) ? `${prenomAr} ${nomAr}`
                         : (nomAr || prenomAr || fullName);

        const dob = formatDate(
            getText(p, 'JOUR_NAIS'),
            getText(p, 'MOIS_NAIS'),
            getText(p, 'AN_NAIS')
        );

        const recDateRaw = getText(p, 'DATE_REC');
        const recDate = formatISODate(recDateRaw);

        const gradeCd  = getText(p, 'CD_GRADE');
        const funcCd   = getText(p, 'CD_LAST_FONC');
        const discipCd = getText(p, 'CD_DISCIP');
        const posCd    = getText(p, 'CD_POSITION');

        const gradeFrRaw   = lookups.GRADE[gradeCd]    || gradeCd    || '';
        const funcFrRaw    = lookups.FONC[funcCd]      || funcCd     || '';
        const discipFrRaw  = lookups.DISCIP[discipCd]  || discipCd   || '';
        const posFrRaw     = lookups.POSITION[posCd]   || posCd      || '';

        const funcFlag = lookups.FONC_FLAGS[funcCd] || '';
        const category = getCategory(funcFlag);

        const local = localEdits[String(ppr)] || {};
        const xmlPhone = getText(p, 'TEL_PORTABLE') || getText(p, 'TEL_FIXE');

        const record = {
            ppr,

            // Names — both, with display layer picking the active language.
            name:    fullName,
            nameAr:  fullNameAr,

            cin:          `${getText(p, 'CINA')}${getText(p, 'CINN')}`,
            gender:       getText(p, 'GENRE'),
            birth:        dob,

            // Personal contact info is identical in both languages -> keep as-is.
            address:      local.address  !== undefined ? local.address  : getText(p, 'ADRESSE'),
            city:         local.city     !== undefined ? local.city     : getText(p, 'VILLE'),
            email:        local.email    !== undefined ? local.email    : getText(p, 'ADRESSE_ELEC'),
            phone:        local.phone    !== undefined ? local.phone    : xmlPhone,

            // FR labels stay for the FR UI mode.
            grade:        gradeFrRaw,
            function:     funcFrRaw,
            discipline:   discipFrRaw,
            position:     posFrRaw,

            // AR labels are produced by translations.js only.
            gradeAr:      translateGrade(gradeFrRaw, ''),
            functionAr:   translateFunctionCode(funcCd, translateFunction(funcFrRaw, '')),
            disciplineAr: translateDiscipline(discipFrRaw, ''),
            positionAr:   translatePosition(posFrRaw, ''),

            recruit_date: recDate,
            category,
        };

        personnel.push(record);
    }

    return personnel;
}

export function parseXML(xmlString, localEdits = {}) {
    const parser = new DOMParser();
    const doc    = parser.parseFromString(xmlString, 'application/xml');

    const parseError = doc.querySelector('parsererror');
    if (parseError) {
        throw new Error(`XML parse error: ${parseError.textContent}`);
    }

    const root    = doc.documentElement;
    const lookups = buildLookups(root);
    const personnel = parsePersonnel(root, lookups, localEdits);

    return { personnel, lookups };
}
