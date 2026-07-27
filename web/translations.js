/**
 * translations.js
 *
 * Curated French → Arabic translations for the personnel export.
 *
 * ─────────────────────────────────────────────────────────────────────
 *  PRECEDENCE CHAIN — what wins when multiple sources are available?
 * ─────────────────────────────────────────────────────────────────────
 *  For each translatable field (grade / function / discipline / position):
 *
 *    1. OVERRIDES (this file, top section)         ← user-editable, ALWAYS wins
 *    2. XML LA_* value  (the <LA_GRADE>, <LA_Fonc>, … inside the export)
 *    3. *_DICT  exact-key lookup  (long / abbreviated forms)
 *    4. *_DICT  longest-substring match
 *    5. FUNCTION_CODE_HINTS / pattern matcher for grade
 *    6. The raw FR string as last resort
 *
 *  WHY YOUR EDITS SOMETIMES DON'T SHOW UP:
 *  The XML export carries its own Arabic label in <LA_Fonc>, <LA_GRADE>, …
 *  When that label is non-empty, it beats every translation below it.
 *  Editing FUNCTION_DICT / FUNCTION_CODE_HINTS has NO effect for code I007
 *  if the XML's <LA_Fonc> for I007 is non-empty. Use OVERRIDES to force.
 *
 * ─────────────────────────────────────────────────────────────────────
 *  POLICY
 * ─────────────────────────────────────────────────────────────────────
 *  - "أستاذ" is used for the teacher cadre — never "مدرس" — even when the
 *    XML ships "مدرس" as its LA value. normalizeTeachingTerm handles this.
 *  - Personal details (address / city / phone / email / cin / ppr / …) are
 *    NEVER translated, they pass through unchanged regardless of the chain.
 *
 * The terminology used here is public Moroccan-Ministry-of-Education
 * classification vocabulary (job titles, grade echelons, subject names).
 */

const OVERRIDES = {
    // ── Edit this section to force a specific value. ─────────────────────
    // Keys are "<field>:<code-or-fr>" — match the rule's source value.
    // Values are the Arabic string you want displayed instead.
    //
    // Examples:
    //   'function:I007':           'ممَوِّن',
    //   'function:C007':           'ناظر ثانوية',
    //   'grade:PROF. DE L\'ENS. SECOND. QUALIFIE GR. PRINCIPAL':
    //                               'أستاذ التعليم الثانوي التأهيلي - الدرجة الرئيسية',
    //   'discipline:ARABE':        'اللغة العربية',

    'function:I007':           'مسير المصالح المادية و الإقتصادية',     // المموّن (لا "مهنون")
    'function:I008':           'مُسير المصالح المادية و الإقتصادية',     // المموّن (لا "مهنون")
    'function:C001':           'ناظر',
    'function:C007':           'ناظر',
    'function:C010':           'مدير',
    'function:D016':           'مدير',
    'function:S015':           'حارس عام للخارجية',
    'function:S016':           'حارس عام للداخلية',
    'function:E001':           'أستاذ(ة)',
    'function:E007':           'أستاذ(ة)',
    'function:A007':           'إداري',
    'function:A004':           'مساعد(ة) تقني(ة)',
    'function:C020':           'مساعد(ة) إداري(ة)',
    'function:F009':           'مساعد(ة) إداري(ة)',
    'function:P004':           'محضر(ة) مختبرات',
    'function:A001':           'كاتب(ة)',
};

const GRADE_DICT = {
    // ── Professeurs (use "أستاذ" not "مدرس") ────────────────────────────
    'PROFESSEUR DE L\'ENSEIGNEMENT SECONDAIRE QUALIFIANT':
        'أستاذ التعليم الثانوي التأهيلي',
    'PROFESSEUR DE L\'ENSEIGNEMENT SECONDAIRE':
        'أستاذ التعليم الثانوي',
    'PROFESSEUR DE L\'ENSEIGNEMENT SUPERIEUR':
        'أستاذ التعليم العالي',
    'PROFESSEUR DE L\'ENSEIGNEMENT PRIMAIRE':
        'أستاذ التعليم الابتدائي',
    'PROFESSEUR DE L\'ENSEIGNEMENT TECHNIQUE':
        'أستاذ التعليم التقني',
    'PROFESSEUR AGREGE':
        'أستاذ مُبرَّز',
    'PROFESSEUR HABILITE':
        'أستاذ مؤهَّل',
    'PROFESSEUR STAGIAIRE':
        'أستاذ مُتدرِّب',

    // ── Professeurs (abbreviated forms found in real XML exports) ──────
    // The export may carry the cadre using an abbreviated string instead of
    // the long form. We list the most common variants explicitly because
    // substring fallback can pick the wrong key on these short labels.
    //
    // Real exports we have observed in the field include BOTH spellings:
    //   * "ENSEIGNEMENT SECONDAIRE QUALIFIANT" (full)
    //   * "ENS. SECOND. QUALIFIE"             (every word abbreviated)
    //   * "ENS. SECONDAIRE QUALIFIANT"        (mixed)
    //   * "ENS. SECONDAIRE" / "ENS. SECOND." (mix again)
    //
    // Adding every shaped variant explicitly so each survives rebuilds of
    // the export.
    'PROF. DE L\'ENS. SECONDAIRE QUALIFIE GR. PRINCIPAL':
        'أستاذ التعليم الثانوي التأهيلي - الدرجة الممتازة',
    'PROF. DE L\'ENS. SECOND. QUALIFIE GR. PRINCIPAL':
        'أستاذ التعليم الثانوي التأهيلي - الدرجة الممتازة',
    'PROF. DE L\'ENSEIGNEMENT SECONDAIRE QUALIFIE GR. PRINCIPAL':
        'أستاذ التعليم الثانوي التأهيلي - الدرجة الممتازة',
    'PROF DE L\'ENS SECONDAIRE QUALIFIE GR PRINCIPAL':
        'أستاذ التعليم الثانوي التأهيلي - الدرجة الممتازة',
    'PROF. DE L\'ENS. SECONDAIRE QUALIFIE GR. EXCEPTIONNEL':
        'أستاذ التعليم الثانوي التأهيلي - الدرجة الاستثنائية',
    'PROF. DE L\'ENS. SECOND. QUALIFIE GR. EXCEPTIONNEL':
        'أستاذ التعليم الثانوي التأهيلي - الدرجة الاستثنائية',
    'PROF. DE L\'ENS. SECONDAIRE QUALIFIE GR. HORS CLASSE':
        'أستاذ التعليم الثانوي التأهيلي -  خارج الإطار',
    'PROF. DE L\'ENS. SECOND. QUALIFIE GR. HORS CLASSE':
        'أستاذ التعليم الثانوي التأهيلي -  خارج الإطار',
    'PROF. DE L\'ENS. SECONDAIRE QUALIFIE 1ER GR.':
        'أستاذ التعليم الثانوي التأهيلي - الدرجة الأولى',
    'PROF. DE L\'ENS. SECOND. QUALIFIE 1ER GR.':
        'أستاذ التعليم الثانوي التأهيلي - الدرجة الأولى',
    'PROF. DE L\'ENS. SECONDAIRE QUALIFIE 1ER GRADE':
        'أستاذ التعليم الثانوي التأهيلي - الدرجة الأولى',
    'PROF. DE L\'ENS. SECOND. QUALIFIE 1ER GRADE':
        'أستاذ التعليم الثانوي التأهيلي - الدرجة الأولى',
    'PROF. DE L\'ENS. SECONDAIRE QUALIFIE 2EME GR.':
        'أستاذ التعليم الثانوي التأهيلي - الدرجة الثانية',
    'PROF. DE L\'ENS. SECOND. QUALIFIE 2EME GR.':
        'أستاذ التعليم الثانوي التأهيلي - الدرجة الثانية',
    'PROF. DE L\'ENS. SECONDAIRE QUALIFIE 2EME GRADE':
        'أستاذ التعليم الثانوي التأهيلي - الدرجة الثانية',
    'PROF. DE L\'ENS. SECOND. QUALIFIE 2EME GRADE':
        'أستاذ التعليم الثانوي التأهيلي - الدرجة الثانية',
    'PROF. DE L\'ENS. SECONDAIRE QUALIFIE 3EME GR.':
        'أستاذ التعليم الثانوي التأهيلي - الدرجة الثالثة',
    'PROF. DE L\'ENS. SECOND. QUALIFIE 3EME GR.':
        'أستاذ التعليم الثانوي التأهيلي - الدرجة الثالثة',
    'PROF. DE L\'ENS. SECONDAIRE QUALIFIE 3EME GRADE':
        'أستاذ التعليم الثانوي التأهيلي - الدرجة الثالثة',
    'PROF. DE L\'ENS. SECOND. QUALIFIE 3EME GRADE':
        'أستاذ التعليم الثانوي التأهيلي - الدرجة الثالثة',
    'PROF. DE L\'ENS. SECONDAIRE QUALIFIE':
        'أستاذ التعليم الثانوي التأهيلي',
    'PROF. DE L\'ENS. SECOND. QUALIFIE':
        'أستاذ التعليم الثانوي التأهيلي',
    'PROF. DE L\'ENS. SECONDAIRE':
        'أستاذ التعليم الثانوي',
    'PROF. DE L\'ENS. SECOND.':
        'أستاذ التعليم الثانوي',

    // ── Mixed abbreviation shapes (PROF/ENSEIGNEMENT swapped independently) ──
    'PROF. DE L\'ENSEIGNEMENT SECONDAIRE QUALIFIANT':
        'أستاذ التعليم الثانوي التأهيلي',
    'PROF. DE L\'ENSEIGNEMENT SECONDAIRE':
        'أستاذ التعليم الثانوي',
    'PROF. DE L\'ENSEIGNEMENT SUPERIEUR':
        'أستاذ التعليم العالي',
    'PROF. DE L\'ENSEIGNEMENT TECHNIQUE':
        'أستاذ التعليم التقني',

    // ── Encadrement pédagogique ─────────────────────────────────────────
    // Cadre (administrative teaching role) + الدرجة (grade/echelon) glued
    // together. The user explicitly asked to surface both pieces side by
    // side, separated by a dash, so the role reads as one phrase.
    'ADMINISTRATEUR PEDAGOGIQUE GRADE PRINCIPAL':
        'متصرف تربوي - الدرجة الممتازة',
    'ADMINISTRATEUR PEDAGOGIQUE GRADE EXCEPTIONNEL':
        'متصرف تربوي - الدرجة الاستثنائية',
    'ADMINISTRATEUR PEDAGOGIQUE GRADE HORS CLASSE':
        'متصرف تربوي -  خارج الإطار',
    'ADMINISTRATEUR PEDAGOGIQUE 1ER GRADE':
        'متصرف تربوي -  الدرجة الأولى',
    'ADMINISTRATEUR PEDAGOGIQUE':
        'متصرف تربوي',
    'CONSEILLER EN PLANIFICATION':
        'مستشار في التخطيط',
    'CONSEILLER EN ORIENTATION':
        'مستشار في التوجيه',

    // ── Inspecteurs / Itinérants ────────────────────────────────────────
    'INSPECTEUR':
        'مفتِّش',
    'INSPECTEUR PRINCIPAL':
        'مفتِّش ممتاز',

    // ── Surveillants / Encadrement administratif ────────────────────────
    'SURVEILLANT GENERAL':
        'حارس عام',
    'SURVEILLANT':
        'حارس',

    // ── Cadres administratifs ───────────────────────────────────────────
    'ADMINISTRATEUR':
        'متصرف ',
    'REDACTEUR':
        'كاتب',
    'TECHNICIEN':
        'تقني',

    // ── Grades génériques (échelon) ─────────────────────────────────────
    'STAGIAIRE':                      'مُتدرِّب',
    'GRADE DE BASE':                  'الدرجة الأساسية',
    'GRADE PRINCIPAL':                'الدرجة الممتازة',
    '1ER GRADE':                      'الدرجة الأولى',
    '2EME GRADE':                     'الدرجة الثانية',
    '3EME GRADE':                     'الدرجة الثالثة',
    'GRADE EXCEPTIONNEL':             'الدرجة الاستثنائية',

    // ── Spécialités (specialists) ────────────────────────────────────────
    // Cadre (speciality) + الدرجة (grade/echelon) glued together so the
    // translation reads as one phrase, exactly like the professeur grade
    // entries above. Both `… DE 1ER GR.`  (no "GRADE") and the long
    // `… DE 1ER GRADE` forms are listed because the XML occasionally
    // carries either shape.
    //
    //   * SPECIALISTE D'ECONOM. ET D'ADMIN.         → economics/admin
    //   * SPECIALISTE PEDAGOGIQUE                   → pedagogy
    //   * SPECIALISTE SOCIAL                        → social
    'SPECIALISTE D\'ECONOM. ET D\'ADMIN.':
        'مختص في الاقتصاد والإدارة',

    // ── Specialist: economics & administration, with grade ─────────────
    'SPECIALISTE D\'ECONOM. ET D\'ADMIN. DE 1ER GR.':
        'ممون من الدرجة الأولى',
    'SPECIALISTE D\'ECONOM. ET D\'ADMIN. DE 2EME  GR.':
        'ممون من الدرجة الثانية',
    'SPECIALISTE D\'ECONOM. ET D\'ADMIN. DE 2EME GR.':
        'ممون من الدرجة الثانية',
    'SPECIALISTE D\'ECONOM. ET D\'ADMIN. DE 3EME GR.':
        'ممون من الدرجة الثالثة',
    'SPECIALISTE D\'ECONOM. ET D\'ADMIN. DE GR. PRINCIPAL':
        'ممون من الدرجة الممتازة',
    'SPECIALISTE D\'ECONOM. ET D\'ADMIN. DE GR. EXCEPTIONNEL':
        'ممون من الدرجة الاستثنائية',
    

    // ── Specialist: pedagogy ────────────────────────────────────────────
    'SPECIALISTE PEDAGOGIQUE':
        'مختص(ة) تربوي(ة)',
    'SPECIALISTE PEDAGOGIQUE DE 1ER GR.':
        'مختص(ة) تربوي(ة) - الدرجة الأولى',
    'SPECIALISTE PEDAGOGIQUE DE 2EME  GR.':
        'مختص(ة) تربوي(ة) - الدرجة الثانية',
    'SPECIALISTE PEDAGOGIQUE DE 2EME GR.':
        'مختص(ة) تربوي(ة) - الدرجة الثانية',
    'SPECIALISTE PEDAGOGIQUE DE 3EME GR.':
        'مختص(ة) تربوي(ة) - الدرجة الثالثة',
    'SPECIALISTE PEDAGOGIQUE DE GR. PRINCIPAL':
        'مختص(ة) تربوي(ة) - الدرجة الرئيسية',

    // ── Specialist: social ──────────────────────────────────────────────
    'SPECIALISTE SOCIAL':
        'مختص(ة) اجتماعي(ة)',
    'SPECIALISTE SOCIAL DE 1ER GR.':
        'مختص(ة) اجتماعي(ة) - الدرجة الأولى',
    'SPECIALISTE SOCIAL DE 2EME GR.':
        'مختص(ة) اجتماعي(ة) - الدرجة الثانية',
    'SPECIALISTE SOCIAL DE 3EME GR.':
        'مختص(ة) اجتماعي(ة) - الدرجة الثالثة',
    'SPECIALISTE SOCIAL DE GR. PRINCIPAL':
        'مختص(ة) اجتماعي(ة) - الدرجة الرئيسية',
    // ── ADJOINT ──────────────────────────────────────────────
    'ADJOINT PEDAGOGIQUE':
        'مساعد(ة) تربوي(ة)',
    'ADJOINT PEDAGOGIQUE DE 1ER GR.':
        'مساعد(ة) تربوي(ة) - الدرجة الأولى',
    'ADJOINT PEDAGOGIQUE DE 2EME GR.':
        'مساعد(ة) تربوي(ة) - الدرجة الثانية',
    'ADJOINT PEDAGOGIQUE DE 3EME GR.':
        'مساعد(ة) تربوي(ة) - الدرجة الثالثة',
    'ADJOINT PEDAGOGIQUE DE 4EME GR.':
        'مساعد(ة) تربوي(ة) - الدرجة الرابعة',
    'ADJOINT PEDAGOGIQUE DE 5EME GR.':
        'مساعد(ة) تربوي(ة) - الدرجة الخامسة',
    'ADJOINT PEDAGOGIQUE DE GR. PRINCIPAL':
        'مساعد(ة) تربوي(ة) - الدرجة الممتازة',

    // ── Adjoint pédagogique: XML typically carries "… DE 1ER GRADE" (without
    // the dot) — listing both shapes so dictionary hits in either form.
    'ADJOINT PEDAGOGIQUE DE 1ER GRADE':
        'مساعد(ة) تربوي(ة) - الدرجة الأولى',
    'ADJOINT PEDAGOGIQUE DE 2EME GRADE':
        'مساعد(ة) تربوي(ة) - الدرجة الثانية',
    'ADJOINT PEDAGOGIQUE DE 3EME GRADE':
        'مساعد(ة) تربوي(ة) - الدرجة الثالثة',
    'ADJOINT PEDAGOGIQUE DE 4EME GRADE':
        'مساعد(ة) تربوي(ة) - الدرجة الرابعة',
    'ADJOINT PEDAGOGIQUE DE 5EME GRADE':
        'مساعد(ة) تربوي(ة) - الدرجة الخامسة',
    'ADJOINT PEDAGOGIQUE GRADE PRINCIPAL':
        'مساعد(ة) تربوي(ة) - الدرجة الممتازة',

    // ── Adjoint administratif ─────────────────────────────────────────
    'ADJOINT ADMINISTRATIF':
        'مساعد(ة) إداري(ة)',
    'ADJOINT ADMINISTRATIF 1ER GRADE':
        'مساعد(ة) إداري(ة) - الدرجة الأولى',
    'ADJOINT ADMINISTRATIF 2EME GRADE':
        'مساعد(ة) إداري(ة) - الدرجة الثانية',
    'ADJOINT ADMINISTRATIF 3EME GRADE':
        'مساعد(ة) إداري(ة) - الدرجة الثالثة',
    'ADJOINT ADMINISTRATIF 4EME GRADE':
        'مساعد(ة) إداري(ة) - الدرجة الرابعة',
    'ADJOINT ADMINISTRATIF GRADE PRINCIPAL':
        'مساعد(ة) إداري(ة) - الدرجة الممتازة',

    // ── Adjoint des Services Économiques ──────────────────────────────
    'ADJOINT DE SERVICE ECONOMIQUE':
        'مساعد(ة) الخدمات الاقتصادية',
    'ADJOINT DES SERVICES ECONOMIQUES':
        'مساعد(ة) الخدمات الاقتصادية',

    // ── Adjoint Technique ─────────────────────────────────────────────
    'ADJOINT TECHNIQUE':
        'مساعد(ة) تقني(ة)',
    'ADJOINT TECHNIQUE 1ER GRADE':
        'مساعد(ة) تقني(ة) - الدرجة الأولى',
    'ADJOINT TECHNIQUE 2EME GRADE':
        'مساعد(ة) تقني(ة) - الدرجة الثانية',
    'ADJOINT TECHNIQUE 3EME GRADE':
        'مساعد(ة) تقني(ة) - الدرجة الثالثة',
    'ADJOINT TECHNIQUE 4EME GRADE':
        'مساعد(ة) تقني(ة) - الدرجة الرابعة',
    'ADJOINT TECHNIQUE GRADE PRINCIPAL':
        'مساعد(ة) تقني(ة) - الدرجة الممتازة',
    'ADJOINT TECHNIQUE DE 1ERE CATEGORIE':
        'مساعد(ة) تقني(ة) - الفئة الأولى',
    'ADJOINT TECHNIQUE DE 2EME CATEGORIE':
        'مساعد(ة) تقني(ة) - الفئة الثانية',
    'ADJOINT TECHNIQUE DE 3EME CATEGORIE':
        'مساعد(ة) تقني(ة) - الفئة الثالثة',
    'ADJOINT TECHNIQUE DE 4EME CATEGORIE':
        'مساعد(ة) تقني(ة) - الفئة الرابعة',
    'ADJOINT TECHNIQUE HORS CATEGORIE':
        'مساعد(ة) تقني(ة) - خارج الفئة',
    'ADJOINT TECHNIQUE HORS CATEGORIE PRINCIPAL':
        'مساعد(ة) تقني(ة) - خارج الفئة - درجة ممتازة',
    'ADJOINT TECHNIQUE (EN VOIE D\'EXTINCTION)':
        'مساعد(ة) تقني(ة) (في طريق الإلغاء)',
    'ADJOINT TECHNIQUE SPECIALISE (EN VOIE D\'EXTINCTION)':
        'مساعد(ة) تقني(ة) متخصص(ة) (في طريق الإلاغ)',

    // ── Adjoint spécialisé en orientation et planification ─────────────
    'ADJOINT SPECIALISE EN ORIENTATION ET PLANIF. DE L\'EDUC.':
        'مساعد(ة) متخصص(ة) في التوجيه والتخطيط التربوي',

    // Generic specialist fallback
    'SPECIALISTE':                    'مختص',
    'ADJOINT':'مساعد',
    'QUALIFIANT':                     'تأهيلي',
};

/**
 * Look up an override by *field* and a *source value* (either the raw
 * code from XML or the FR label). Returns the override string or ''.
 */
function lookupOverride(field, source) {
    if (!source) return '';
    if (OVERRIDES[`${field}:${source}`]) return OVERRIDES[`${field}:${source}`];
    // Also try the trimmed-normalized form the user might paste from XML.
    const norm = normalizeFrKey(source);
    for (const k of Object.keys(OVERRIDES)) {
        if (!k.startsWith(field + ':')) continue;
        const ovKey = k.slice(field.length + 1);
        if (normalizeFrKey(ovKey) === norm) return OVERRIDES[k];
    }
    return '';
}

/**
 * Apply the override layer first, then run the existing translator.
 */
function applyOverride(field, source, fallbackFn) {
    const ov = lookupOverride(field, source);
    if (ov) return ov;
    return fallbackFn(source, '');
}

const FUNCTION_DICT = {
    'ENSEIGNANT':       'أستاذ(ة)',
    'ENSEIGNANTE':      'أستاذة',
    'ENFANT DE LA NATION': '',
    'DIRECTEUR':        'مدير(ة)',
    'DIRECTRICE':       'مديرة',
    'PROVISEUR':        'ناظر(ة)',
    'PROVISEUR ADJOINT':'ناظر مساعد',
    'CENSEUR':          'ناظر مساعد',
    'SURVEILLANT GENERAL': 'حارس عام',
    'SURVEILLANT':      'حارس',
    'INTENDANT':        'مُمَوِّن',
    'GESTIONNAIRE':     'مُدبِّر',
    'CONSEILLER':       'مستشار',
    'INSPECTEUR':       'مفتِّش',
    'SECRETAIRE':       'كاتب(ة)',
    'COMPTABLE':        'محاسب',
    'TECHNICIEN':       'تقني',
    'BIBLIOTHECAIRE':   'أمين مكتبة',
    'AGENT':            'عون',
    'AGENT DE SERVICE': 'عون خدمة',
};

/**
 * Final-text normalizer: the user explicitly forbade "مدرس" anywhere in
 * teaching-adjacent fields. Some XML exports ship their LA_Fonc as
 * "مدرس" for teacher roles, which the project's terminology standard
 * replaces with "أستاذ". Apply this last, after dictionary lookup, so
 * the policy is enforced consistently.
 */
function normalizeTeachingTerm(s) {
    if (!s) return s;
    return s
        .replace(/مدرس(?=[ \t)\]\.,;:،]|$)/g, 'أستاذ')   // مدرس as a token
        .replace(/مدرسٍ/g,    'أستاذ')
        .replace(/مدرّس/g,    'أستاذ')
        .replace(/مُدَرِّس/g,  'أستاذ');
}

/**
 * Strip punctuation/whitespace variation from French labels so the
 * translator is forgiving to short/abbreviated punctuation differences
 * in real XML exports.
 *
 *   "PROF. DE L'ENS. SECOND. QUALIFIE GR. PRINCIPAL"
 *     → "PROF DE L ENS SECOND QUALIFIE GR PRINCIPAL"
 *
 * The result is uppercase and uses single spaces only.
 */
function normalizeFrKey(s) {
    if (!s) return '';
    return String(s)
        .toUpperCase()
        .replace(/[\u2018\u2019'`´]/g, '')           // curly/straight apostrophes
        .replace(/[.,;:()\-]/g, ' ')                  // punctuation → space
        .replace(/\s+/g, ' ')
        .trim();
}

/**
 * Pattern-based grade translator. The XML export emits many equivalent
 * shapes for the same cadre (long form, partial abbreviation, full
 * abbreviation, mixed). Exact-key lookup is too fragile when each export
 * runs tends to use slightly different punctuation, so we:
 *   (a) look up the *normalized* (dots/stripped) form of the input,
 *   (b) fall back to a structural pattern: detach the cadre role
 *       ("professeur de l'enseignement X"), the level (secondaire /
 *       superieur / primaire / technique / qualifiant...) and the grade
 *       (1er / 2eme / 3eme / principal / exceptionnel / hors classe).
 *
 * The user's policy:
 *   - Always render the teacher role as "أستاذ" (never "مدرس").
 *   - Use the CD-grade Arabic label if the XML already provided one.
 */
function translateGradePattern(frRaw) {
    const norm = normalizeFrKey(frRaw);
    if (!norm) return frRaw || '';

    // ── Step 1 — try a normalized-key lookup against GRADE_DICT ──────
    const normDict = {};
    for (const k of Object.keys(GRADE_DICT)) {
        normDict[normalizeFrKey(k)] = GRADE_DICT[k];
    }
    if (normDict[norm]) return normDict[norm];

    // ── Step 1b — specialist (غير أستاذ) structural fallback ─────────
    // When the cadre is a SPECIALISTE … (pedagogique / social / economie /
    // admin / etc.) and the dict didn't already hit, build the translation
    // out of the speciality + grade suffix. This guarantees the cadre and
    // grade travel together even for variants not yet in the dictionary.
    if (/SPECIALISTE/.test(norm)) {
        let cadreAr;
        if (/PEDAGOG/.test(norm))               cadreAr = 'مختص تربوي';
        else if (/SOCIAL/.test(norm))           cadreAr = 'مختص اجتماعي';
        else if (/ECONOM/.test(norm)
              || /ADMIN/.test(norm))            cadreAr = 'مختص في الاقتصاد والإدارة';
        else                                    cadreAr = 'مختص';

        let gradAr = '';
        if (/PRINCIPAL/.test(norm))             gradAr = 'الدرجة الرئيسية';
        else if (/EXCEPTIONNEL/.test(norm))     gradAr = 'الدرجة الاستثنائية';
        else if (/HORS CLASSE/.test(norm))      gradAr = 'درجة خارج الإطار';
        else if (/1ER/.test(norm))              gradAr = 'الدرجة الأولى';
        else if (/2EME/.test(norm))             gradAr = 'الدرجة الثانية';
        else if (/3EME/.test(norm))             gradAr = 'الدرجة الثالثة';

        return gradAr ? (cadreAr + ' - ' + gradAr) : cadreAr;
    }

    // ── Step 1c — Adjoint (educational assistant) structural fallback ─
    // Same shape as the specialist rule but for ADJOINT PEDAGOGIQUE /
    // ADJOINT ADMINISTRATIF / ADJOINT TECHNIQUE / ADJOINT DE SERVICE etc.
    if (/ADJOINT/.test(norm)) {
        let cadreAr;
        if (/PEDAGOG/.test(norm))                       cadreAr = 'مساعد(ة) تربوي(ة)';
        else if (/ADMIN/.test(norm))                    cadreAr = 'مساعد(ة) إداري(ة)';
        else if (/TECHNIQUE/.test(norm))                cadreAr = 'مساعد(ة) تقني(ة)';
        else if (/SERVICE.*ECONOM|SERVICES.*ECONOM/.test(norm))
                                                          cadreAr = 'مساعد(ة) الخدمات الاقتصادية';
        else if (/ORIENTATION|PLANIF/.test(norm))        cadreAr = 'مساعد(ة) متخصص(ة) في التوجيه والتخطيط التربوي';
        else                                             cadreAr = 'مساعد';

        let gradAr = '';
        if (/GRADE PRINCIPAL/.test(norm))              gradAr = 'الدرجة الممتازة';
        else if (/PRINCIPAL/.test(norm))               gradAr = 'الدرجة الممتازة';
        else if (/HORS CATEGORIE/.test(norm))          gradAr = 'خارج الفئة';
        else if (/1ERE\s*CATEGOR|1ER\s*GRADE|1ER\s*GR\./.test(norm))
                                                     gradAr = 'الدرجة الأولى';
        else if (/1ER/.test(norm))                     gradAr = 'الدرجة الأولى';
        else if (/2EME/.test(norm))                    gradAr = 'الدرجة الثانية';
        else if (/3EME/.test(norm))                    gradAr = 'الدرجة الثالثة';
        else if (/4EME/.test(norm))                    gradAr = 'الدرجة الرابعة';
        else if (/5EME/.test(norm))                    gradAr = 'الدرجة الخامسة';

        return gradAr ? (cadreAr + ' - ' + gradAr) : cadreAr;
    }

    // ── Step 2 — pattern match for "professeur …" ────────────────────
    // Detect role + level + grade suffix.
    if (!/PROF|ENSEIGNEMENT|ENS/.test(norm)) {
        // Not a "professeur …" string — let the existing fallback run.
        return translateLabel(frRaw, undefined, GRADE_DICT);
    }

    // Cadre level (after "ENSEIGNEMENT" or "ENS" / "ENS." / "DE L'ENS.")
    let levelAr;
    if (/SUP/ .test(norm))                     levelAr = 'العالي';
    else if (/PRIMAIRE/.test(norm))            levelAr = 'الابتدائي';
    else if (/TECHNIQUE/.test(norm))           levelAr = 'التقني';
    else if (/QUALIF/.test(norm))              levelAr = 'الثانوي التأهيلي';
    else if (/SECONDAIRE|SECOND/.test(norm))   levelAr = 'الثانوي';
    else                                       levelAr = '';

    const cadre = 'أستاذ التعليم' + (levelAr ? ' ' + levelAr : '');

    // Grade (echelon) suffix.
    let gradAr = '';
    if (/PRINCIPAL/.test(norm))                gradAr = 'الدرجة الممتازة';
    else if (/EXCEPTIONNEL/.test(norm))        gradAr = 'الدرجة الاستثنائية';
    else if (/HORS CLASSE/.test(norm))         gradAr = ' خارج الإطار';
    else if (/HORS ECHELLE/.test(norm))        gradAr = ' خارج السلم';
    else if (/1ER/.test(norm))                 gradAr = 'الدرجة الأولى';
    else if (/2EME/.test(norm))                gradAr = 'الدرجة الثانية';
    else if (/3EME/.test(norm))                gradAr = 'الدرجة الثالثة';
    else if (/STAGIAIRE/.test(norm))           gradAr = 'درجة المُتدرِّب';
    else if (/AGREGE/.test(norm))              gradAr = 'درجة المُبرَّز';
    else if (/HABILITE/.test(norm))            gradAr = 'درجة المُؤهَّل';

    return gradAr ? (cadre + ' - ' + gradAr) : cadre;
}

const DISCIPLINE_DICT = {
    // Disciplines scolaires standards (termes utilisés par le Ministère
    // de l'Éducation nationale marocain).
    'ARABE':                           'اللغة العربية',
    'FRANCAIS':                        'اللغة الفرنسية',
    'ANGLAIS':                         'اللغة الإنجليزية',
    'ESPAGNOL':                        'اللغة الإسبانية',
    'ALLEMAND':                        'اللغة الألمانية',
    'SCIENCES SOCIALES':               'الاجتماعيات',
    'SOCIALES':                        'الاجتماعيات',
    'EDUCATION ISLAMIQUE':             'التربية الإسلامية',
    'EDUCATION PHYSIQUE':              'التربية البدنية',
    'MATHEMATIQUES':                   'الرياضيات',
    'PHYSIQUE CHIMIE':              'الفيزياء والكيمياء',
    'SCIENCES PHYSIQUES':              'العلوم الفيزيائية',
    'SCIENCES DE LA VIE ET DE LA TERRE':'علوم الحياة والأرض',
    'SVT':                             'علوم الحياة والأرض',
    'PHILOSOPHIE':                     'الفلسفة',
    'INFORMATIQUE':                    'المعلوميات',
    'TECHNOLOGIE':                     'التكنولوجيا',
    'ECONOMIE':                        'الاقتصاد',
    'GESTION':                         'التدبير',
    'COMPTABILITE':                    'المحاسبة',
    'DROIT':                           'القانون',
    'HISTOIRE':                        'التاريخ',
    'GEOGRAPHIE':                      'الجغرافيا',
    'ARTS PLASTIQUES':                 'التربية الفنية',
    'EDUCATION MUSICALE':              'التربية الموسيقية',
    'NEANT':                           'منعدم',
};

const POSITION_DICT = {
    'EN ACTIVITE':                   'في وضعية نشاط',
    'EN DETACHEMENT':                'في وضعية إلحاق',
    'EN DISPONIBILITE':              'في وضعية رخصة',
    'SOUS LES DRAPEAUX':             'تحت الراية',
    'CONGE':                         'في عطلة',
    'MALADIE':                       'في عطلة مرضية',
    'RETRAITE':                      'مُتقاعد',
    'SUSPENSION':                    'في حالة توقيف',
};

/**
 * Algorithm:
 *  1. Exact (case-insensitive) match against the dict.
 *  2. Substring: longest matching key, used to translate within a longer
 *     label.
 *  3. Fallback to the original FR string.
 *
 * @param {string} fr  French label from the XML (e.g. "PROFESSEUR DE L'ENSEIGNEMENT SECONDAIRE QUALIFIANT")
 * @param {string} ar  Arabic value from the XML (possibly empty)
 * @param {Object} dict Dictionary of FR→AR strings (keys uppercase)
 * @returns {string} Best available Arabic label
 */
function translateLabel(fr, ar, dict) {
    if (ar && ar.trim && ar.trim().length) return ar;
    if (!fr) return fr;
    const norm = fr.toUpperCase().trim();
    if (dict[norm]) return dict[norm];
    // Substring fallback: pick the longest key that appears in norm.
    let best = '';
    for (const key of Object.keys(dict)) {
        if (norm.includes(key) && key.length > best.length) best = key;
    }
    if (best) return dict[best];
    return fr;
}

export function translateGrade(fr, ar)    {
    // 1. User OVERRIDES always win.
    const ov = lookupOverride('grade', fr) || lookupOverride('grade', ar);
    if (ov) return normalizeTeachingTerm(ov);
    // 2. XML LA_GRADE wins next.
    if (ar && ar.trim && ar.trim().length) return normalizeTeachingTerm(ar);
    // 3. Pattern matcher (long / abbreviated / mixed) reaches for the rest.
    return normalizeTeachingTerm(translateGradePattern(fr));
}

export function translateFunction(fr, ar) {
    const ov = lookupOverride('function', fr) || lookupOverride('function', ar);
    if (ov) return normalizeTeachingTerm(ov);
    return normalizeTeachingTerm(translateLabel(fr, ar, FUNCTION_DICT));
}

export function translateDiscipline(fr, ar) {
    const ov = lookupOverride('discipline', fr) || lookupOverride('discipline', ar);
    if (ov) return normalizeTeachingTerm(ov);
    return normalizeTeachingTerm(translateLabel(fr, ar, DISCIPLINE_DICT));
}

export function translatePosition(fr, ar) {
    const ov = lookupOverride('position', fr) || lookupOverride('position', ar);
    if (ov) return ov;
    return translateLabel(fr, ar, POSITION_DICT);
}

// Substring fallbacks used when the XML value is the literal code (e.g. "I007")
// These are common Moroccan-education role abbreviations.
const FUNCTION_CODE_HINTS = {
    'I007': 'مسير المصالح المادية و الإقتصادية',
    'I008': 'مسير المصالح المادية و الإقتصادية',
    'C001': 'ناظر',
    'C007': 'ناظر ',
    'C010': 'مدير ',
    'S015': 'حارس عام للداخلية',
    'S016': 'حارس عام للداخلية',
    'E007': 'أستاذ(ة)',
    'A007': 'إداري',
    'A001': 'كاتب(ة)',
};

/**
 * If *fr* looks like a function code and we have no Arabic translation,
 * use FUNCTION_CODE_HINTS.
 */
export function translateFunctionCode(code, ar) {
    // OVERRIDES match either by code, FR, or LA.
    const ov = lookupOverride('function', code)
            || lookupOverride('function', ar)
            || lookupOverride('function', code ? code.toUpperCase() : '');
    if (ov) return normalizeTeachingTerm(ov);

    // Function keywords come from LA_Fonc in the XML and may carry whatever
    // the source system decided (including the forbidden "مدرس"). After
    // OVERRIDES and the dictionary have run we still normalizeTeachingTerm.
    const fromXml = (ar && ar.trim && ar.trim().length) ? normalizeTeachingTerm(ar) : '';
    if (fromXml) return fromXml;

    if (!code) return '';
    const hint = FUNCTION_CODE_HINTS[code.toUpperCase()] || code;
    return normalizeTeachingTerm(hint);
}
