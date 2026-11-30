/**
 * DOCUMENT SPLITTER - STREAMING ARCHITECTURE
 * High-performance, memory-efficient document processing
 * Handles enormous files with progressive loading and real-time feedback
 */

// Import configuration from config.js
import { CONFIG } from './config.js';

// ===== APPLICATION STATE =====
const AppState = {
    currentFile: null,
    documentMetadata: null,
    extractedTOC: null,
    scannedHeadings: [],
    selectedSections: [],
    processingQueue: [],
    currentProgress: { phase: 'idle', progress: 0, message: '' },
    isProcessing: false
};

// ===== DOM ELEMENTS =====
let elements = {};

// ===== INITIALIZATION =====
function initializeApp() {
    console.log('🚀 Document Splitter - Streaming Architecture Initialized');

    // Cache DOM elements
    elements = {
        uploadArea: document.getElementById('uploadArea'),
        fileInput: document.getElementById('fileInput'),
        sectionInput: document.getElementById('sectionInput'),
        addSectionBtn: document.getElementById('addSectionBtn'),
        sectionsList: document.getElementById('sectionsList'),
        processBtn: document.getElementById('processBtn'),
        output: document.getElementById('output')
    };

    setupEventListeners();
    resetUI();
}

function setupEventListeners() {
    // File upload
    elements.uploadArea.addEventListener('click', () => elements.fileInput.click());
    elements.uploadArea.addEventListener('dragover', handleDragOver);
    elements.uploadArea.addEventListener('dragleave', handleDragLeave);
    elements.uploadArea.addEventListener('drop', handleDrop);
    elements.fileInput.addEventListener('change', handleFileSelect);

    // Manual sections
    elements.addSectionBtn.addEventListener('click', addManualSection);
    elements.sectionInput.addEventListener('keypress', (e) => {
        if (e.key === 'Enter') addManualSection();
    });

    // Processing
    elements.processBtn.addEventListener('click', () => startDocumentSplitting());

    const actions = new Map(Object.entries({
        selectAllHeadings, deselectAllHeadings, processSelectedSections,
        toggleHeadingSelection, scanForHeadings, manualSplitMode, pageSplitMode,
        removeSection, downloadAllFiles, downloadIndividualFile, resetApplication,
        toggleScannedHeading, addManualSection, createPageBasedSections
    }));
    document.addEventListener('click', event => {
        const control = event.target.closest?.('[data-action]');
        if (control) actions.get(control.dataset.action)?.(Number(control.dataset.index));
    });
    document.addEventListener('keydown', event => {
        const control = event.target.closest?.('[role="button"][data-action]');
        if (control && (event.key === 'Enter' || event.key === ' ')) {
            event.preventDefault();
            control.click();
        }
    });
}

function resetUI() {
    elements.sectionsList.innerHTML = `
        <div style="text-align: center; padding: 30px; color: #666;">
            <p>Detected headings will appear here.</p>
        </div>
    `;

    elements.output.innerHTML = `
        <div style="text-align: center; padding: 40px; color: #666;">
            <p>Download your sections here after splitting the document.</p>
        </div>
    `;

    elements.processBtn.disabled = true;
}

// ===== FILE HANDLING =====
function handleDragOver(e) {
    e.preventDefault();
    elements.uploadArea.classList.add('dragover');
}

function handleDragLeave(e) {
    e.preventDefault();
    elements.uploadArea.classList.remove('dragover');
}

function handleDrop(e) {
    e.preventDefault();
    elements.uploadArea.classList.remove('dragover');
    const files = e.dataTransfer.files;
    if (files.length > 0) processFileUpload(files[0]);
}

function handleFileSelect(e) {
    const file = e.target.files[0];
    if (file) processFileUpload(file);
}

async function processFileUpload(file) {
    if (AppState.isProcessing) {
        showError('Another operation is in progress. Please wait.');
        return;
    }

    try {
        // Validate file (now async)
        const isValid = await validateFile(file);
        if (!isValid) return;

        AppState.isProcessing = true;
        AppState.extractedTOC = null;
        AppState.selectedSections = [];
        AppState.scannedHeadings = [];
        updateSelectedSections();
        elements.processBtn.disabled = true;
        AppState.currentFile = file;

        // Start TOC extraction pipeline
        await extractTOCFromDocument(file);

    } catch (error) {
        console.error('File processing error:', error);
        showError('Error processing file: ' + error.message);
    } finally {
        AppState.isProcessing = false;
    }
}

async function validateFile(file) {
    // Check file size
    if (file.size > CONFIG.document.maxFileSize) {
        const maxSizeMB = CONFIG.document.maxFileSize / (1024 * 1024);
        showError(`File too large. Maximum size: ${maxSizeMB}MB`);
        return false;
    }

    // Check file type
    const extension = '.' + file.name.split('.').pop().toLowerCase();
    if (!CONFIG.document.supportedTypes.includes(extension)) {
        showError(`Unsupported file type. Supported: ${CONFIG.document.supportedTypes.join(', ')}`);
        return false;
    }

    // Additional validation for DOCX files - verify it's a valid ZIP file
    if (extension === '.docx') {
        try {
            // Basic validation - check if file starts with ZIP signature
            const firstBytes = await file.slice(0, 10).arrayBuffer();
            const view = new Uint8Array(firstBytes);

            // ZIP files start with 'PK' (0x504B)
            if (view.length < 2 || view[0] !== 0x50 || view[1] !== 0x4B) {
                showError('Invalid DOCX file format. The file appears to be corrupted or is not a valid DOCX file.');
                return false;
            }
        } catch (error) {
            console.warn('File validation warning:', error);
            showError('Cannot validate DOCX file. It may be corrupted.');
            return false;
        }
    }

    return true;
}


// ===== SMART TOC EXTRACTION (ENHANCED) =====
async function extractTOCFromDocument(file) {
    updateProgress('toc-extraction', 0, 'Analyzing document structure...');

    try {
        // Get document metadata first
        AppState.documentMetadata = await getDocumentMetadata(file);
        updateProgress('toc-extraction', 10, 'Reading document content...');

        // Read document content to find the table of contents
        let documentText = '';
        if (file.name.toLowerCase().endsWith('.docx')) {
            const arrayBuffer = await file.arrayBuffer();
            const result = await mammoth.extractRawText({ arrayBuffer });
            documentText = result.value;
        } else {
            documentText = await file.text();
        }

        updateProgress('toc-extraction', 40, 'Performing comprehensive TOC search...');

        // Extract the actual TOC from the document
        const tocData = extractTOCFromText(documentText);

        if (tocData && tocData.sections.length > 0) {
            // Convert TOC sections to the enhanced format
            const enhancedTOC = convertTOCToEnhancedFormat(tocData);
            AppState.extractedTOC = enhancedTOC;

            applyRuleBasedSuggestions(enhancedTOC);
            updateProgress('toc-extraction', 100, 'Analysis complete!');

            displayCompleteDocumentStructure();
        } else {
            updateProgress('toc-extraction', 100, 'No TOC found - scanning for headings...');
            // Fallback to advanced heading detection
            await performAdvancedHeadingDetection(file, documentText);
        }

    } catch (error) {
        console.error('TOC extraction error:', error);
        showError('Failed to extract document structure: ' + error.message);
        showFallbackOptions();
    }
}

async function getDocumentMetadata(file) {
    const metadata = {
        name: file.name,
        size: file.size,
        type: file.type,
        estimatedPages: 0,
        estimatedWords: 0
    };

    // For DOCX files, we can get more accurate estimates
    if (file.name.toLowerCase().endsWith('.docx')) {
        try {
            console.log('📊 Analyzing DOCX file for metadata...');
            // Read the entire DOCX file for analysis
            const arrayBuffer = await file.arrayBuffer();
            const result = await mammoth.extractRawText({ arrayBuffer });
            const wordCount = result.value.split(/\s+/).filter(word => word.length > 0).length;

            metadata.estimatedWords = wordCount;
            metadata.estimatedPages = Math.ceil(wordCount / CONFIG.document.estimatedWordsPerPage);

            console.log(`✅ DOCX analysis complete: ${wordCount} words, ~${metadata.estimatedPages} pages`);
        } catch (error) {
            console.warn('⚠️ Could not analyze DOCX file:', error.message);
            // Fallback estimation
            metadata.estimatedPages = Math.ceil(file.size / (50 * 1024)); // Rough estimate
            metadata.estimatedWords = metadata.estimatedPages * CONFIG.document.estimatedWordsPerPage;
        }
    } else {
        // Rough estimation for other file types
        metadata.estimatedPages = Math.ceil(file.size / (50 * 1024));
        metadata.estimatedWords = metadata.estimatedPages * CONFIG.document.estimatedWordsPerPage;
    }

    return metadata;
}

// ===== ADVANCED DOCUMENT STRUCTURE EXTRACTION =====
async function extractDocumentStructure(file) {
    console.log('📋 Extracting complete document structure...');

    if (file.name.toLowerCase().endsWith('.docx')) {
        return await extractDocxStructure(file);
    } else {
        return await extractTextStructure(file);
    }
}

async function extractDocxStructure(file) {
    const arrayBuffer = await file.arrayBuffer();

    // Use Mammoth.js with custom document transform to extract ALL headings
    const options = {
        convertImage: mammoth.images.imgElement(function (image) {
            return image.read("base64").then(function (imageBuffer) {
                return {
                    src: "data:" + image.contentType + ";base64," + imageBuffer
                };
            });
        }),
        includeDefaultStyleMap: true,
        // Custom transformation to capture ALL paragraph styles
        transformDocument: mammoth.transforms.paragraph(function (element) {
            // Capture the style information
            if (element.styleName || element.styleId) {
                element.customData = {
                    styleName: element.styleName,
                    styleId: element.styleId,
                    isHeading: isHeadingStyle(element.styleName || element.styleId)
                };
            }
            return element;
        })
    };

    try {
        // Extract both HTML and raw text for comprehensive analysis
        const [htmlResult, textResult] = await Promise.all([
            mammoth.convertToHtml({ arrayBuffer }, options),
            mammoth.extractRawText({ arrayBuffer })
        ]);

        console.log('📄 Mammoth conversion complete');

        // Parse the HTML to extract headings with their hierarchy
        const parser = new DOMParser();
        const doc = parser.parseFromString(htmlResult.value, 'text/html');

        const allHeadings = [];
        const headingSelectors = ['h1', 'h2', 'h3', 'h4', 'h5', 'h6'];

        // Extract HTML-detected headings
        headingSelectors.forEach((selector, index) => {
            const headings = doc.querySelectorAll(selector);
            headings.forEach((heading, headingIndex) => {
                const text = heading.textContent.trim();
                if (text.length > 0 && text.length < 200) {
                    allHeadings.push({
                        text: text,
                        level: index + 1,
                        type: 'style-based',
                        confidence: 90,
                        selector: selector,
                        index: allHeadings.length
                    });
                }
            });
        });

        // Also extract from raw text for additional pattern-based headings
        const textHeadings = extractHeadingsFromText(textResult.value);

        // Merge and deduplicate headings
        const combinedHeadings = mergeHeadings(allHeadings, textHeadings);

        return {
            allHeadings: combinedHeadings,
            totalHeadings: combinedHeadings.length,
            htmlContent: htmlResult.value,
            rawText: textResult.value,
            messages: htmlResult.messages
        };

    } catch (error) {
        console.error('Error in DOCX structure extraction:', error);
        // Fallback to raw text extraction
        const textResult = await mammoth.extractRawText({ arrayBuffer });
        const textHeadings = extractHeadingsFromText(textResult.value);

        return {
            allHeadings: textHeadings,
            totalHeadings: textHeadings.length,
            rawText: textResult.value,
            fallback: true
        };
    }
}

function isHeadingStyle(styleName) {
    if (!styleName) return false;

    const headingPatterns = [
        /^heading\s*\d*/i,
        /^h\d$/i,
        /^title/i,
        /^subtitle/i,
        /^chapter/i,
        /^section/i,
        /^part/i
    ];

    return headingPatterns.some(pattern => pattern.test(styleName));
}

async function extractTextStructure(file) {
    const text = await file.text();
    const headings = extractHeadingsFromText(text);

    return {
        allHeadings: headings,
        totalHeadings: headings.length,
        rawText: text
    };
}

function extractHeadingsFromText(text) {
    console.log('🔍 Extracting headings from text using advanced patterns...');

    const lines = text.split('\n').map((line, index) => ({
        text: line.trim(),
        lineIndex: index
    })).filter(line => line.text.length > 0);

    const potentialHeadings = [];

    for (let i = 0; i < lines.length; i++) {
        const line = lines[i];
        const text = line.text;

        // Skip very long lines (likely paragraphs)
        if (text.length > 150) continue;

        const headingData = analyzeHeadingPatterns(text, line.lineIndex, lines, i);

        if (headingData.confidence > 30) {
            potentialHeadings.push({
                text: text,
                level: headingData.level,
                type: headingData.type,
                confidence: headingData.confidence,
                lineIndex: line.lineIndex,
                index: potentialHeadings.length
            });
        }
    }

    // Sort by line position to maintain document order
    potentialHeadings.sort((a, b) => a.lineIndex - b.lineIndex);

    console.log(`✅ Found ${potentialHeadings.length} potential headings`);
    return potentialHeadings;
}

function analyzeHeadingPatterns(text, lineIndex, allLines, currentIndex) {
    let confidence = 0;
    let level = 3; // Default heading level
    let type = 'pattern-based';

    // Pattern 1: Numbered sections (highest confidence)
    if (/^\d+\.?\s+/.test(text)) {
        confidence += 40;
        level = 1;
        type = 'numbered';
    }

    // Pattern 2: Multi-level numbering (1.1, 1.1.1, etc.)
    const numberMatch = text.match(/^(\d+(?:\.\d+)*)\s+(.+)/);
    if (numberMatch) {
        confidence += 35;
        const depth = numberMatch[1].split('.').length;
        level = Math.min(depth, 6);
        type = 'numbered-hierarchical';
    }

    // Pattern 3: All caps (medium-high confidence)
    if (text === text.toUpperCase() && text.length > 5 && text.length < 80) {
        confidence += 30;
        level = 2;
    }

    // Pattern 4: Common heading keywords
    const headingKeywords = [
        /^(introduction|overview|background|executive\s+summary)/i,
        /^(conclusion|summary|recommendations|findings)/i,
        /^(chapter|section|part)\s+\d+/i,
        /^(appendix|annex|attachment)/i,
        /^(table\s+of\s+contents|contents|index)/i,
        /^(scope|objectives|requirements|specifications)/i
    ];

    headingKeywords.forEach((pattern, index) => {
        if (pattern.test(text)) {
            confidence += 25 + (5 - index); // Earlier patterns get slightly higher confidence
            level = index < 2 ? 1 : 2;
        }
    });

    // Pattern 5: Short lines (potential headings)
    if (text.length < 60 && text.length > 10) {
        confidence += 15;
    }

    // Pattern 6: Capitalized first letters of major words
    const words = text.split(/\s+/);
    const capitalizedWords = words.filter(word => /^[A-Z]/.test(word)).length;
    const capitalRatio = capitalizedWords / words.length;

    if (capitalRatio > 0.6 && words.length > 1) {
        confidence += 20;
    }

    // Pattern 7: Standalone lines (surrounded by empty lines or different content)
    const prevLine = currentIndex > 0 ? allLines[currentIndex - 1]?.text || '' : '';
    const nextLine = currentIndex < allLines.length - 1 ? allLines[currentIndex + 1]?.text || '' : '';

    if ((prevLine.length === 0 || prevLine.length > 100) &&
        (nextLine.length === 0 || nextLine.length > 100)) {
        confidence += 15;
    }

    // Pattern 8: Contains common section indicators
    if (/\b(section|part|chapter|article|clause|paragraph)\b/i.test(text)) {
        confidence += 10;
    }

    return { confidence, level, type };
}

function mergeHeadings(styleHeadings, textHeadings) {
    const merged = [...styleHeadings];

    // Add text headings that don't overlap with style-based ones
    textHeadings.forEach(textHeading => {
        const isDuplicate = styleHeadings.some(styleHeading =>
            textHeading.text.toLowerCase().trim() === styleHeading.text.toLowerCase().trim()
        );

        if (!isDuplicate) {
            merged.push(textHeading);
        }
    });

    // Sort by document order (line index or original index)
    merged.sort((a, b) => {
        if (a.lineIndex !== undefined && b.lineIndex !== undefined) {
            return a.lineIndex - b.lineIndex;
        }
        return a.index - b.index;
    });

    // Re-index
    merged.forEach((heading, index) => {
        heading.index = index;
    });

    return merged;
}

function extractTOCFromText(text) {
    const lines = text.split('\n');
    const tocStart = lines.findIndex(line => /^(?:table of )?contents:?$/i.test(line.trim()));
    if (tocStart === -1) return null;

    let tocEnd = tocStart + 1;
    while (tocEnd < lines.length) {
        const line = lines[tocEnd].trim();
        if (line && !parseTOCLineFixed(line, tocEnd + 1)?.pageNumber) break;
        tocEnd++;
    }

    const sections = extractTOCSections(tocStart, tocEnd, lines);
    if (!sections.length) return null;

    return { sections, startLine: tocStart, endLine: tocEnd, totalSections: sections.length };
}

// ===== TOC FORMAT CONVERSION =====
function convertTOCToEnhancedFormat(tocData) {
    console.log('🔄 Converting TOC to enhanced format...');

    const allHeadings = tocData.sections.map((section, index) => {
        // Use the enhanced level from extraction, fallback to analysis
        const level = section.level || determineTOCLevel(section.text, section.originalLine);
        const confidence = calculateTOCConfidence(section.text, section.originalLine, section.hasPageNumber);

        return {
            text: section.text,
            originalLine: section.originalLine,
            level: level,
            type: 'toc-extracted',
            confidence: confidence,
            lineIndex: section.lineIndex,
            index: index,
            selected: false,
            estimatedWords: section.estimatedWords,
            hasPageNumber: section.hasPageNumber || false
        };
    });

    // Sort by hierarchical order and group by levels
    const sortedHeadings = sortTOCHeadingsHierarchically(allHeadings);

    return {
        allHeadings: sortedHeadings,
        totalHeadings: sortedHeadings.length,
        source: 'table-of-contents',
        startLine: tocData.startLine,
        endLine: tocData.endLine,
        detectionMethod: tocData.detectionMethod || 'enhanced'
    };
}

function determineTOCLevel(text, originalLine) {
    // Analyze the text to determine heading level

    // Level 1: Main sections (usually ALL CAPS or major sections)
    if (text === text.toUpperCase() ||
        /^(introduction|overview|background|conclusion|summary|appendix)/i.test(text)) {
        return 1;
    }

    // Level 2: Numbered sections at top level (1., 2., 3., etc.)
    if (/^\d+\.?\s/.test(text)) {
        return 2;
    }

    // Level 3: Sub-sections (1.1, 2.1, etc.)
    if (/^\d+\.\d+/.test(text)) {
        return 3;
    }

    // Level 4: Sub-sub-sections (1.1.1, etc.)
    if (/^\d+\.\d+\.\d+/.test(text)) {
        return 4;
    }

    // Default to level 2 for most TOC entries
    return 2;
}

function calculateTOCConfidence(text, originalLine, hasPageNumber = false) {
    let confidence = 75; // Base confidence for TOC-extracted items

    // Higher confidence for items with page numbers (strong TOC indicator)
    if (hasPageNumber) {
        confidence += 20;
    }

    // Higher confidence for numbered items
    if (/^\d+\.?\d*\.?\s/.test(text)) {
        confidence += 15;
    }

    // Higher confidence for hierarchical numbering (1.1, 1.2.1, etc.)
    const numberMatch = text.match(/^(\d+(?:\.\d+)*)\s/);
    if (numberMatch) {
        const depth = numberMatch[1].split('.').length;
        confidence += Math.min(depth * 3, 10); // More depth = higher confidence
    }

    // Higher confidence for all caps (major sections)
    if (text === text.toUpperCase() && text.length > 5) {
        confidence += 12;
    }

    // Higher confidence for common section types
    const sectionKeywords = [
        /^(introduction|overview|background|scope|executive\s+summary)/i,
        /^(technical|specifications?|requirements?|methodology)/i,
        /^(conclusion|summary|recommendations|findings)/i,
        /^(appendix|annex|attachment|bibliography|references)/i
    ];

    sectionKeywords.forEach(pattern => {
        if (pattern.test(text)) {
            confidence += 8;
        }
    });

    // Adjust for text characteristics
    if (text.length < 8) {
        confidence -= 25; // Very short entries are less reliable
    } else if (text.length > 80) {
        confidence -= 10; // Very long entries might not be section headers
    }

    // Higher confidence for properly capitalized text
    const words = text.split(/\s+/);
    const capitalizedWords = words.filter(word => /^[A-Z]/.test(word)).length;
    if (words.length > 1 && capitalizedWords / words.length > 0.7) {
        confidence += 8;
    }

    return Math.max(Math.min(confidence, 95), 20); // Cap between 20-95%
}

function sortTOCHeadingsHierarchically(headings) {
    // Sort headings to maintain hierarchical structure
    return headings.sort((a, b) => {
        // First, sort by original document order (line index)
        if (a.lineIndex !== b.lineIndex) {
            return a.lineIndex - b.lineIndex;
        }

        // Then by level (lower levels first)
        if (a.level !== b.level) {
            return a.level - b.level;
        }

        // Finally by confidence (higher confidence first)
        return b.confidence - a.confidence;
    });
}

async function performAdvancedHeadingDetection(file, documentText) {
    console.log('🔍 Performing advanced heading detection as fallback...');

    updateProgress('toc-extraction', 50, 'Scanning document for headings...');

    // Use the existing heading detection logic
    const headings = extractHeadingsFromText(documentText);

    if (headings.length > 0) {
        const enhancedStructure = {
            allHeadings: headings,
            totalHeadings: headings.length,
            source: 'heading-detection'
        };

        AppState.extractedTOC = enhancedStructure;

        applyRuleBasedSuggestions(enhancedStructure);
        updateProgress('toc-extraction', 100, 'Heading detection complete!');

        displayCompleteDocumentStructure();
    } else {
        updateProgress('toc-extraction', 100, 'No structure found - using manual options');
        showFallbackOptions();
    }
}

function estimateWordsInSection(sectionTitle) {
    // This is a rough estimation - in real implementation, we'd need more sophisticated analysis
    const avgWordsPerSection = 1000; // Base estimate

    // Adjust based on section title keywords
    const keywordMultipliers = {
        'introduction': 0.5,
        'overview': 0.7,
        'summary': 0.5,
        'conclusion': 0.5,
        'specification': 1.5,
        'requirements': 1.5,
        'technical': 1.3,
        'detailed': 1.4,
        'appendix': 0.8
    };

    let multiplier = 1.0;
    const lowerTitle = sectionTitle.toLowerCase();

    for (const [keyword, mult] of Object.entries(keywordMultipliers)) {
        if (lowerTitle.includes(keyword)) {
            multiplier = mult;
            break;
        }
    }

    return Math.round(avgWordsPerSection * multiplier);
}

// ===== TOC DETECTION HELPER FUNCTIONS =====
function normalizeText(text) {
    // Normalize text for better matching
    return text
        .toLowerCase()
        .replace(/[^\w\s]/g, ' ')  // Replace punctuation with spaces
        .replace(/\s+/g, ' ')      // Normalize whitespace
        .trim();
}

function isFuzzyTOCMatch(normalizedText) {
    // Common TOC terms for fuzzy matching (handles OCR errors)
    const fuzzyTerms = [
        'table of contents',
        'table of content',
        'contents',
        'content',
        'toc',
        'index',
        'outline'
    ];

    // Calculate Levenshtein distance for fuzzy matching
    return fuzzyTerms.some(term => {
        const distance = levenshteinDistance(normalizedText, term);
        const threshold = Math.ceil(term.length * 0.2); // Allow 20% character differences
        return distance <= threshold;
    });
}

function levenshteinDistance(str1, str2) {
    const matrix = [];

    // Create matrix
    for (let i = 0; i <= str2.length; i++) {
        matrix[i] = [i];
    }

    for (let j = 0; j <= str1.length; j++) {
        matrix[0][j] = j;
    }

    // Fill matrix
    for (let i = 1; i <= str2.length; i++) {
        for (let j = 1; j <= str1.length; j++) {
            if (str2.charAt(i - 1) === str1.charAt(j - 1)) {
                matrix[i][j] = matrix[i - 1][j - 1];
            } else {
                matrix[i][j] = Math.min(
                    matrix[i - 1][j - 1] + 1, // substitution
                    matrix[i][j - 1] + 1,     // insertion
                    matrix[i - 1][j] + 1      // deletion
                );
            }
        }
    }

    return matrix[str2.length][str1.length];
}

function isLikelyTOCByPosition(line, lineIndex, allLines) {
    // Position-based heuristics for TOC detection
    const normalizedLine = normalizeText(line);

    // Must be in first 20% of document or first 50 lines
    if (lineIndex > Math.min(allLines.length * 0.2, 50)) {
        return false;
    }

    // Check for centered text (common in TOCs)
    const isCentered = line.length < 50 && line === line.trim();

    // Check for TOC-like content after this line
    const hasNumberedContent = checkForNumberedContent(lineIndex, allLines);
    const hasPageNumbers = checkForPageNumbers(lineIndex, allLines);

    // Keywords that might indicate TOC in context
    const contextKeywords = ['content', 'table', 'list', 'index', 'section'];
    const hasContextKeywords = contextKeywords.some(keyword =>
        normalizedLine.includes(keyword)
    );

    return isCentered && hasContextKeywords && (hasNumberedContent || hasPageNumbers);
}

function checkForNumberedContent(startIndex, lines) {
    // Look for numbered sections in the next 20 lines
    const checkLines = lines.slice(startIndex + 1, startIndex + 21);
    let numberedCount = 0;

    checkLines.forEach(line => {
        if (/^\d+\.?\s+\w/.test(line.text || line)) {
            numberedCount++;
        }
    });

    return numberedCount >= 3; // At least 3 numbered items suggest TOC
}

function checkForPageNumbers(startIndex, lines) {
    // Look for page numbers in the next 20 lines
    const checkLines = lines.slice(startIndex + 1, startIndex + 21);
    let pageNumberCount = 0;

    checkLines.forEach(line => {
        const text = line.text || line;
        // Common page number patterns in TOC
        if (/\.{3,}\s*\d+\s*$/.test(text) ||  // "Section....5"
            /\s+\d+\s*$/.test(text) ||        // "Section  5"
            /\t+\d+\s*$/.test(text)) {        // "Section\t5"
            pageNumberCount++;
        }
    });

    return pageNumberCount >= 3; // At least 3 lines with page numbers
}

function findTOCEnd(tocStart, lines, tocType) {
    let tocEnd = -1;
    const maxSearchLines = Math.min(lines.length, tocStart + 300); // Search max 300 lines

    // Different strategies based on how TOC was detected
    if (tocType === 'direct-match' || tocType === 'fuzzy-match') {
        // Use content-based detection for clearly identified TOCs
        tocEnd = findTOCEndByContent(tocStart, lines, maxSearchLines);
    } else {
        // Use pattern-based detection for position-based TOCs
        tocEnd = findTOCEndByPattern(tocStart, lines, maxSearchLines);
    }

    // Fallback: reasonable default
    if (tocEnd === -1) {
        tocEnd = Math.min(tocStart + 150, lines.length);
    }

    return tocEnd;
}

function findTOCEndByContent(tocStart, lines, maxSearchLines) {
    for (let i = tocStart + 1; i < maxSearchLines; i++) {
        const line = lines[i];

        // End indicators - actual document content begins
        const contentIndicators = [
            /^(introduction|background|executive\s+summary|overview|abstract)/i,
            /^(chapter\s+1|section\s+1|part\s+1)/i,
            /^1\.\s+[A-Z]/,  // "1. Introduction" etc.
            /^\d+\s+[A-Z][a-z]{4,}/, // "1 Introduction" etc.
        ];

        if (contentIndicators.some(pattern => pattern.test(line))) {
            return i;
        }

        // Long paragraphs (>200 chars) likely indicate content start
        if (line.length > 200) {
            return i;
        }

        // Multiple consecutive long lines indicate paragraph content
        if (i > tocStart + 5) {
            const recentLines = lines.slice(i - 3, i + 1);
            const longLineCount = recentLines.filter(l => l.length > 100).length;
            if (longLineCount >= 3) {
                return i - 2; // Back up a bit to avoid cutting content
            }
        }
    }

    return -1;
}

function findTOCEndByPattern(tocStart, lines, maxSearchLines) {
    let lastTOCLineIndex = tocStart;
    let consecutiveNonTOCLines = 0;

    for (let i = tocStart + 1; i < maxSearchLines; i++) {
        const line = lines[i];

        if (isTOCLine(line)) {
            lastTOCLineIndex = i;
            consecutiveNonTOCLines = 0;
        } else {
            consecutiveNonTOCLines++;

            // If we have 5+ consecutive non-TOC lines, we've likely left the TOC
            if (consecutiveNonTOCLines >= 5) {
                return Math.max(lastTOCLineIndex + 1, i - consecutiveNonTOCLines);
            }
        }
    }

    return lastTOCLineIndex + 1;
}

function isTOCLine(line) {
    // Characteristics of TOC lines
    if (!line || line.length < 3) return false;

    // Has page numbers at the end
    if (/\.{2,}\s*\d+\s*$/.test(line) ||
        /\t+\d+\s*$/.test(line) ||
        /\s{3,}\d+\s*$/.test(line)) {
        return true;
    }

    // Starts with numbers (section numbering)
    if (/^\d+\.?\d*\.?\s+\w/.test(line)) {
        return true;
    }

    // Short lines that look like headings (10-80 chars)
    if (line.length >= 10 && line.length <= 80) {
        const words = line.split(/\s+/);
        // Not too many words (headings are usually concise)
        if (words.length <= 12) {
            return true;
        }
    }

    return false;
}

function extractTOCSections(tocStart, tocEnd, lines) {
    const tocSections = [];

    console.log(`📋 PROCESSING TOC LINES ${tocStart + 1} to ${tocEnd}:`);

    for (let i = tocStart + 1; i < tocEnd; i++) {
        const line = lines[i];
        const trimmedLine = line.trim();

        // Skip empty lines
        if (trimmedLine.length === 0) continue;

        // Skip pure numbers (standalone page numbers)
        if (/^\d+$/.test(trimmedLine)) continue;

        // Skip very short lines
        if (trimmedLine.length < 3) continue;

        // Skip obvious non-content lines
        if (trimmedLine.match(/^-+$/) || trimmedLine.match(/^=+$/)) continue;

        // Parse the line
        const parsed = parseTOCLineFixed(trimmedLine, i + 1);

        if (parsed && parsed.title && parsed.title.length >= 3) {
            // Filter out some obvious non-section entries
            if (!isValidTOCEntryFixed(parsed.title)) continue;

            tocSections.push({
                text: parsed.title,
                originalLine: trimmedLine,
                lineIndex: i,
                level: parsed.level,
                pageNumber: parsed.pageNumber,
                estimatedWords: estimateWordsInSection(parsed.title),
                hasPageNumber: parsed.pageNumber !== null,
                tocType: parsed.type
            });
        }
    }

    return tocSections;
}

function parseTOCLineFixed(line, lineNumber) {
    // Handle various TOC formats more robustly

    // Pattern 1: Clear numbered sections "1 Title 8" or "1     Title   8"
    const numberedMatch = line.match(/^(\d+)\s+(.+?)\s+(\d+)$/);
    if (numberedMatch) {
        return {
            title: numberedMatch[2].trim(),
            pageNumber: parseInt(numberedMatch[3]),
            level: 2,
            type: 'numbered-section'
        };
    }

    // Pattern 2: Page reference with multiple spaces "Title     8"
    const pageRefMatch = line.match(/^(.+?)\s{2,}(\d+)$/);
    if (pageRefMatch) {
        const title = pageRefMatch[1].trim();
        const pageNum = parseInt(pageRefMatch[2]);

        // Determine level by content - Major sections in ALL CAPS
        let level = 2; // Default to level 2

        // Check if it's a major section (ALL CAPS and longer than 8 characters)
        if (title === title.toUpperCase() && title.length > 8) {
            // List of known major sections that should be Level 1
            const majorSections = [
                'INTRODUCTION',
                'OVERVIEW OF THE REQUIREMENT',
                'HOW TO RESPOND TO THIS OPPORTUNITY',
                'AWARD CRITERIA',
                'TENDER ASSESSMENT – SELECTION AND SHORTLISTING STAGE',
                'TENDER ASSESSMENT – TENDER SUBMISSION',
                'PROCUREMENT TERMS AND CONDITIONS',
                'AUTHORITY\'S DETAILED REQUIREMENT',
                'TENDER SUBMISSION RESPONSE DOCUMENT',
                'CONTENTS'
            ];

            if (majorSections.includes(title)) {
                level = 1; // Major sections
            } else {
                level = 2; // Other ALL CAPS items are still sub-sections
            }
        } else if (title.startsWith('Part ') || title.startsWith('PART ')) {
            level = 1; // Parts are major sections
        }

        return {
            title: title,
            pageNumber: pageNum,
            level: level,
            type: 'page-reference'
        };
    }

    // Pattern 3: Tab-separated "Title\t8"
    const tabMatch = line.match(/^(.+?)\t+(\d+)$/);
    if (tabMatch) {
        return {
            title: tabMatch[1].trim(),
            pageNumber: parseInt(tabMatch[2]),
            level: 2,
            type: 'tab-separated'
        };
    }

    // Pattern 4: Dot leaders "Title.....8"
    const dotMatch = line.match(/^(.+?)\.{3,}\s*(\d+)$/);
    if (dotMatch) {
        return {
            title: dotMatch[1].trim(),
            pageNumber: parseInt(dotMatch[2]),
            level: 2,
            type: 'dot-leaders'
        };
    }

    // Pattern 5: Just a title without page number (but looks like a section)
    if (line.length > 5 && line.match(/[a-zA-Z]{3,}/)) {
        let level = 2; // Default to level 2

        // Check if it's a major section
        if (line === line.toUpperCase() && line.length > 10) {
            const majorSections = [
                'INTRODUCTION',
                'OVERVIEW OF THE REQUIREMENT',
                'HOW TO RESPOND TO THIS OPPORTUNITY',
                'AWARD CRITERIA',
                'TENDER ASSESSMENT – SELECTION AND SHORTLISTING STAGE',
                'TENDER ASSESSMENT – TENDER SUBMISSION',
                'PROCUREMENT TERMS AND CONDITIONS',
                'AUTHORITY\'S DETAILED REQUIREMENT',
                'TENDER SUBMISSION RESPONSE DOCUMENT',
                'CONTENTS'
            ];

            level = majorSections.includes(line.trim()) ? 1 : 2;
        }

        return {
            title: line.trim(),
            pageNumber: null,
            level: level,
            type: 'title-only'
        };
    } return null;
}

function isValidTOCEntryFixed(title) {
    // Filter out invalid TOC entries
    const invalidPatterns = [
        /^\d+$/,                    // Just numbers
        /^page\s*\d*$/i,           // "Page" or "Page 1"
        /^see\s+/i,                // "See page..."
        /^continued\s+/i,          // "Continued..."
        /^total\s*$/i,             // "Total"
        /^\s*[-=]+\s*$/,           // Lines made of dashes or equals
    ];

    return !invalidPatterns.some(pattern => pattern.test(title));
}

function applyRuleBasedSuggestions(documentStructure) {
    // Apply intelligent rule-based pre-selections
    documentStructure.allHeadings.forEach(heading => {
        heading.selected = false;

        // Special handling for TOC-extracted items (most reliable)
        if (heading.type === 'toc-extracted') {
            // Auto-select level 1 and 2 headings from TOC
            if (heading.level <= 2) {
                heading.selected = true;
            }

            // Auto-select numbered main sections
            if (/^\d+\.?\s/.test(heading.text) && !(/^\d+\.\d+/.test(heading.text))) {
                heading.selected = true;
            }
        } else {
            // For other types, use more conservative selection
            // Auto-select high-confidence, low-level headings
            if (heading.confidence >= 70 && heading.level <= 2) {
                heading.selected = true;
            }

            // Auto-select numbered sections
            if (heading.type === 'numbered' || heading.type === 'numbered-hierarchical') {
                heading.selected = true;
            }
        }

        // Auto-select major sections regardless of type
        const majorSectionPatterns = [
            /^(introduction|overview|background|executive\s+summary)/i,
            /^(scope|objectives|requirements|specifications)/i,
            /^(technical|implementation|methodology)/i,
            /^(results|findings|conclusion|recommendations)/i,
            /^(appendix|references|bibliography)/i,
            /^(award\s+criteria|procurement|tender)/i
        ];

        if (majorSectionPatterns.some(pattern => pattern.test(heading.text))) {
            heading.selected = true;
        }

        // Auto-select ALL CAPS sections (likely major headings)
        if (heading.text === heading.text.toUpperCase() && heading.text.length > 10) {
            heading.selected = true;
        }
    });

    console.log('📋 Rule-based suggestions applied - prioritizing TOC sections');
}// ===== UI DISPLAY =====
function escapeText(value) {
    return String(value).replace(/[&<>]/g, char => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' })[char]);
}

function displayCompleteDocumentStructure() {
    const headings = AppState.extractedTOC.allHeadings || [];
    const selectedCount = headings.filter(h => h.selected).length;

    const tocInfo = AppState.extractedTOC;
    const detectionMethod = tocInfo.detectionMethod || 'standard';
    const hasPageNumbers = headings.filter(h => h.hasPageNumber).length;

    elements.sectionsList.innerHTML = `
        <div style="margin-bottom: 20px;">
            <h4 style="color: #2196F3;">📋 Document Structure Analysis</h4>
            <div style="background: #e3f2fd; padding: 15px; border-radius: 8px; margin: 10px 0;">
                <strong>Document:</strong> ${escapeText(AppState.currentFile.name)}<br>
                <strong>Estimated Pages:</strong> ${AppState.documentMetadata.estimatedPages}<br>
                <strong>Detection Source:</strong> ${getSourceDescription(AppState.extractedTOC.source)}<br>
                <strong>Detection Method:</strong> ${getDetectionMethodDescription(detectionMethod)}<br>
                <strong>Total Sections Found:</strong> ${headings.length}<br>
                ${hasPageNumbers > 0 ? `<strong>With Page Numbers:</strong> ${hasPageNumbers} sections<br>` : ''}
                <strong>Currently Selected:</strong> <span id="selectedCount" style="color: #2196F3; font-weight: bold;">${selectedCount}</span> sections
                ${tocInfo.startLine !== undefined ? `<br><strong>TOC Location:</strong> Lines ${tocInfo.startLine}-${tocInfo.endLine}` : ''}
            </div>
            <div style="background: ${AppState.extractedTOC.source === 'table-of-contents' ? '#d4edda' : '#f8f9fa'}; 
                        padding: 12px; border-radius: 6px; margin: 10px 0; font-size: 0.9rem; 
                        border-left: 4px solid ${AppState.extractedTOC.source === 'table-of-contents' ? '#28a745' : '#6c757d'};">
                ${AppState.extractedTOC.source === 'table-of-contents' ?
            '<strong>Table of contents found.</strong> Choose the entries you want to split at.' :
            '<strong>Headings detected.</strong> Review the suggested split points before exporting.'
        }
                <br><br>💡 <strong>Instructions:</strong> Click any section to toggle selection. Selected sections will become separate files when processed.
            </div>
            <div style="margin: 15px 0;">
                <button data-action="selectAllHeadings" class="btn">Select all</button>
                <button data-action="deselectAllHeadings" class="btn">Clear selection</button>
            </div>
        </div>
        <div id="headingsList" style="max-height: 400px; overflow-y: auto; border: 1px solid #ddd; border-radius: 8px; padding: 10px;">
            ${generateHeadingsHTML(headings)}
        </div>
        <div style="margin-top: 20px; text-align: center;">
            <button data-action="processSelectedSections" class="btn" id="processButton">
                Process Selected Sections (${selectedCount})
            </button>
        </div>
    `;
}

function getSourceDescription(source) {
    const descriptions = {
        'table-of-contents': '📋 Table of Contents (most accurate)',
        'heading-detection': '🔍 Heading Detection (fallback)',
        'style-based': '🎨 Document Styles',
        'pattern-based': '🔤 Text Patterns'
    };
    return descriptions[source] || '📄 Document Analysis';
}

function getDetectionMethodDescription(method) {
    const descriptions = {
        'direct-match': '🎯 Direct Pattern Match',
        'fuzzy-match': '🔍 Fuzzy Text Matching',
        'position-based': '📍 Position & Context Analysis',
        'enhanced': '🚀 Enhanced Multi-Pattern',
        'standard': '📝 Standard Analysis'
    };
    return descriptions[method] || method;
}

function generateHeadingsHTML(headings) {
    return headings.map((heading, index) => {
        const selectedClass = heading.selected ? 'selected' : '';
        const confidenceColor = heading.confidence >= 80 ? '#27ae60' :
            heading.confidence >= 60 ? '#f39c12' : '#e74c3c';

        // Enhanced icons based on type and characteristics
        const typeIcon = heading.type === 'toc-extracted' ? '📋' :
            heading.type === 'numbered' ? '🔢' :
                heading.type === 'numbered-hierarchical' ? '📊' :
                    heading.type === 'style-based' ? '🎨' : '🔤';

        // Calculate indentation based on level for visual hierarchy
        const indentLevel = Math.max(0, heading.level - 1) * 20;

        // Background color based on level
        const levelBgColor = heading.level === 1 ? '#f8f9fa' :
            heading.level === 2 ? '#ffffff' : '#fdfdfd';

        // Special formatting for TOC items with page numbers
        const pageNumberIcon = heading.hasPageNumber ? ' 📄' : '';

        // Determine heading size and weight based on level
        const headingStyle = {
            1: { size: '1.1rem', weight: '700', color: '#1976d2' },
            2: { size: '1.05rem', weight: '600', color: '#333' },
            3: { size: '1rem', weight: '500', color: '#555' },
            4: { size: '0.95rem', weight: '500', color: '#666' },
            5: { size: '0.9rem', weight: '400', color: '#777' },
            6: { size: '0.85rem', weight: '400', color: '#888' }
        };

        const style = headingStyle[heading.level] || headingStyle[6];

        return `
            <div class="heading-item ${selectedClass}" data-action="toggleHeadingSelection" data-index="${index}"
                 role="button" tabindex="0" aria-pressed="${heading.selected}"
                 style="margin-bottom: 6px; cursor: pointer; 
                        border-left: 4px solid ${heading.selected ? '#2196F3' : (heading.level === 1 ? '#1976d2' : '#ddd')};
                        background: ${heading.selected ? '#e3f2fd' : levelBgColor};
                        border-radius: 4px;
                        margin-left: ${indentLevel}px;
                        transition: all 0.2s ease;">
                <div style="display: flex; justify-content: space-between; align-items: center; padding: 10px 12px;">
                    <div style="flex: 1;">
                        <div style="font-weight: ${style.weight}; 
                                    font-size: ${style.size}; 
                                    margin-bottom: 4px; 
                                    color: ${style.color};
                                    line-height: 1.3;">
                            ${typeIcon}${pageNumberIcon} ${escapeText(heading.text)}
                        </div>
                        <div style="font-size: 0.75rem; color: #666; display: flex; flex-wrap: wrap; gap: 8px;">
                            <span style="background: #e9ecef; padding: 2px 6px; border-radius: 3px;">
                                Level ${heading.level}
                            </span>
                            <span style="background: ${confidenceColor}; color: white; padding: 2px 6px; border-radius: 3px; font-weight: 500;">
                                ${heading.confidence}% confidence
                            </span>
                            ${heading.lineIndex !== undefined ?
                `<span style="background: #6c757d; color: white; padding: 2px 6px; border-radius: 3px;">
                                    Line ${heading.lineIndex}
                                </span>` : ''
            }
                            ${heading.estimatedWords ?
                `<span style="background: #17a2b8; color: white; padding: 2px 6px; border-radius: 3px;">
                                    ~${heading.estimatedWords} words
                                </span>` : ''
            }
                            ${heading.hasPageNumber ?
                `<span style="background: #28a745; color: white; padding: 2px 6px; border-radius: 3px;">
                                    Has page #
                                </span>` : ''
            }
                        </div>
                    </div>
                    <div style="padding-left: 15px;">
                        <span style="display: inline-block; width: 24px; height: 24px; border-radius: 50%; 
                                     background: ${heading.selected ? '#2196F3' : '#e9ecef'}; 
                                     color: ${heading.selected ? 'white' : '#6c757d'}; 
                                     text-align: center; line-height: 24px; font-size: 0.8rem;
                                     border: 2px solid ${heading.selected ? '#2196F3' : '#ddd'};
                                     transition: all 0.2s ease;">
                            ${heading.selected ? '✓' : index + 1}
                        </span>
                    </div>
                </div>
            </div>
        `;
    }).join('');
} function showFallbackOptions() {
    elements.sectionsList.innerHTML = `
        <div style="text-align: center; padding: 30px;">
            <h4 style="color: #f39c12;">⚠️ No Document Structure Detected</h4>
            <p style="color: #666; margin: 15px 0;">
                The document doesn't appear to have recognizable headings or table of contents.
                You can still split the document using these options:
            </p>
            
            <div style="margin-top: 25px;">
                <button data-action="scanForHeadings" class="btn" style="margin: 5px;">
                    🔍 Advanced Heading Scan
                </button>
                <button data-action="manualSplitMode" class="btn" style="margin: 5px;">
                    ✏️ Manual Section Entry
                </button>
                <button data-action="pageSplitMode" class="btn" style="margin: 5px;">
                    📄 Split by Page Count
                </button>
            </div>
        </div>
    `;
}

// ===== HEADING SELECTION CONTROLS =====
function toggleHeadingSelection(index) {
    const heading = AppState.extractedTOC.allHeadings[index];
    heading.selected = !heading.selected;

    // Re-render the display
    displayCompleteDocumentStructure();
}

function selectAllHeadings() {
    AppState.extractedTOC.allHeadings.forEach(heading => {
        heading.selected = true;
    });
    displayCompleteDocumentStructure();
}

function deselectAllHeadings() {
    AppState.extractedTOC.allHeadings.forEach(heading => {
        heading.selected = false;
    });
    displayCompleteDocumentStructure();
}

function processSelectedSections() {
    const headings = AppState.extractedTOC.allHeadings.filter(heading => heading.selected);
    const sections = [...new Set([...headings.map(heading => heading.text), ...AppState.selectedSections])];
    if (!sections.length) {
        showError('Please select at least one heading to split the document.');
        return;
    }

    startDocumentSplitting(sections);
}

function toggleRecommendation(text, index) {
    const btn = document.getElementById(`rec-btn-${index}`);

    if (AppState.selectedSections.includes(text)) {
        AppState.selectedSections = AppState.selectedSections.filter(s => s !== text);
        btn.textContent = 'Select';
        btn.style.background = '#2196F3';
    } else {
        AppState.selectedSections.push(text);
        btn.textContent = 'Selected ✓';
        btn.style.background = '#27ae60';
    }

    updateSelectedSections();
    updateProcessButton();
}

function addManualSection() {
    const input = document.getElementById('manualSectionInput') || elements.sectionInput;
    const sectionText = input.value.trim();

    if (sectionText && !AppState.selectedSections.includes(sectionText)) {
        AppState.selectedSections.push(sectionText);
        input.value = '';
        updateSelectedSections();
        updateProcessButton();
    }
}

function updateSelectedSections() {
    let selectedDiv = document.getElementById('selectedSections');

    if (!selectedDiv) {
        selectedDiv = document.createElement('div');
        selectedDiv.id = 'selectedSections';
        selectedDiv.style.cssText = `
            margin-top: 20px; 
            padding: 15px; 
            background: #e8f5e8; 
            border-radius: 8px; 
            border-left: 4px solid #27ae60;
            display: none;
        `;
        elements.processBtn.parentNode.insertBefore(selectedDiv, elements.processBtn);
    }

    if (AppState.selectedSections.length === 0) {
        selectedDiv.style.display = 'none';
        return;
    }

    selectedDiv.style.display = 'block';
    selectedDiv.innerHTML = `
        <h4 style="color: #27ae60; margin-bottom: 10px;">📌 Selected Sections for Splitting (${AppState.selectedSections.length})</h4>
        ${AppState.selectedSections.map((section, index) => `
            <div style="display: flex; justify-content: space-between; align-items: center; 
                        background: white; padding: 10px; margin: 5px 0; border-radius: 5px;">
                <span style="font-weight: 500;">${escapeText(section)}</span>
                <button data-action="removeSection" data-index="${index}" style="background: #e74c3c; color: white;
                        border: none; padding: 5px 10px; border-radius: 3px; cursor: pointer;">Remove</button>
            </div>
        `).join('')}
    `;
}

function removeSection(index) {
    AppState.selectedSections.splice(index, 1);
    updateSelectedSections();
    updateProcessButton();

}

function updateProcessButton() {
    const hasFile = AppState.currentFile !== null;
    const hasSections = AppState.selectedSections.length > 0;
    const isProcessing = AppState.isProcessing;

    elements.processBtn.disabled = !hasFile || !hasSections || isProcessing;

    if (isProcessing) {
        elements.processBtn.textContent = 'Processing...';
    } else if (hasSections) {
        elements.processBtn.textContent = `Split into ${AppState.selectedSections.length} Files`;
    } else {
        elements.processBtn.textContent = 'Select Sections First';
    }
}

// ===== PROGRESS TRACKING =====
function updateProgress(phase, progress, message) {
    AppState.currentProgress = { phase, progress, message };

    // Update UI
    const progressHTML = `
        <div class="progress-container">
            <div class="progress-header">
                <h4>${getPhaseTitle(phase)}</h4>
                <span class="progress-percent">${Math.round(progress)}%</span>
            </div>
            <div class="progress-bar">
                <div class="progress-fill" style="width: ${progress}%"></div>
            </div>
            <div class="progress-message">${escapeText(message)}</div>
        </div>
    `;

    // Show in output area if processing
    if (AppState.isProcessing) {
        elements.output.innerHTML = progressHTML;
    }

}

function getPhaseTitle(phase) {
    const titles = {
        'toc-extraction': '🔍 Analyzing Document Structure',
        'file-splitting': '✂️ Creating Split Files',
        'idle': '⏳ Ready'
    };
    return titles[phase] || '⚡ Processing';
}

// ===== ERROR HANDLING =====
function showError(message) {
    console.error('❌ Error:', message);

    const errorDiv = document.createElement('div');
    errorDiv.style.cssText = `
        background: #ffebee; 
        color: #c62828; 
        padding: 15px; 
        border-radius: 8px; 
        border-left: 4px solid #f44336;
        margin: 10px 0;
    `;
    errorDiv.textContent = `Error: ${message}`;

    elements.output.insertBefore(errorDiv, elements.output.firstChild);
    setTimeout(() => errorDiv.remove(), 8000);
}

function showSuccess(message) {
    console.log('✅ Success:', message);

    const successDiv = document.createElement('div');
    successDiv.style.cssText = `
        background: #e8f5e8; 
        color: #2e7d32; 
        padding: 15px; 
        border-radius: 8px; 
        border-left: 4px solid #4caf50;
        margin: 10px 0;
    `;
    successDiv.textContent = message;

    elements.output.insertBefore(successDiv, elements.output.firstChild);
    setTimeout(() => successDiv.remove(), 5000);
}

// ===== DOCUMENT SPLITTING (STREAMING) =====
async function startDocumentSplitting(sections = AppState.selectedSections) {
    if (AppState.isProcessing || sections.length === 0) return;

    try {
        AppState.isProcessing = true;
        updateProgress('file-splitting', 0, 'Preparing document splitting...');

        await performStreamingSplit(sections);

    } catch (error) {
        console.error('Document splitting error:', error);
        showError('Failed to split document: ' + error.message);
    } finally {
        AppState.isProcessing = false;
        updateProcessButton();
    }
}

async function performStreamingSplit(sections) {
    const file = AppState.currentFile;

    if (!file || sections.length === 0) {
        throw new Error('No file or sections selected for splitting');
    }

    updateProgress('file-splitting', 5, 'Reading complete document...');

    // Read the entire document content
    let fullContent = '';
    try {
        if (file.name.toLowerCase().endsWith('.docx')) {
            const arrayBuffer = await file.arrayBuffer();
            const result = await mammoth.extractRawText({ arrayBuffer });
            fullContent = result.value;
        } else {
            // Text files
            fullContent = await file.text();
        }
    } catch (error) {
        throw new Error(`Failed to read document: ${error.message}`);
    }

    updateProgress('file-splitting', 15, 'Analyzing document structure...');

    // Split content into sections based on selected headings
    const splitFiles = await createSplitFiles(fullContent, sections);

    updateProgress('file-splitting', 80, 'Generating downloadable files...');

    // Create downloadable files
    await generateDownloadableFiles(splitFiles);

    showSuccess(`Successfully split document into ${splitFiles.length} files!`);
}

async function createSplitFiles(fullContent, sectionHeaders) {
    const lines = fullContent.split('\n');
    const splitFiles = [];

    // Check if we're dealing with page-based sections
    const isPageBasedSplit = sectionHeaders.every(header => /^Pages \d+-\d+$/.test(header));

    if (isPageBasedSplit) {
        return await createPageBasedSplitFiles(fullContent, sectionHeaders);
    }

    const sectionBoundaries = [];
    const pending = new Map(sectionHeaders.map(header => [normalizeSectionHeading(header), header]));
    const bodyStart = AppState.extractedTOC?.source === 'table-of-contents' ? AppState.extractedTOC.endLine : 0;
    for (let i = bodyStart; i < lines.length && pending.size > 0; i++) {
        const key = normalizeSectionHeading(lines[i]);
        if (!key || !pending.has(key)) continue;
        sectionBoundaries.push({ header: pending.get(key), lineIndex: i });
        pending.delete(key);
    }
    if (pending.size) {
        throw new Error(`Headings not found in the document body: ${[...pending.values()].join(', ')}`);
    }

    updateProgress('file-splitting', 25, `Found ${sectionBoundaries.length} section boundaries`);

    // Create files from sections
    for (let i = 0; i < sectionBoundaries.length; i++) {
        const currentSection = sectionBoundaries[i];
        const nextSection = sectionBoundaries[i + 1];

        const startLine = currentSection.lineIndex;
        const endLine = nextSection ? nextSection.lineIndex : lines.length;

        // Extract content for this section
        const sectionContent = lines.slice(startLine, endLine).join('\n');

        // Calculate some metadata
        const wordCount = sectionContent.split(/\s+/).filter(word => word.length > 0).length;
        const estimatedPages = Math.ceil(wordCount / CONFIG.document.estimatedWordsPerPage);

        // Create file object
        const fileName = `${String(i + 1).padStart(2, '0')}_${sanitizeFileName(currentSection.header) || 'section'}`;

        splitFiles.push({
            name: fileName,
            content: sectionContent,
            originalHeader: currentSection.header,
            wordCount: wordCount,
            estimatedPages: estimatedPages,
            startLine: startLine,
            endLine: endLine
        });

        updateProgress('file-splitting', 25 + (i / sectionBoundaries.length) * 40,
            `Processing section: ${currentSection.header}`);
    }

    // Verify content coverage
    const totalOriginalWords = fullContent.split(/\s+/).filter(word => word.length > 0).length;
    const totalSplitWords = splitFiles.reduce((sum, file) => sum + file.wordCount, 0);
    const coveragePercentage = (totalSplitWords / totalOriginalWords) * 100;

    console.log(`📊 Content Coverage: ${coveragePercentage.toFixed(1)}% (${totalSplitWords}/${totalOriginalWords} words)`);

    if (coveragePercentage < CONFIG.splitting.contentCoverageThreshold) {
        console.warn(`⚠️ Low content coverage: ${coveragePercentage.toFixed(1)}%`);
    }

    return splitFiles;
}

function normalizeSectionHeading(text) {
    return text.trim().normalize('NFKC').toLowerCase()
        .replace(/^\d+(?:\.\d+)*[.)]?\s+/, '')
        .replace(/\s+/g, ' ');
}

async function createPageBasedSplitFiles(fullContent, sectionHeaders) {
    const splitFiles = [];
    const totalWords = fullContent.split(/\s+/).filter(word => word.length > 0).length;
    const wordsPerFile = Math.ceil(totalWords / sectionHeaders.length);

    const words = fullContent.split(/\s+/).filter(word => word.length > 0);

    for (let i = 0; i < sectionHeaders.length; i++) {
        const header = sectionHeaders[i];
        const startWordIndex = i * wordsPerFile;
        const endWordIndex = Math.min((i + 1) * wordsPerFile, words.length);

        // Extract words for this section
        const sectionWords = words.slice(startWordIndex, endWordIndex);
        const sectionContent = sectionWords.join(' ');

        // Estimate pages based on word count
        const wordCount = sectionWords.length;
        const estimatedPages = Math.ceil(wordCount / CONFIG.document.estimatedWordsPerPage);

        // Create file object
        const fileName = sanitizeFileName(`section_${i + 1}_${header.replace('Pages ', 'pages_')}`);

        splitFiles.push({
            name: fileName,
            content: sectionContent,
            originalHeader: header,
            wordCount: wordCount,
            estimatedPages: estimatedPages,
            startWordIndex: startWordIndex,
            endWordIndex: endWordIndex
        });

        updateProgress('file-splitting', 25 + (i / sectionHeaders.length) * 40,
            `Creating file: ${header}`);
    }

    return splitFiles;
}

function sanitizeFileName(text) {
    // Clean up text for use as filename
    return text
        .replace(/[^\w\s-]/g, '') // Remove special characters
        .replace(/\s+/g, '_')     // Replace spaces with underscores
        .toLowerCase()            // Convert to lowercase
        .substring(0, 50)         // Limit length
        .replace(/_+$/, '');      // Remove trailing underscores
}

async function generateDownloadableFiles(splitFiles) {
    // Create a ZIP file containing all split documents
    const zip = new JSZip();

    // Add each split file to the ZIP
    for (const file of splitFiles) {
        const fileName = `${file.name}.txt`;

        // Create file header with metadata
        const fileHeader = `Document Section: ${file.originalHeader}
Word Count: ${file.wordCount}
Estimated Pages: ${file.estimatedPages}
Generated: ${new Date().toLocaleString()}

${'='.repeat(60)}

`;

        const fullFileContent = fileHeader + file.content;
        zip.file(fileName, fullFileContent);
    }

    // Add a summary file
    const summaryContent = createSummaryFile(splitFiles);
    zip.file('_SPLITTING_SUMMARY.txt', summaryContent);

    // Generate the ZIP file
    const zipBlob = await zip.generateAsync({ type: 'blob' });

    // Display results in UI
    displaySplitResults(splitFiles, zipBlob);
}

function createSummaryFile(splitFiles) {
    const originalFileName = AppState.currentFile.name;
    const totalWords = splitFiles.reduce((sum, file) => sum + file.wordCount, 0);
    const totalPages = splitFiles.reduce((sum, file) => sum + file.estimatedPages, 0);

    return `DOCUMENT SPLITTING SUMMARY
${'='.repeat(50)}

Original Document: ${originalFileName}
Split Date: ${new Date().toLocaleString()}
Total Files Created: ${splitFiles.length}
Total Word Count: ${totalWords}
Total Estimated Pages: ${totalPages}

FILE BREAKDOWN:
${'='.repeat(50)}

${splitFiles.map((file, index) => `
${index + 1}. ${file.name}.txt
   Section: ${file.originalHeader}
   Words: ${file.wordCount}
   Pages: ~${file.estimatedPages}
   Lines: ${file.startLine}-${file.endLine}
`).join('')}

PROCESSING DETAILS:
${'='.repeat(50)}

- Processing: local browser text extraction
- Word output: ${totalWords} words in the exported sections
- Page counts: estimates based on word count

Generated by Console Document Splitter
`;
}

function displaySplitResults(splitFiles, zipBlob) {
    const totalWords = splitFiles.reduce((sum, file) => sum + file.wordCount, 0);
    const totalPages = splitFiles.reduce((sum, file) => sum + file.estimatedPages, 0);

    elements.output.innerHTML = `
        <div class="results-container">
            <div class="results-header">
                <h3 style="color: #27ae60; margin-bottom: 15px;">✅ Document Successfully Split!</h3>
                <div class="results-stats">
                    <div class="stat">
                        <strong>${splitFiles.length}</strong>
                        <span>Files Created</span>
                    </div>
                    <div class="stat">
                        <strong>${totalWords.toLocaleString()}</strong>
                        <span>Total Words</span>
                    </div>
                    <div class="stat">
                        <strong>~${totalPages}</strong>
                        <span>Total Pages</span>
                    </div>
                </div>
            </div>

            <div class="download-section">
                <button data-action="downloadAllFiles" class="download-btn">
                    📦 Download All Files (ZIP)
                </button>
                <p style="color: #666; font-size: 0.9rem; margin-top: 10px;">
                    Contains ${splitFiles.length} text files + summary report
                </p>
            </div>

            <div class="files-list">
                <h4>📄 Individual Files:</h4>
                ${splitFiles.map((file, index) => `
                    <div class="file-item">
                        <div class="file-info">
                            <div class="file-name">${escapeText(file.name)}.txt</div>
                            <div class="file-meta">
                                Section: ${escapeText(file.originalHeader)}<br>
                                ${file.wordCount} words • ~${file.estimatedPages} pages
                            </div>
                        </div>
                        <button data-action="downloadIndividualFile" data-index="${index}" class="download-individual-btn">
                            💾 Download
                        </button>
                    </div>
                `).join('')}
            </div>

            <div class="action-buttons" style="margin-top: 20px;">
                <button data-action="resetApplication" class="btn" style="background: #6c757d;">
                    🔄 Process Another Document
                </button>
            </div>
        </div>
    `;

    // Store the files globally for download functions
    window.splitFilesData = splitFiles;
    window.zipBlobData = zipBlob;
}

// ===== INITIALIZATION =====
document.addEventListener('DOMContentLoaded', initializeApp);

// ===== DOWNLOAD FUNCTIONS =====
function downloadAllFiles() {
    if (!window.zipBlobData) {
        showError('No files available for download');
        return;
    }

    const link = document.createElement('a');
    link.href = URL.createObjectURL(window.zipBlobData);
    link.download = `${AppState.currentFile.name.replace(/\.[^.]+$/, '')}_split_files.zip`;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    setTimeout(() => URL.revokeObjectURL(link.href), 1000);

    showSuccess('ZIP file download started!');
}

function downloadIndividualFile(index) {
    if (!window.splitFilesData || !window.splitFilesData[index]) {
        showError('File not available for download');
        return;
    }

    const file = window.splitFilesData[index];

    // Create file header with metadata
    const fileHeader = `Document Section: ${file.originalHeader}
Word Count: ${file.wordCount}
Estimated Pages: ${file.estimatedPages}
Generated: ${new Date().toLocaleString()}

${'='.repeat(60)}

`;

    const fullContent = fileHeader + file.content;
    const blob = new Blob([fullContent], { type: 'text/plain' });

    const link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = `${file.name}.txt`;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    setTimeout(() => URL.revokeObjectURL(link.href), 1000);

    showSuccess(`Downloaded: ${file.name}.txt`);
}

function resetApplication() {
    // Reset application state
    AppState.currentFile = null;
    AppState.documentMetadata = null;
    AppState.extractedTOC = null;
    AppState.scannedHeadings = [];
    AppState.selectedSections = [];
    AppState.processingQueue = [];
    AppState.currentProgress = { phase: 'idle', progress: 0, message: '' };
    AppState.isProcessing = false;

    // Clear global data
    window.splitFilesData = null;
    window.zipBlobData = null;

    // Reset UI
    resetUI();

    // Clear file input
    elements.fileInput.value = '';

    showSuccess('Application reset. Ready for new document.');
}

// ===== FALLBACK OPTIONS =====
async function scanForHeadings() {
    if (!AppState.currentFile) {
        showError('No file uploaded');
        return;
    }

    try {
        AppState.isProcessing = true;
        updateProgress('toc-extraction', 0, 'Scanning document for headings...');

        // Read the full document
        let content = '';
        if (AppState.currentFile.name.toLowerCase().endsWith('.docx')) {
            const arrayBuffer = await AppState.currentFile.arrayBuffer();
            const result = await mammoth.extractRawText({ arrayBuffer });
            content = result.value;
        } else {
            content = await AppState.currentFile.text();
        }

        updateProgress('toc-extraction', 50, 'Analyzing heading patterns...');

        // Find potential headings using various patterns
        const lines = content.split('\n');
        const potentialHeadings = [];

        for (let i = 0; i < lines.length; i++) {
            const line = lines[i].trim();

            // Skip empty lines or very short lines
            if (line.length < 3 || line.length > 100) continue;

            // Check for heading patterns
            const isAllCaps = line === line.toUpperCase() && line.length > 5;
            const hasNumber = /^\d+\./.test(line);
            const isShort = line.length < 80;
            const hasKeywords = /^(chapter|section|part|introduction|overview|conclusion|summary|appendix)/i.test(line);

            if ((isAllCaps && isShort) || hasNumber || hasKeywords) {
                potentialHeadings.push({
                    text: line,
                    lineIndex: i,
                    confidence: calculateHeadingConfidence(line, i, lines)
                });
            }
        }

        // Sort by confidence and take top candidates
        potentialHeadings.sort((a, b) => b.confidence - a.confidence);
        const topHeadings = potentialHeadings.slice(0, 20); // Limit to 20 best candidates

        updateProgress('toc-extraction', 100, 'Heading scan complete!');

        displayScannedHeadings(topHeadings);

    } catch (error) {
        showError('Failed to scan for headings: ' + error.message);
    } finally {
        AppState.isProcessing = false;
    }
}

function calculateHeadingConfidence(line, lineIndex, allLines) {
    let confidence = 0;

    // All caps bonus
    if (line === line.toUpperCase()) confidence += 30;

    // Short line bonus
    if (line.length < 50) confidence += 20;

    // Numbered section bonus
    if (/^\d+\./.test(line)) confidence += 25;

    // Keyword bonus
    if (/^(chapter|section|part|introduction|overview|conclusion|summary|appendix)/i.test(line)) {
        confidence += 40;
    }

    // Standalone line bonus (surrounded by empty lines)
    if (lineIndex > 0 && lineIndex < allLines.length - 1) {
        const prevLine = allLines[lineIndex - 1].trim();
        const nextLine = allLines[lineIndex + 1].trim();

        if (prevLine === '' && nextLine === '') confidence += 20;
    }

    return Math.min(confidence, 100);
}

function displayScannedHeadings(headings) {
    AppState.scannedHeadings = headings;
    elements.sectionsList.innerHTML = `
        <div style="margin-bottom: 20px;">
            <h4 style="color: #f39c12;">🔍 Scanned Headings Found</h4>
            <p style="color: #666; font-size: 0.9rem; margin-bottom: 15px;">
                Found ${headings.length} potential section headings. Select the ones you want to use as split points:
            </p>
        </div>
        
        ${headings.map((heading, index) => `
            <div class="scanned-heading-item" data-action="toggleScannedHeading" data-index="${index}">
                <div class="heading-content">
                    <div class="heading-title">${escapeText(heading.text)}</div>
                    <div class="heading-meta">
                        Line: ${heading.lineIndex} | Confidence: ${heading.confidence}%
                    </div>
                </div>
                <button id="scan-btn-${index}" class="rec-toggle-btn">Select</button>
            </div>
        `).join('')}
        
        <div style="margin-top: 20px; padding: 15px; background: #f8f9fa; border-radius: 8px;">
            <h5>Manual Section Addition</h5>
            <div style="display: flex; gap: 10px;">
                <input type="text" id="manualSectionInput" placeholder="Enter section header..." 
                       style="flex: 1; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                <button data-action="addManualSection" class="btn" style="padding: 8px 16px;">Add</button>
            </div>
        </div>
    `;

    updateProcessButton();
}

function toggleScannedHeading(index) {
    const text = AppState.scannedHeadings[index].text;
    const btn = document.getElementById(`scan-btn-${index}`);

    if (AppState.selectedSections.includes(text)) {
        AppState.selectedSections = AppState.selectedSections.filter(s => s !== text);
        btn.textContent = 'Select';
        btn.style.background = '#2196F3';
    } else {
        AppState.selectedSections.push(text);
        btn.textContent = 'Selected ✓';
        btn.style.background = '#27ae60';
    }

    updateSelectedSections();
    updateProcessButton();
}

function manualSplitMode() {
    elements.sectionsList.innerHTML = `
        <div style="text-align: center; padding: 30px;">
            <h4 style="color: #9b59b6;">✏️ Manual Section Entry Mode</h4>
            <p style="color: #666; margin: 15px 0;">
                Enter section headings manually. The app will search for these headings in your document.
            </p>
            
            <div style="margin-top: 25px;">
                <div style="display: flex; gap: 10px; margin-bottom: 15px;">
                    <input type="text" id="manualSectionInput" placeholder="Enter section header..." 
                           style="flex: 1; padding: 12px; border: 1px solid #ddd; border-radius: 4px; font-size: 1rem;">
                    <button data-action="addManualSection" class="btn" style="padding: 12px 20px;">Add Section</button>
                </div>
                
                <p style="color: #666; font-size: 0.9rem;">
                    Examples: "INTRODUCTION", "TECHNICAL REQUIREMENTS", "CONCLUSION"
                </p>
            </div>
        </div>
    `;

    updateProcessButton();
}

function pageSplitMode() {
    elements.sectionsList.innerHTML = `
        <div style="text-align: center; padding: 30px;">
            <h4 style="color: #27ae60;">📄 Page-Based Splitting Mode</h4>
            <p style="color: #666; margin: 15px 0;">
                Split the document into chunks of approximately equal size based on page count.
            </p>
            
            <div style="margin-top: 25px;">
                <label style="display: block; margin-bottom: 10px; font-weight: 500;">
                    Pages per file:
                </label>
                <select id="pagesPerFile" style="padding: 10px; border: 1px solid #ddd; border-radius: 4px; font-size: 1rem;">
                    <option value="3">3 pages per file</option>
                    <option value="5" selected>5 pages per file</option>
                    <option value="7">7 pages per file</option>
                    <option value="10">10 pages per file</option>
                </select>
                
                <button data-action="createPageBasedSections" class="btn" style="margin-top: 15px; padding: 12px 20px;">
                    Create Page-Based Sections
                </button>
            </div>
        </div>
    `;

    updateProcessButton();
}

async function createPageBasedSections() {
    const pagesPerFile = parseInt(document.getElementById('pagesPerFile').value);
    const totalPages = AppState.documentMetadata.estimatedPages;
    const numberOfFiles = Math.ceil(totalPages / pagesPerFile);

    AppState.selectedSections = [];

    for (let i = 0; i < numberOfFiles; i++) {
        const startPage = (i * pagesPerFile) + 1;
        const endPage = Math.min((i + 1) * pagesPerFile, totalPages);

        AppState.selectedSections.push(`Pages ${startPage}-${endPage}`);
    }

    elements.sectionsList.innerHTML = `
        <div style="margin-bottom: 20px;">
            <h4 style="color: #27ae60;">📄 Page-Based Sections Created</h4>
            <div style="background: #e8f5e8; padding: 15px; border-radius: 8px; margin: 10px 0;">
                <strong>Document:</strong> ${escapeText(AppState.currentFile.name)}<br>
                <strong>Total Pages:</strong> ~${totalPages}<br>
                <strong>Files to Create:</strong> ${numberOfFiles}<br>
                <strong>Pages per File:</strong> ${pagesPerFile}
            </div>
        </div>
        
        ${AppState.selectedSections.map((section, index) => `
            <div class="page-section-item">
                <div class="section-content">
                    <div class="section-title">File ${index + 1}: ${escapeText(section)}</div>
                    <div class="section-meta">~${pagesPerFile} pages | Auto-generated</div>
                </div>
                <button data-action="removeSection" data-index="${index}" class="remove-btn">Remove</button>
            </div>
        `).join('')}
    `;

    updateSelectedSections();
    updateProcessButton();
    showSuccess(`Created ${numberOfFiles} page-based sections`);
}
