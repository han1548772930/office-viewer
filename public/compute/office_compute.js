/* @ts-self-types="./office_compute.d.ts" */

export class ByteLeaseBuffer {
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        ByteLeaseBufferFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_byteleasebuffer_free(ptr, 0);
    }
    /**
     * Returns an opaque token usable only with this owner and lease lifetime.
     * It is not the numeric generation published by `metadata`.
     * @returns {number}
     */
    begin_lease() {
        const ret = wasm.byteleasebuffer_begin_lease(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0] >>> 0;
    }
    /**
     * @returns {number}
     */
    get byte_length() {
        const ret = wasm.byteleasebuffer_byte_length(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0] >>> 0;
    }
    /**
     * @returns {Uint8Array}
     */
    copy_bytes() {
        const ret = wasm.byteleasebuffer_copy_bytes(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    dispose() {
        const ret = wasm.byteleasebuffer_dispose(this.__wbg_ptr);
        if (ret[1]) {
            throw takeFromExternrefTable0(ret[0]);
        }
    }
    /**
     * @param {number} token
     */
    end_lease(token) {
        const ret = wasm.byteleasebuffer_end_lease(this.__wbg_ptr, token);
        if (ret[1]) {
            throw takeFromExternrefTable0(ret[0]);
        }
    }
    /**
     * Low-level synchronous lease. Keep this owner alive, never free/consume it
     * or re-enter allocating WASM while reading. After ANY memory.grow obtain
     * a fresh view. Public callers should prefer copy_bytes instead.
     * @param {number} token
     * @returns {Uint8Array}
     */
    lease_view(token) {
        const ret = wasm.byteleasebuffer_lease_view(this.__wbg_ptr, token);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {any}
     */
    metadata() {
        const ret = wasm.byteleasebuffer_metadata(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @param {Uint8Array} input
     * @param {number} maximum_bytes
     */
    constructor(input, maximum_bytes) {
        const ret = wasm.byteleasebuffer_new(input, maximum_bytes);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        this.__wbg_ptr = ret[0];
        ByteLeaseBufferFinalization.register(this, this.__wbg_ptr, this);
        return this;
    }
}
if (Symbol.dispose) ByteLeaseBuffer.prototype[Symbol.dispose] = ByteLeaseBuffer.prototype.free;

export class CanvasDomHost {
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        CanvasDomHostFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_canvasdomhost_free(ptr, 0);
    }
    dispose() {
        wasm.canvasdomhost_dispose(this.__wbg_ptr);
    }
    /**
     * @param {HTMLCanvasElement} canvas
     */
    constructor(canvas) {
        const ret = wasm.canvasdomhost_new(canvas);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        this.__wbg_ptr = ret[0];
        CanvasDomHostFinalization.register(this, this.__wbg_ptr, this);
        return this;
    }
    /**
     * The renderer still owns the backing store, GPU context and DPR. CSS
     * dimensions are independent of page geometry and editor content.
     * @param {number} width
     * @param {number} height
     */
    set_css_size(width, height) {
        const ret = wasm.canvasdomhost_set_css_size(this.__wbg_ptr, width, height);
        if (ret[1]) {
            throw takeFromExternrefTable0(ret[0]);
        }
    }
}
if (Symbol.dispose) CanvasDomHost.prototype[Symbol.dispose] = CanvasDomHost.prototype.free;

export class DocumentBidiOwnedResult {
    static __wrap(ptr) {
        const obj = Object.create(DocumentBidiOwnedResult.prototype);
        obj.__wbg_ptr = ptr;
        DocumentBidiOwnedResultFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        DocumentBidiOwnedResultFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_documentbidiownedresult_free(ptr, 0);
    }
    /**
     * @returns {Uint8Array}
     */
    copy_base_levels() {
        const ret = wasm.documentbidiownedresult_copy_base_levels(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {Uint8Array}
     */
    copy_levels() {
        const ret = wasm.documentbidiownedresult_copy_levels(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {Uint8Array}
     */
    copy_paragraph_levels() {
        const ret = wasm.documentbidiownedresult_copy_paragraph_levels(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {any}
     */
    metadata() {
        const ret = wasm.documentbidiownedresult_metadata(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
}
if (Symbol.dispose) DocumentBidiOwnedResult.prototype[Symbol.dispose] = DocumentBidiOwnedResult.prototype.free;

export class DocumentBidiStepper {
    static __wrap(ptr) {
        const obj = Object.create(DocumentBidiStepper.prototype);
        obj.__wbg_ptr = ptr;
        DocumentBidiStepperFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        DocumentBidiStepperFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_documentbidistepper_free(ptr, 0);
    }
    /**
     * @returns {DocumentBidiOwnedResult}
     */
    finish() {
        const ret = wasm.documentbidistepper_finish(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return DocumentBidiOwnedResult.__wrap(ret[0]);
    }
    /**
     * @returns {number}
     */
    progress() {
        const ret = wasm.documentbidistepper_progress(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0];
    }
    /**
     * @param {number} budget
     * @returns {boolean}
     */
    step(budget) {
        const ret = wasm.documentbidistepper_step(this.__wbg_ptr, budget);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0] !== 0;
    }
}
if (Symbol.dispose) DocumentBidiStepper.prototype[Symbol.dispose] = DocumentBidiStepper.prototype.free;

/**
 * Owns a curated rule group; release on language eviction, cancellation or Worker disposal.
 */
export class DocumentGrammarOwner {
    static __wrap(ptr) {
        const obj = Object.create(DocumentGrammarOwner.prototype);
        obj.__wbg_ptr = ptr;
        DocumentGrammarOwnerFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        DocumentGrammarOwnerFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_documentgrammarowner_free(ptr, 0);
    }
    /**
     * Analyze one bounded text unit. The main thread terminates the Worker on cancellation.
     * @param {Uint16Array} text
     * @param {any} control
     * @returns {any}
     */
    check(text, control) {
        const ret = wasm.documentgrammarowner_check(this.__wbg_ptr, text, control);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * DTO conversions are reported separately from binary copies. There is no zero-copy output.
     * @returns {any}
     */
    transfer_stats() {
        const ret = wasm.documentgrammarowner_transfer_stats(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
}
if (Symbol.dispose) DocumentGrammarOwner.prototype[Symbol.dispose] = DocumentGrammarOwner.prototype.free;

export class DocumentShapingOwnedResult {
    static __wrap(ptr) {
        const obj = Object.create(DocumentShapingOwnedResult.prototype);
        obj.__wbg_ptr = ptr;
        DocumentShapingOwnedResultFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        DocumentShapingOwnedResultFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_documentshapingownedresult_free(ptr, 0);
    }
    /**
     * @returns {Uint32Array}
     */
    copy_glyphs() {
        const ret = wasm.documentshapingownedresult_copy_glyphs(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {Uint8Array}
     */
    copy_path_commands() {
        const ret = wasm.documentshapingownedresult_copy_path_commands(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {Float64Array}
     */
    copy_path_coordinates() {
        const ret = wasm.documentshapingownedresult_copy_path_coordinates(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {Uint32Array}
     */
    copy_path_offsets() {
        const ret = wasm.documentshapingownedresult_copy_path_offsets(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {Float64Array}
     */
    copy_positions() {
        const ret = wasm.documentshapingownedresult_copy_positions(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {any}
     */
    metadata() {
        const ret = wasm.documentshapingownedresult_metadata(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
}
if (Symbol.dispose) DocumentShapingOwnedResult.prototype[Symbol.dispose] = DocumentShapingOwnedResult.prototype.free;

export class DocumentShapingStepper {
    static __wrap(ptr) {
        const obj = Object.create(DocumentShapingStepper.prototype);
        obj.__wbg_ptr = ptr;
        DocumentShapingStepperFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        DocumentShapingStepperFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_documentshapingstepper_free(ptr, 0);
    }
    /**
     * @returns {DocumentShapingOwnedResult}
     */
    finish() {
        const ret = wasm.documentshapingstepper_finish(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return DocumentShapingOwnedResult.__wrap(ret[0]);
    }
    /**
     * @returns {number}
     */
    progress() {
        const ret = wasm.documentshapingstepper_progress(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0];
    }
    /**
     * @param {number} budget
     * @returns {boolean}
     */
    step(budget) {
        const ret = wasm.documentshapingstepper_step(this.__wbg_ptr, budget);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0] !== 0;
    }
}
if (Symbol.dispose) DocumentShapingStepper.prototype[Symbol.dispose] = DocumentShapingStepper.prototype.free;

/**
 * Owns a compiled dictionary; free it when its worker evicts the language.
 */
export class DocumentSpellingDictionary {
    static __wrap(ptr) {
        const obj = Object.create(DocumentSpellingDictionary.prototype);
        obj.__wbg_ptr = ptr;
        DocumentSpellingDictionaryFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        DocumentSpellingDictionaryFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_documentspellingdictionary_free(ptr, 0);
    }
    /**
     * Check packed UTF-8 words. The offsets start at zero and end at the buffer length.
     * Each result is 0 (misspelled) or 1 (valid), in input order.
     * @param {Uint8Array} text
     * @param {Uint32Array} offsets
     * @returns {Uint8Array}
     */
    check_batch(text, offsets) {
        const ret = wasm.documentspellingdictionary_check_batch(this.__wbg_ptr, text, offsets);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * Compute suggestions only for the word being reviewed, retaining dictionary order.
     * @param {Uint8Array} word
     * @returns {any}
     */
    suggest(word) {
        const ret = wasm.documentspellingdictionary_suggest(this.__wbg_ptr, word);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * Actual copies between JavaScript and WASM, cumulative for this dictionary owner.
     * @returns {any}
     */
    transfer_stats() {
        const ret = wasm.documentspellingdictionary_transfer_stats(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
}
if (Symbol.dispose) DocumentSpellingDictionary.prototype[Symbol.dispose] = DocumentSpellingDictionary.prototype.free;

export class DrawingMLEffectResult {
    static __wrap(ptr) {
        const obj = Object.create(DrawingMLEffectResult.prototype);
        obj.__wbg_ptr = ptr;
        DrawingMLEffectResultFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        DrawingMLEffectResultFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_drawingmleffectresult_free(ptr, 0);
    }
    /**
     * @returns {Uint8Array}
     */
    copy_pixels() {
        const ret = wasm.drawingmleffectresult_copy_pixels(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {any}
     */
    metadata() {
        const ret = wasm.drawingmleffectresult_metadata(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
}
if (Symbol.dispose) DrawingMLEffectResult.prototype[Symbol.dispose] = DrawingMLEffectResult.prototype.free;

export class DrawingMLEffectStepper {
    static __wrap(ptr) {
        const obj = Object.create(DrawingMLEffectStepper.prototype);
        obj.__wbg_ptr = ptr;
        DrawingMLEffectStepperFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        DrawingMLEffectStepperFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_drawingmleffectstepper_free(ptr, 0);
    }
    /**
     * @returns {DrawingMLEffectResult}
     */
    finish() {
        const ret = wasm.drawingmleffectstepper_finish(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return DrawingMLEffectResult.__wrap(ret[0]);
    }
    /**
     * @returns {number}
     */
    progress() {
        const ret = wasm.drawingmleffectstepper_progress(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0];
    }
    /**
     * @param {number} scanlines
     * @returns {boolean}
     */
    step(scanlines) {
        const ret = wasm.drawingmleffectstepper_step(this.__wbg_ptr, scanlines);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0] !== 0;
    }
}
if (Symbol.dispose) DrawingMLEffectStepper.prototype[Symbol.dispose] = DrawingMLEffectStepper.prototype.free;

export class EditorInputHost {
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        EditorInputHostFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_editorinputhost_free(ptr, 0);
    }
    dispose() {
        const ret = wasm.editorinputhost_dispose(this.__wbg_ptr);
        if (ret[1]) {
            throw takeFromExternrefTable0(ret[0]);
        }
    }
    /**
     * Restores a logical session range, without making DOM value authoritative.
     * RefCell borrows end before focus because focus can synchronously re-enter.
     * @param {any} selection
     * @returns {boolean}
     */
    focus_and_select(selection) {
        const ret = wasm.editorinputhost_focus_and_select(this.__wbg_ptr, selection);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0] !== 0;
    }
    /**
     * @param {any} element
     * @param {any} context
     */
    constructor(element, context) {
        const ret = wasm.editorinputhost_new(element, context);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        this.__wbg_ptr = ret[0];
        EditorInputHostFinalization.register(this, this.__wbg_ptr, this);
        return this;
    }
    /**
     * @returns {any}
     */
    status() {
        const ret = wasm.editorinputhost_status(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @param {any} context
     */
    update_context(context) {
        const ret = wasm.editorinputhost_update_context(this.__wbg_ptr, context);
        if (ret[1]) {
            throw takeFromExternrefTable0(ret[0]);
        }
    }
}
if (Symbol.dispose) EditorInputHost.prototype[Symbol.dispose] = EditorInputHost.prototype.free;

export class FormulaNumericOwnedResult {
    static __wrap(ptr) {
        const obj = Object.create(FormulaNumericOwnedResult.prototype);
        obj.__wbg_ptr = ptr;
        FormulaNumericOwnedResultFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        FormulaNumericOwnedResultFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_formulanumericownedresult_free(ptr, 0);
    }
    /**
     * @returns {Float64Array}
     */
    copy_values() {
        const ret = wasm.formulanumericownedresult_copy_values(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {any}
     */
    metadata() {
        const ret = wasm.formulanumericownedresult_metadata(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
}
if (Symbol.dispose) FormulaNumericOwnedResult.prototype[Symbol.dispose] = FormulaNumericOwnedResult.prototype.free;

export class FormulaNumericStepper {
    static __wrap(ptr) {
        const obj = Object.create(FormulaNumericStepper.prototype);
        obj.__wbg_ptr = ptr;
        FormulaNumericStepperFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        FormulaNumericStepperFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_formulanumericstepper_free(ptr, 0);
    }
    /**
     * @returns {FormulaNumericOwnedResult}
     */
    finish() {
        const ret = wasm.formulanumericstepper_finish(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return FormulaNumericOwnedResult.__wrap(ret[0]);
    }
    /**
     * @returns {number}
     */
    progress() {
        const ret = wasm.formulanumericstepper_progress(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0];
    }
    /**
     * @param {number} budget
     * @returns {boolean}
     */
    step(budget) {
        const ret = wasm.formulanumericstepper_step(this.__wbg_ptr, budget);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0] !== 0;
    }
}
if (Symbol.dispose) FormulaNumericStepper.prototype[Symbol.dispose] = FormulaNumericStepper.prototype.free;

/**
 * Owned bounded search state; JS must free it when finished or cancelled.
 */
export class GoalSeekOwner {
    static __wrap(ptr) {
        const obj = Object.create(GoalSeekOwner.prototype);
        obj.__wbg_ptr = ptr;
        GoalSeekOwnerFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        GoalSeekOwnerFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_goalseekowner_free(ptr, 0);
    }
    /**
     * Return the matching context and actual typed control conversions.
     * @returns {any}
     */
    metadata() {
        const ret = wasm.goalseekowner_metadata(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * Advance with one scalar result; no workbook crosses the Rust boundary.
     * @param {number} value
     * @returns {any}
     */
    observe(value) {
        const ret = wasm.goalseekowner_observe(this.__wbg_ptr, value);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * Read a structured state, accounting for the DTO conversion.
     * @returns {any}
     */
    state() {
        const ret = wasm.goalseekowner_state(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * Retain the last valid trial and mark an unfinished search stopped.
     * @returns {any}
     */
    stop() {
        const ret = wasm.goalseekowner_stop(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
}
if (Symbol.dispose) GoalSeekOwner.prototype[Symbol.dispose] = GoalSeekOwner.prototype.free;

/**
 * Single retained tableau. Call `free` on completion, cancellation or failure.
 */
export class LinearProgramOwner {
    static __wrap(ptr) {
        const obj = Object.create(LinearProgramOwner.prototype);
        obj.__wbg_ptr = ptr;
        LinearProgramOwnerFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        LinearProgramOwnerFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_linearprogramowner_free(ptr, 0);
    }
    /**
     * Independent output survives owner release and linear-memory growth.
     * A failed copy leaves the tableau available for retry.
     * @returns {Float64Array}
     */
    copy_solution() {
        const ret = wasm.linearprogramowner_copy_solution(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * Actual boundary copies and typed control conversions.
     * @returns {any}
     */
    metadata() {
        const ret = wasm.linearprogramowner_metadata(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * Inspect progress without copying the variable vector.
     * @returns {any}
     */
    state() {
        const ret = wasm.linearprogramowner_state(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * Advance bounded work, allowing the Worker to yield between calls.
     * @param {number} operations
     * @returns {any}
     */
    step(operations) {
        const ret = wasm.linearprogramowner_step(this.__wbg_ptr, operations);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
}
if (Symbol.dispose) LinearProgramOwner.prototype[Symbol.dispose] = LinearProgramOwner.prototype.free;

export class NumericAggregator {
    static __wrap(ptr) {
        const obj = Object.create(NumericAggregator.prototype);
        obj.__wbg_ptr = ptr;
        NumericAggregatorFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        NumericAggregatorFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_numericaggregator_free(ptr, 0);
    }
    /**
     * @returns {number}
     */
    progress() {
        const ret = wasm.numericaggregator_progress(this.__wbg_ptr);
        return ret;
    }
    /**
     * @returns {any}
     */
    result() {
        const ret = wasm.numericaggregator_result(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @param {number} budget
     * @returns {boolean}
     */
    step(budget) {
        const ret = wasm.numericaggregator_step(this.__wbg_ptr, budget);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0] !== 0;
    }
}
if (Symbol.dispose) NumericAggregator.prototype[Symbol.dispose] = NumericAggregator.prototype.free;

export class NumericChartResult {
    static __wrap(ptr) {
        const obj = Object.create(NumericChartResult.prototype);
        obj.__wbg_ptr = ptr;
        NumericChartResultFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        NumericChartResultFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_numericchartresult_free(ptr, 0);
    }
    /**
     * @returns {Uint32Array}
     */
    copy_indices() {
        const ret = wasm.numericchartresult_copy_indices(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {Float64Array}
     */
    copy_values() {
        const ret = wasm.numericchartresult_copy_values(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {any}
     */
    metadata() {
        const ret = wasm.numericchartresult_metadata(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
}
if (Symbol.dispose) NumericChartResult.prototype[Symbol.dispose] = NumericChartResult.prototype.free;

export class NumericChartStatistics {
    static __wrap(ptr) {
        const obj = Object.create(NumericChartStatistics.prototype);
        obj.__wbg_ptr = ptr;
        NumericChartStatisticsFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        NumericChartStatisticsFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_numericchartstatistics_free(ptr, 0);
    }
    /**
     * @returns {NumericChartResult}
     */
    finish() {
        const ret = wasm.numericchartstatistics_finish(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return NumericChartResult.__wrap(ret[0]);
    }
    /**
     * @returns {number}
     */
    progress() {
        const ret = wasm.numericchartstatistics_progress(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0];
    }
    /**
     * @param {number} jobs
     * @returns {boolean}
     */
    step(jobs) {
        const ret = wasm.numericchartstatistics_step(this.__wbg_ptr, jobs);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0] !== 0;
    }
}
if (Symbol.dispose) NumericChartStatistics.prototype[Symbol.dispose] = NumericChartStatistics.prototype.free;

export class NumericIndexFilter {
    static __wrap(ptr) {
        const obj = Object.create(NumericIndexFilter.prototype);
        obj.__wbg_ptr = ptr;
        NumericIndexFilterFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        NumericIndexFilterFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_numericindexfilter_free(ptr, 0);
    }
    /**
     * @returns {NumericIndexResult}
     */
    finish() {
        const ret = wasm.numericindexfilter_finish(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return NumericIndexResult.__wrap(ret[0]);
    }
    /**
     * @returns {number}
     */
    progress() {
        const ret = wasm.numericindexfilter_progress(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0];
    }
    /**
     * @param {number} budget
     * @returns {boolean}
     */
    step(budget) {
        const ret = wasm.numericindexfilter_step(this.__wbg_ptr, budget);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0] !== 0;
    }
}
if (Symbol.dispose) NumericIndexFilter.prototype[Symbol.dispose] = NumericIndexFilter.prototype.free;

export class NumericIndexResult {
    static __wrap(ptr) {
        const obj = Object.create(NumericIndexResult.prototype);
        obj.__wbg_ptr = ptr;
        NumericIndexResultFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        NumericIndexResultFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_numericindexresult_free(ptr, 0);
    }
    /**
     * No result Vec clone or glue copy. Only the effective index region is
     * copied once into a JS-owned buffer; callers may transfer that buffer.
     * @returns {Uint32Array}
     */
    copy_indices() {
        const ret = wasm.numericindexresult_copy_indices(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {any}
     */
    metadata() {
        const ret = wasm.numericindexresult_metadata(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
}
if (Symbol.dispose) NumericIndexResult.prototype[Symbol.dispose] = NumericIndexResult.prototype.free;

export class NumericIndexSort {
    static __wrap(ptr) {
        const obj = Object.create(NumericIndexSort.prototype);
        obj.__wbg_ptr = ptr;
        NumericIndexSortFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        NumericIndexSortFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_numericindexsort_free(ptr, 0);
    }
    /**
     * @returns {NumericIndexResult}
     */
    finish() {
        const ret = wasm.numericindexsort_finish(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return NumericIndexResult.__wrap(ret[0]);
    }
    /**
     * @returns {number}
     */
    progress() {
        const ret = wasm.numericindexsort_progress(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0];
    }
    /**
     * @param {number} budget
     * @returns {boolean}
     */
    step(budget) {
        const ret = wasm.numericindexsort_step(this.__wbg_ptr, budget);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0] !== 0;
    }
}
if (Symbol.dispose) NumericIndexSort.prototype[Symbol.dispose] = NumericIndexSort.prototype.free;

export class OfficePasswordOwner {
    static __wrap(ptr) {
        const obj = Object.create(OfficePasswordOwner.prototype);
        obj.__wbg_ptr = ptr;
        OfficePasswordOwnerFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        OfficePasswordOwnerFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_officepasswordowner_free(ptr, 0);
    }
    /**
     * @returns {OfficePasswordResult}
     */
    finish() {
        const ret = wasm.officepasswordowner_finish(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return OfficePasswordResult.__wrap(ret[0]);
    }
    /**
     * @returns {number}
     */
    progress() {
        const ret = wasm.officepasswordowner_progress(this.__wbg_ptr);
        return ret;
    }
    /**
     * @param {number} budget
     * @returns {boolean}
     */
    step(budget) {
        const ret = wasm.officepasswordowner_step(this.__wbg_ptr, budget);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0] !== 0;
    }
}
if (Symbol.dispose) OfficePasswordOwner.prototype[Symbol.dispose] = OfficePasswordOwner.prototype.free;

export class OfficePasswordResult {
    static __wrap(ptr) {
        const obj = Object.create(OfficePasswordResult.prototype);
        obj.__wbg_ptr = ptr;
        OfficePasswordResultFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        OfficePasswordResultFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_officepasswordresult_free(ptr, 0);
    }
    /**
     * @returns {Uint8Array}
     */
    copy_hash() {
        const ret = wasm.officepasswordresult_copy_hash(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {any}
     */
    metadata() {
        const ret = wasm.officepasswordresult_metadata(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
}
if (Symbol.dispose) OfficePasswordResult.prototype[Symbol.dispose] = OfficePasswordResult.prototype.free;

export class RemoveDuplicatesOwnedResult {
    static __wrap(ptr) {
        const obj = Object.create(RemoveDuplicatesOwnedResult.prototype);
        obj.__wbg_ptr = ptr;
        RemoveDuplicatesOwnedResultFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        RemoveDuplicatesOwnedResultFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_removeduplicatesownedresult_free(ptr, 0);
    }
    /**
     * @returns {Uint32Array}
     */
    copy_indices() {
        const ret = wasm.removeduplicatesownedresult_copy_indices(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {any}
     */
    metadata() {
        const ret = wasm.removeduplicatesownedresult_metadata(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
}
if (Symbol.dispose) RemoveDuplicatesOwnedResult.prototype[Symbol.dispose] = RemoveDuplicatesOwnedResult.prototype.free;

export class RemoveDuplicatesStepper {
    static __wrap(ptr) {
        const obj = Object.create(RemoveDuplicatesStepper.prototype);
        obj.__wbg_ptr = ptr;
        RemoveDuplicatesStepperFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        RemoveDuplicatesStepperFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_removeduplicatesstepper_free(ptr, 0);
    }
    /**
     * @returns {RemoveDuplicatesOwnedResult}
     */
    finish() {
        const ret = wasm.removeduplicatesstepper_finish(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return RemoveDuplicatesOwnedResult.__wrap(ret[0]);
    }
    /**
     * @returns {number}
     */
    progress() {
        const ret = wasm.removeduplicatesstepper_progress(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0];
    }
    /**
     * @param {number} budget
     * @returns {boolean}
     */
    step(budget) {
        const ret = wasm.removeduplicatesstepper_step(this.__wbg_ptr, budget);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0] !== 0;
    }
}
if (Symbol.dispose) RemoveDuplicatesStepper.prototype[Symbol.dispose] = RemoveDuplicatesStepper.prototype.free;

/**
 * Independent output bytes; neither an input lease nor WASM linear memory is exposed.
 */
export class SheetCellMetadataProjection {
    static __wrap(ptr) {
        const obj = Object.create(SheetCellMetadataProjection.prototype);
        obj.__wbg_ptr = ptr;
        SheetCellMetadataProjectionFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        SheetCellMetadataProjectionFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_sheetcellmetadataprojection_free(ptr, 0);
    }
    /**
     * @returns {Uint8Array}
     */
    copy_bytes() {
        const ret = wasm.sheetcellmetadataprojection_copy_bytes(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {any}
     */
    metadata() {
        const ret = wasm.sheetcellmetadataprojection_metadata(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
}
if (Symbol.dispose) SheetCellMetadataProjection.prototype[Symbol.dispose] = SheetCellMetadataProjection.prototype.free;

export class SparklineSamplesOwnedResult {
    static __wrap(ptr) {
        const obj = Object.create(SparklineSamplesOwnedResult.prototype);
        obj.__wbg_ptr = ptr;
        SparklineSamplesOwnedResultFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        SparklineSamplesOwnedResultFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_sparklinesamplesownedresult_free(ptr, 0);
    }
    /**
     * @returns {Uint8Array}
     */
    copy_flags() {
        const ret = wasm.sparklinesamplesownedresult_copy_flags(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {Uint32Array}
     */
    copy_indices() {
        const ret = wasm.sparklinesamplesownedresult_copy_indices(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {Uint32Array}
     */
    copy_offsets() {
        const ret = wasm.sparklinesamplesownedresult_copy_offsets(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {Float64Array}
     */
    copy_values() {
        const ret = wasm.sparklinesamplesownedresult_copy_values(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {Float64Array}
     */
    copy_x() {
        const ret = wasm.sparklinesamplesownedresult_copy_x(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {any}
     */
    metadata() {
        const ret = wasm.sparklinesamplesownedresult_metadata(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
}
if (Symbol.dispose) SparklineSamplesOwnedResult.prototype[Symbol.dispose] = SparklineSamplesOwnedResult.prototype.free;

export class SparklineSamplesStepper {
    static __wrap(ptr) {
        const obj = Object.create(SparklineSamplesStepper.prototype);
        obj.__wbg_ptr = ptr;
        SparklineSamplesStepperFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        SparklineSamplesStepperFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_sparklinesamplesstepper_free(ptr, 0);
    }
    /**
     * @returns {SparklineSamplesOwnedResult}
     */
    finish() {
        const ret = wasm.sparklinesamplesstepper_finish(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return SparklineSamplesOwnedResult.__wrap(ret[0]);
    }
    /**
     * @returns {number}
     */
    progress() {
        const ret = wasm.sparklinesamplesstepper_progress(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0];
    }
    /**
     * @param {number} budget
     * @returns {boolean}
     */
    step(budget) {
        const ret = wasm.sparklinesamplesstepper_step(this.__wbg_ptr, budget);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0] !== 0;
    }
}
if (Symbol.dispose) SparklineSamplesStepper.prototype[Symbol.dispose] = SparklineSamplesStepper.prototype.free;

export class TextToColumnsOwnedResult {
    static __wrap(ptr) {
        const obj = Object.create(TextToColumnsOwnedResult.prototype);
        obj.__wbg_ptr = ptr;
        TextToColumnsOwnedResultFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        TextToColumnsOwnedResultFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_texttocolumnsownedresult_free(ptr, 0);
    }
    /**
     * @returns {Uint32Array}
     */
    copy_fields() {
        const ret = wasm.texttocolumnsownedresult_copy_fields(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {Uint32Array}
     */
    copy_rows() {
        const ret = wasm.texttocolumnsownedresult_copy_rows(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {Uint32Array}
     */
    copy_text() {
        const ret = wasm.texttocolumnsownedresult_copy_text(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {any}
     */
    metadata() {
        const ret = wasm.texttocolumnsownedresult_metadata(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
}
if (Symbol.dispose) TextToColumnsOwnedResult.prototype[Symbol.dispose] = TextToColumnsOwnedResult.prototype.free;

export class TextToColumnsStepper {
    static __wrap(ptr) {
        const obj = Object.create(TextToColumnsStepper.prototype);
        obj.__wbg_ptr = ptr;
        TextToColumnsStepperFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        TextToColumnsStepperFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_texttocolumnsstepper_free(ptr, 0);
    }
    /**
     * @returns {TextToColumnsOwnedResult}
     */
    finish() {
        const ret = wasm.texttocolumnsstepper_finish(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return TextToColumnsOwnedResult.__wrap(ret[0]);
    }
    /**
     * @returns {number}
     */
    progress() {
        const ret = wasm.texttocolumnsstepper_progress(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0];
    }
    /**
     * @param {number} budget
     * @returns {boolean}
     */
    step(budget) {
        const ret = wasm.texttocolumnsstepper_step(this.__wbg_ptr, budget);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0] !== 0;
    }
}
if (Symbol.dispose) TextToColumnsStepper.prototype[Symbol.dispose] = TextToColumnsStepper.prototype.free;

export class TypedCheckboxCells {
    static __wrap(ptr) {
        const obj = Object.create(TypedCheckboxCells.prototype);
        obj.__wbg_ptr = ptr;
        TypedCheckboxCellsFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        TypedCheckboxCellsFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_typedcheckboxcells_free(ptr, 0);
    }
    /**
     * @returns {TypedCheckboxCellsResult}
     */
    finish() {
        const ret = wasm.typedcheckboxcells_finish(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return TypedCheckboxCellsResult.__wrap(ret[0]);
    }
    /**
     * @returns {number}
     */
    progress() {
        const ret = wasm.typedcheckboxcells_progress(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0];
    }
    /**
     * @param {number} budget
     * @returns {boolean}
     */
    step(budget) {
        const ret = wasm.typedcheckboxcells_step(this.__wbg_ptr, budget);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0] !== 0;
    }
}
if (Symbol.dispose) TypedCheckboxCells.prototype[Symbol.dispose] = TypedCheckboxCells.prototype.free;

export class TypedCheckboxCellsResult {
    static __wrap(ptr) {
        const obj = Object.create(TypedCheckboxCellsResult.prototype);
        obj.__wbg_ptr = ptr;
        TypedCheckboxCellsResultFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        TypedCheckboxCellsResultFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_typedcheckboxcellsresult_free(ptr, 0);
    }
    /**
     * @returns {Uint32Array}
     */
    copy_runs() {
        const ret = wasm.typedcheckboxcellsresult_copy_runs(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {any}
     */
    metadata() {
        const ret = wasm.typedcheckboxcellsresult_metadata(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
}
if (Symbol.dispose) TypedCheckboxCellsResult.prototype[Symbol.dispose] = TypedCheckboxCellsResult.prototype.free;

/**
 * Unique owner of a budgeted query; free releases all retained input buffers.
 */
export class TypedMailMergeQuery {
    static __wrap(ptr) {
        const obj = Object.create(TypedMailMergeQuery.prototype);
        obj.__wbg_ptr = ptr;
        TypedMailMergeQueryFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        TypedMailMergeQueryFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_typedmailmergequery_free(ptr, 0);
    }
    /**
     * Moves the result and drops dictionaries, plan, and sorting scratch space.
     * @returns {TypedMailMergeQueryResult}
     */
    finish() {
        const ret = wasm.typedmailmergequery_finish(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return TypedMailMergeQueryResult.__wrap(ret[0]);
    }
    /**
     * Returns measured row/merge work, with no timer-derived progress.
     * @returns {number}
     */
    progress() {
        const ret = wasm.typedmailmergequery_progress(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0];
    }
    /**
     * A failed step destroys the retained input owner immediately.
     * @param {number} budget
     * @returns {boolean}
     */
    step(budget) {
        const ret = wasm.typedmailmergequery_step(this.__wbg_ptr, budget);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0] !== 0;
    }
}
if (Symbol.dispose) TypedMailMergeQuery.prototype[Symbol.dispose] = TypedMailMergeQuery.prototype.free;

/**
 * Completed query rows; the default JS output is an independent buffer.
 */
export class TypedMailMergeQueryResult {
    static __wrap(ptr) {
        const obj = Object.create(TypedMailMergeQueryResult.prototype);
        obj.__wbg_ptr = ptr;
        TypedMailMergeQueryResultFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        TypedMailMergeQueryResultFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_typedmailmergequeryresult_free(ptr, 0);
    }
    /**
     * The bridge leases only after allocating the JS destination, refreshes the
     * view against current memory, and copies once without await or reentrancy.
     * @returns {Uint32Array}
     */
    copy_indices() {
        const ret = wasm.typedmailmergequeryresult_copy_indices(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * Read after copy_indices to include its measured outbound copy.
     * @returns {any}
     */
    metadata() {
        const ret = wasm.typedmailmergequeryresult_metadata(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
}
if (Symbol.dispose) TypedMailMergeQueryResult.prototype[Symbol.dispose] = TypedMailMergeQueryResult.prototype.free;

export class TypedPivotAggregateBatch {
    static __wrap(ptr) {
        const obj = Object.create(TypedPivotAggregateBatch.prototype);
        obj.__wbg_ptr = ptr;
        TypedPivotAggregateBatchFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        TypedPivotAggregateBatchFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_typedpivotaggregatebatch_free(ptr, 0);
    }
    /**
     * @returns {Uint8Array}
     */
    copy_states() {
        const ret = wasm.typedpivotaggregatebatch_copy_states(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {Float64Array}
     */
    copy_values() {
        const ret = wasm.typedpivotaggregatebatch_copy_values(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {any}
     */
    metadata() {
        const ret = wasm.typedpivotaggregatebatch_metadata(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
}
if (Symbol.dispose) TypedPivotAggregateBatch.prototype[Symbol.dispose] = TypedPivotAggregateBatch.prototype.free;

export class TypedPivotAggregateTable {
    static __wrap(ptr) {
        const obj = Object.create(TypedPivotAggregateTable.prototype);
        obj.__wbg_ptr = ptr;
        TypedPivotAggregateTableFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        TypedPivotAggregateTableFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_typedpivotaggregatetable_free(ptr, 0);
    }
    /**
     * @param {Uint32Array} columns
     * @param {Uint8Array} operations
     * @param {Uint32Array} job_offsets
     * @param {Uint32Array} dimensions
     * @param {Uint32Array} item_offsets
     * @param {Uint32Array} items
     * @returns {TypedPivotAggregateBatch}
     */
    aggregate_batch(columns, operations, job_offsets, dimensions, item_offsets, items) {
        const ret = wasm.typedpivotaggregatetable_aggregate_batch(this.__wbg_ptr, columns, operations, job_offsets, dimensions, item_offsets, items);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return TypedPivotAggregateBatch.__wrap(ret[0]);
    }
    /**
     * @returns {any}
     */
    metadata() {
        const ret = wasm.typedpivotaggregatetable_metadata(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @param {Uint8Array} selection
     */
    set_selection(selection) {
        const ret = wasm.typedpivotaggregatetable_set_selection(this.__wbg_ptr, selection);
        if (ret[1]) {
            throw takeFromExternrefTable0(ret[0]);
        }
    }
}
if (Symbol.dispose) TypedPivotAggregateTable.prototype[Symbol.dispose] = TypedPivotAggregateTable.prototype.free;

export class TypedSheetRangeCursor {
    static __wrap(ptr) {
        const obj = Object.create(TypedSheetRangeCursor.prototype);
        obj.__wbg_ptr = ptr;
        TypedSheetRangeCursorFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        TypedSheetRangeCursorFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_typedsheetrangecursor_free(ptr, 0);
    }
    /**
     * @returns {any}
     */
    metadata() {
        const ret = wasm.typedsheetrangecursor_metadata(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @param {number} cells
     * @returns {Uint32Array}
     */
    next_batch(cells) {
        const ret = wasm.typedsheetrangecursor_next_batch(this.__wbg_ptr, cells);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
}
if (Symbol.dispose) TypedSheetRangeCursor.prototype[Symbol.dispose] = TypedSheetRangeCursor.prototype.free;

export class TypedSlicerMemberResult {
    static __wrap(ptr) {
        const obj = Object.create(TypedSlicerMemberResult.prototype);
        obj.__wbg_ptr = ptr;
        TypedSlicerMemberResultFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        TypedSlicerMemberResultFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_typedslicermemberresult_free(ptr, 0);
    }
    /**
     * @returns {Uint8Array}
     */
    copy_has_data() {
        const ret = wasm.typedslicermemberresult_copy_has_data(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * Shared bridge acquires a synchronous immutable lease only after the
     * JS destination allocation. Views never escape/await/reenter; each call
     * rebuilds its view against current memory, including after memory.grow.
     * @returns {Uint32Array}
     */
    copy_indices() {
        const ret = wasm.typedslicermemberresult_copy_indices(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {any}
     */
    metadata() {
        const ret = wasm.typedslicermemberresult_metadata(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
}
if (Symbol.dispose) TypedSlicerMemberResult.prototype[Symbol.dispose] = TypedSlicerMemberResult.prototype.free;

export class TypedSlicerMembers {
    static __wrap(ptr) {
        const obj = Object.create(TypedSlicerMembers.prototype);
        obj.__wbg_ptr = ptr;
        TypedSlicerMembersFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        TypedSlicerMembersFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_typedslicermembers_free(ptr, 0);
    }
    /**
     * @returns {TypedSlicerMemberResult}
     */
    finish() {
        const ret = wasm.typedslicermembers_finish(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return TypedSlicerMemberResult.__wrap(ret[0]);
    }
    /**
     * @returns {number}
     */
    progress() {
        const ret = wasm.typedslicermembers_progress(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0];
    }
    /**
     * @param {number} budget
     * @returns {boolean}
     */
    step(budget) {
        const ret = wasm.typedslicermembers_step(this.__wbg_ptr, budget);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0] !== 0;
    }
}
if (Symbol.dispose) TypedSlicerMembers.prototype[Symbol.dispose] = TypedSlicerMembers.prototype.free;

export class TypedValidationListQuery {
    static __wrap(ptr) {
        const obj = Object.create(TypedValidationListQuery.prototype);
        obj.__wbg_ptr = ptr;
        TypedValidationListQueryFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        TypedValidationListQueryFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_typedvalidationlistquery_free(ptr, 0);
    }
    /**
     * @returns {TypedValidationListQueryResult}
     */
    finish() {
        const ret = wasm.typedvalidationlistquery_finish(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return TypedValidationListQueryResult.__wrap(ret[0]);
    }
    /**
     * @returns {number}
     */
    progress() {
        const ret = wasm.typedvalidationlistquery_progress(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0];
    }
    /**
     * @param {number} budget
     * @returns {boolean}
     */
    step(budget) {
        const ret = wasm.typedvalidationlistquery_step(this.__wbg_ptr, budget);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0] !== 0;
    }
}
if (Symbol.dispose) TypedValidationListQuery.prototype[Symbol.dispose] = TypedValidationListQuery.prototype.free;

export class TypedValidationListQueryResult {
    static __wrap(ptr) {
        const obj = Object.create(TypedValidationListQueryResult.prototype);
        obj.__wbg_ptr = ptr;
        TypedValidationListQueryResultFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        TypedValidationListQueryResultFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_typedvalidationlistqueryresult_free(ptr, 0);
    }
    /**
     * The shared bridge creates a synchronous lease after destination
     * allocation and copies only the requested indices. No view escapes,
     * crosses await or survives memory.grow/reentrancy; the JS buffer is independent.
     * @returns {Uint32Array}
     */
    copy_indices() {
        const ret = wasm.typedvalidationlistqueryresult_copy_indices(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {any}
     */
    metadata() {
        const ret = wasm.typedvalidationlistqueryresult_metadata(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
}
if (Symbol.dispose) TypedValidationListQueryResult.prototype[Symbol.dispose] = TypedValidationListQueryResult.prototype.free;

/**
 * Retains one bounded staging batch and the expanded WebGPU vertices per surface.
 */
export class WebGpuVertexBuffer {
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        WebGpuVertexBufferFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_webgpuvertexbuffer_free(ptr, 0);
    }
    /**
     * Expands a complete staging batch; invalid input leaves existing vertices intact.
     * @param {number} count
     * @param {number} width
     * @param {number} height
     */
    append(count, width, height) {
        const ret = wasm.webgpuvertexbuffer_append(this.__wbg_ptr, count, width, height);
        if (ret[1]) {
            throw takeFromExternrefTable0(ret[0]);
        }
    }
    /**
     * Bytes uploaded by the current frame; GPU upload is a separate copy boundary.
     * @returns {number}
     */
    byte_length() {
        const ret = wasm.webgpuvertexbuffer_byte_length(this.__wbg_ptr);
        return ret >>> 0;
    }
    /**
     * Creates the staging owner through the shared bounded buffer allocator.
     */
    constructor() {
        const ret = wasm.webgpuvertexbuffer_new();
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        this.__wbg_ptr = ret[0];
        WebGpuVertexBufferFinalization.register(this, this.__wbg_ptr, this);
        return this;
    }
    /**
     * Starts a new frame, retaining bounded vertex capacity for this surface.
     */
    reset() {
        wasm.webgpuvertexbuffer_reset(this.__wbg_ptr);
    }
    /**
     * Actual retained staging and vertex capacity, excluding JS/GPU resources.
     * @returns {number}
     */
    retained_bytes() {
        const ret = wasm.webgpuvertexbuffer_retained_bytes(this.__wbg_ptr);
        return ret >>> 0;
    }
    /**
     * Number of writable f64 elements, valid while this owner is live.
     * @returns {number}
     */
    staging_len() {
        const ret = wasm.webgpuvertexbuffer_staging_len(this.__wbg_ptr);
        return ret >>> 0;
    }
    /**
     * The host writes this region synchronously, refreshing its memory view
     * after every call that may allocate. The region belongs to this owner.
     * @returns {number}
     */
    staging_ptr() {
        const ret = wasm.webgpuvertexbuffer_staging_ptr(this.__wbg_ptr);
        return ret >>> 0;
    }
    /**
     * Called synchronously with the native queue belonging to the surface.
     * The queue must consume the view immediately, without retaining it or
     * re-entering this WASM instance. No view may survive upload or owner free.
     * @param {any} queue
     * @param {any} buffer
     */
    upload(queue, buffer) {
        const ret = wasm.webgpuvertexbuffer_upload(this.__wbg_ptr, queue, buffer);
        if (ret[1]) {
            throw takeFromExternrefTable0(ret[0]);
        }
    }
}
if (Symbol.dispose) WebGpuVertexBuffer.prototype[Symbol.dispose] = WebGpuVertexBuffer.prototype.free;

/**
 * @returns {number}
 */
export function compute_protocol_version() {
    const ret = wasm.compute_protocol_version();
    return ret >>> 0;
}

/**
 * @returns {string}
 */
export function compute_version() {
    let deferred1_0;
    let deferred1_1;
    try {
        const ret = wasm.compute_version();
        deferred1_0 = ret[0];
        deferred1_1 = ret[1];
        return getStringFromWasm0(ret[0], ret[1]);
    } finally {
        wasm.__wbindgen_free(deferred1_0, deferred1_1, 1);
    }
}

/**
 * @returns {Promise<void>}
 */
export function compute_yield() {
    const ret = wasm.compute_yield();
    return ret;
}

/**
 * @param {Float64Array} values
 * @param {Uint8Array} states
 * @param {Uint32Array} category_ids
 * @param {any} control
 * @returns {NumericChartStatistics}
 */
export function create_chart_statistics(values, states, category_ids, control) {
    const ret = wasm.create_chart_statistics(values, states, category_ids, control);
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return NumericChartStatistics.__wrap(ret[0]);
}

/**
 * @param {Uint32Array} ranges
 * @param {Uint32Array} merges
 * @param {Uint32Array} positions
 * @param {Uint8Array} actions
 * @param {any} control
 * @returns {TypedCheckboxCells}
 */
export function create_checkbox_cells(ranges, merges, positions, actions, control) {
    const ret = wasm.create_checkbox_cells(ranges, merges, positions, actions, control);
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return TypedCheckboxCells.__wrap(ret[0]);
}

/**
 * @param {Uint16Array} text
 * @param {Uint32Array} paragraphs
 * @param {Uint8Array} directions
 * @param {any} control
 * @returns {DocumentBidiStepper}
 */
export function create_document_bidi(text, paragraphs, directions, control) {
    const ret = wasm.create_document_bidi(text, paragraphs, directions, control);
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return DocumentBidiStepper.__wrap(ret[0]);
}

/**
 * The host yields before constructing or invoking this synchronous upstream engine.
 * @param {string} language
 * @returns {DocumentGrammarOwner}
 */
export function create_document_grammar(language) {
    const ptr0 = passStringToWasm0(language, wasm.__wbindgen_malloc, wasm.__wbindgen_realloc);
    const len0 = WASM_VECTOR_LEN;
    const ret = wasm.create_document_grammar(ptr0, len0);
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return DocumentGrammarOwner.__wrap(ret[0]);
}

/**
 * @param {Uint16Array} text
 * @param {Uint32Array} segments
 * @param {Uint8Array} font_bytes
 * @param {any} control
 * @returns {DocumentShapingStepper}
 */
export function create_document_shaping(text, segments, font_bytes, control) {
    const ret = wasm.create_document_shaping(text, segments, font_bytes, control);
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return DocumentShapingStepper.__wrap(ret[0]);
}

/**
 * @param {Uint16Array} text
 * @param {Uint32Array} segments
 * @param {Uint8Array} font_bytes
 * @param {any} control
 * @returns {DocumentShapingStepper}
 */
export function create_document_shaping_batch(text, segments, font_bytes, control) {
    const ret = wasm.create_document_shaping_batch(text, segments, font_bytes, control);
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return DocumentShapingStepper.__wrap(ret[0]);
}

/**
 * Load original UTF-8 dictionary files using one copy per buffer into WASM.
 * @param {Uint8Array} aff
 * @param {Uint8Array} dic
 * @returns {DocumentSpellingDictionary}
 */
export function create_document_spelling_dictionary(aff, dic) {
    const ret = wasm.create_document_spelling_dictionary(aff, dic);
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return DocumentSpellingDictionary.__wrap(ret[0]);
}

/**
 * @param {Uint8Array} layers
 * @param {any} control
 * @returns {DrawingMLEffectStepper}
 */
export function create_drawingml_effects(layers, control) {
    const ret = wasm.create_drawingml_effects(layers, control);
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return DrawingMLEffectStepper.__wrap(ret[0]);
}

/**
 * @param {Float64Array} left
 * @param {Float64Array} right
 * @param {any} control
 * @returns {FormulaNumericStepper}
 */
export function create_formula_numeric(left, right, control) {
    const ret = wasm.create_formula_numeric(left, right, control);
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return FormulaNumericStepper.__wrap(ret[0]);
}

/**
 * Construct a search from a typed control DTO under the shared task budget.
 * @param {any} control
 * @returns {GoalSeekOwner}
 */
export function create_goal_seek(control) {
    const ret = wasm.create_goal_seek(control);
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return GoalSeekOwner.__wrap(ret[0]);
}

/**
 * Copy one row-major coefficient matrix after shape and peak-budget checks.
 * @param {Float64Array} input
 * @param {any} control
 * @returns {LinearProgramOwner}
 */
export function create_linear_program(input, control) {
    const ret = wasm.create_linear_program(input, control);
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return LinearProgramOwner.__wrap(ret[0]);
}

/**
 * Check admission before copying six ordinary typed arrays into retained memory.
 * @param {Float64Array} numbers
 * @param {Uint8Array} states
 * @param {Uint32Array} text_ids
 * @param {Uint32Array} offsets
 * @param {Uint32Array} characters
 * @param {Uint32Array} ranks
 * @param {any} control
 * @returns {TypedMailMergeQuery}
 */
export function create_mail_merge_query(numbers, states, text_ids, offsets, characters, ranks, control) {
    const ret = wasm.create_mail_merge_query(numbers, states, text_ids, offsets, characters, ranks, control);
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return TypedMailMergeQuery.__wrap(ret[0]);
}

/**
 * @param {Float64Array} values
 * @param {Uint8Array} states
 * @param {any} control
 * @returns {NumericAggregator}
 */
export function create_numeric_aggregate(values, states, control) {
    const ret = wasm.create_numeric_aggregate(values, states, control);
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return NumericAggregator.__wrap(ret[0]);
}

/**
 * @param {Float64Array} values
 * @param {Uint8Array} states
 * @param {any} control
 * @returns {NumericIndexFilter}
 */
export function create_numeric_filter(values, states, control) {
    const ret = wasm.create_numeric_filter(values, states, control);
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return NumericIndexFilter.__wrap(ret[0]);
}

/**
 * @param {Float64Array} values
 * @param {Uint8Array} states
 * @param {any} control
 * @returns {NumericIndexSort}
 */
export function create_numeric_sort(values, states, control) {
    const ret = wasm.create_numeric_sort(values, states, control);
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return NumericIndexSort.__wrap(ret[0]);
}

/**
 * @param {Uint8Array} input
 * @param {any} control
 * @returns {OfficePasswordOwner}
 */
export function create_office_password(input, control) {
    const ret = wasm.create_office_password(input, control);
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return OfficePasswordOwner.__wrap(ret[0]);
}

/**
 * @param {Float64Array} values
 * @param {Uint8Array} states
 * @param {Uint32Array} labels
 * @param {any} control
 * @returns {TypedPivotAggregateTable}
 */
export function create_pivot_aggregate_table(values, states, labels, control) {
    const ret = wasm.create_pivot_aggregate_table(values, states, labels, control);
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return TypedPivotAggregateTable.__wrap(ret[0]);
}

/**
 * @param {Uint32Array} keys
 * @param {any} control
 * @returns {RemoveDuplicatesStepper}
 */
export function create_remove_duplicates(keys, control) {
    const ret = wasm.create_remove_duplicates(keys, control);
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return RemoveDuplicatesStepper.__wrap(ret[0]);
}

/**
 * @param {Uint32Array} rows
 * @param {Uint32Array} columns
 * @param {any} control
 * @returns {TypedSheetRangeCursor}
 */
export function create_sheet_range_cursor(rows, columns, control) {
    const ret = wasm.create_sheet_range_cursor(rows, columns, control);
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return TypedSheetRangeCursor.__wrap(ret[0]);
}

/**
 * @param {Float64Array} values
 * @param {Uint8Array} states
 * @param {Uint32Array} text_ids
 * @param {Uint8Array} availability
 * @param {Uint32Array} text_offsets
 * @param {Uint8Array} text_bytes
 * @param {Uint32Array} text_ranks
 * @param {any} control
 * @returns {TypedSlicerMembers}
 */
export function create_slicer_members(values, states, text_ids, availability, text_offsets, text_bytes, text_ranks, control) {
    const ret = wasm.create_slicer_members(values, states, text_ids, availability, text_offsets, text_bytes, text_ranks, control);
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return TypedSlicerMembers.__wrap(ret[0]);
}

/**
 * @param {Float64Array} values
 * @param {Uint8Array} states
 * @param {Float64Array} dates
 * @param {Uint32Array} offsets
 * @param {any} control
 * @returns {SparklineSamplesStepper}
 */
export function create_sparkline_samples(values, states, dates, offsets, control) {
    const ret = wasm.create_sparkline_samples(values, states, dates, offsets, control);
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return SparklineSamplesStepper.__wrap(ret[0]);
}

/**
 * Copies two independent inputs into an owned, cancellable parsing plan.
 * @param {Uint32Array} text
 * @param {Uint32Array} offsets
 * @param {any} control
 * @returns {TextToColumnsStepper}
 */
export function create_text_to_columns(text, offsets, control) {
    const ret = wasm.create_text_to_columns(text, offsets, control);
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return TextToColumnsStepper.__wrap(ret[0]);
}

/**
 * @param {Uint32Array} offsets
 * @param {Uint8Array} text_bytes
 * @param {Uint8Array} query_bytes
 * @param {any} control
 * @returns {TypedValidationListQuery}
 */
export function create_validation_list_query(offsets, text_bytes, query_bytes, control) {
    const ret = wasm.create_validation_list_query(offsets, text_bytes, query_bytes, control);
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return TypedValidationListQuery.__wrap(ret[0]);
}

/**
 * @returns {any}
 */
export function office_wasm_bridge_capabilities() {
    const ret = wasm.office_wasm_bridge_capabilities();
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return takeFromExternrefTable0(ret[0]);
}

/**
 * JavaScript entry point for the scoped browser/Worker macro-task scheduler.
 * @returns {Promise<void>}
 */
export function office_wasm_yield() {
    const ret = wasm.office_wasm_yield();
    return ret;
}

/**
 * @param {Uint8Array} input
 * @param {any} control
 * @returns {SheetCellMetadataProjection}
 */
export function project_sheet_cell_metadata(input, control) {
    const ret = wasm.project_sheet_cell_metadata(input, control);
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return SheetCellMetadataProjection.__wrap(ret[0]);
}

/**
 * Managed capacity and reuse counters for this WASM instance and thread.
 * @returns {any}
 */
export function wasm_buffer_pool_metadata() {
    const ret = wasm.wasm_buffer_pool_metadata();
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return takeFromExternrefTable0(ret[0]);
}

/**
 * Applies explicit capacity limits without changing ownership of live buffers.
 * @param {any} limits
 * @returns {any}
 */
export function wasm_configure_buffer_pool(limits) {
    const ret = wasm.wasm_configure_buffer_pool(limits);
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return takeFromExternrefTable0(ret[0]);
}

/**
 * Releases unused cached blocks; live buffers and leases remain owned.
 * @returns {any}
 */
export function wasm_trim_buffer_pool() {
    const ret = wasm.wasm_trim_buffer_pool();
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return takeFromExternrefTable0(ret[0]);
}
function __wbg_get_imports() {
    const import0 = {
        __proto__: null,
        __wbg_Error_208446807d0d1e30: function(arg0, arg1) {
            const ret = Error(getStringFromWasm0(arg0, arg1));
            return ret;
        },
        __wbg_Number_ff192a72a0dcdf6d: function(arg0) {
            const ret = Number(arg0);
            return ret;
        },
        __wbg_String_8564e559799eccda: function(arg0, arg1) {
            const ret = String(arg1);
            const ptr1 = passStringToWasm0(ret, wasm.__wbindgen_malloc, wasm.__wbindgen_realloc);
            const len1 = WASM_VECTOR_LEN;
            getDataViewMemory0().setInt32((arg0 >>> 0) + 4 * 1, len1, true);
            getDataViewMemory0().setInt32((arg0 >>> 0) + 4 * 0, ptr1, true);
        },
        __wbg___wbindgen_bigint_get_as_i64_11da4b52cd0aedef: function(arg0, arg1) {
            const v = arg1;
            const ret = typeof(v) === 'bigint' ? v : undefined;
            getDataViewMemory0().setBigInt64((arg0 >>> 0) + 8 * 1, isLikeNone(ret) ? BigInt(0) : ret, true);
            getDataViewMemory0().setInt32((arg0 >>> 0) + 4 * 0, !isLikeNone(ret), true);
        },
        __wbg___wbindgen_boolean_get_4f1baf9a00be3c74: function(arg0) {
            const v = arg0;
            const ret = typeof(v) === 'boolean' ? v : undefined;
            return isLikeNone(ret) ? 0xFFFFFF : ret ? 1 : 0;
        },
        __wbg___wbindgen_debug_string_f249a2a76caa9a55: function(arg0, arg1) {
            const ret = debugString(arg1);
            const ptr1 = passStringToWasm0(ret, wasm.__wbindgen_malloc, wasm.__wbindgen_realloc);
            const len1 = WASM_VECTOR_LEN;
            getDataViewMemory0().setInt32((arg0 >>> 0) + 4 * 1, len1, true);
            getDataViewMemory0().setInt32((arg0 >>> 0) + 4 * 0, ptr1, true);
        },
        __wbg___wbindgen_in_3f58a9d3b3a7eed2: function(arg0, arg1) {
            const ret = arg0 in arg1;
            return ret;
        },
        __wbg___wbindgen_is_bigint_5fa10641e039d3ef: function(arg0) {
            const ret = typeof(arg0) === 'bigint';
            return ret;
        },
        __wbg___wbindgen_is_function_741ff2bb612836f5: function(arg0) {
            const ret = typeof(arg0) === 'function';
            return ret;
        },
        __wbg___wbindgen_is_object_8b968c3ab8e96595: function(arg0) {
            const val = arg0;
            const ret = typeof(val) === 'object' && val !== null;
            return ret;
        },
        __wbg___wbindgen_is_string_fc456fee5d3317de: function(arg0) {
            const ret = typeof(arg0) === 'string';
            return ret;
        },
        __wbg___wbindgen_is_undefined_be5b34249ff1fc15: function(arg0) {
            const ret = arg0 === undefined;
            return ret;
        },
        __wbg___wbindgen_jsval_eq_38d7bfbe4cc84039: function(arg0, arg1) {
            const ret = arg0 === arg1;
            return ret;
        },
        __wbg___wbindgen_jsval_loose_eq_b2f214e2e4b30e36: function(arg0, arg1) {
            const ret = arg0 == arg1;
            return ret;
        },
        __wbg___wbindgen_memory_17a1178bc3328ea3: function() {
            const ret = wasm.memory;
            return ret;
        },
        __wbg___wbindgen_number_get_934b640d0889af78: function(arg0, arg1) {
            const obj = arg1;
            const ret = typeof(obj) === 'number' ? obj : undefined;
            getDataViewMemory0().setFloat64((arg0 >>> 0) + 8 * 1, isLikeNone(ret) ? 0 : ret, true);
            getDataViewMemory0().setInt32((arg0 >>> 0) + 4 * 0, !isLikeNone(ret), true);
        },
        __wbg___wbindgen_string_get_7ce8eee7fd327545: function(arg0, arg1) {
            const obj = arg1;
            const ret = typeof(obj) === 'string' ? obj : undefined;
            var ptr1 = isLikeNone(ret) ? 0 : passStringToWasm0(ret, wasm.__wbindgen_malloc, wasm.__wbindgen_realloc);
            var len1 = WASM_VECTOR_LEN;
            getDataViewMemory0().setInt32((arg0 >>> 0) + 4 * 1, len1, true);
            getDataViewMemory0().setInt32((arg0 >>> 0) + 4 * 0, ptr1, true);
        },
        __wbg___wbindgen_throw_4c88d8bf264fd984: function(arg0, arg1) {
            throw new Error(getStringFromWasm0(arg0, arg1));
        },
        __wbg__wbg_cb_unref_09736879a3f67559: function(arg0) {
            arg0._wbg_cb_unref();
        },
        __wbg_activeElement_6c30fe7fda33ef51: function(arg0) {
            const ret = arg0.activeElement;
            return isLikeNone(ret) ? 0 : addToExternrefTable0(ret);
        },
        __wbg_activeElement_f9fa238dd2650f32: function(arg0) {
            const ret = arg0.activeElement;
            return isLikeNone(ret) ? 0 : addToExternrefTable0(ret);
        },
        __wbg_addEventListener_847fd86b8c33ec43: function() { return handleError(function (arg0, arg1, arg2, arg3) {
            arg0.addEventListener(getStringFromWasm0(arg1, arg2), arg3);
        }, arguments); },
        __wbg_allocate_bytes_ac6caf48d8d5f519: function() { return handleError(function (arg0) {
            const ret = new Uint8Array(arg0 >>> 0);
            return ret;
        }, arguments); },
        __wbg_allocate_indices_965b270092cd8a99: function() { return handleError(function (arg0) {
            const ret = new Uint32Array(arg0 >>> 0);
            return ret;
        }, arguments); },
        __wbg_allocate_numbers_dcc80a2c3d8cd883: function() { return handleError(function (arg0) {
            const ret = new Float64Array(arg0 >>> 0);
            return ret;
        }, arguments); },
        __wbg_buffer_0eaa216bac6b8749: function(arg0) {
            const ret = arg0.buffer;
            return ret;
        },
        __wbg_buffer_477574b02c761fa1: function(arg0) {
            const ret = arg0.buffer;
            return ret;
        },
        __wbg_buffer_57476cc1661662e7: function(arg0) {
            const ret = arg0.buffer;
            return ret;
        },
        __wbg_buffer_9e12a16e72b0c535: function(arg0) {
            const ret = arg0.buffer;
            return ret;
        },
        __wbg_buffer_aca05a93c046db1a: function(arg0) {
            const ret = arg0.buffer;
            return ret;
        },
        __wbg_call_40b008ba32f73991: function() { return handleError(function (arg0, arg1) {
            const ret = arg0.call(arg1);
            return ret;
        }, arguments); },
        __wbg_call_a410eb4b59ed5965: function() { return handleError(function (arg0, arg1, arg2) {
            const ret = arg0.call(arg1, arg2);
            return ret;
        }, arguments); },
        __wbg_clearTimeout_d859c3fbfd863ce7: function(arg0, arg1) {
            arg0.clearTimeout(arg1);
        },
        __wbg_clearTimeout_fd2c5dfcf4c67f84: function(arg0, arg1) {
            arg0.clearTimeout(arg1);
        },
        __wbg_close_ba88eb9a9b3180c7: function(arg0) {
            arg0.close();
        },
        __wbg_done_57e08d0be6e30c02: function(arg0) {
            const ret = arg0.done;
            return ret;
        },
        __wbg_entries_7bb1459bd9b5c2b9: function(arg0) {
            const ret = Object.entries(arg0);
            return ret;
        },
        __wbg_focus_0a8d513ea5d8338e: function() { return handleError(function (arg0, arg1) {
            arg0.focus(arg1);
        }, arguments); },
        __wbg_getRandomValues_5d8c030b527203a6: function() { return handleError(function (arg0, arg1) {
            globalThis.crypto.getRandomValues(getArrayU8FromWasm0(arg0, arg1));
        }, arguments); },
        __wbg_getRootNode_6de097189559981d: function(arg0) {
            const ret = arg0.getRootNode();
            return ret;
        },
        __wbg_get_635eea311fa1a291: function() { return handleError(function (arg0, arg1) {
            const ret = Reflect.get(arg0, arg1);
            return ret;
        }, arguments); },
        __wbg_get_d7176cfb76d71114: function(arg0, arg1) {
            const ret = arg0[arg1 >>> 0];
            return ret;
        },
        __wbg_get_unchecked_e6325ad374eff861: function(arg0, arg1) {
            const ret = arg0[arg1 >>> 0];
            return ret;
        },
        __wbg_instanceof_ArrayBuffer_12cdaa4161423e6b: function(arg0) {
            let result;
            try {
                result = arg0 instanceof ArrayBuffer;
            } catch (_) {
                result = false;
            }
            const ret = result;
            return ret;
        },
        __wbg_instanceof_HtmlInputElement_28751c98d77a5a65: function(arg0) {
            let result;
            try {
                result = arg0 instanceof HTMLInputElement;
            } catch (_) {
                result = false;
            }
            const ret = result;
            return ret;
        },
        __wbg_instanceof_HtmlTextAreaElement_37c6efee878106d5: function(arg0) {
            let result;
            try {
                result = arg0 instanceof HTMLTextAreaElement;
            } catch (_) {
                result = false;
            }
            const ret = result;
            return ret;
        },
        __wbg_instanceof_Map_0b4fc8b62e73f163: function(arg0) {
            let result;
            try {
                result = arg0 instanceof Map;
            } catch (_) {
                result = false;
            }
            const ret = result;
            return ret;
        },
        __wbg_instanceof_ShadowRoot_cd78159e03fed884: function(arg0) {
            let result;
            try {
                result = arg0 instanceof ShadowRoot;
            } catch (_) {
                result = false;
            }
            const ret = result;
            return ret;
        },
        __wbg_instanceof_Uint8Array_d7aeb0dcb3108fea: function(arg0) {
            let result;
            try {
                result = arg0 instanceof Uint8Array;
            } catch (_) {
                result = false;
            }
            const ret = result;
            return ret;
        },
        __wbg_instanceof_Window_5cf453f5639aa1a2: function(arg0) {
            let result;
            try {
                result = arg0 instanceof Window;
            } catch (_) {
                result = false;
            }
            const ret = result;
            return ret;
        },
        __wbg_instanceof_WorkerGlobalScope_a8f1cd8c19b6daec: function(arg0) {
            let result;
            try {
                result = arg0 instanceof WorkerGlobalScope;
            } catch (_) {
                result = false;
            }
            const ret = result;
            return ret;
        },
        __wbg_isArray_bcf1376d0d732d08: function(arg0) {
            const ret = Array.isArray(arg0);
            return ret;
        },
        __wbg_isConnected_c529655b02d009e7: function(arg0) {
            const ret = arg0.isConnected;
            return ret;
        },
        __wbg_isSafeInteger_1a35ba4d31e71d38: function(arg0) {
            const ret = Number.isSafeInteger(arg0);
            return ret;
        },
        __wbg_is_2248ff2b575d60c7: function(arg0, arg1) {
            const ret = Object.is(arg0, arg1);
            return ret;
        },
        __wbg_iterator_e4c5e8f68ada7b58: function() {
            const ret = Symbol.iterator;
            return ret;
        },
        __wbg_length_186163212ffe79c3: function(arg0) {
            const ret = arg0.length;
            return ret;
        },
        __wbg_length_2bed110acaa683b2: function(arg0) {
            const ret = arg0.length;
            return ret;
        },
        __wbg_length_5a8bb8abe1e54e15: function(arg0) {
            const ret = arg0.length;
            return ret;
        },
        __wbg_length_b03a0fabb109b1e9: function(arg0) {
            const ret = arg0.length;
            return ret;
        },
        __wbg_length_c702d06d28b96b72: function(arg0) {
            const ret = arg0.length;
            return ret;
        },
        __wbg_new_13de428334042d26: function(arg0) {
            const ret = new Uint8Array(arg0);
            return ret;
        },
        __wbg_new_37eb45aaf5eeb820: function() {
            const ret = new Array();
            return ret;
        },
        __wbg_new_4f75c2b453083268: function() { return handleError(function () {
            const ret = new MessageChannel();
            return ret;
        }, arguments); },
        __wbg_new_7075786089b89c5e: function() {
            const ret = new Map();
            return ret;
        },
        __wbg_new_787b9fb330d55d78: function(arg0, arg1) {
            const ret = new Error(getStringFromWasm0(arg0, arg1));
            return ret;
        },
        __wbg_new_8a1847cd91d0d7fb: function(arg0, arg1) {
            const ret = new RangeError(getStringFromWasm0(arg0, arg1));
            return ret;
        },
        __wbg_new_ba40181b3f24ac80: function(arg0, arg1) {
            try {
                var state0 = {a: arg0, b: arg1};
                var cb0 = (arg0, arg1) => {
                    const a = state0.a;
                    state0.a = 0;
                    try {
                        return wasm_bindgen_b256543fee00b9ef___convert__closures_____invoke___js_sys_169fef995712a120___Function_fn_wasm_bindgen_b256543fee00b9ef___JsValue_____wasm_bindgen_b256543fee00b9ef___sys__Undefined___js_sys_169fef995712a120___Function_fn_wasm_bindgen_b256543fee00b9ef___JsValue_____wasm_bindgen_b256543fee00b9ef___sys__Undefined_______true_(a, state0.b, arg0, arg1);
                    } finally {
                        state0.a = a;
                    }
                };
                const ret = new Promise(cb0);
                return ret;
            } finally {
                state0.a = 0;
            }
        },
        __wbg_new_cd4348290afae586: function() {
            const ret = new Object();
            return ret;
        },
        __wbg_new_typed_e09da9dae6ee5935: function(arg0, arg1) {
            try {
                var state0 = {a: arg0, b: arg1};
                var cb0 = (arg0, arg1) => {
                    const a = state0.a;
                    state0.a = 0;
                    try {
                        return wasm_bindgen_b256543fee00b9ef___convert__closures_____invoke___js_sys_169fef995712a120___Function_fn_wasm_bindgen_b256543fee00b9ef___JsValue_____wasm_bindgen_b256543fee00b9ef___sys__Undefined___js_sys_169fef995712a120___Function_fn_wasm_bindgen_b256543fee00b9ef___JsValue_____wasm_bindgen_b256543fee00b9ef___sys__Undefined_______true_(a, state0.b, arg0, arg1);
                    } finally {
                        state0.a = a;
                    }
                };
                const ret = new Promise(cb0);
                return ret;
            } finally {
                state0.a = 0;
            }
        },
        __wbg_next_178c1651c11432b3: function(arg0) {
            const ret = arg0.next;
            return ret;
        },
        __wbg_next_af5ac6a08bb0a717: function() { return handleError(function (arg0) {
            const ret = arg0.next();
            return ret;
        }, arguments); },
        __wbg_ownerDocument_adefd47fd596fe80: function(arg0) {
            const ret = arg0.ownerDocument;
            return isLikeNone(ret) ? 0 : addToExternrefTable0(ret);
        },
        __wbg_port1_3496d05bb44c8f4e: function(arg0) {
            const ret = arg0.port1;
            return ret;
        },
        __wbg_port2_7bdd24b86c6fc95d: function(arg0) {
            const ret = arg0.port2;
            return ret;
        },
        __wbg_postMessage_56704f0f0cc1999c: function() { return handleError(function (arg0, arg1) {
            arg0.postMessage(arg1);
        }, arguments); },
        __wbg_probe_buffer_04e1ba1d7729158f: function() { return handleError(function (arg0, arg1, arg2) {
            const ret = new Uint8Array(arg0, arg1 >>> 0, arg2 >>> 0);
            return ret;
        }, arguments); },
        __wbg_prototypesetcall_13162965d1fe7aa3: function(arg0, arg1, arg2) {
            Uint8Array.prototype.set.call(getArrayU8FromWasm0(arg0, arg1), arg2);
        },
        __wbg_prototypesetcall_176a45d9d7816388: function(arg0, arg1, arg2) {
            Uint16Array.prototype.set.call(getArrayU16FromWasm0(arg0, arg1), arg2);
        },
        __wbg_prototypesetcall_4aea6470234c8414: function(arg0, arg1, arg2) {
            Uint32Array.prototype.set.call(getArrayU32FromWasm0(arg0, arg1), arg2);
        },
        __wbg_prototypesetcall_a366c038a3918afa: function(arg0, arg1, arg2) {
            Float64Array.prototype.set.call(getArrayF64FromWasm0(arg0, arg1), arg2);
        },
        __wbg_queueMicrotask_1e8503a8a690f0a3: function(arg0) {
            const ret = arg0.queueMicrotask;
            return ret;
        },
        __wbg_queueMicrotask_4a1a4d8dd332373b: function(arg0) {
            queueMicrotask(arg0);
        },
        __wbg_removeEventListener_4e20bd5fac3de092: function() { return handleError(function (arg0, arg1, arg2, arg3) {
            arg0.removeEventListener(getStringFromWasm0(arg1, arg2), arg3);
        }, arguments); },
        __wbg_resolve_dbf78ab4942478b0: function(arg0) {
            const ret = Promise.resolve(arg0);
            return ret;
        },
        __wbg_setProperty_3fe74e09d53acb0b: function() { return handleError(function (arg0, arg1, arg2, arg3, arg4) {
            arg0.setProperty(getStringFromWasm0(arg1, arg2), getStringFromWasm0(arg3, arg4));
        }, arguments); },
        __wbg_setSelectionRange_849f28aa6cf12f64: function() { return handleError(function (arg0, arg1, arg2, arg3, arg4) {
            arg0.setSelectionRange(arg1 >>> 0, arg2 >>> 0, getStringFromWasm0(arg3, arg4));
        }, arguments); },
        __wbg_setSelectionRange_a90dc6e7097b0a15: function() { return handleError(function (arg0, arg1, arg2, arg3, arg4) {
            arg0.setSelectionRange(arg1 >>> 0, arg2 >>> 0, getStringFromWasm0(arg3, arg4));
        }, arguments); },
        __wbg_setTimeout_7b54aa5f72cd7066: function() { return handleError(function (arg0, arg1, arg2) {
            const ret = arg0.setTimeout(arg1, arg2);
            return ret;
        }, arguments); },
        __wbg_setTimeout_9ef22b48643bd7de: function() { return handleError(function (arg0, arg1, arg2) {
            const ret = arg0.setTimeout(arg1, arg2);
            return ret;
        }, arguments); },
        __wbg_set_118fefd528ab0a79: function(arg0, arg1, arg2) {
            arg0.set(arg1, arg2 >>> 0);
        },
        __wbg_set_33fed6813b060081: function(arg0, arg1, arg2) {
            arg0.set(arg1, arg2 >>> 0);
        },
        __wbg_set_41d4160be415d65f: function(arg0, arg1, arg2) {
            arg0.set(arg1, arg2 >>> 0);
        },
        __wbg_set_8282f7e0d2d01336: function(arg0, arg1, arg2) {
            const ret = arg0.set(arg1, arg2);
            return ret;
        },
        __wbg_set_d2d33b52458e984a: function(arg0, arg1, arg2) {
            arg0[arg1 >>> 0] = arg2;
        },
        __wbg_set_e4b9a833d288759a: function(arg0, arg1, arg2) {
            arg0[arg1] = arg2;
        },
        __wbg_set_onmessage_5e09c5c5df17fb8b: function(arg0, arg1) {
            arg0.onmessage = arg1;
        },
        __wbg_set_prevent_scroll_1d8392770c4be456: function(arg0, arg1) {
            arg0.preventScroll = arg1 !== 0;
        },
        __wbg_start_519d7e0585a678a1: function(arg0) {
            arg0.start();
        },
        __wbg_static_accessor_GLOBAL_THIS_003ee833af9699fc: function() {
            const ret = typeof globalThis === 'undefined' ? undefined : globalThis;
            return isLikeNone(ret) ? 0 : addToExternrefTable0(ret);
        },
        __wbg_static_accessor_GLOBAL_e4293fb22cbe77da: function() {
            const ret = typeof global === 'undefined' ? undefined : global;
            return isLikeNone(ret) ? 0 : addToExternrefTable0(ret);
        },
        __wbg_static_accessor_SELF_53bb20457401453d: function() {
            const ret = typeof self === 'undefined' ? undefined : self;
            return isLikeNone(ret) ? 0 : addToExternrefTable0(ret);
        },
        __wbg_static_accessor_WINDOW_b5e0810bfecb7feb: function() {
            const ret = typeof window === 'undefined' ? undefined : window;
            return isLikeNone(ret) ? 0 : addToExternrefTable0(ret);
        },
        __wbg_style_f499e599ac70277f: function(arg0) {
            const ret = arg0.style;
            return ret;
        },
        __wbg_then_656f253a5dd7d8ea: function(arg0, arg1, arg2) {
            const ret = arg0.then(arg1, arg2);
            return ret;
        },
        __wbg_then_e3f7f2d365708be8: function(arg0, arg1) {
            const ret = arg0.then(arg1);
            return ret;
        },
        __wbg_value_df0a0e29a4d182fe: function(arg0, arg1) {
            const ret = arg1.value;
            const ptr1 = passStringToWasm0(ret, wasm.__wbindgen_malloc, wasm.__wbindgen_realloc);
            const len1 = WASM_VECTOR_LEN;
            getDataViewMemory0().setInt32((arg0 >>> 0) + 4 * 1, len1, true);
            getDataViewMemory0().setInt32((arg0 >>> 0) + 4 * 0, ptr1, true);
        },
        __wbg_value_e0f328965e184931: function(arg0) {
            const ret = arg0.value;
            return ret;
        },
        __wbg_value_f61036dc298faa36: function(arg0, arg1) {
            const ret = arg1.value;
            const ptr1 = passStringToWasm0(ret, wasm.__wbindgen_malloc, wasm.__wbindgen_realloc);
            const len1 = WASM_VECTOR_LEN;
            getDataViewMemory0().setInt32((arg0 >>> 0) + 4 * 1, len1, true);
            getDataViewMemory0().setInt32((arg0 >>> 0) + 4 * 0, ptr1, true);
        },
        __wbg_values_f55adc165fead356: function() { return handleError(function (arg0) {
            const ret = arg0.values();
            return ret;
        }, arguments); },
        __wbg_writeBuffer_91f5fdaa207fa89f: function() { return handleError(function (arg0, arg1, arg2, arg3) {
            arg0.writeBuffer(arg1, arg2 >>> 0, arg3);
        }, arguments); },
        __wbindgen_generic_0000000000000001: function(arg0, arg1) {
            // Cast intrinsic for `Closure(Closure { owned: true, function: Function { arguments: [Externref], shim_idx: 2399, ret: Result(Unit), inner_ret: Some(Result(Unit)) }, mutable: true }) -> Externref`.
            const ret = makeMutClosure(arg0, arg1, wasm_bindgen_b256543fee00b9ef___convert__closures_____invoke___wasm_bindgen_b256543fee00b9ef___JsValue__core_6a51abefd5362b2___result__Result_____wasm_bindgen_b256543fee00b9ef___JsError___true_);
            return ret;
        },
        __wbindgen_generic_0000000000000002: function(arg0, arg1) {
            // Cast intrinsic for `Closure(Closure { owned: true, function: Function { arguments: [NamedExternref("Event")], shim_idx: 2358, ret: Unit, inner_ret: Some(Unit) }, mutable: true }) -> Externref`.
            const ret = makeMutClosure(arg0, arg1, wasm_bindgen_b256543fee00b9ef___convert__closures_____invoke___web_sys_6e1261ce142dc298___features__gen_Event__Event______true_);
            return ret;
        },
        __wbindgen_generic_0000000000000003: function(arg0, arg1) {
            // Cast intrinsic for `Closure(Closure { owned: true, function: Function { arguments: [], shim_idx: 2360, ret: Unit, inner_ret: Some(Unit) }, mutable: true }) -> Externref`.
            const ret = makeMutClosure(arg0, arg1, wasm_bindgen_b256543fee00b9ef___convert__closures_____invoke_______true_);
            return ret;
        },
        __wbindgen_generic_0000000000000004: function(arg0) {
            // Cast intrinsic for `F64 -> Externref`.
            const ret = arg0;
            return ret;
        },
        __wbindgen_generic_0000000000000005: function(arg0) {
            // Cast intrinsic for `I64 -> Externref`.
            const ret = arg0;
            return ret;
        },
        __wbindgen_generic_0000000000000006: function(arg0, arg1) {
            // Cast intrinsic for `Ref(Slice(F32)) -> NamedExternref("Float32Array")`.
            const ret = getArrayF32FromWasm0(arg0, arg1);
            return ret;
        },
        __wbindgen_generic_0000000000000007: function(arg0, arg1) {
            // Cast intrinsic for `Ref(Slice(F64)) -> NamedExternref("Float64Array")`.
            const ret = getArrayF64FromWasm0(arg0, arg1);
            return ret;
        },
        __wbindgen_generic_0000000000000008: function(arg0, arg1) {
            // Cast intrinsic for `Ref(Slice(U32)) -> NamedExternref("Uint32Array")`.
            const ret = getArrayU32FromWasm0(arg0, arg1);
            return ret;
        },
        __wbindgen_generic_0000000000000009: function(arg0, arg1) {
            // Cast intrinsic for `Ref(Slice(U8)) -> NamedExternref("Uint8Array")`.
            const ret = getArrayU8FromWasm0(arg0, arg1);
            return ret;
        },
        __wbindgen_generic_000000000000000a: function(arg0, arg1) {
            // Cast intrinsic for `Ref(String) -> Externref`.
            const ret = getStringFromWasm0(arg0, arg1);
            return ret;
        },
        __wbindgen_generic_000000000000000b: function(arg0) {
            // Cast intrinsic for `U64 -> Externref`.
            const ret = BigInt.asUintN(64, arg0);
            return ret;
        },
        __wbindgen_init_externref_table: function() {
            const table = wasm.__wbindgen_externrefs;
            table.set(0, undefined);
            table.set(1024, undefined);
            table.set(1025, null);
            table.set(1026, true);
            table.set(1027, false);
        },
    };
    return {
        __proto__: null,
        "./office_compute_bg.js": import0,
    };
}

function wasm_bindgen_b256543fee00b9ef___convert__closures_____invoke_______true_(arg0, arg1) {
    wasm.wasm_bindgen_b256543fee00b9ef___convert__closures_____invoke_______true_(arg0, arg1);
}

function wasm_bindgen_b256543fee00b9ef___convert__closures_____invoke___web_sys_6e1261ce142dc298___features__gen_Event__Event______true_(arg0, arg1, arg2) {
    wasm.wasm_bindgen_b256543fee00b9ef___convert__closures_____invoke___web_sys_6e1261ce142dc298___features__gen_Event__Event______true_(arg0, arg1, arg2);
}

function wasm_bindgen_b256543fee00b9ef___convert__closures_____invoke___wasm_bindgen_b256543fee00b9ef___JsValue__core_6a51abefd5362b2___result__Result_____wasm_bindgen_b256543fee00b9ef___JsError___true_(arg0, arg1, arg2) {
    const ret = wasm.wasm_bindgen_b256543fee00b9ef___convert__closures_____invoke___wasm_bindgen_b256543fee00b9ef___JsValue__core_6a51abefd5362b2___result__Result_____wasm_bindgen_b256543fee00b9ef___JsError___true_(arg0, arg1, arg2);
    if (ret[1]) {
        throw takeFromExternrefTable0(ret[0]);
    }
}

function wasm_bindgen_b256543fee00b9ef___convert__closures_____invoke___js_sys_169fef995712a120___Function_fn_wasm_bindgen_b256543fee00b9ef___JsValue_____wasm_bindgen_b256543fee00b9ef___sys__Undefined___js_sys_169fef995712a120___Function_fn_wasm_bindgen_b256543fee00b9ef___JsValue_____wasm_bindgen_b256543fee00b9ef___sys__Undefined_______true_(arg0, arg1, arg2, arg3) {
    wasm.wasm_bindgen_b256543fee00b9ef___convert__closures_____invoke___js_sys_169fef995712a120___Function_fn_wasm_bindgen_b256543fee00b9ef___JsValue_____wasm_bindgen_b256543fee00b9ef___sys__Undefined___js_sys_169fef995712a120___Function_fn_wasm_bindgen_b256543fee00b9ef___JsValue_____wasm_bindgen_b256543fee00b9ef___sys__Undefined_______true_(arg0, arg1, arg2, arg3);
}

const ByteLeaseBufferFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_byteleasebuffer_free(ptr, 1));
const CanvasDomHostFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_canvasdomhost_free(ptr, 1));
const DocumentBidiOwnedResultFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_documentbidiownedresult_free(ptr, 1));
const DocumentBidiStepperFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_documentbidistepper_free(ptr, 1));
const DocumentGrammarOwnerFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_documentgrammarowner_free(ptr, 1));
const DocumentShapingOwnedResultFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_documentshapingownedresult_free(ptr, 1));
const DocumentShapingStepperFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_documentshapingstepper_free(ptr, 1));
const DocumentSpellingDictionaryFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_documentspellingdictionary_free(ptr, 1));
const DrawingMLEffectResultFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_drawingmleffectresult_free(ptr, 1));
const DrawingMLEffectStepperFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_drawingmleffectstepper_free(ptr, 1));
const EditorInputHostFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_editorinputhost_free(ptr, 1));
const FormulaNumericOwnedResultFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_formulanumericownedresult_free(ptr, 1));
const FormulaNumericStepperFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_formulanumericstepper_free(ptr, 1));
const GoalSeekOwnerFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_goalseekowner_free(ptr, 1));
const LinearProgramOwnerFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_linearprogramowner_free(ptr, 1));
const NumericAggregatorFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_numericaggregator_free(ptr, 1));
const NumericChartResultFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_numericchartresult_free(ptr, 1));
const NumericChartStatisticsFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_numericchartstatistics_free(ptr, 1));
const NumericIndexFilterFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_numericindexfilter_free(ptr, 1));
const NumericIndexResultFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_numericindexresult_free(ptr, 1));
const NumericIndexSortFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_numericindexsort_free(ptr, 1));
const OfficePasswordOwnerFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_officepasswordowner_free(ptr, 1));
const OfficePasswordResultFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_officepasswordresult_free(ptr, 1));
const RemoveDuplicatesOwnedResultFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_removeduplicatesownedresult_free(ptr, 1));
const RemoveDuplicatesStepperFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_removeduplicatesstepper_free(ptr, 1));
const SheetCellMetadataProjectionFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_sheetcellmetadataprojection_free(ptr, 1));
const SparklineSamplesOwnedResultFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_sparklinesamplesownedresult_free(ptr, 1));
const SparklineSamplesStepperFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_sparklinesamplesstepper_free(ptr, 1));
const TextToColumnsOwnedResultFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_texttocolumnsownedresult_free(ptr, 1));
const TextToColumnsStepperFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_texttocolumnsstepper_free(ptr, 1));
const TypedCheckboxCellsFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_typedcheckboxcells_free(ptr, 1));
const TypedCheckboxCellsResultFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_typedcheckboxcellsresult_free(ptr, 1));
const TypedMailMergeQueryFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_typedmailmergequery_free(ptr, 1));
const TypedMailMergeQueryResultFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_typedmailmergequeryresult_free(ptr, 1));
const TypedPivotAggregateBatchFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_typedpivotaggregatebatch_free(ptr, 1));
const TypedPivotAggregateTableFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_typedpivotaggregatetable_free(ptr, 1));
const TypedSheetRangeCursorFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_typedsheetrangecursor_free(ptr, 1));
const TypedSlicerMemberResultFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_typedslicermemberresult_free(ptr, 1));
const TypedSlicerMembersFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_typedslicermembers_free(ptr, 1));
const TypedValidationListQueryFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_typedvalidationlistquery_free(ptr, 1));
const TypedValidationListQueryResultFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_typedvalidationlistqueryresult_free(ptr, 1));
const WebGpuVertexBufferFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_webgpuvertexbuffer_free(ptr, 1));

function addToExternrefTable0(obj) {
    const idx = wasm.__externref_table_alloc();
    wasm.__wbindgen_externrefs.set(idx, obj);
    return idx;
}

const CLOSURE_DTORS = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(state => wasm.__wbindgen_destroy_closure(state.a, state.b));

function debugString(val) {
    switch (typeof val) {
        // primitive types
        case 'number':
        case 'boolean':
        case 'undefined':
        return `${val}`;
        case 'string':
        return JSON.stringify(val);
        case 'bigint':
        return `${val}n`;
        case 'symbol':
        return val.description !== undefined
            ? `Symbol(${val.description})`
            : 'Symbol';
        case 'function':
        return typeof val.name === 'string' && val.name !== ''
            ? `Function(${val.name})`
            : 'Function';
        case 'object': {
            if (val === null) {
                return 'null';
            }
            // objects
            if (Array.isArray(val)) {
                return '[' + Array.from(val, debugString).join(', ') + ']';
            }
            // errors
            if (val instanceof Error) {
                return `${val.name}: ${val.message}\n${val.stack}`;
            }

            const toStringOutput = toString.call(val);
            // Test for built-in
            const className = /\[object ([^\]]+)\]/.exec(toStringOutput)?.[1];

            // Failed to match the standard '[object ClassName]'
            if (className === undefined) {
                return toStringOutput;
            }
            if (className === 'Object') {
                // we're a user defined class or Object
                // JSON.stringify avoids problems with cycles, and is generally much
                // easier than looping through ownProperties of `val`.
                try {
                    return 'Object(' + JSON.stringify(val) + ')';
                } catch (_) {
                    return 'Object';
                }
            }
            // TODO we could test for more things here, like `Set`s and `Map`s.
            return className;
        }
        // Per MDN: 'This list of values is exhaustive.'
        // https://developer.mozilla.org/en-US/docs/Web/JavaScript/Reference/Operators/typeof#description
    }
}

function getArrayF32FromWasm0(ptr, len) {
    ptr = ptr >>> 0;
    return getFloat32ArrayMemory0().subarray(ptr / 4, ptr / 4 + len);
}

function getArrayF64FromWasm0(ptr, len) {
    ptr = ptr >>> 0;
    return getFloat64ArrayMemory0().subarray(ptr / 8, ptr / 8 + len);
}

function getArrayU16FromWasm0(ptr, len) {
    ptr = ptr >>> 0;
    return getUint16ArrayMemory0().subarray(ptr / 2, ptr / 2 + len);
}

function getArrayU32FromWasm0(ptr, len) {
    ptr = ptr >>> 0;
    return getUint32ArrayMemory0().subarray(ptr / 4, ptr / 4 + len);
}

function getArrayU8FromWasm0(ptr, len) {
    ptr = ptr >>> 0;
    return getUint8ArrayMemory0().subarray(ptr / 1, ptr / 1 + len);
}

let cachedDataViewMemory0 = null;
function getDataViewMemory0() {
    if (cachedDataViewMemory0 === null || cachedDataViewMemory0.buffer.detached === true || (cachedDataViewMemory0.buffer.detached === undefined && cachedDataViewMemory0.buffer !== wasm.memory.buffer)) {
        cachedDataViewMemory0 = new DataView(wasm.memory.buffer);
    }
    return cachedDataViewMemory0;
}

let cachedFloat32ArrayMemory0 = null;
function getFloat32ArrayMemory0() {
    if (cachedFloat32ArrayMemory0 === null || cachedFloat32ArrayMemory0.byteLength === 0) {
        cachedFloat32ArrayMemory0 = new Float32Array(wasm.memory.buffer);
    }
    return cachedFloat32ArrayMemory0;
}

let cachedFloat64ArrayMemory0 = null;
function getFloat64ArrayMemory0() {
    if (cachedFloat64ArrayMemory0 === null || cachedFloat64ArrayMemory0.byteLength === 0) {
        cachedFloat64ArrayMemory0 = new Float64Array(wasm.memory.buffer);
    }
    return cachedFloat64ArrayMemory0;
}

function getStringFromWasm0(ptr, len) {
    ptr = ptr >>> 0;
    return decodeText(getUint8ArrayMemory0().subarray(ptr, ptr + len));
}

let cachedUint16ArrayMemory0 = null;
function getUint16ArrayMemory0() {
    if (cachedUint16ArrayMemory0 === null || cachedUint16ArrayMemory0.byteLength === 0) {
        cachedUint16ArrayMemory0 = new Uint16Array(wasm.memory.buffer);
    }
    return cachedUint16ArrayMemory0;
}

let cachedUint32ArrayMemory0 = null;
function getUint32ArrayMemory0() {
    if (cachedUint32ArrayMemory0 === null || cachedUint32ArrayMemory0.byteLength === 0) {
        cachedUint32ArrayMemory0 = new Uint32Array(wasm.memory.buffer);
    }
    return cachedUint32ArrayMemory0;
}

let cachedUint8ArrayMemory0 = null;
function getUint8ArrayMemory0() {
    if (cachedUint8ArrayMemory0 === null || cachedUint8ArrayMemory0.byteLength === 0) {
        cachedUint8ArrayMemory0 = new Uint8Array(wasm.memory.buffer);
    }
    return cachedUint8ArrayMemory0;
}

function handleError(f, args) {
    try {
        return f.apply(this, args);
    } catch (e) {
        const idx = addToExternrefTable0(e);
        wasm.__wbindgen_exn_store(idx);
    }
}

function isLikeNone(x) {
    return x === undefined || x === null;
}

function makeMutClosure(arg0, arg1, f) {
    const state = { a: arg0, b: arg1, cnt: 1 };
    const real = (...args) => {

        // First up with a closure we increment the internal reference
        // count. This ensures that the Rust closure environment won't
        // be deallocated while we're invoking it.
        state.cnt++;
        const a = state.a;
        state.a = 0;
        try {
            return f(a, state.b, ...args);
        } finally {
            state.a = a;
            real._wbg_cb_unref();
        }
    };
    real._wbg_cb_unref = () => {
        if (--state.cnt === 0) {
            wasm.__wbindgen_destroy_closure(state.a, state.b);
            state.a = 0;
            CLOSURE_DTORS.unregister(state);
        }
    };
    CLOSURE_DTORS.register(real, state, state);
    return real;
}

function passStringToWasm0(arg, malloc, realloc) {
    if (realloc === undefined) {
        const buf = cachedTextEncoder.encode(arg);
        const ptr = malloc(buf.length, 1) >>> 0;
        getUint8ArrayMemory0().subarray(ptr, ptr + buf.length).set(buf);
        WASM_VECTOR_LEN = buf.length;
        return ptr;
    }

    let len = arg.length;
    let ptr = malloc(len, 1) >>> 0;

    const mem = getUint8ArrayMemory0();

    let offset = 0;

    for (; offset < len; offset++) {
        const code = arg.charCodeAt(offset);
        if (code > 0x7F) break;
        mem[ptr + offset] = code;
    }
    if (offset !== len) {
        if (offset !== 0) {
            arg = arg.slice(offset);
        }
        ptr = realloc(ptr, len, len = offset + arg.length * 3, 1) >>> 0;
        const view = getUint8ArrayMemory0().subarray(ptr + offset, ptr + len);
        const ret = cachedTextEncoder.encodeInto(arg, view);

        offset += ret.written;
        ptr = realloc(ptr, len, offset, 1) >>> 0;
    }

    WASM_VECTOR_LEN = offset;
    return ptr;
}

function takeFromExternrefTable0(idx) {
    const value = wasm.__wbindgen_externrefs.get(idx);
    wasm.__externref_table_dealloc(idx);
    return value;
}

let cachedTextDecoder = new TextDecoder('utf-8', { ignoreBOM: true });
cachedTextDecoder.decode();
const MAX_SAFARI_DECODE_BYTES = 2146435072;
let numBytesDecoded = 0;
function decodeText(bytes) {
    numBytesDecoded += bytes.length;
    if (numBytesDecoded >= MAX_SAFARI_DECODE_BYTES) {
        cachedTextDecoder = new TextDecoder('utf-8', { ignoreBOM: true });
        cachedTextDecoder.decode();
        numBytesDecoded = bytes.length;
    }
    return cachedTextDecoder.decode(bytes);
}

const cachedTextEncoder = new TextEncoder();

if (!('encodeInto' in cachedTextEncoder)) {
    cachedTextEncoder.encodeInto = function (arg, view) {
        const buf = cachedTextEncoder.encode(arg);
        view.set(buf);
        return {
            read: arg.length,
            written: buf.length
        };
    };
}

let WASM_VECTOR_LEN = 0;

let wasmModule, wasmInstance, wasm;
function __wbg_finalize_init(instance, module) {
    wasmInstance = instance;
    wasm = instance.exports;
    wasmModule = module;
    cachedDataViewMemory0 = null;
    cachedFloat32ArrayMemory0 = null;
    cachedFloat64ArrayMemory0 = null;
    cachedUint16ArrayMemory0 = null;
    cachedUint32ArrayMemory0 = null;
    cachedUint8ArrayMemory0 = null;
    wasm.__wbindgen_start();
    return wasm;
}

async function __wbg_load(module, imports) {
    if (typeof Response === 'function' && module instanceof Response) {
        if (!module.ok) {
            throw new Error(`failed to fetch Wasm: ${module.status} ${module.statusText} fetching '${module.url}'`);
        }

        if (typeof WebAssembly.instantiateStreaming === 'function') {
            try {
                return await WebAssembly.instantiateStreaming(module, imports);
            } catch (e) {
                const validResponse = expectedResponseType(module.type);

                if (validResponse && module.headers.get('Content-Type') !== 'application/wasm') {
                    console.warn("`WebAssembly.instantiateStreaming` failed because your server does not serve Wasm with `application/wasm` MIME type. Falling back to `WebAssembly.instantiate` which is slower. Original error:\n", e);

                } else { throw e; }
            }
        }

        const bytes = await module.arrayBuffer();
        return await WebAssembly.instantiate(bytes, imports);
    } else {
        const instance = await WebAssembly.instantiate(module, imports);

        if (instance instanceof WebAssembly.Instance) {
            return { instance, module };
        } else {
            return instance;
        }
    }

    function expectedResponseType(type) {
        switch (type) {
            case 'basic': case 'cors': case 'default': return true;
        }
        return false;
    }
}

function initSync(module) {
    if (wasm !== undefined) return wasm;


    if (module !== undefined) {
        if (Object.getPrototypeOf(module) === Object.prototype) {
            ({module} = module)
        } else {
            console.warn('using deprecated parameters for `initSync()`; pass a single object instead')
        }
    }

    const imports = __wbg_get_imports();
    if (!(module instanceof WebAssembly.Module)) {
        module = new WebAssembly.Module(module);
    }
    const instance = new WebAssembly.Instance(module, imports);
    return __wbg_finalize_init(instance, module);
}

let __wbg_init_promise;
async function __wbg_init(module_or_path) {
    if (wasm !== undefined) return wasm;
    if (__wbg_init_promise === undefined) {
        __wbg_init_promise = __wbg_init_once(module_or_path);
        __wbg_init_promise.catch(() => { __wbg_init_promise = undefined; });
    }
    return __wbg_init_promise;
}

async function __wbg_init_once(module_or_path) {

    if (module_or_path !== undefined) {
        if (Object.getPrototypeOf(module_or_path) === Object.prototype) {
            ({module_or_path} = module_or_path)
        } else {
            console.warn('using deprecated parameters for the initialization function; pass a single object instead')
        }
    }

    if (module_or_path === undefined) {
        module_or_path = new URL('office_compute_bg.wasm', import.meta.url);
    }
    const imports = __wbg_get_imports();

    if (typeof module_or_path === 'string' || (typeof Request === 'function' && module_or_path instanceof Request) || (typeof URL === 'function' && module_or_path instanceof URL)) {
        module_or_path = fetch(module_or_path);
    }

    const { instance, module } = await __wbg_load(await module_or_path, imports);

    return __wbg_finalize_init(instance, module);
}

export { initSync, __wbg_init as default };
