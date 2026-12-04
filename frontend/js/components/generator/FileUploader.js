import { useGeneratorStore } from '../../stores/generatorStore.js';
import { formatNotices, formatErrors } from '../../utils/noticeFormatter.js';
import { storeToRefs } from 'pinia';
import { ref, computed, watch, onMounted, nextTick } from 'vue';

export default {
    name: 'FileUploader',
    template: `
        <div class="bg-slate-800 border border-slate-700/80 rounded-xl mb-6 text-slate-200 shadow-sm overflow-hidden">
            <!-- Header & Working Folder Bar -->
            <div class="p-5 pb-4 border-b border-slate-700/80 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                <div>
                    <h2 class="text-base font-bold text-slate-100 tracking-tight">1. Source Data</h2>
                    <p class="text-xs text-slate-400 mt-1">Select an Excel file from the working folder or upload a new one.</p>
                </div>

                <!-- Folder Path & Change Toggle -->
                <div class="flex items-center gap-2 bg-slate-900/90 border border-slate-700/70 rounded-lg px-3 py-1.5 text-xs self-start sm:self-auto">
                    <span class="text-slate-400 font-medium shrink-0">Folder:</span>
                    <div v-if="!isEditingFolder" class="flex items-center gap-2 overflow-hidden">
                        <span class="font-mono text-slate-200 text-[11px] truncate max-w-[180px] sm:max-w-xs bg-slate-800/80 px-2 py-0.5 rounded border border-slate-700/50" :title="sourceFolderPath || 'Default uploads folder'">
                            {{ sourceFolderPath || 'Loading...' }}
                        </span>
                        <button 
                            type="button"
                            @click="startEditingFolder" 
                            class="text-slate-400 hover:text-blue-400 px-2 py-0.5 rounded hover:bg-slate-800 transition-colors text-[11px] font-medium" 
                            title="Change Source Folder">
                            Edit
                        </button>
                    </div>
                    <div v-else class="flex items-center gap-1.5">
                        <input 
                            type="text" 
                            v-model="tempFolderPath" 
                            placeholder="C:\\path\\to\\folder" 
                            class="bg-slate-800 border border-blue-500/70 rounded px-2 py-1 text-slate-100 font-mono text-xs w-48 sm:w-64 focus:outline-none focus:ring-1 focus:ring-blue-500" 
                            @keyup.enter="saveFolder" 
                            @keyup.esc="cancelEditingFolder"
                        />
                        <button 
                            type="button" 
                            @click="saveFolder" 
                            class="px-2.5 py-1 bg-blue-600 hover:bg-blue-500 text-white rounded text-xs font-semibold shadow transition-colors">
                            Save
                        </button>
                        <button 
                            type="button" 
                            @click="cancelEditingFolder" 
                            class="px-2 py-1 bg-slate-800 hover:bg-slate-700 text-slate-300 border border-slate-600/60 rounded text-xs transition-colors">
                            Cancel
                        </button>
                    </div>
                </div>
            </div>

            <!-- Main Content Area: Tabs + Selector/Upload -->
            <div class="p-5 space-y-4">
                <!-- Tab Bar & Mode Toggle -->
                <div class="flex flex-wrap items-center justify-between gap-3">
                    <!-- Segmented Tab Bar -->
                    <div class="inline-flex items-center p-1 bg-slate-900/90 border border-slate-700/80 rounded-lg">
                        <button 
                            type="button" 
                            @click="activeTab = 'selector'" 
                            :class="[
                                'px-3.5 py-1.5 text-xs font-semibold rounded-md transition-all', 
                                activeTab === 'selector' 
                                    ? 'bg-blue-600 text-white' 
                                    : 'text-slate-400 hover:text-slate-200 hover:bg-slate-800/60'
                            ]">
                            Folder Files ({{ availableFiles.length }})
                        </button>
                        <button 
                            type="button" 
                            @click="activeTab = 'upload'" 
                            :class="[
                                'px-3.5 py-1.5 text-xs font-semibold rounded-md transition-all', 
                                activeTab === 'upload' 
                                    ? 'bg-blue-600 text-white' 
                                    : 'text-slate-400 hover:text-slate-200 hover:bg-slate-800/60'
                            ]">
                            Upload from PC
                        </button>
                    </div>

                    <!-- Parser Mode Toggle -->
                    <div class="inline-flex items-center p-1 bg-slate-900/90 border border-slate-700/80 rounded-lg">
                        <button 
                            type="button" 
                            @click="parserMode = 'standard'" 
                            :class="[
                                'px-3.5 py-1.5 text-xs font-semibold rounded-md transition-all flex items-center gap-1.5', 
                                parserMode === 'standard' 
                                    ? 'bg-blue-600 text-white' 
                                    : 'text-slate-400 hover:text-slate-200 hover:bg-slate-800/60'
                            ]">
                            <span>📦</span> Packing List
                        </button>
                        <button 
                            type="button" 
                            @click="parserMode = 'summary'" 
                            :class="[
                                'px-3.5 py-1.5 text-xs font-semibold rounded-md transition-all flex items-center gap-1.5', 
                                parserMode === 'summary' 
                                    ? 'bg-blue-600 text-white' 
                                    : 'text-slate-400 hover:text-slate-200 hover:bg-slate-800/60'
                            ]">
                            <span>⚖️</span> Summary / Net Weight
                        </button>
                    </div>
                </div>

                <!-- TAB 1: Folder Files (Selector) -->
                <div v-if="activeTab === 'selector'" class="space-y-3">
                    <!-- Search Bar with Clear Button -->
                    <div class="relative">
                        <input 
                            type="text" 
                            v-model="fileSearchQuery" 
                            @keyup.enter="handleEnterKey"
                            placeholder="Search files in folder..." 
                            class="w-full px-3 py-2 text-xs sm:text-sm bg-slate-900/90 border border-slate-700/80 rounded-lg text-slate-100 placeholder-slate-500 focus:border-blue-500 focus:ring-1 focus:ring-blue-500 focus:outline-none font-mono transition-all"
                        />
                        <button 
                            v-if="fileSearchQuery" 
                            @click="clearSearch" 
                            type="button"
                            class="absolute inset-y-0 right-0 flex items-center pr-3 text-slate-400 hover:text-slate-200 text-xs font-mono"
                            title="Clear search">
                            Clear
                        </button>
                    </div>

                    <!-- Scrollable List Box -->
                    <div class="border border-slate-700/80 rounded-lg bg-slate-900/90 max-h-60 overflow-y-auto p-1.5 space-y-1 custom-scrollbar">
                        <div v-if="isLoadingFiles" class="p-8 text-center text-xs text-slate-400">
                            Scanning files in working folder...
                        </div>
                        <div v-else-if="filteredFiles.length === 0" class="p-8 text-center text-xs text-slate-400">
                            No files matching "<span class="text-slate-200 font-mono">{{ fileSearchQuery }}</span>" found.
                        </div>
                        <div 
                            v-else
                            v-for="fileItem in filteredFiles" 
                            :key="fileItem.filename"
                            @click="selectFileRow(fileItem)"
                            @dblclick="processFileDirectly(fileItem.filename)"
                            :class="[
                                'px-3 py-2 cursor-pointer flex items-center justify-between text-xs rounded-md transition-all select-none border',
                                isSelected(fileItem) 
                                    ? 'bg-blue-600/15 border-blue-500/50 text-blue-100' 
                                    : 'border-transparent hover:bg-slate-800/80 text-slate-300 hover:border-slate-700/60'
                            ]">
                            <div class="min-w-0 pr-3">
                                <span class="truncate font-mono font-medium block" :title="fileItem.filename">
                                    {{ fileItem.filename }}
                                </span>
                            </div>
                            <div class="flex items-center gap-3 shrink-0 text-[11px] font-mono">
                                <span class="hidden sm:inline text-slate-500 text-[10px]">{{ formatDate(fileItem.modified_at) }}</span>
                                <span class="text-slate-400">
                                    {{ formatSize(fileItem.size_bytes) }}
                                </span>
                            </div>
                        </div>
                    </div>
                </div>

                <!-- TAB 2: Upload Dropzone -->
                <div v-else class="space-y-3">
                    <input 
                        type="file" 
                        ref="fileInputRef"
                        @click="$event.target.value = ''"
                        @change="onFileChange" 
                        accept=".xlsx, .xls, application/vnd.openxmlformats-officedocument.spreadsheetml.sheet, application/vnd.ms-excel" 
                        class="hidden" 
                    />

                    <!-- Dashed Dropzone Box -->
                    <div 
                        @click="triggerFileInput"
                        @dragover.prevent="isDragging = true"
                        @dragenter.prevent="isDragging = true"
                        @dragleave.prevent="isDragging = false"
                        @drop.prevent="onDrop"
                        :class="[
                            'border-2 border-dashed rounded-lg p-8 text-center cursor-pointer transition-all bg-slate-900/40 hover:bg-slate-900/80 flex flex-col items-center justify-center gap-2',
                            isDragging ? 'border-blue-500 bg-blue-900/20' : 'border-slate-700/80 hover:border-blue-500/70'
                        ]">

                        <!-- File selected card -->
                        <div v-if="localUploadedFile" class="w-full max-w-lg bg-slate-800 border border-slate-700 rounded-lg p-4 flex flex-col sm:flex-row items-center justify-between gap-3 shadow-md" @click.stop>
                            <div class="min-w-0 text-left w-full sm:w-auto">
                                <p class="text-xs font-semibold text-slate-100 font-mono truncate" :title="localUploadedFile.name">
                                    {{ localUploadedFile.name }}
                                </p>
                                <p class="text-[11px] text-slate-400 font-mono mt-0.5">
                                    {{ formatSize(localUploadedFile.size) }}
                                </p>
                            </div>
                            <div class="flex items-center gap-2 shrink-0 w-full sm:w-auto justify-end">
                                <button
                                    type="button"
                                    @click="openRenamePrompt(localUploadedFile)"
                                    class="px-3 py-1.5 text-xs font-medium text-blue-300 hover:text-white bg-blue-950/60 hover:bg-blue-600 border border-blue-700/60 rounded-md transition-colors">
                                    Rename
                                </button>
                                <button 
                                    type="button" 
                                    @click="triggerFileInput"
                                    class="px-3 py-1.5 text-xs font-medium text-slate-300 hover:text-white bg-slate-700 hover:bg-slate-600 border border-slate-600 rounded-md transition-colors">
                                    Change File
                                </button>
                            </div>
                        </div>

                        <!-- Empty dropzone default view -->
                        <div v-else class="flex flex-col items-center gap-1.5 pointer-events-none py-4">
                            <p class="text-xs sm:text-sm font-medium text-slate-200 pointer-events-none">
                                Click to browse or drag & drop Excel file (.xlsx, .xls)
                            </p>
                            <p class="text-[11px] text-slate-400 pointer-events-none">
                                Files are automatically saved to your working folder
                            </p>
                        </div>
                    </div>
                </div>
            </div>

            <!-- Action Toolbar Footer -->
            <div class="p-4 bg-slate-900/70 border-t border-slate-700/70 rounded-b-xl flex flex-wrap items-center justify-between gap-3">
                <!-- Left: Selected File Info Badge -->
                <div class="flex items-center gap-2 min-w-0 text-xs">
                    <span class="text-slate-400 font-medium shrink-0">Selected:</span>
                    <span v-if="activeFilename" class="font-mono text-slate-100 font-semibold truncate max-w-[200px] sm:max-w-xs bg-slate-800/90 px-2.5 py-1 rounded border border-slate-700/80" :title="activeFilename">
                        {{ activeFilename }}
                    </span>
                    <span v-else class="text-slate-500 italic">None</span>
                    <span v-if="processingComplete" class="shrink-0 px-2.5 py-0.5 rounded bg-emerald-950/80 border border-emerald-600/60 text-emerald-400 text-[10px] font-semibold">
                        Processed
                    </span>
                </div>

                <!-- Right: Action Buttons -->
                <div class="flex items-center flex-wrap gap-2">
                    <!-- Process File -->
                    <button 
                        type="button" 
                        @click="handleProcessAction" 
                        :disabled="!activeFilename || isUploading"
                        class="bg-blue-600 hover:bg-blue-500 active:bg-blue-700 text-white px-4 py-2 rounded-lg text-xs font-semibold transition-all disabled:opacity-40 disabled:cursor-not-allowed">
                        {{ isUploading ? 'Processing...' : 'Process File' }}
                    </button>

                    <!-- Open in Excel -->
                    <button 
                        type="button"
                        @click="openSelectedInExcel(selectedExistingFile.filename)"
                        :disabled="!selectedExistingFile || hasRawFile || isOpeningFile"
                        class="bg-slate-800 hover:bg-slate-700 text-slate-200 px-3.5 py-2 rounded-lg text-xs font-semibold border border-slate-700 transition-colors disabled:opacity-40 disabled:cursor-not-allowed"
                        title="Open file directly in Excel">
                        {{ isOpeningFile ? 'Opening...' : 'Open in Excel' }}
                    </button>

                    <!-- Refresh Files -->
                    <button 
                        type="button"
                        @click="fetchSourceFiles"
                        :disabled="isLoadingFiles"
                        class="bg-slate-800 hover:bg-slate-700 text-slate-200 px-3.5 py-2 rounded-lg text-xs font-semibold border border-slate-700 transition-colors disabled:opacity-40 disabled:cursor-not-allowed"
                        title="Scan folder for new files">
                        {{ isLoadingFiles ? 'Scanning...' : 'Refresh' }}
                    </button>

                    <!-- Reset -->
                    <button 
                        type="button"
                        @click="handleReset"
                        class="bg-rose-950/30 hover:bg-rose-950/60 text-rose-300 hover:text-rose-200 px-3 py-2 rounded-lg text-xs font-semibold border border-rose-900/50 hover:border-rose-800/80 transition-colors"
                        title="Clear selection and reset state">
                        Reset
                    </button>
                </div>
            </div>

            <!-- Status Box -->
            <div v-if="uploadStatus && !uploadError" :class="['status-box', uploadStatus.type, 'mx-5 mb-5']">
                {{ uploadStatus.message }}
            </div>

            <!-- NORMALIZATION WARNINGS PANEL -->
            <div v-if="formattedWarnings.length > 0" class="warning-panel mx-5 mb-5">
                <div class="warning-header">
                    <div class="flex items-center gap-2">
                        <span class="inline-flex items-center justify-center w-5 h-5 rounded-full bg-amber-400/20 text-amber-300 text-xs font-bold">!</span>
                        <h3>Data Auto-Correction Notices</h3>
                    </div>
                    <span class="notice-badge bg-amber-500/20 text-amber-200 border border-amber-400/30">
                        {{ formattedWarnings.length }} {{ formattedWarnings.length === 1 ? 'notice' : 'notices' }}
                    </span>
                </div>
                <ul class="notice-list">
                    <li v-for="(item, idx) in formattedWarnings" :key="idx" class="notice-item">
                        <div class="flex items-start gap-2.5">
                            <div class="flex items-center gap-1.5 shrink-0 pt-0.5">
                                <span v-if="item.tableTag" class="notice-badge bg-slate-800 text-slate-300 border border-slate-600/80 font-mono">
                                    {{ item.tableTag }}
                                </span>
                                <span :class="['notice-badge', item.badgeClass]">
                                    {{ item.category }}
                                </span>
                            </div>
                            <div class="min-w-0 flex-1 space-y-1">
                                <p v-for="(segments, lineIdx) in item.lines" :key="lineIdx" class="m-0 text-xs text-slate-200 leading-relaxed break-words">
                                    <span v-for="(seg, segIdx) in segments" :key="segIdx" :class="seg.cls">{{ seg.text }}</span>
                                </p>
                            </div>
                        </div>
                    </li>
                </ul>
            </div>

            <!-- ERROR PANEL FOR UPLOAD -->
            <div v-if="uploadError" class="error-panel mx-5 mb-5">
                <div class="error-header">
                    <div class="flex items-center gap-2">
                        <span class="inline-flex items-center justify-center w-5 h-5 rounded-full bg-rose-500/20 text-rose-300 text-xs font-bold">✕</span>
                        <h3>Upload / Processing Failed</h3>
                    </div>
                    <span v-if="uploadError.step" class="notice-badge bg-rose-500/20 text-rose-200 border border-rose-400/30">
                        {{ uploadError.step }}
                    </span>
                </div>
                <ul v-if="formattedUploadErrors.length > 0" class="notice-list">
                    <li v-for="(item, idx) in formattedUploadErrors" :key="idx" class="error-item">
                        <div class="flex items-start gap-2.5">
                            <div class="flex items-center gap-1.5 shrink-0 pt-0.5">
                                <span v-if="item.tableTag" class="notice-badge bg-slate-800 text-slate-300 border border-slate-600/80 font-mono">
                                    {{ item.tableTag }}
                                </span>
                                <span :class="['notice-badge', item.badgeClass]">
                                    {{ item.category }}
                                </span>
                            </div>
                            <div class="min-w-0 flex-1 space-y-1">
                                <p v-for="(segments, lineIdx) in item.lines" :key="lineIdx" class="m-0 text-xs text-slate-200 leading-relaxed break-words">
                                    <span v-for="(seg, segIdx) in segments" :key="segIdx" :class="seg.cls">{{ seg.text }}</span>
                                </p>
                            </div>
                        </div>
                    </li>
                </ul>
                
                <div v-if="uploadError.traceback" 
                     class="traceback-toggle" 
                     :class="{ open: showUploadTraceback }"
                     @click="showUploadTraceback = !showUploadTraceback">
                     <span>{{ showUploadTraceback ? 'Hide Technical Details' : 'View Technical Details' }}</span>
                     <span class="chevron">▼</span>
                </div>
                <div v-if="uploadError.traceback" class="traceback-content" :class="{ open: showUploadTraceback }">
                    <pre class="m-0 overflow-x-auto">{{ uploadError.traceback }}</pre>
                </div>
                
                <div class="error-actions">
                    <button class="btn-retry text-xs px-3 py-1.5 rounded-lg" @click="retryUpload">Try Again</button>
                    <button v-if="canBypassBoth" class="px-3 py-1.5 bg-amber-600 hover:bg-amber-500 text-white font-semibold rounded-lg text-xs transition-colors" @click="ignoreAllAndRetry">Bypass Weight &amp; CBM Checks</button>
                    <button v-else-if="canBypassTare" class="px-3 py-1.5 bg-amber-600 hover:bg-amber-500 text-white font-semibold rounded-lg text-xs transition-colors" @click="ignoreTareAndRetry">Bypass Weight Check</button>
                    <button v-else-if="canBypassCbm" class="px-3 py-1.5 bg-amber-600 hover:bg-amber-500 text-white font-semibold rounded-lg text-xs transition-colors" @click="ignoreCbmAndRetry">Bypass CBM Check</button>
                    <button class="btn-copy-error text-xs px-3 py-1.5 rounded-lg" @click="copyError(uploadError)">Copy Error</button>
                </div>
            </div>

            <teleport to="body">
                <div
                    v-if="showRenameModal"
                    class="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/75 backdrop-blur-sm p-4"
                    @click.self="cancelRename"
                >
                    <div class="w-full max-w-lg bg-slate-800 border border-slate-700 rounded-xl shadow-2xl p-5 space-y-4 text-slate-200">
                        <div>
                            <h3 class="text-base font-bold text-slate-100 m-0">Rename Uploaded File</h3>
                            <p class="text-xs text-slate-400 mt-1 mb-0">Press Enter to keep the original name, or remove unwanted parts before processing.</p>
                        </div>

                        <div class="space-y-1.5">
                            <label class="block text-xs font-medium text-slate-300">Filename</label>
                            <div class="flex items-center gap-2">
                                <input
                                    ref="renameInputRef"
                                    type="text"
                                    v-model="renameStem"
                                    @input="renameError = ''"
                                    @keydown.enter="onRenameEnter"
                                    @keydown.esc="cancelRename"
                                    class="flex-1 bg-slate-900 border border-slate-600 focus:border-blue-500 focus:ring-1 focus:ring-blue-500 rounded-lg px-3 py-2 text-sm font-mono text-slate-100 focus:outline-none"
                                    placeholder="Enter filename"
                                />
                                <span v-if="renameExt" class="px-2.5 py-2 bg-slate-950 border border-slate-700 rounded-lg font-mono text-xs text-slate-400 shrink-0">
                                    {{ renameExt }}
                                </span>
                            </div>
                            <p v-if="renameError" class="text-xs text-rose-400 m-0">{{ renameError }}</p>
                        </div>

                        <div class="flex items-center justify-between gap-2 pt-2 border-t border-slate-700/70">
                            <button
                                type="button"
                                @click="resetRenameToOriginal"
                                :disabled="renameStem === renameOriginalStem"
                                class="px-3 py-1.5 text-xs font-medium text-slate-400 hover:text-slate-200 disabled:opacity-40 disabled:cursor-not-allowed transition-colors"
                            >
                                Reset to Original
                            </button>
                            <div class="flex items-center gap-2">
                                <button
                                    type="button"
                                    @click="cancelRename"
                                    class="px-3.5 py-2 bg-slate-700 hover:bg-slate-600 text-slate-200 rounded-lg text-xs font-semibold transition-colors"
                                >
                                    Cancel
                                </button>
                                <button
                                    type="button"
                                    @click="confirmRename"
                                    class="px-4 py-2 bg-blue-600 hover:bg-blue-500 text-white rounded-lg text-xs font-semibold transition-colors"
                                >
                                    Confirm &amp; Process
                                </button>
                            </div>
                        </div>
                    </div>
                </div>
            </teleport>
        </div>
    `,
    setup() {
        const store = useGeneratorStore();
        const {
            selectedFile,
            hasRawFile,
            isUploading,
            uploadStatus,
            uploadError,
            showUploadTraceback,
            validationWarnings,
            sourceFolderPath,
            availableFiles,
            isLoadingFiles,
            fileSearchQuery,
            selectedExistingFile,
            isOpeningFile,
            processingComplete,
            parserMode
        } = storeToRefs(store);

        const isEditingFolder = ref(false);
        const tempFolderPath = ref('');
        const activeTab = ref('upload');
        const fileInputRef = ref(null);
        const isDragging = ref(false);
        const localUploadedFile = ref(null);
        const showRenameModal = ref(false);
        const pendingUploadFile = ref(null);
        const renameStem = ref('');
        const renameOriginalStem = ref('');
        const renameExt = ref('');
        const renameError = ref('');
        const renameInputRef = ref(null);

        const INVALID_FILENAME_CHARS = /[<>:"/\\|?*\x00-\x1f]/;

        const splitFilename = (filename) => {
            const dotIdx = filename.lastIndexOf('.');
            if (dotIdx <= 0) {
                return { stem: filename, ext: '' };
            }
            return { stem: filename.slice(0, dotIdx), ext: filename.slice(dotIdx) };
        };

        const openRenamePrompt = async (file) => {
            if (!file) return;
            const { stem, ext } = splitFilename(file.name);
            pendingUploadFile.value = file;
            renameStem.value = stem;
            renameOriginalStem.value = stem;
            renameExt.value = ext;
            renameError.value = '';
            showRenameModal.value = true;
            await nextTick();
            if (renameInputRef.value) {
                renameInputRef.value.focus();
                renameInputRef.value.setSelectionRange(stem.length, stem.length);
            }
        };

        const resetRenameToOriginal = () => {
            renameStem.value = renameOriginalStem.value;
            renameError.value = '';
            renameInputRef.value?.focus();
        };

        const cancelRename = () => {
            showRenameModal.value = false;
            pendingUploadFile.value = null;
            renameError.value = '';
        };

        const confirmRename = () => {
            if (!pendingUploadFile.value) return;
            const trimmed = renameStem.value.trim();
            if (!trimmed) {
                renameError.value = 'Filename cannot be empty.';
                return;
            }
            if (INVALID_FILENAME_CHARS.test(trimmed)) {
                renameError.value = 'Filename cannot contain <>:"/\\|?* characters.';
                return;
            }
            const sourceFile = pendingUploadFile.value;
            const finalName = `${trimmed}${renameExt.value}`;
            const finalFile = finalName !== sourceFile.name
                ? new File([sourceFile], finalName, { type: sourceFile.type, lastModified: sourceFile.lastModified })
                : sourceFile;

            showRenameModal.value = false;
            pendingUploadFile.value = null;
            renameError.value = '';

            localUploadedFile.value = finalFile;
            store.setRawFile(finalFile);
            store.uploadFile();
        };

        const onRenameEnter = (event) => {
            if (event.isComposing) return;
            event.preventDefault();
            confirmRename();
        };

        const filteredFiles = computed(() => {
            const q = (fileSearchQuery.value || '').trim().toLowerCase();
            if (!q) return availableFiles.value;
            return availableFiles.value.filter(f => f.filename.toLowerCase().includes(q));
        });

        const activeFilename = computed(() => {
            return selectedExistingFile.value?.filename || selectedFile.value?.name || '';
        });

        const bypassableKinds = computed(() => {
            return Array.isArray(uploadError.value?.bypassable) ? uploadError.value.bypassable : [];
        });

        const canBypassTare = computed(() => bypassableKinds.value.includes('tare'));
        const canBypassCbm = computed(() => bypassableKinds.value.includes('cbm'));
        const canBypassBoth = computed(() => canBypassTare.value && canBypassCbm.value);

        const isSelected = (fileItem) => {
            return selectedExistingFile.value?.filename === fileItem.filename;
        };

        const formatSize = (bytes) => {
            if (!bytes && bytes !== 0) return '';
            if (bytes < 1024) return `${bytes} B`;
            if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
            return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
        };

        const formatDate = (isoStr) => {
            if (!isoStr) return '';
            try {
                const d = new Date(isoStr);
                if (isNaN(d.getTime())) return isoStr;
                return d.toLocaleString(undefined, { 
                    month: 'short', day: 'numeric', hour: '2-digit', minute: '2-digit'
                });
            } catch {
                return isoStr;
            }
        };

        const startEditingFolder = () => {
            tempFolderPath.value = sourceFolderPath.value;
            isEditingFolder.value = true;
        };

        const cancelEditingFolder = () => {
            isEditingFolder.value = false;
        };

        const saveFolder = async () => {
            if (!tempFolderPath.value.trim()) return;
            const success = await store.updateSourceFolder(tempFolderPath.value);
            if (success) {
                isEditingFolder.value = false;
            }
        };

        const selectFileRow = (fileItem) => {
            localUploadedFile.value = null;
            store.setRawFile(null);
            selectedExistingFile.value = fileItem;
            selectedFile.value = { name: fileItem.filename };
        };

        const processFileDirectly = (filename) => {
            if (!filename) return;
            localUploadedFile.value = null;
            store.processExistingFile(filename);
        };

        const handleEnterKey = () => {
            const q = (fileSearchQuery.value || '').trim();
            if (q) {
                if (filteredFiles.value.length === 0) {
                    return;
                }
                store.processExistingFile(filteredFiles.value[0].filename);
            } else if (selectedExistingFile.value) {
                store.processExistingFile(selectedExistingFile.value.filename);
            }
        };

        const triggerFileInput = () => {
            fileInputRef.value?.click();
        };

        const onDrop = (event) => {
            isDragging.value = false;
            const file = event.dataTransfer?.files?.[0];
            if (file) {
                const name = (file.name || '').toLowerCase();
                if (!name.endsWith('.xlsx') && !name.endsWith('.xls')) {
                    uploadError.value = {
                        message: 'Only Excel files (.xlsx, .xls) are supported.',
                        step: 'File Upload',
                        traceback: null
                    };
                    return;
                }
                openRenamePrompt(file);
            }
        };

        const onFileChange = (event) => {
            const file = event.target.files?.[0];
            if (file) {
                openRenamePrompt(file);
            }
        };

        const handleProcessAction = () => {
            if (hasRawFile.value || localUploadedFile.value) {
                store.uploadFile();
            } else if (selectedExistingFile.value) {
                store.processExistingFile(selectedExistingFile.value.filename);
            } else if (activeFilename.value) {
                store.processExistingFile(activeFilename.value);
            }
        };

        const handleReset = () => {
            localUploadedFile.value = null;
            store.resetGeneratorState();
        };

        const formattedWarnings = computed(() => formatNotices(validationWarnings.value));
        const formattedUploadErrors = computed(() => {
            const errors = uploadError.value?.errors;
            if (Array.isArray(errors) && errors.length > 0) {
                return formatErrors(errors);
            }
            return uploadError.value?.message ? formatErrors([uploadError.value.message]) : [];
        });

        const clearSearch = () => {
            fileSearchQuery.value = '';
        };

        watch(hasRawFile, (val) => {
            if (!val) {
                localUploadedFile.value = null;
            }
        });

        onMounted(async () => {
            await store.fetchSourceFolder();
            await store.fetchSourceFiles();
        });

        return {
            selectedFile,
            hasRawFile,
            isUploading,
            uploadStatus,
            uploadError,
            formattedUploadErrors,
            canBypassTare,
            canBypassCbm,
            canBypassBoth,
            showUploadTraceback,
            validationWarnings,
            formattedWarnings,
            sourceFolderPath,
            availableFiles,
            isLoadingFiles,
            fileSearchQuery,
            selectedExistingFile,
            isOpeningFile,
            processingComplete,
            parserMode,
            isEditingFolder,
            tempFolderPath,
            activeTab,
            fileInputRef,
            isDragging,
            localUploadedFile,
            showRenameModal,
            renameStem,
            renameOriginalStem,
            renameExt,
            renameError,
            renameInputRef,
            openRenamePrompt,
            resetRenameToOriginal,
            cancelRename,
            confirmRename,
            onRenameEnter,
            filteredFiles,
            activeFilename,
            isSelected,
            formatSize,
            formatDate,
            startEditingFolder,
            cancelEditingFolder,
            saveFolder,
            selectFileRow,
            processFileDirectly,
            handleEnterKey,
            triggerFileInput,
            onDrop,
            onFileChange,
            handleProcessAction,
            handleReset,
            clearSearch,
            openSelectedInExcel: store.openSelectedInExcel,
            fetchSourceFiles: store.fetchSourceFiles,
            resetGeneratorState: store.resetGeneratorState,
            retryUpload: store.retryUpload,
            ignoreTareAndRetry: store.ignoreTareAndRetry,
            ignoreCbmAndRetry: store.ignoreCbmAndRetry,
            ignoreAllAndRetry: store.ignoreAllAndRetry,
            copyError: store.copyError
        };
    }
};
