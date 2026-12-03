import { computed } from 'vue';
import { useTemplateExtractorStore } from '../../stores/templateExtractorStore.js';
import { formatNotices } from '../../utils/noticeFormatter.js';

export default {
    name: 'ExtractorMappingStep',
    template: `
        <div class="bg-slate-800/80 backdrop-blur-md border border-slate-700/50 shadow-2xl rounded-2xl p-8 mb-8 delay-100 animate-in fade-in" v-if="store.currentStep === 2">
            <h2>2. Map Unrecognized Headers</h2>
            <p class="text-secondary mb-6">
                We found some headers we don't recognize. Please map them to system fields.
            </p>

            <div class="form-group">
                <label>Template Prefix (Unique ID)</label>
                <input type="text" v-model="store.filePrefix" class="w-full bg-slate-900 border border-slate-700 rounded-lg px-4 py-2 text-slate-100 focus:outline-none focus:border-blue-500 focus:ring-1 focus:ring-blue-500 transition-all" placeholder="e.g. MOTO, JLFHM" />
                
                <!-- Show preview of what will be created -->
                <div v-if="store.filePrefix && store.isDualMode" class="mt-2 py-2 px-3 bg-blue-950/50 border border-blue-800/50 rounded-md text-sm text-blue-300">
                    📁 Will create: <strong>{{ store.filePrefix }}</strong> (KH + VN variants) in database
                </div>
                <div v-else-if="store.filePrefix && store.singleFileSuffix" class="mt-2 py-2 px-3 bg-blue-950/50 border border-blue-800/50 rounded-md text-sm text-blue-300">
                    📁 Will create: <strong>{{ store.filePrefix }}</strong> ({{ store.singleFileSuffix }} variant) in database
                </div>
            </div>

            <!-- PRICING MODE SELECTOR -->
            <div class="form-group mt-4">
                <label>Pricing Mode</label>
                <select v-model="store.pricingMode" class="w-full bg-slate-900 border border-slate-700 rounded-lg px-4 py-2 text-slate-100 focus:outline-none focus:border-blue-500 focus:ring-1 focus:ring-blue-500 transition-all w-72">
                    <option value="standard">Standard (SQFT × Unit Price)</option>
                    <option value="net">Net Weight (Global Price per kg)</option>
                </select>
                <p v-if="store.pricingMode === 'net'" class="text-emerald-500 text-sm mt-1">
                    ⚖️ Generator will ask for a global unit price at invoice time.
                </p>
            </div>

            <div v-if="store.allMissingHeaders.length === 0" class="status-box success">
                ✅ All headers recognized automatically!
            </div>

            <div v-else class="flex flex-col gap-2 mt-4 max-h-[400px] overflow-y-auto pr-2 custom-scrollbar">
                <div v-for="(headerText, index) in store.allMissingHeaders" :key="index" style="display: grid; grid-template-columns: 1fr 2fr 2fr auto; gap: 1rem; align-items: center;" class="bg-white/5 p-3 rounded-md">
                    <div class="whitespace-pre-line break-words font-bold text-yellow-400 text-sm leading-tight" :title="headerText">"{{ headerText }}"<span v-if="headerText.includes('\\n')" class="ml-1.5 px-1.5 py-0.5 text-[10px] bg-yellow-500/20 text-yellow-300 rounded border border-yellow-500/30 select-none inline-block font-normal align-middle">↵ multiline</span></div>
                    <div class="flex flex-col gap-1 w-full">
                        <select v-model="store.userMappings[headerText]" class="w-full bg-slate-900 border border-slate-700 rounded-lg px-4 py-2 text-slate-100 focus:outline-none focus:border-blue-500 focus:ring-1 focus:ring-blue-500 transition-all text-sm" :disabled="store.confirmedHeaders.includes(headerText)">
                            <option value="" disabled selected>Select a field...</option>
                            <option v-for="opt in store.systemOptions" :value="opt.id" :key="opt.id">
                                {{ opt.label }} ({{ opt.id }})
                            </option>
                            <option value="__custom__">+ Custom Column ID...</option>
                        </select>
                        <input v-if="store.userMappings[headerText] === '__custom__'" type="text" v-model="store.userCustomMappings[headerText]" placeholder="Enter custom col_id (e.g. po_number)" class="w-full bg-slate-900 border border-amber-500/50 rounded-lg px-3 py-1.5 text-slate-100 focus:outline-none focus:border-blue-500 focus:ring-1 focus:ring-blue-500 transition-all text-xs font-mono" :disabled="store.confirmedHeaders.includes(headerText)" />
                    </div>
                    <input type="text" v-model="store.userFallbacks[headerText]" placeholder="Fallback text (optional, e.g. COW HIDE)" class="w-full bg-slate-900 border border-slate-700 rounded-lg px-4 py-2 text-slate-100 focus:outline-none focus:border-blue-500 focus:ring-1 focus:ring-blue-500 transition-all text-sm" :disabled="store.confirmedHeaders.includes(headerText)" />
                    <button 
                        @click="store.toggleMapping(headerText)"
                        :class="[store.confirmedHeaders.includes(headerText) ? 'btn-danger' : 'btn-success', 'btn-sm text-sm py-2 px-4 min-w-[90px] h-full whitespace-nowrap']">
                        {{ store.confirmedHeaders.includes(headerText) ? 'Remove' : 'Add' }}
                    </button>
                </div>
            </div>
            
            <!-- FOOTER MAPPINGS -->
            <div v-if="store.allMissingFooters.length > 0" class="mt-8">
                <div class="flex items-center gap-2 mb-2">
                    <span class="text-xl">🔍</span>
                    <h3 class="m-0 text-emerald-400">Unconfirmed Footer Label</h3>
                </div>
                <p class="text-secondary mb-4 text-sm">
                    We detected a potential footer label via partial match. If you confirm it, it will be mapped permanently so future templates are scanned exactly.
                </p>
                <div v-for="(footerText, idx) in store.allMissingFooters" :key="'f'+idx" class="bg-emerald-900/30 border border-emerald-500/20 p-4 rounded-md mb-2 flex justify-between items-center">
                    <div class="font-bold text-emerald-400">"{{ footerText }}"</div>
                    <button class="btn-sm min-w-24" :class="store.confirmedFooters.includes(footerText) ? 'btn-secondary' : 'btn-success'" @click="store.toggleFooter(footerText)">
                        {{ store.confirmedFooters.includes(footerText) ? 'Confirmed ✓' : 'Confirm It' }}
                    </button>
                </div>
            </div>

            <div class="flex-row flex gap-4 mt-8">
                <button class="px-6 py-3 bg-slate-700 hover:bg-slate-600 text-slate-200 rounded-full transition-colors" @click="store.currentStep = 1">Back</button>
                <button class="w-full px-6 py-3 bg-gradient-to-r from-emerald-500 to-teal-500 hover:from-emerald-400 hover:to-teal-400 text-white font-bold rounded-full shadow-lg shadow-emerald-500/20 transition-all transform hover:-translate-y-0.5 disabled:opacity-50 disabled:cursor-not-allowed disabled:transform-none" @click="store.generateTemplate" :disabled="store.isProcessing || !store.filePrefix">
                    {{ store.isProcessing ? 'Generating...' : 'Create Template' }}
                </button>
            </div>
             
            <!-- PROACTIVE WARNINGS PANEL -->
            <div v-if="formattedWarnings.length > 0" class="warning-panel mb-6">
                <div class="warning-header">
                    <div class="flex items-center gap-2">
                        <span class="inline-flex items-center justify-center w-5 h-5 rounded-full bg-amber-400/20 text-amber-300 text-xs font-bold">!</span>
                        <h3>Template Structural Warnings</h3>
                    </div>
                    <span class="notice-badge bg-amber-500/20 text-amber-200 border border-amber-400/30">
                        {{ formattedWarnings.length }} {{ formattedWarnings.length === 1 ? 'warning' : 'warnings' }}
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

            <div v-if="store.statusMessage" :class="['status-box', store.statusType]" class="mt-4">
                {{ store.statusMessage }}
            </div>
        </div>
    `,
    setup() {
        const store = useTemplateExtractorStore();
        const formattedWarnings = computed(() => formatNotices(store.proactiveWarnings));
        return { store, formattedWarnings };
    }
};
