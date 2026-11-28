import { createApp, ref, onMounted, onUnmounted } from 'vue';
import { createPinia } from 'pinia';
import GeneratorView from './views/Generator.js?v=8';
import InspectorView from './views/Inspector.js?v=6';
import TemplateExtractorView from './views/TemplateExtractor.js?v=11';
import TemplateInspectorView from './views/TemplateInspector.js?v=10';
import LogViewerView from './views/LogViewer.js?v=6';
import ExportDataView from './views/ExportData.js?v=6';

const NAV_ITEMS = Object.freeze([
    { id: 'home', label: '⚡ Generator', shortcut: '1', code: 'Digit1' },
    { id: 'inspector', label: '🔍 Inspector', shortcut: '2', code: 'Digit2' },
    { id: 'export', label: '📦 Export', shortcut: '3', code: 'Digit3' },
    { id: 'template_inspector', label: '📐 Templates', shortcut: '4', code: 'Digit4' },
    { id: 'extractor', label: '✨ New Template', shortcut: '5', code: 'Digit5' },
    { id: 'logs', label: '📋 Logs', shortcut: '6', code: 'Digit6' }
]);

const SHORTCUT_TO_VIEW = new Map(NAV_ITEMS.map((item) => [item.code, item.id]));

const App = {
    components: {
        GeneratorView,
        InspectorView,
        TemplateExtractorView,
        TemplateInspectorView,
        LogViewerView,
        ExportDataView
    },
    template: `
        <div class="max-w-[1600px] mx-auto px-6 py-6 fade-in min-h-screen flex flex-col">
            <!-- Navigation -->
            <div class="flex gap-4 p-4 bg-slate-800/80 backdrop-blur-md border border-slate-700/50 shadow-2xl rounded-2xl mb-8 overflow-x-auto custom-scrollbar flex-shrink-0 justify-center">
                <button
                    v-for="item in navItems"
                    :key="item.id"
                    type="button"
                    class="px-6 py-3 font-medium rounded-xl transition-all whitespace-nowrap inline-flex items-center gap-2"
                    :class="currentView === item.id ? 'bg-blue-600 text-white shadow-lg shadow-blue-500/30' : 'bg-slate-700/50 hover:bg-slate-600/80 text-slate-300'"
                    :title="\`Alt+\${item.shortcut}\`"
                    @click="switchView(item.id)"
                >
                    <span>{{ item.label }}</span>
                    <kbd
                        class="px-1.5 py-0.5 text-[10px] font-mono rounded border"
                        :class="currentView === item.id ? 'bg-blue-700/60 border-blue-400/40 text-blue-100' : 'bg-slate-800/70 border-slate-600/60 text-slate-400'"
                    >Alt+{{ item.shortcut }}</kbd>
                </button>
            </div>

            <!-- HOME VIEW: Generator -->
            <div v-show="currentView === 'home'">
                <generator-view @switch-view="switchView"></generator-view>
            </div>

            <!-- INSPECTOR VIEW -->
            <div v-show="currentView === 'inspector'">
                <inspector-view ref="inspectorRef"></inspector-view>
            </div>

            <!-- EXPORT VIEW -->
            <div v-show="currentView === 'export'">
                <export-data-view></export-data-view>
            </div>
            
            <!-- EXTRACTOR VIEW -->
            <div v-show="currentView === 'extractor'">
                <template-extractor-view></template-extractor-view>
            </div>

            <!-- TEMPLATE INSPECTOR VIEW -->
            <div v-show="currentView === 'template_inspector'">
                <template-inspector-view></template-inspector-view>
            </div>

            <!-- LOG VIEWER -->
            <div v-show="currentView === 'logs'">
                <log-viewer-view></log-viewer-view>
            </div>

        </div>
    `,
    setup() {
        const currentView = ref('home');
        const inspectorRef = ref(null);

        const switchView = (viewName) => {
            currentView.value = viewName;
            // Optionally trigger refresh if switching to inspector
            if (viewName === 'inspector' && inspectorRef.value) {
                // inspectorRef.value.fetchHistory(); // If needed, but onMounted handles it
            }
        };

        const handleKeydown = (event) => {
            if (!event.altKey || event.ctrlKey || event.metaKey || event.shiftKey || event.repeat || event.isComposing) {
                return;
            }
            const targetView = SHORTCUT_TO_VIEW.get(event.code);
            if (!targetView) {
                return;
            }
            event.preventDefault();
            switchView(targetView);
        };

        onMounted(() => {
            window.addEventListener('keydown', handleKeydown);
        });

        onUnmounted(() => {
            window.removeEventListener('keydown', handleKeydown);
        });

        return {
            navItems: NAV_ITEMS,
            currentView,
            switchView,
            inspectorRef
        };
    }
};

const app = createApp(App);
app.use(createPinia());
app.mount('#app');
