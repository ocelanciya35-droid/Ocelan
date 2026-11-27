import React, { useEffect, useState } from 'react';
import { User } from 'firebase/auth';
import { Download, RotateCcw } from 'lucide-react';
import { ConfirmModal } from './components/ConfirmModal';
import { DataGridSheetView } from './components/DataGridSheetView';
import { GoogleSheetsBar } from './components/GoogleSheetsBar';
import { MainMenuHub } from './components/MainMenuHub';
import { PostingSheetView } from './components/PostingSheetView';
import { ReportsAndClientsView } from './components/ReportsAndClientsView';
import { PWAInstallButton } from './components/PWAInstallButton';
import { createInitialWarehouseState, SHEETS_CATALOG } from './data/seedData';
import {
  getSheetsAccessToken,
  initGoogleAuth,
  signInWithGoogleSheets,
  signOutGoogleSheets,
} from './services/googleAuth';
import {
  createWarehouseGoogleSheet,
  syncStateToGoogleSheet,
} from './services/googleSheetsSync';
import {
  GoogleSheetConnection,
  MovementType,
  Partner,
  PostingDraft,
  Product,
  SheetId,
  WarehouseState,
} from './types/warehouse';
import {
  createEmptyPostingDraft,
  postInvoiceDraft,
  suggestNextInvoiceNo,
} from './utils/calculations';
import { exportWarehouseToExcel } from './utils/excelExport';

const STORAGE_KEY = 'warehouse_ledger_state_v1';
const CONNECTION_META_KEY = 'warehouse_google_sheet_meta_v1';

function loadSavedState(): WarehouseState {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return createInitialWarehouseState();
    const parsed = JSON.parse(raw) as WarehouseState;
    if (
      Array.isArray(parsed.products) &&
      Array.isArray(parsed.suppliers) &&
      Array.isArray(parsed.customers) &&
      Array.isArray(parsed.inbound) &&
      Array.isArray(parsed.outbound)
    ) {
      return parsed;
    }
  } catch {
    // fallback to seed state
  }
  return createInitialWarehouseState();
}

function loadSavedSheetMeta(): GoogleSheetConnection | null {
  try {
    const raw = localStorage.getItem(CONNECTION_META_KEY);
    return raw ? (JSON.parse(raw) as GoogleSheetConnection) : null;
  } catch {
    return null;
  }
}

type PendingAction =
  | { kind: 'create_gsheet' }
  | { kind: 'sync_gsheet'; spreadsheetId: string }
  | { kind: 'delete_entry'; entryType: 'inbound' | 'outbound'; id: string }
  | { kind: 'reset_demo' }
  | null;

export default function App() {
  const [state, setState] = useState<WarehouseState>(() => loadSavedState());
  const [activeSheet, setActiveSheet] = useState<SheetId>('home');
  const [draft, setDraft] = useState<PostingDraft>(() => {
    const initial = createEmptyPostingDraft('outbound');
    return {
      ...initial,
      invoiceNo: suggestNextInvoiceNo('outbound', state.inbound, state.outbound),
    };
  });

  // Google Auth & Sheets state (token kept strictly in memory in googleAuth.ts)
  const [googleUser, setGoogleUser] = useState<User | null>(null);
  const [needsAuth, setNeedsAuth] = useState(true);
  const [isAuthenticating, setIsAuthenticating] = useState(false);
  const [isSyncing, setIsSyncing] = useState(false);
  const [sheetConnection, setSheetConnection] =
    useState<GoogleSheetConnection | null>(() => loadSavedSheetMeta());
  const [sheetStatus, setSheetStatus] = useState<{
    type: 'success' | 'error';
    text: string;
  } | null>(null);

  const [pendingAction, setPendingAction] = useState<PendingAction>(null);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
    } catch {
      // ignore storage quota errors
    }
  }, [state]);

  useEffect(() => {
    try {
      if (sheetConnection) {
        localStorage.setItem(CONNECTION_META_KEY, JSON.stringify(sheetConnection));
      } else {
        localStorage.removeItem(CONNECTION_META_KEY);
      }
    } catch {
      // ignore
    }
  }, [sheetConnection]);

  useEffect(() => {
    const unsubscribe = initGoogleAuth(
      (user) => {
        setGoogleUser(user);
        setNeedsAuth(false);
      },
      (user) => {
        setGoogleUser(user);
        setNeedsAuth(true);
      }
    );
    return () => unsubscribe();
  }, []);

  const handleGoogleSignIn = async () => {
    setIsAuthenticating(true);
    setSheetStatus(null);
    try {
      const res = await signInWithGoogleSheets();
      setGoogleUser(res.user);
      setNeedsAuth(false);
      setSheetStatus({
        type: 'success',
        text: 'تم تسجيل الدخول بحساب Google بنجاح. يمكنك الآن إنشاء شيت Google أو مزامنته.',
      });
    } catch (err) {
      setSheetStatus({
        type: 'error',
        text:
          err instanceof Error
            ? `تعذر تسجيل الدخول: ${err.message}`
            : 'تعذر إكمال تسجيل الدخول بحساب Google.',
      });
    } finally {
      setIsAuthenticating(false);
    }
  };

  const handleGoogleSignOut = async () => {
    await signOutGoogleSheets();
    setGoogleUser(null);
    setNeedsAuth(true);
    setSheetStatus(null);
  };

  const handlePostInvoice = (submittedDraft: PostingDraft) => {
    const partners =
      submittedDraft.type === 'outbound' ? state.customers : state.suppliers;
    const result = postInvoiceDraft(
      submittedDraft,
      state.products,
      partners,
      state.inbound,
      state.outbound
    );

    setState((prev) => ({
      ...prev,
      inbound: result.nextInbound,
      outbound: result.nextOutbound,
    }));

    // Reset & zero the posting sheet immediately for a brand new entry
    setDraft({
      ...result.resetDraft,
      invoiceNo: suggestNextInvoiceNo(
        result.resetDraft.type,
        result.nextInbound,
        result.nextOutbound
      ),
    });

    const grandTotal = result.newEntries.reduce((s, e) => s + e.total, 0);
    return {
      postedCount: result.newEntries.length,
      targetSheet: submittedDraft.type,
      invoiceNo: result.newEntries[0].invoiceNo,
      partnerName: result.newEntries[0].partnerName,
      grandTotal,
    };
  };

  const handleResetDraft = (type: MovementType) => {
    const cleared = createEmptyPostingDraft(type);
    setDraft({
      ...cleared,
      invoiceNo: suggestNextInvoiceNo(type, state.inbound, state.outbound),
    });
  };

  const handleAddProduct = (prod: Omit<Product, 'id'>) => {
    const created: Product = {
      ...prod,
      id: `p-${Date.now()}`,
    };
    setState((prev) => ({
      ...prev,
      products: [...prev.products, created],
    }));
  };

  const handleUpdateProductPrice = (productId: string, unitPrice: number) => {
    setState((prev) => ({
      ...prev,
      products: prev.products.map((p) =>
        p.id === productId ? { ...p, unitPrice } : p
      ),
    }));
  };

  const handleAddPartner = (
    kind: 'supplier' | 'customer',
    partner: Omit<Partner, 'id'>
  ) => {
    const created: Partner = {
      ...partner,
      id: `${kind === 'supplier' ? 'sup' : 'cust'}-${Date.now()}`,
    };
    setState((prev) => ({
      ...prev,
      suppliers: kind === 'supplier' ? [...prev.suppliers, created] : prev.suppliers,
      customers: kind === 'customer' ? [...prev.customers, created] : prev.customers,
    }));
  };

  const handleConfirmPendingAction = async () => {
    if (!pendingAction) return;

    if (pendingAction.kind === 'delete_entry') {
      setState((prev) => ({
        ...prev,
        inbound:
          pendingAction.entryType === 'inbound'
            ? prev.inbound.filter((e) => e.id !== pendingAction.id)
            : prev.inbound,
        outbound:
          pendingAction.entryType === 'outbound'
            ? prev.outbound.filter((e) => e.id !== pendingAction.id)
            : prev.outbound,
      }));
      setPendingAction(null);
      return;
    }

    if (pendingAction.kind === 'reset_demo') {
      const fresh = createInitialWarehouseState();
      setState(fresh);
      setDraft({
        ...createEmptyPostingDraft('outbound'),
        invoiceNo: suggestNextInvoiceNo('outbound', fresh.inbound, fresh.outbound),
      });
      setPendingAction(null);
      return;
    }

    const token = getSheetsAccessToken();
    if (!token) {
      setNeedsAuth(true);
      setPendingAction(null);
      setSheetStatus({
        type: 'error',
        text: 'يرجى تسجيل الدخول بحساب Google أولاً لتنفيذ العملية على Google Sheets.',
      });
      return;
    }

    setIsSyncing(true);
    setSheetStatus(null);
    try {
      if (pendingAction.kind === 'create_gsheet') {
        const conn = await createWarehouseGoogleSheet(token, state);
        setSheetConnection(conn);
        setSheetStatus({
          type: 'success',
          text: 'تم إنشاء شيت Google جديد بكافة الصفحات الـ 14 والمعادلات التلقائية بنجاح.',
        });
      } else if (pendingAction.kind === 'sync_gsheet') {
        const conn = await syncStateToGoogleSheet(
          token,
          pendingAction.spreadsheetId,
          state
        );
        setSheetConnection(conn);
        setSheetStatus({
          type: 'success',
          text: 'تمت مزامنة كافة البيانات والمعادلات إلى Google Sheets بنجاح.',
        });
      }
    } catch (err) {
      setSheetStatus({
        type: 'error',
        text:
          err instanceof Error
            ? err.message
            : 'حدث خطأ أثناء الاتصال بواجهة Google Sheets.',
      });
    } finally {
      setIsSyncing(false);
      setPendingAction(null);
    }
  };

  const modalConfig = (() => {
    if (!pendingAction) return null;
    if (pendingAction.kind === 'create_gsheet') {
      return {
        title: 'تأكيد إنشاء شيت Google جديد',
        description:
          'سيتم إنشاء ملف Google Sheets جديد في حسابك يحتوي على 14 صفحة مرتبطة بالمعادلات (SUMIFS / FILTER / HYPERLINK) وكتابة بيانات المخازن الحالية داخله.',
        details: [
          `عدد المنتجات: ${state.products.length}`,
          `حركات الوارد: ${state.inbound.length} · حركات الصادر: ${state.outbound.length}`,
          'الصفحات تشمل: القائمة الرئيسية، الترحيل، المخزون، الصادر، الوارد، الموردين، العملاء، التقرير الشهري، جرد LOJISTÎKA Ş.CIGER (H.XORT)، وجرد باقي العملاء.',
        ],
        confirmLabel: 'إنشاء الشيت الآن',
        tone: 'primary' as const,
      };
    }
    if (pendingAction.kind === 'sync_gsheet') {
      return {
        title: 'تأكيد تحديث ومزامنة Google Sheets',
        description: `سيتم تحديث الصفحات الـ 14 في الشيت (${pendingAction.spreadsheetId}) وإعادة كتابة الجداول والمعادلات لتطابق أحدث البيانات المسجلة هنا.`,
        details: [
          `حركات الوارد: ${state.inbound.length}`,
          `حركات الصادر: ${state.outbound.length}`,
          'سيتم استخدام المعادلات الحية داخل Google Sheets.',
        ],
        confirmLabel: 'تأكيد المزامنة',
        tone: 'primary' as const,
      };
    }
    if (pendingAction.kind === 'delete_entry') {
      return {
        title: 'تأكيد حذف حركة من السجل',
        description:
          'هل أنت متأكد من حذف هذا السطر من السجل؟ سيؤثر ذلك تلقائياً على رصيد المخزون والتقرير الشهري.',
        details: [],
        confirmLabel: 'حذف السطر',
        tone: 'danger' as const,
      };
    }
    return {
      title: 'استعادة البيانات التجريبية الافتراضية',
      description:
        'سيتم مسح التعديلات المحلية الحالية واستعادة البيانات الافتراضية الأولية للمخازن.',
      details: [],
      confirmLabel: 'استعادة البيانات',
      tone: 'danger' as const,
    };
  })();

  return (
    <div className="min-h-screen flex flex-col bg-slate-50 text-slate-900">
      {/* Top Bar Contract: 3 zones */}
      <header className="sticky top-0 z-30 border-b border-slate-200 bg-white no-print">
        <div className="mx-auto flex max-w-[1440px] items-center justify-between gap-8 px-4 py-3 sm:px-6">
          <button
            type="button"
            onClick={() => setActiveSheet('home')}
            className="text-lg font-bold tracking-tight text-slate-900 whitespace-nowrap shrink-0 hover:text-teal-800"
          >
            دفتر المخازن المتكامل
          </button>

          <nav
            aria-label="التنقل الرئيسي"
            className="hidden lg:flex items-center gap-6 text-sm font-semibold text-slate-600"
          >
            <button
              type="button"
              onClick={() => setActiveSheet('home')}
              className={`whitespace-nowrap shrink-0 transition-colors hover:text-slate-900 ${
                activeSheet === 'home' ? 'text-teal-800 underline underline-offset-8' : ''
              }`}
            >
              القائمة الرئيسية
            </button>
            <button
              type="button"
              onClick={() => setActiveSheet('inventory')}
              className={`whitespace-nowrap shrink-0 transition-colors hover:text-slate-900 ${
                activeSheet === 'inventory' ? 'text-teal-800 underline underline-offset-8' : ''
              }`}
            >
              المخزون
            </button>
            <button
              type="button"
              onClick={() => setActiveSheet('monthly_report')}
              className={`whitespace-nowrap shrink-0 transition-colors hover:text-slate-900 ${
                activeSheet === 'monthly_report' ? 'text-teal-800 underline underline-offset-8' : ''
              }`}
            >
              التقرير الشهري
            </button>
            <button
              type="button"
              onClick={() => setActiveSheet('lojistika_sheet')}
              className={`whitespace-nowrap shrink-0 transition-colors hover:text-slate-900 ${
                activeSheet === 'lojistika_sheet' ? 'text-teal-800 underline underline-offset-8' : ''
              }`}
            >
              LOJISTÎKA Ş.CIGER (H.XORT)
            </button>
            <button
              type="button"
              onClick={() => setActiveSheet('other_customers_sheet')}
              className={`whitespace-nowrap shrink-0 transition-colors hover:text-slate-900 ${
                activeSheet === 'other_customers_sheet'
                  ? 'text-teal-800 underline underline-offset-8'
                  : ''
              }`}
            >
              باقي العملاء
            </button>
          </nav>

          <div className="flex items-center gap-2 shrink-0">
            <PWAInstallButton />
            <button
              type="button"
              onClick={() => setActiveSheet('posting')}
              className="whitespace-nowrap shrink-0 rounded-md bg-teal-700 px-4 py-2 text-xs font-bold text-white transition-colors hover:bg-teal-800"
            >
              صفحة الترحيل
            </button>
          </div>
        </div>
      </header>

      {/* Main Content */}
      <main className="mx-auto w-full max-w-[1440px] flex-1 space-y-5 px-4 py-5 sm:px-6">
        {activeSheet === 'home' && (
          <>
            <div className="no-print">
              <GoogleSheetsBar
                user={googleUser}
                needsAuth={needsAuth}
                isAuthenticating={isAuthenticating}
                isSyncing={isSyncing}
                connection={sheetConnection}
                statusMessage={sheetStatus}
                onSignIn={handleGoogleSignIn}
                onSignOut={handleGoogleSignOut}
                onRequestCreateSheet={() => setPendingAction({ kind: 'create_gsheet' })}
                onRequestSyncSheet={(spreadsheetId) =>
                  setPendingAction({ kind: 'sync_gsheet', spreadsheetId })
                }
              />
            </div>

            <MainMenuHub
              state={state}
              onNavigate={setActiveSheet}
              onExportExcel={() => exportWarehouseToExcel(state)}
            />
          </>
        )}

        {activeSheet === 'posting' && (
          <PostingSheetView
            draft={draft}
            products={state.products}
            suppliers={state.suppliers}
            customers={state.customers}
            inbound={state.inbound}
            outbound={state.outbound}
            onChangeDraft={setDraft}
            onPostInvoice={handlePostInvoice}
            onResetDraft={handleResetDraft}
            onBackHome={() => setActiveSheet('home')}
            onNavigate={setActiveSheet}
          />
        )}

        {(activeSheet === 'inventory' ||
          activeSheet === 'inbound' ||
          activeSheet === 'outbound' ||
          activeSheet === 'suppliers' ||
          activeSheet === 'customers' ||
          activeSheet === 'products_categories' ||
          activeSheet === 'customer_products' ||
          activeSheet === 'supplier_products') && (
          <DataGridSheetView
            sheetId={activeSheet}
            state={state}
            onBackHome={() => setActiveSheet('home')}
            onAddProduct={handleAddProduct}
            onUpdateProductPrice={handleUpdateProductPrice}
            onAddPartner={handleAddPartner}
            onDeleteLedgerEntry={(entryType, id) =>
              setPendingAction({ kind: 'delete_entry', entryType, id })
            }
            onGoToPosting={() => setActiveSheet('posting')}
          />
        )}

        {(activeSheet === 'monthly_report' ||
          activeSheet === 'annual_monthly' ||
          activeSheet === 'lojistika_sheet' ||
          activeSheet === 'other_customers_sheet') && (
          <ReportsAndClientsView
            sheetId={activeSheet}
            state={state}
            onBackHome={() => setActiveSheet('home')}
          />
        )}
      </main>

      {/* Bottom Excel-Style Sheet Tabs Strip & Quiet Footer */}
      <footer className="border-t border-slate-200 bg-white no-print">
        <div className="mx-auto max-w-[1440px] px-4 py-2.5 sm:px-6">
          <div className="flex items-center gap-1.5 overflow-x-auto pb-1">
            {SHEETS_CATALOG.map((tab) => {
              const isActive = activeSheet === tab.id;
              return (
                <button
                  key={tab.id}
                  type="button"
                  onClick={() => setActiveSheet(tab.id)}
                  className={`whitespace-nowrap shrink-0 rounded border px-2.5 py-1 text-xs font-semibold transition-colors ${
                    isActive
                      ? 'border-teal-700 bg-teal-700 text-white'
                      : 'border-slate-200 bg-slate-50 text-slate-700 hover:border-slate-300 hover:bg-slate-100'
                  }`}
                >
                  {tab.sheetTabName}
                </button>
              );
            })}
          </div>

          <div className="mt-2 flex flex-wrap items-center justify-between gap-2 border-t border-slate-100 pt-2 text-[11px] text-slate-500">
            <span>دفتر المخازن المتكامل · 14 شيت مرتبط بالمعادلات</span>
            <div className="flex items-center gap-4">
              <button
                type="button"
                onClick={() => exportWarehouseToExcel(state)}
                className="inline-flex items-center gap-1 font-semibold text-slate-600 hover:text-teal-800"
              >
                <Download className="h-3.5 w-3.5" />
                <span>تنزيل ملف Excel (.xlsx)</span>
              </button>
              <button
                type="button"
                onClick={() => setPendingAction({ kind: 'reset_demo' })}
                className="inline-flex items-center gap-1 font-semibold text-slate-600 hover:text-red-700"
              >
                <RotateCcw className="h-3.5 w-3.5" />
                <span>استعادة البيانات الافتراضية</span>
              </button>
            </div>
          </div>
        </div>
      </footer>

      <ConfirmModal
        open={modalConfig !== null}
        title={modalConfig?.title ?? ''}
        description={modalConfig?.description ?? ''}
        details={modalConfig?.details ?? []}
        confirmLabel={modalConfig?.confirmLabel ?? 'تأكيد'}
        tone={modalConfig?.tone ?? 'primary'}
        isBusy={isSyncing}
        onConfirm={handleConfirmPendingAction}
        onCancel={() => !isSyncing && setPendingAction(null)}
      />
    </div>
  );
}
