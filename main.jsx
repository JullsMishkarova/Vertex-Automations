import React, { useEffect, useMemo, useState } from 'react';
import { createRoot } from 'react-dom/client';
import {
  Plus,
  Trash2,
  FileText,
  Users,
  Package,
  WalletCards,
  BarChart3,
  Printer,
  CheckCircle2,
  XCircle,
  ReceiptText,
  Settings,
  Warehouse
} from 'lucide-react';
import { supabase } from './supabaseClient';
import * as XLSX from 'xlsx-js-style';
import invoiceLogo from './assets/invoice-logo.jpeg';
import './styles.css';

const DEMO_COMPANY_ID = '11111111-1111-1111-1111-111111111111';

const emptyClient = {
  type: 'company',
  name: '',
  eik: '',
  vat_number: '',
  address: '',
  accountable_person: '',
  email: '',
  phone: '',
  notes: ''
};

const emptyProduct = {
  type: 'product',
  name: '',
  sku: '',
  measure: 'бр.',
  purchase_price: 0,
  sale_price: 0,
  vat_rate: 20,
  quantity: 0,
  min_quantity: 0
};

const emptyDocumentItem = {
  product_id: '',
  name: '',
  measure: 'бр.',
  quantity: 1,
  unit_price: 0,
  vat_rate: 20
};

const rolePermissions = {
  owner: ['*'],
  admin: ['documents:*', 'clients:*', 'products:*', 'inventory:*', 'payments:*', 'reports:read', 'users:read', 'settings:read'],
  accountant: ['documents:*', 'clients:read', 'products:read', 'payments:*', 'reports:read', 'inventory:read', 'settings:read'],
  employee: ['documents:create', 'clients:read', 'products:read', 'inventory:read'],
  viewer: ['*:read']
};

function hasPermission(role, permission) {
  const allowed = rolePermissions[(role || '').toLowerCase()] || [];
  const [resource, action] = permission.split(':');

  return (
    allowed.includes('*') ||
    allowed.includes(permission) ||
    allowed.includes(`${resource}:*`) ||
    (allowed.includes('*:read') && action === 'read')
  );
}

function money(value) {
  return Number(value || 0).toLocaleString('bg-BG', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2
  });
}

function calculateItem(item) {
  const quantity = Number(item.quantity || 0);
  const unitPrice = Number(item.unit_price || 0);
  const vatRate = Number(item.vat_rate || 0);
  const net = quantity * unitPrice;
  const vat = (net * vatRate) / 100;

  return {
    ...item,
    net_total: +net.toFixed(2),
    vat_total: +vat.toFixed(2),
    grand_total: +(net + vat).toFixed(2)
  };
}

function documentLabel(type) {
  return {
    invoice: 'Фактура',
    proforma: 'Проформа фактура',
    credit_note: 'Кредитно известие',
    debit_note: 'Дебитно известие'
  }[type] || type;
}

function statusLabel(status) {
  return {
    draft: 'Чернова',
    issued: 'Издадена',
    paid: 'Платена',
    canceled: 'Анулирана'
  }[status] || status;
}

function documentShortLabel(type) {
  return {
    invoice: 'ФАКТУРА',
    proforma: 'ПРОФОРМА ФАКТУРА',
    credit_note: 'КРЕДИТНО ИЗВЕСТИЕ',
    debit_note: 'ДЕБИТНО ИЗВЕСТИЕ'
  }[type] || 'ДОКУМЕНТ';
}

function printBadgeLabel(mode, type) {
  if (type === 'proforma') return 'ПРОФОРМА';
  if (mode === 'copy') return 'КОПИЕ';
  if (mode === 'preview') return 'ПРЕГЛЕД';
  return 'ОРИГИНАЛ';
}

function App() {
  const [session, setSession] = useState(null);
  const [authMode, setAuthMode] = useState('login');
  const [authForm, setAuthForm] = useState({ email: '', password: '', company_name: '', full_name: '' });
  const [profile, setProfile] = useState(null);
  const [active, setActive] = useState('documents');
  const [company, setCompany] = useState(null);

  const currentCompanyId = profile?.company_id;

  const [clients, setClients] = useState([]);
  const [products, setProducts] = useState([]);
  const [documents, setDocuments] = useState([]);
  const [documentItems, setDocumentItems] = useState({});
  const [payments, setPayments] = useState([]);
  const [inventoryMovements, setInventoryMovements] = useState([]);
  const [team, setTeam] = useState([]);
  const [loading, setLoading] = useState(true);

  const [selectedDoc, setSelectedDoc] = useState(null);
  const [printMode, setPrintMode] = useState('original');
  const [printJob, setPrintJob] = useState(null);

  const [clientForm, setClientForm] = useState(emptyClient);
  const [productForm, setProductForm] = useState(emptyProduct);
  const [paymentForm, setPaymentForm] = useState({
    document_id: '',
    method: 'bank',
    amount: '',
    paid_at: new Date().toISOString().slice(0, 10),
    reference: ''
  });
  const [reportRange, setReportRange] = useState({ from: '', to: '' });
  const [inventoryForm, setInventoryForm] = useState({
    product_id: '',
    movement_type: 'in',
    quantity: '',
    reason: ''
  });
  const [documentForm, setDocumentForm] = useState({
    document_type: 'invoice',
    client_id: '',
    issue_date: new Date().toISOString().slice(0, 10),
    due_date: '',
    tax_event_date: new Date().toISOString().slice(0, 10),
    description: '',
    items: [{ ...emptyDocumentItem }]
  });
  const [editingDocumentId, setEditingDocumentId] = useState(null);

  const userRole = (profile?.role || 'owner').toLowerCase();
  const can = (permission) => hasPermission(userRole, permission);

  const totals = useMemo(() => {
    return documentForm.items.map(calculateItem).reduce(
      (acc, item) => ({
        net: acc.net + item.net_total,
        vat: acc.vat + item.vat_total,
        total: acc.total + item.grand_total
      }),
      { net: 0, vat: 0, total: 0 }
    );
  }, [documentForm.items]);

  const activeDocs = documents.filter((doc) => doc.status !== 'canceled');

  const filteredDocs = activeDocs.filter((doc) => {
    if (reportRange.from && doc.issue_date < reportRange.from) return false;
    if (reportRange.to && doc.issue_date > reportRange.to) return false;
    return true;
  });

  const reportTurnover = filteredDocs.reduce((sum, doc) => sum + Number(doc.grand_total || 0), 0);
  const reportPaid = filteredDocs.reduce((sum, doc) => sum + Number(doc.paid_total || 0), 0);

  const overdueDocs = filteredDocs.filter((doc) => {
    const today = new Date().toISOString().slice(0, 10);
    return doc.due_date && doc.due_date < today && doc.status !== 'paid' && doc.status !== 'canceled';
  });

  const topClients = Object.values(
    filteredDocs.reduce((acc, doc) => {
      const name = doc.clients?.name || 'Без клиент';
      acc[name] = acc[name] || { client: name, total: 0, count: 0 };
      acc[name].total += Number(doc.grand_total || 0);
      acc[name].count += 1;
      return acc;
    }, {})
  )
    .sort((a, b) => b.total - a.total)
    .slice(0, 5);

  const productSales = Object.values(
    Object.entries(documentItems)
      .flatMap(([docId, items]) => {
        const doc = filteredDocs.find((d) => d.id === docId);
        return doc ? items : [];
      })
      .reduce((acc, item) => {
        acc[item.name] = acc[item.name] || { product: item.name, quantity: 0, total: 0 };
        acc[item.name].quantity += Number(item.quantity || 0);
        acc[item.name].total += Number(item.grand_total || 0);
        return acc;
      }, {})
  )
    .sort((a, b) => b.total - a.total)
    .slice(0, 8);

  async function loadProfile(activeSession) {
    const user = activeSession?.user;
    if (!user) return null;

    const { data, error } = await supabase.from('profiles').select('*').eq('id', user.id).maybeSingle();
    if (error) console.error(error);

    setProfile(data || null);
    return data || null;
  }

  function demoCompanyFallback(companyId) {
    return {
      id: companyId || DEMO_COMPANY_ID,
      name: 'Demo company',
      eik: '',
      vat_number: '',
      accountable_person: '',
      address: '',
      email: '',
      phone: '',
      iban: '',
      bank_name: '',
      logo_url: ''
    };
  }

  async function loadData(companyId = currentCompanyId) {
    if (!companyId) return;

    setLoading(true);

    const [companyRes, clientsRes, productsRes, documentsRes, paymentsRes, inventoryRes, teamRes] = await Promise.all([
      supabase.from('companies').select('*').eq('id', companyId).maybeSingle(),
      supabase.from('clients').select('*').eq('company_id', companyId).order('created_at', { ascending: false }),
      supabase.from('products').select('*').eq('company_id', companyId).order('created_at', { ascending: false }),
      supabase.from('documents').select('*, clients(*)').eq('company_id', companyId).order('created_at', { ascending: false }),
      supabase.from('payments').select('*').eq('company_id', companyId).order('created_at', { ascending: false }),
      supabase
        .from('inventory_movements')
        .select('*, products(name, sku)')
        .eq('company_id', companyId)
        .order('created_at', { ascending: false })
        .limit(50),
      supabase.from('profiles').select('*').eq('company_id', companyId).order('created_at', { ascending: false })
    ]);

    if (companyRes.error) console.error(companyRes.error);
    if (clientsRes.error) console.error(clientsRes.error);
    if (productsRes.error) console.error(productsRes.error);
    if (documentsRes.error) console.error(documentsRes.error);
    if (paymentsRes.error) console.error(paymentsRes.error);
    if (inventoryRes.error) console.error(inventoryRes.error);
    if (teamRes.error) console.error(teamRes.error);

    setCompany(companyRes.data || demoCompanyFallback(companyId));
    setClients(clientsRes.data || []);
    setProducts(productsRes.data || []);
    setPayments(paymentsRes.data || []);
    setInventoryMovements(inventoryRes.data || []);
    setTeam(teamRes.data || []);

    const docs = documentsRes.data || [];
    setDocuments(docs);

    if (docs.length) {
      const itemsRes = await supabase
        .from('document_items')
        .select('*')
        .in('document_id', docs.map((doc) => doc.id))
        .order('created_at', { ascending: true });

      if (itemsRes.error) console.error(itemsRes.error);

      const grouped = {};
      (itemsRes.data || []).forEach((item) => {
        grouped[item.document_id] = grouped[item.document_id] || [];
        grouped[item.document_id].push(item);
      });

      setDocumentItems(grouped);
    } else {
      setDocumentItems({});
    }

    setLoading(false);
  }

  useEffect(() => {
    let mounted = true;

    supabase.auth.getSession().then(async ({ data }) => {
      if (!mounted) return;

      setSession(data.session);
      const loadedProfile = await loadProfile(data.session);
      const companyId = loadedProfile?.company_id || DEMO_COMPANY_ID;
      await loadData(companyId);
    });

    const {
      data: { subscription }
    } = supabase.auth.onAuthStateChange(async (_event, newSession) => {
      if (!mounted) return;

      setSession(newSession);

      if (!newSession) {
        setProfile(null);
        setCompany(null);
        setLoading(false);
        return;
      }

      const loadedProfile = await loadProfile(newSession);
      const companyId = loadedProfile?.company_id || DEMO_COMPANY_ID;
      await loadData(companyId);
    });

    return () => {
      mounted = false;
      subscription.unsubscribe();
    };
  }, []);

  useEffect(() => {
    if (profile?.company_id) loadData(profile.company_id);
  }, [profile?.company_id]);

  async function signIn(event) {
    event.preventDefault();

    const { data, error } = await supabase.auth.signInWithPassword({
      email: authForm.email,
      password: authForm.password
    });

    if (error) return alert(error.message);

    setSession(data.session);
    const loadedProfile = await loadProfile(data.session);
    await loadData(loadedProfile?.company_id || DEMO_COMPANY_ID);
  }

  async function signUp(event) {
    event.preventDefault();

    const { data, error } = await supabase.auth.signUp({
      email: authForm.email,
      password: authForm.password
    });

    if (error) return alert(error.message);

    if (!data.session) {
      alert('Регистрацията е създадена. Ако Supabase иска email confirmation, потвърди имейла. Да, още една малка бюрокрация, този път дигитална.');
      return;
    }

    setSession(data.session);

    const { error: companyError } = await supabase.rpc('create_company_for_current_user', {
      p_company_name: authForm.company_name || 'Моята фирма',
      p_accountable_person: authForm.full_name || authForm.email,
      p_email: authForm.email
    });

    if (companyError) return alert(companyError.message);

    const loadedProfile = await loadProfile(data.session);
    await loadData(loadedProfile?.company_id || DEMO_COMPANY_ID);
  }

  async function signOut() {
    await supabase.auth.signOut();
    localStorage.clear();
    sessionStorage.clear();
    setSession(null);
    setProfile(null);
    setCompany(null);
  }

  function resetDocumentForm() {
    setEditingDocumentId(null);

    setDocumentForm({
      document_type: 'invoice',
      client_id: '',
      issue_date: new Date().toISOString().slice(0, 10),
      due_date: '',
      tax_event_date: new Date().toISOString().slice(0, 10),
      description: '',
      items: [{ ...emptyDocumentItem }]
    });
  }

  function updateItem(index, field, value) {
    setDocumentForm((prev) => {
      const items = [...prev.items];
      items[index] = { ...items[index], [field]: value };
      return { ...prev, items };
    });
  }

  function updateItemName(index, value) {
    setDocumentForm((prev) => {
      const items = [...prev.items];
      items[index] = { ...items[index], product_id: '', name: value };
      return { ...prev, items };
    });
  }

  function selectProduct(index, productId) {
    const product = products.find((item) => item.id === productId);

    setDocumentForm((prev) => {
      const items = [...prev.items];
      items[index] = product
        ? {
            ...items[index],
            product_id: product.id,
            name: product.name,
            measure: product.measure,
            unit_price: product.sale_price,
            vat_rate: product.vat_rate
          }
        : { ...items[index], product_id: '', name: '', measure: 'бр.', unit_price: 0, vat_rate: 20 };

      return { ...prev, items };
    });
  }

  function addItem() {
    setDocumentForm((prev) => ({
      ...prev,
      items: [...prev.items, { ...emptyDocumentItem }]
    }));
  }

  function removeItem(index) {
    setDocumentForm((prev) => {
      if (prev.items.length === 1) return { ...prev, items: [{ ...emptyDocumentItem }] };
      return { ...prev, items: prev.items.filter((_, itemIndex) => itemIndex !== index) };
    });
  }

  async function saveCompany(event) {
    event.preventDefault();

    const payload = {
      name: company?.name || '',
      eik: company?.eik || '',
      vat_number: company?.vat_number || '',
      accountable_person: company?.accountable_person || '',
      address: company?.address || '',
      email: company?.email || '',
      phone: company?.phone || '',
      iban: company?.iban || '',
      bank_name: company?.bank_name || '',
      logo_url: company?.logo_url || ''
    };

    const { error } = await supabase.from('companies').update(payload).eq('id', currentCompanyId);
    if (error) return alert(error.message);

    await loadData(currentCompanyId);
    alert('Фирмените настройки са записани. Малка победа срещу хаоса.');
  }

  async function createClient(event) {
    event.preventDefault();

    if (!clientForm.name.trim()) return alert('Име на клиента, моля. Не фактурираме на призраци.');

    const { error } = await supabase.from('clients').insert({
      ...clientForm,
      company_id: currentCompanyId
    });

    if (error) return alert(error.message);

    setClientForm(emptyClient);
    await loadData(currentCompanyId);
  }

  async function deleteClient(client) {
    const confirmed = window.confirm(`Да изтрия ли контрагент "${client.name}"? Ако има документи към него, Supabase може да откаже. Което е досадно, но логично.`);
    if (!confirmed) return;

    const { error } = await supabase.from('clients').delete().eq('id', client.id).eq('company_id', currentCompanyId);
    if (error) return alert(error.message);

    await loadData(currentCompanyId);
  }

  async function createProduct(event) {
    event.preventDefault();

    if (!productForm.name.trim()) return alert('Име на артикул/услуга. Празният продукт е философия, не склад.');

    const { error } = await supabase.from('products').insert({
      ...productForm,
      purchase_price: Number(productForm.purchase_price || 0),
      sale_price: Number(productForm.sale_price || 0),
      vat_rate: Number(productForm.vat_rate || 0),
      quantity: Number(productForm.quantity || 0),
      min_quantity: Number(productForm.min_quantity || 0),
      company_id: currentCompanyId
    });

    if (error) return alert(error.message);

    setProductForm(emptyProduct);
    await loadData(currentCompanyId);
  }

  async function adjustInventory(event) {
    event.preventDefault();

    if (!inventoryForm.product_id || !inventoryForm.quantity) {
      return alert('Избери продукт и количество. Складът пак иска конкретика, нахалникът.');
    }

    const { error } = await supabase.rpc('adjust_inventory', {
      p_company_id: currentCompanyId,
      p_product_id: inventoryForm.product_id,
      p_quantity: Number(inventoryForm.quantity),
      p_movement_type: inventoryForm.movement_type,
      p_reason: inventoryForm.reason || 'Ръчна складова операция'
    });

    if (error) return alert(error.message);

    setInventoryForm({ product_id: '', movement_type: 'in', quantity: '', reason: '' });
    await loadData(currentCompanyId);
  }

  function editDraft(doc) {
    if (doc.status !== 'draft') {
      alert('Можеш да коригираш само чернови.');
      return;
    }

    const items = documentItems[doc.id] || [];
    setEditingDocumentId(doc.id);

    setDocumentForm({
      document_type: doc.document_type || 'invoice',
      client_id: doc.client_id || '',
      issue_date: doc.issue_date || new Date().toISOString().slice(0, 10),
      due_date: doc.due_date || '',
      tax_event_date: doc.tax_event_date || doc.issue_date || new Date().toISOString().slice(0, 10),
      description: doc.description || '',
      items: items.length
        ? items.map((item) => ({
            product_id: item.product_id || '',
            name: item.name || '',
            measure: item.measure || 'бр.',
            quantity: item.quantity || 1,
            unit_price: item.unit_price || 0,
            vat_rate: item.vat_rate || 20
          }))
        : [{ ...emptyDocumentItem }]
    });

    setActive('documents');
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  async function deleteDraft(doc) {
    if (doc.status !== 'draft') {
      alert('Можеш да триеш само чернови.');
      return;
    }

    const confirmed = window.confirm('Да изтрия ли тази чернова?');
    if (!confirmed) return;

    const { error: itemsError } = await supabase
      .from('document_items')
      .delete()
      .eq('document_id', doc.id);

    if (itemsError) return alert(itemsError.message);

    const { error: docError } = await supabase
      .from('documents')
      .delete()
      .eq('id', doc.id)
      .eq('company_id', currentCompanyId);

    if (docError) return alert(docError.message);

    if (editingDocumentId === doc.id) resetDocumentForm();

    await loadData(currentCompanyId);
  }

  async function createDocument(event) {
    event.preventDefault();

    const calculatedItems = documentForm.items
      .filter((item) => String(item.name || '').trim())
      .map(calculateItem);

    if (!documentForm.client_id || !calculatedItems.length) {
      return alert('Избери клиент и добави поне един ред. Документ без редове е просто тъжна бележка.');
    }

    const documentTotals = calculatedItems.reduce(
      (acc, item) => ({
        net: acc.net + item.net_total,
        vat: acc.vat + item.vat_total,
        total: acc.total + item.grand_total
      }),
      { net: 0, vat: 0, total: 0 }
    );

    const payload = {
      company_id: currentCompanyId,
      client_id: documentForm.client_id,
      document_type: documentForm.document_type,
      status: 'draft',
      issue_date: documentForm.issue_date,
      due_date: documentForm.due_date || null,
      tax_event_date: documentForm.tax_event_date || null,
      description: documentForm.description,
      net_total: documentTotals.net,
      vat_total: documentTotals.vat,
      grand_total: documentTotals.total
    };

    let doc;

    if (editingDocumentId) {
      const { data, error } = await supabase
        .from('documents')
        .update(payload)
        .eq('id', editingDocumentId)
        .eq('company_id', currentCompanyId)
        .select()
        .single();

      if (error) return alert(error.message);

      const { error: deleteItemsError } = await supabase
        .from('document_items')
        .delete()
        .eq('document_id', editingDocumentId);

      if (deleteItemsError) return alert(deleteItemsError.message);

      doc = data;
    } else {
      const { data, error } = await supabase
        .from('documents')
        .insert(payload)
        .select()
        .single();

      if (error) return alert(error.message);

      doc = data;
    }

    const { error: itemsError } = await supabase.from('document_items').insert(
      calculatedItems.map((item) => ({
        document_id: doc.id,
        product_id: item.product_id || null,
        name: item.name,
        measure: item.measure,
        quantity: Number(item.quantity || 0),
        unit_price: Number(item.unit_price || 0),
        vat_rate: Number(item.vat_rate || 0),
        net_total: item.net_total,
        vat_total: item.vat_total,
        grand_total: item.grand_total
      }))
    );

    if (itemsError) return alert(itemsError.message);

    await supabase.from('audit_logs').insert({
      company_id: currentCompanyId,
      entity_type: 'document',
      entity_id: doc.id,
      action: editingDocumentId ? 'updated_draft' : 'created_draft',
      after_data: doc
    });

    resetDocumentForm();
    await loadData(currentCompanyId);
  }

  async function issueDocument(doc) {
    const { error } = await supabase.rpc('issue_document', { p_document_id: doc.id });
    if (error) return alert(error.message);
    await loadData(currentCompanyId);
  }

  async function cancelDocument(doc) {
    const reason = window.prompt('Причина за анулиране:');
    if (!reason) return;

    const { error } = await supabase.rpc('cancel_document', {
      p_document_id: doc.id,
      p_reason: reason
    });

    if (error) return alert(error.message);
    await loadData(currentCompanyId);
  }

  async function addPayment(event) {
    event.preventDefault();

    if (!paymentForm.document_id || !paymentForm.amount) return alert('Избери документ и сума. Парите, уви, още не се телепортират.');

    const { error } = await supabase.from('payments').insert({
      ...paymentForm,
      company_id: currentCompanyId,
      amount: Number(paymentForm.amount)
    });

    if (error) return alert(error.message);

    await supabase.rpc('recalculate_document_payment_status', { p_document_id: paymentForm.document_id });
    setPaymentForm({
      document_id: '',
      method: 'bank',
      amount: '',
      paid_at: new Date().toISOString().slice(0, 10),
      reference: ''
    });
    await loadData(currentCompanyId);
  }

  function openPrint(doc, mode = 'original') {
    setSelectedDoc(doc);
    setPrintMode(mode);
    setPrintJob({ id: doc.id, mode, startedAt: Date.now() });
  }

  useEffect(() => {
    if (!printJob || !selectedDoc) return;
    if (selectedDoc.id !== printJob.id) return;

    const printTimer = window.setTimeout(() => {
      const invoiceNode = document.querySelector('.invoice-document');
      if (!invoiceNode) return;

      window.print();

      window.setTimeout(() => {
        setPrintJob(null);
      }, 300);
    }, 900);

    return () => window.clearTimeout(printTimer);
  }, [printJob, selectedDoc, printMode]);

  function buildCompanyInfoRows() {
    return [
      ['Фирма', company?.name || ''],
      ['ЕИК', company?.eik || ''],
      ['ДДС №', company?.vat_number || ''],
      ['МОЛ', company?.accountable_person || ''],
      ['Адрес', company?.address || ''],
      ['Имейл', company?.email || ''],
      ['Телефон', company?.phone || ''],
      ['IBAN', company?.iban || ''],
      ['Банка', company?.bank_name || '']
    ];
  }

  function styleWorksheet(ws, totalColumns) {
    if (!ws['!ref']) return;

    const range = XLSX.utils.decode_range(ws['!ref']);
    const border = {
      top: { style: 'thin', color: { rgb: 'D9E2F3' } },
      bottom: { style: 'thin', color: { rgb: 'D9E2F3' } },
      left: { style: 'thin', color: { rgb: 'D9E2F3' } },
      right: { style: 'thin', color: { rgb: 'D9E2F3' } }
    };

    for (let row = range.s.r; row <= range.e.r; row += 1) {
      for (let column = range.s.c; column <= range.e.c; column += 1) {
        const address = XLSX.utils.encode_cell({ r: row, c: column });
        if (!ws[address]) continue;

        ws[address].s = {
          font: { name: 'Arial', sz: 10, color: { rgb: '0F172A' } },
          alignment: { vertical: 'center', wrapText: true },
          border
        };

        if (row === 0) {
          ws[address].s = {
            font: { name: 'Arial', sz: 18, bold: true, color: { rgb: 'FFFFFF' } },
            fill: { fgColor: { rgb: '0F172A' } },
            alignment: { horizontal: 'center', vertical: 'center' }
          };
        }

        if (row === 1) {
          ws[address].s = {
            font: { name: 'Arial', sz: 12, bold: true, color: { rgb: '075985' } },
            fill: { fgColor: { rgb: 'E0F2FE' } },
            alignment: { horizontal: 'center', vertical: 'center' }
          };
        }

        if (row === 14) {
          ws[address].s = {
            font: { name: 'Arial', sz: 10, bold: true, color: { rgb: 'FFFFFF' } },
            fill: { fgColor: { rgb: '1E293B' } },
            alignment: { horizontal: 'center', vertical: 'center' },
            border
          };
        }
      }
    }

    ws['!merges'] = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: Math.max(0, totalColumns - 1) } },
      { s: { r: 1, c: 0 }, e: { r: 1, c: Math.max(0, totalColumns - 1) } }
    ];

    ws['!rows'] = [{ hpt: 30 }, { hpt: 24 }];
    ws['!autofilter'] = {
      ref: XLSX.utils.encode_range({
        s: { r: 14, c: 0 },
        e: { r: range.e.r, c: Math.max(0, totalColumns - 1) }
      })
    };
  }

  function exportXlsx(rows, sheetName, filename) {
    const dataRows = rows && rows.length ? rows : [{ Информация: 'Няма данни' }];
    const keys = Object.keys(dataRows[0] || {});
    const aoa = [
      ['VERTEX BUSINESS MANAGER'],
      [sheetName],
      [''],
      ['Фирмени данни'],
      ...buildCompanyInfoRows(),
      [''],
      keys,
      ...dataRows.map((row) => keys.map((key) => row[key]))
    ];

    const ws = XLSX.utils.aoa_to_sheet(aoa);
    ws['!cols'] = keys.map((key) => ({
      wch: Math.max(16, key.length + 4, ...dataRows.map((row) => String(row[key] ?? '').length + 2))
    }));

    styleWorksheet(ws, Math.max(1, keys.length));

    const wb = XLSX.utils.book_new();
    wb.Props = {
      Title: sheetName,
      Subject: 'Vertex Business Manager export',
      Author: company?.name || 'Vertex Automations Ltd.',
      CreatedDate: new Date()
    };

    XLSX.utils.book_append_sheet(wb, ws, sheetName.slice(0, 31));
    XLSX.writeFile(wb, filename);
  }

  function exportInvoices() {
    exportXlsx(
      documents.map((doc) => ({
        Тип: documentLabel(doc.document_type),
        Номер: doc.number || '',
        Дата: doc.issue_date,
        Клиент: doc.clients?.name || '',
        Статус: statusLabel(doc.status),
        Нетно: Number(doc.net_total || 0),
        ДДС: Number(doc.vat_total || 0),
        Общо: Number(doc.grand_total || 0),
        Платено: Number(doc.paid_total || 0),
        Остатък: Number(doc.grand_total || 0) - Number(doc.paid_total || 0)
      })),
      'Фактури',
      'vertex-invoices.xlsx'
    );
  }

  function exportClients() {
    exportXlsx(
      clients.map((client) => ({
        Име: client.name,
        ЕИК: client.eik || '',
        ДДС_номер: client.vat_number || '',
        МОЛ: client.accountable_person || '',
        Адрес: client.address || '',
        Имейл: client.email || '',
        Телефон: client.phone || ''
      })),
      'Клиенти',
      'vertex-clients.xlsx'
    );
  }

  function exportProducts() {
    exportXlsx(
      products.map((product) => ({
        Име: product.name,
        SKU: product.sku || '',
        Тип: product.type,
        Мярка: product.measure,
        Доставна_цена: Number(product.purchase_price || 0),
        Продажна_цена: Number(product.sale_price || 0),
        ДДС: Number(product.vat_rate || 0),
        Наличност: Number(product.quantity || 0),
        Минимална_наличност: Number(product.min_quantity || 0)
      })),
      'Артикули',
      'vertex-products.xlsx'
    );
  }

  function exportPayments() {
    exportXlsx(
      payments.map((payment) => ({
        Дата: payment.paid_at,
        Метод: payment.method,
        Сума: Number(payment.amount || 0),
        Референция: payment.reference || '',
        Документ_ID: payment.document_id
      })),
      'Плащания',
      'vertex-payments.xlsx'
    );
  }

  function exportInventory() {
    exportXlsx(
      inventoryMovements.map((movement) => ({
        Дата: new Date(movement.created_at).toLocaleDateString('bg-BG'),
        Продукт: movement.products?.name || '',
        SKU: movement.products?.sku || '',
        Тип: movement.movement_type,
        Количество: Number(movement.quantity || 0),
        Причина: movement.reason || ''
      })),
      'Склад',
      'vertex-inventory.xlsx'
    );
  }

  function exportReportWorkbook() {
    exportXlsx(
      [
        { Показател: 'Оборот', Стойност: reportTurnover },
        { Показател: 'Платено', Стойност: reportPaid },
        { Показател: 'Вземания', Стойност: reportTurnover - reportPaid },
        { Показател: 'Период от', Стойност: reportRange.from || 'Всички' },
        { Показател: 'Период до', Стойност: reportRange.to || 'Всички' }
      ],
      'Обобщен отчет',
      'vertex-reports.xlsx'
    );
  }

  if (!session) {
    return (
      <div className="auth-page">
        <div className="auth-card">
          <div className="brand auth-brand">
            <div className="brand-mark">V</div>
            <div>
              <h1>Vertex</h1>
              <p>Business Manager</p>
            </div>
          </div>

          <h2>{authMode === 'login' ? 'Вход' : 'Регистрация'}</h2>
          <p className="muted">Phase 1.7: login, фирми и роли. Най-сетне не всички живеят в една демо база, каква цивилизация.</p>

          <form onSubmit={authMode === 'login' ? signIn : signUp}>
            {authMode === 'signup' && (
              <>
                <label>
                  Име на фирма
                  <input value={authForm.company_name} onChange={(event) => setAuthForm({ ...authForm, company_name: event.target.value })} />
                </label>
                <label>
                  Име / МОЛ
                  <input value={authForm.full_name} onChange={(event) => setAuthForm({ ...authForm, full_name: event.target.value })} />
                </label>
              </>
            )}

            <label>
              Имейл
              <input type="email" value={authForm.email} onChange={(event) => setAuthForm({ ...authForm, email: event.target.value })} />
            </label>
            <label>
              Парола
              <input type="password" value={authForm.password} onChange={(event) => setAuthForm({ ...authForm, password: event.target.value })} />
            </label>
            <button className="primary">{authMode === 'login' ? 'Влез' : 'Създай акаунт'}</button>
          </form>

          <button className="link-btn" onClick={() => setAuthMode(authMode === 'login' ? 'signup' : 'login')}>
            {authMode === 'login' ? 'Нямаш акаунт? Регистрация' : 'Имаш акаунт? Вход'}
          </button>
        </div>
      </div>
    );
  }

  if (loading) {
    return (
      <div className="app-shell">
        <div className="empty-state-card">
          <h1>Зареждаме...</h1>
          <p>React и Supabase броят овце. Уж цифрови, пак се бавят.</p>
        </div>
      </div>
    );
  }

  return (
    <div className="app-shell">
      <aside className="sidebar">
        <div className="brand">
          <div className="brand-mark">V</div>
          <div>
            <h1>Vertex</h1>
            <p>Business Manager</p>
          </div>
        </div>

        <nav>
          {can('documents:read') && <button className={active === 'documents' ? 'active' : ''} onClick={() => setActive('documents')}><FileText size={18} /> Документи</button>}
          {can('clients:read') && <button className={active === 'clients' ? 'active' : ''} onClick={() => setActive('clients')}><Users size={18} /> Контрагенти</button>}
          {can('products:read') && <button className={active === 'products' ? 'active' : ''} onClick={() => setActive('products')}><Package size={18} /> Артикули</button>}
          {can('inventory:read') && <button className={active === 'inventory' ? 'active' : ''} onClick={() => setActive('inventory')}><Warehouse size={18} /> Склад</button>}
          {can('payments:read') && <button className={active === 'payments' ? 'active' : ''} onClick={() => setActive('payments')}><WalletCards size={18} /> Плащания</button>}
          {can('reports:read') && <button className={active === 'reports' ? 'active' : ''} onClick={() => setActive('reports')}><BarChart3 size={18} /> Отчети</button>}
          {can('settings:read') && <button className={active === 'settings' ? 'active' : ''} onClick={() => setActive('settings')}><Settings size={18} /> Настройки</button>}
          {can('users:read') && <button className={active === 'users' ? 'active' : ''} onClick={() => setActive('users')}><Users size={18} /> Потребители</button>}
        </nav>

        <div className="sidebar-note">
          <strong>Phase 1.7</strong>
          <span>Отчети export, права и фактура polish.</span>
        </div>
      </aside>

      <main>
        <header className="topbar">
          <div>
            <p className="eyebrow">Счетоводен модул</p>
            <h2>{({
              documents: 'Документи и фактуриране',
              clients: 'Контрагенти',
              products: 'Артикули и услуги',
              inventory: 'Складови движения',
              payments: 'Плащания',
              reports: 'Отчети',
              settings: 'Настройки',
              users: 'Потребители и роли'
            })[active]}</h2>
          </div>
          <div className="top-actions">
            <div className="status-pill">{company?.name || 'Demo company'} · {profile?.role || 'owner'}</div>
            <button className="logout-btn" onClick={signOut}>Изход</button>
          </div>
        </header>

        {active === 'documents' && (
          <section className="grid two">
            <form className="card" onSubmit={createDocument}>
              <div className="section-title">
                <h3>{editingDocumentId ? 'Корекция на чернова' : 'Нов документ'}</h3>
                <p>{editingDocumentId ? 'Редактираш съществуваща чернова. Най-сетне, цивилизация.' : 'Избираш клиент, артикули и после издаваш.'}</p>
              </div>

              <div className="form-grid">
                <label>
                  Тип
                  <select value={documentForm.document_type} onChange={(event) => setDocumentForm({ ...documentForm, document_type: event.target.value })}>
                    <option value="proforma">Проформа</option>
                    <option value="invoice">Фактура</option>
                    <option value="credit_note">Кредитно известие</option>
                  </select>
                </label>
                <label>
                  Дата
                  <input type="date" value={documentForm.issue_date} onChange={(event) => setDocumentForm({ ...documentForm, issue_date: event.target.value })} />
                </label>
                <label>
                  Клиент
                  <select value={documentForm.client_id} onChange={(event) => setDocumentForm({ ...documentForm, client_id: event.target.value })}>
                    <option value="">Избери клиент</option>
                    {clients.map((client) => <option key={client.id} value={client.id}>{client.name}</option>)}
                  </select>
                </label>
                <label>
                  Данъчно събитие
                  <input type="date" value={documentForm.tax_event_date} onChange={(event) => setDocumentForm({ ...documentForm, tax_event_date: event.target.value })} />
                </label>
                <label>
                  Падеж
                  <input type="date" value={documentForm.due_date} onChange={(event) => setDocumentForm({ ...documentForm, due_date: event.target.value })} />
                </label>
              </div>

              <label>
                Описание
                <input value={documentForm.description} onChange={(event) => setDocumentForm({ ...documentForm, description: event.target.value })} />
              </label>

              <div className="items">
                <div className="items-head">
                  <strong>Редове</strong>
                  <button type="button" className="ghost add-btn" onClick={addItem} title="Добави нов ред">
                    <Plus size={16} />
                    <span>Добави ред</span>
                  </button>
                </div>

                <div className="item-row item-head">
                  <span>Артикул</span>
                  <span>Описание</span>
                  <span>Мярка</span>
                  <span>Кол.</span>
                  <span>Цена</span>
                  <span>ДДС</span>
                  <span></span>
                </div>

                {documentForm.items.map((item, index) => (
                  <div className="item-row" key={`item-${index}`}>
                    <select value={item.product_id || ''} onChange={(event) => selectProduct(index, event.target.value)}>
                      <option value="">Свободен ред</option>
                      {products.map((product) => <option key={product.id} value={product.id}>{product.name}</option>)}
                    </select>
                    <input value={item.name || ''} onChange={(event) => updateItemName(index, event.target.value)} placeholder="Описание на ред" />
                    <input value={item.measure} onChange={(event) => updateItem(index, 'measure', event.target.value)} />
                    <input type="number" step="0.001" value={item.quantity} onChange={(event) => updateItem(index, 'quantity', event.target.value)} />
                    <input type="number" step="0.01" value={item.unit_price} onChange={(event) => updateItem(index, 'unit_price', event.target.value)} />
                    <input type="number" step="0.01" value={item.vat_rate} onChange={(event) => updateItem(index, 'vat_rate', event.target.value)} />
                    <button type="button" className="icon-btn" onClick={() => removeItem(index)} title="Изтрий ред">
                      <Trash2 size={16} />
                    </button>
                  </div>
                ))}
              </div>

              <div className="totals">
                <span>Нетно:<strong>{money(totals.net)} €</strong></span>
                <span>ДДС:<strong>{money(totals.vat)} €</strong></span>
                <span>Общо:<strong>{money(totals.total)} €</strong></span>
              </div>

              <div className="doc-actions">
                <button className="primary">{editingDocumentId ? 'Запази корекциите' : 'Запази чернова'}</button>
                {editingDocumentId && (
                  <button type="button" className="small danger" onClick={resetDocumentForm}>
                    Откажи корекция
                  </button>
                )}
              </div>
            </form>

            <div className="card">
              <div className="section-title">
                <h3>Документи</h3>
                <p>Чернова → издадена → платена / анулирана.</p>
                <button className="export-btn" onClick={exportInvoices}>Експорт фактури XLSX</button>
              </div>

              <div className="doc-list">
                {documents.map((doc) => (
                  <article className="doc-card" key={doc.id}>
                    <div className="doc-main">
                      <div>
                        <strong>{documentLabel(doc.document_type)} {doc.number ? `№ ${doc.number}` : 'без номер'}</strong>
                        <span>{doc.clients?.name || '—'} · {doc.issue_date}</span>
                      </div>
                      <b className={`badge ${doc.status}`}>{statusLabel(doc.status)}</b>
                    </div>
                    <div className="doc-money">
                      <span>Общо:<strong>{money(doc.grand_total)} €</strong></span>
                      <span>Платено:<strong>{money(doc.paid_total)} €</strong></span>
                      <span>Остатък:<strong>{money(Number(doc.grand_total || 0) - Number(doc.paid_total || 0))} €</strong></span>
                    </div>
                    <div className="doc-actions">
                      {doc.status === 'draft' && (
                        <>
                          {can('documents:issue') && <button className="small success" onClick={() => issueDocument(doc)}><CheckCircle2 size={15} /> Издай</button>}
                          <button className="small" onClick={() => editDraft(doc)}><FileText size={15} /> Коригирай</button>
                          <button className="small danger" onClick={() => deleteDraft(doc)}><Trash2 size={15} /> Изтрий</button>
                        </>
                      )}
                      {doc.status !== 'draft' && <button className="small" onClick={() => { setSelectedDoc(doc); setPrintMode('preview'); }}><FileText size={15} /> Преглед</button>}
                      {doc.status !== 'draft' && <button className="small" onClick={() => openPrint(doc, 'original')}><Printer size={15} /> Оригинал</button>}
                      {doc.status !== 'draft' && <button className="small" onClick={() => openPrint(doc, 'copy')}><ReceiptText size={15} /> Копие</button>}
                      {doc.status !== 'canceled' && doc.status !== 'draft' && can('documents:cancel') && <button className="small danger" onClick={() => cancelDocument(doc)}><XCircle size={15} /> Анулирай</button>}
                    </div>
                  </article>
                ))}
              </div>
            </div>
          </section>
        )}

        {active === 'clients' && (
          <section className="grid two">
            <form className="card" onSubmit={createClient}>
              <div className="section-title">
                <h3>Нов контрагент</h3>
                <p>Клиент или доставчик, както му е писано в търговския живот.</p>
              </div>

              <div className="form-grid">
                {['name', 'eik', 'vat_number', 'accountable_person', 'email', 'phone'].map((key) => (
                  <label key={key}>
                    {({ name: 'Име', eik: 'ЕИК', vat_number: 'ДДС номер', accountable_person: 'МОЛ', email: 'Имейл', phone: 'Телефон' })[key]}
                    <input value={clientForm[key]} onChange={(event) => setClientForm({ ...clientForm, [key]: event.target.value })} />
                  </label>
                ))}
              </div>
              <label>
                Адрес
                <input value={clientForm.address} onChange={(event) => setClientForm({ ...clientForm, address: event.target.value })} />
              </label>
              <button className="primary">Добави контрагент</button>
            </form>

            <div className="card">
              <div className="section-title">
                <h3>Списък</h3>
                <button className="export-btn" onClick={exportClients}>Експорт клиенти XLSX</button>
              </div>
              <div className="table clients-table">
                <div className="table-row head">
                  <span>Име</span>
                  <span>ЕИК</span>
                  <span>ДДС</span>
                  <span>Контакт</span>
                  <span></span>
                </div>
                {clients.map((client) => (
                  <div className="table-row" key={client.id}>
                    <span>{client.name}</span>
                    <span>{client.eik}</span>
                    <span>{client.vat_number}</span>
                    <span>{client.email || client.phone}</span>
                    <span>
                      {can('clients:delete') && (
                        <button type="button" className="icon-btn danger" onClick={() => deleteClient(client)} title="Изтрий контрагент">
                          <Trash2 size={16} />
                        </button>
                      )}
                    </span>
                  </div>
                ))}
              </div>
            </div>
          </section>
        )}

        {active === 'products' && (
          <section className="grid two">
            <form className="card" onSubmit={createProduct}>
              <div className="section-title"><h3>Нов артикул / услуга</h3></div>
              <div className="form-grid">
                <label>
                  Тип
                  <select value={productForm.type} onChange={(event) => setProductForm({ ...productForm, type: event.target.value })}>
                    <option value="product">Продукт</option>
                    <option value="service">Услуга</option>
                  </select>
                </label>
                <label>Име<input value={productForm.name} onChange={(event) => setProductForm({ ...productForm, name: event.target.value })} /></label>
                <label>SKU<input value={productForm.sku} onChange={(event) => setProductForm({ ...productForm, sku: event.target.value })} /></label>
                <label>Мярка<input value={productForm.measure} onChange={(event) => setProductForm({ ...productForm, measure: event.target.value })} /></label>
                <label>Продажна цена<input type="number" step="0.01" value={productForm.sale_price} onChange={(event) => setProductForm({ ...productForm, sale_price: event.target.value })} /></label>
                <label>ДДС %<input type="number" step="0.01" value={productForm.vat_rate} onChange={(event) => setProductForm({ ...productForm, vat_rate: event.target.value })} /></label>
                <label>Наличност<input type="number" step="0.001" value={productForm.quantity} onChange={(event) => setProductForm({ ...productForm, quantity: event.target.value })} /></label>
                <label>Мин. наличност<input type="number" step="0.001" value={productForm.min_quantity} onChange={(event) => setProductForm({ ...productForm, min_quantity: event.target.value })} /></label>
              </div>
              <button className="primary">Добави артикул</button>
            </form>

            <div className="card">
              <div className="section-title">
                <h3>Списък</h3>
                <button className="export-btn" onClick={exportProducts}>Експорт артикули XLSX</button>
              </div>
              <div className="table">
                <div className="table-row head"><span>Име</span><span>SKU</span><span>Наличност</span><span>Цена</span></div>
                {products.map((product) => (
                  <div className="table-row" key={product.id}>
                    <span>{product.name} {product.type === 'product' && Number(product.quantity) <= Number(product.min_quantity) ? <b className="stock-low">Ниска</b> : null}</span>
                    <span>{product.sku}</span>
                    <span>{product.type === 'product' ? `${money(product.quantity)} ${product.measure}` : 'услуга'}</span>
                    <span>{money(product.sale_price)} €</span>
                  </div>
                ))}
              </div>
            </div>
          </section>
        )}

        {active === 'inventory' && (
          <section className="grid two">
            <form className="card" onSubmit={adjustInventory}>
              <div className="section-title">
                <h3>Складова операция</h3>
                <p>Вход, изход или корекция. Да, вече складът има памет, не просто надежди.</p>
              </div>
              <label>
                Продукт
                <select value={inventoryForm.product_id} onChange={(event) => setInventoryForm({ ...inventoryForm, product_id: event.target.value })}>
                  <option value="">Избери продукт</option>
                  {products.filter((product) => product.type === 'product').map((product) => (
                    <option key={product.id} value={product.id}>{product.name} · наличност {money(product.quantity)} {product.measure}</option>
                  ))}
                </select>
              </label>
              <div className="form-grid">
                <label>
                  Тип
                  <select value={inventoryForm.movement_type} onChange={(event) => setInventoryForm({ ...inventoryForm, movement_type: event.target.value })}>
                    <option value="in">Вход</option>
                    <option value="out">Изход</option>
                    <option value="correction">Корекция</option>
                  </select>
                </label>
                <label>Количество<input type="number" step="0.001" value={inventoryForm.quantity} onChange={(event) => setInventoryForm({ ...inventoryForm, quantity: event.target.value })} /></label>
              </div>
              <label>Причина<input value={inventoryForm.reason} onChange={(event) => setInventoryForm({ ...inventoryForm, reason: event.target.value })} placeholder="Доставка, корекция, брак..." /></label>
              <button className="primary">Запиши движение</button>
            </form>

            <div className="card">
              <div className="section-title">
                <h3>Последни движения</h3>
                <p>Автоматичните движения от фактури също се появяват тук.</p>
                <button className="export-btn" onClick={exportInventory}>Експорт склад XLSX</button>
              </div>
              <div className="table">
                <div className="table-row head"><span>Дата</span><span>Продукт</span><span>Тип</span><span>Кол.</span></div>
                {inventoryMovements.map((movement) => (
                  <div className="table-row" key={movement.id}>
                    <span>{new Date(movement.created_at).toLocaleDateString('bg-BG')}</span>
                    <span>{movement.products?.name || '—'}</span>
                    <span>{movement.movement_type}</span>
                    <span>{money(movement.quantity)}</span>
                  </div>
                ))}
              </div>
            </div>
          </section>
        )}

        {active === 'payments' && (
          <section className="grid two">
            <form className="card" onSubmit={addPayment}>
              <div className="section-title"><h3>Добави плащане</h3></div>
              <label>
                Документ
                <select value={paymentForm.document_id} onChange={(event) => setPaymentForm({ ...paymentForm, document_id: event.target.value })}>
                  <option value="">Избери документ</option>
                  {documents.filter((doc) => doc.status !== 'draft' && doc.status !== 'canceled').map((doc) => (
                    <option key={doc.id} value={doc.id}>{documentLabel(doc.document_type)} № {doc.number} · {doc.clients?.name} · {money(doc.grand_total)} €</option>
                  ))}
                </select>
              </label>
              <div className="form-grid">
                <label>
                  Метод
                  <select value={paymentForm.method} onChange={(event) => setPaymentForm({ ...paymentForm, method: event.target.value })}>
                    <option value="bank">Банка</option>
                    <option value="cash">В брой</option>
                    <option value="card">Карта</option>
                  </select>
                </label>
                <label>Сума<input type="number" step="0.01" value={paymentForm.amount} onChange={(event) => setPaymentForm({ ...paymentForm, amount: event.target.value })} /></label>
              </div>
              <label>Дата<input type="date" value={paymentForm.paid_at} onChange={(event) => setPaymentForm({ ...paymentForm, paid_at: event.target.value })} /></label>
              <label>Референция<input value={paymentForm.reference} onChange={(event) => setPaymentForm({ ...paymentForm, reference: event.target.value })} /></label>
              <button className="primary">Запиши плащане</button>
            </form>

            <div className="card">
              <div className="section-title">
                <h3>Плащания</h3>
                <button className="export-btn" onClick={exportPayments}>Експорт плащания XLSX</button>
              </div>
              <div className="table">
                <div className="table-row head"><span>Дата</span><span>Метод</span><span>Сума</span><span>Реф.</span></div>
                {payments.map((payment) => (
                  <div className="table-row" key={payment.id}>
                    <span>{payment.paid_at}</span>
                    <span>{payment.method}</span>
                    <span>{money(payment.amount)} €</span>
                    <span>{payment.reference || '—'}</span>
                  </div>
                ))}
              </div>
            </div>
          </section>
        )}

        {active === 'reports' && (
          <section className="reports-layout">
            <div className="card">
              <div className="section-title">
                <h3>Филтър по период</h3>
                <p>Отчетите вече не гледат просто в тавана, а в конкретни дати.</p>
                <button className="export-btn" type="button" onClick={exportReportWorkbook}>Експорт отчет XLSX</button>
              </div>
              <div className="form-grid">
                <label>От дата<input type="date" value={reportRange.from} onChange={(event) => setReportRange({ ...reportRange, from: event.target.value })} /></label>
                <label>До дата<input type="date" value={reportRange.to} onChange={(event) => setReportRange({ ...reportRange, to: event.target.value })} /></label>
              </div>
            </div>

            <div className="kpi-grid">
              <div className="kpi"><span>Оборот за периода</span><strong>{money(reportTurnover)} €</strong></div>
              <div className="kpi"><span>Платено</span><strong>{money(reportPaid)} €</strong></div>
              <div className="kpi"><span>Вземания</span><strong>{money(reportTurnover - reportPaid)} €</strong></div>
            </div>

            <div className="grid two">
              <div className="card">
                <div className="section-title"><h3>Топ клиенти</h3><p>Кой носи пари, а не само имейли.</p></div>
                <div className="table">
                  <div className="table-row head"><span>Клиент</span><span>Док.</span><span>Оборот</span><span></span></div>
                  {topClients.map((row) => <div className="table-row" key={row.client}><span>{row.client}</span><span>{row.count}</span><span>{money(row.total)} €</span><span></span></div>)}
                </div>
              </div>

              <div className="card">
                <div className="section-title"><h3>Продажби по артикули</h3><p>Най-полезният gossip в бизнеса.</p></div>
                <div className="table">
                  <div className="table-row head"><span>Артикул</span><span>Кол.</span><span>Оборот</span><span></span></div>
                  {productSales.map((row) => <div className="table-row" key={row.product}><span>{row.product}</span><span>{money(row.quantity)}</span><span>{money(row.total)} €</span><span></span></div>)}
                </div>
              </div>
            </div>

            <div className="card">
              <div className="section-title"><h3>Просрочени документи</h3><p>Любимата секция на всички, които чакат да им платят. Тоест всички.</p></div>
              <div className="table">
                <div className="table-row head"><span>Документ</span><span>Клиент</span><span>Падеж</span><span>Остатък</span></div>
                {overdueDocs.map((doc) => (
                  <div className="table-row overdue" key={doc.id}>
                    <span>{documentLabel(doc.document_type)} № {doc.number}</span>
                    <span>{doc.clients?.name}</span>
                    <span>{doc.due_date}</span>
                    <span>{money(Number(doc.grand_total || 0) - Number(doc.paid_total || 0))} €</span>
                  </div>
                ))}
              </div>
            </div>
          </section>
        )}

        {active === 'users' && (
          <section className="card">
            <div className="section-title">
              <h3>Потребители и роли</h3>
              <p>Phase 1.7 показва ролите. Поканите ще ги направим в следващата итерация, за да не се правим, че email магията е безплатна.</p>
            </div>
            <div className="role-grid">
              <div className="role-card"><strong>owner</strong><span>Пълен достъп, настройки, документи.</span></div>
              <div className="role-card"><strong>admin</strong><span>Оперативно управление.</span></div>
              <div className="role-card"><strong>accountant</strong><span>Документи, плащания, отчети.</span></div>
              <div className="role-card"><strong>employee</strong><span>Ограничени операции.</span></div>
              <div className="role-card"><strong>viewer</strong><span>Само преглед.</span></div>
            </div>
            <div className="table">
              <div className="table-row head"><span>Имейл</span><span>Име</span><span>Роля</span><span>Създаден</span></div>
              {team.map((user) => (
                <div className="table-row" key={user.id}>
                  <span>{user.email || '—'}</span>
                  <span>{user.full_name || '—'}</span>
                  <span>{user.role}</span>
                  <span>{new Date(user.created_at).toLocaleDateString('bg-BG')}</span>
                </div>
              ))}
            </div>
          </section>
        )}

        {active === 'settings' && company && (
          <form className="card settings-card" onSubmit={saveCompany}>
            <div className="section-title">
              <h3>Фирмени настройки</h3>
              <p>Тези данни влизат във фактурата. Най-сетне спираме hardcoded магиите.</p>
            </div>
            <div className="form-grid">
              {['name', 'eik', 'vat_number', 'accountable_person', 'email', 'phone', 'iban', 'bank_name'].map((key) => (
                <label key={key}>
                  {({ name: 'Име на фирма', eik: 'ЕИК', vat_number: 'ДДС номер', accountable_person: 'МОЛ', email: 'Имейл', phone: 'Телефон', iban: 'IBAN', bank_name: 'Банка' })[key]}
                  <input value={company[key] || ''} onChange={(event) => setCompany({ ...company, [key]: event.target.value })} />
                </label>
              ))}
            </div>
            <label>Адрес<input value={company.address || ''} onChange={(event) => setCompany({ ...company, address: event.target.value })} /></label>
            <label>Лого URL<input value={company.logo_url || ''} onChange={(event) => setCompany({ ...company, logo_url: event.target.value })} /></label>
            <button className="primary">Запази настройки</button>
          </form>
        )}
      </main>

      {selectedDoc && (
        <div className="print-sheet preview-visible">
          {printMode === 'preview' && (
            <div className="invoice-actions no-print">
              <button type="button" className="danger" onClick={() => setSelectedDoc(null)}>Затвори</button>
              <button type="button" onClick={() => openPrint(selectedDoc, 'original')}>Печат оригинал</button>
              <button type="button" onClick={() => openPrint(selectedDoc, 'copy')}>Печат копие</button>
            </div>
          )}

          <div className="print-watermark">{printBadgeLabel(printMode, selectedDoc.document_type)}</div>

          <section className="invoice-document">
            <header className="invoice-header-pro">
              <div className="invoice-logo-box"><img src={invoiceLogo} alt="Vertex logo" /></div>
              <div className="invoice-title-pro">
                <span>{printBadgeLabel(printMode, selectedDoc.document_type)}</span>
                <h1>{documentShortLabel(selectedDoc.document_type)}</h1>
                <p>№ {selectedDoc.number || 'без номер'}</p>
              </div>
            </header>

            <div className="invoice-meta-pro">
              <div><small>Дата на издаване</small><strong>{selectedDoc.issue_date}</strong></div>
              <div><small>Данъчно събитие</small><strong>{selectedDoc.tax_event_date || selectedDoc.issue_date}</strong></div>
              <div><small>Падеж</small><strong>{selectedDoc.due_date || '—'}</strong></div>
              <div><small>Статус</small><strong>{statusLabel(selectedDoc.status)}</strong></div>
            </div>

            <div className="invoice-parties-pro">
              <div>
                <h3>Доставчик</h3>
                <p><strong>{company?.name || '—'}</strong></p>
                <p>ЕИК: {company?.eik || '—'}</p>
                <p>ДДС №: {company?.vat_number || '—'}</p>
                <p>МОЛ: {company?.accountable_person || '—'}</p>
                <p>Адрес: {company?.address || '—'}</p>
                <p>IBAN: {company?.iban || '—'}</p>
                <p>Банка: {company?.bank_name || '—'}</p>
              </div>
              <div>
                <h3>Получател</h3>
                <p><strong>{selectedDoc.clients?.name || '—'}</strong></p>
                <p>ЕИК: {selectedDoc.clients?.eik || '—'}</p>
                <p>ДДС №: {selectedDoc.clients?.vat_number || '—'}</p>
                <p>МОЛ: {selectedDoc.clients?.accountable_person || '—'}</p>
                <p>Адрес: {selectedDoc.clients?.address || '—'}</p>
              </div>
            </div>

            <table className="invoice-table-pro">
              <thead>
                <tr>
                  <th>№</th>
                  <th>Наименование</th>
                  <th>Мярка</th>
                  <th>Кол.</th>
                  <th>Ед. цена</th>
                  <th>ДДС</th>
                  <th>Сума</th>
                </tr>
              </thead>
              <tbody>
                {(documentItems[selectedDoc.id] || []).map((item, index) => (
                  <tr key={item.id || index}>
                    <td>{index + 1}</td>
                    <td>{item.name}</td>
                    <td>{item.measure}</td>
                    <td>{money(item.quantity)}</td>
                    <td>{money(item.unit_price)}</td>
                    <td>{money(item.vat_total)}</td>
                    <td>{money(item.grand_total)}</td>
                  </tr>
                ))}
              </tbody>
            </table>

            <div className="invoice-bottom-pro">
              <div className="invoice-note-pro">
                <strong>Основание / описание</strong>
                <span>{selectedDoc.description || '—'}</span>
              </div>
              <div className="invoice-totals-pro">
                <p><span>Данъчна основа</span><strong>{money(selectedDoc.net_total)} €</strong></p>
                <p><span>ДДС</span><strong>{money(selectedDoc.vat_total)} €</strong></p>
                <p className="grand"><span>Общо</span><strong>{money(selectedDoc.grand_total)} €</strong></p>
              </div>
            </div>

            <div className="invoice-signatures-pro">
              <span>Съставил: __________________</span>
              <span>Получил: __________________</span>
            </div>

            <footer className="invoice-footer-pro">
              <strong>{company?.name || ''}</strong>
              <span>{company?.address || ''}</span>
              <span>ЕИК: {company?.eik || '—'} · ДДС №: {company?.vat_number || '—'}</span>
              <span>{company?.email || ''}{company?.phone ? ` · ${company.phone}` : ''}</span>
            </footer>
          </section>
        </div>
      )}
    </div>
  );
}

createRoot(document.getElementById('root')).render(<App />);
