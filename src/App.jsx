import React, { useState, useMemo, useEffect } from 'react';
import * as XLSX from 'xlsx';
import {
  ShoppingCart,
  Search,
  X,
  Plus,
  Minus,
  Trash2,
  ShieldCheck,
  Truck,
  Phone,
  MapPin,
  Instagram,
  CheckCircle2,
  SlidersHorizontal,
  Database,
  PackagePlus,
  LogOut,
  Pencil,
  ClipboardList,
  RefreshCw,
  ArchiveRestore,
  Upload,
  MessageCircle,
  Download,
  Share2,
} from 'lucide-react';
import { supabase, isSupabaseConfigured } from './supabaseClient';
import { uploadProductImage } from './uploadProductImage';

const INITIAL_PRODUCTS = [
  {
    id: '1',
    name: 'LS2 Tiger H2O Kışlık Eldiven',
    brand: 'LS2',
    category: 'Eldiven',
    price: 1990,
    description: 'Su geçirmez membran, rüzgar kesici yapı ve eklem korumalarıyla kış sürüşleri için ideal.',
    variants: [
      { id: 'v1', color: 'Siyah', size: 'M', stock: 4, sku: 'LS2-TGR-BLK-M' },
      { id: 'v2', color: 'Siyah', size: 'L', stock: 6, sku: 'LS2-TGR-BLK-L' },
      { id: 'v3', color: 'Kırmızı-Siyah', size: 'XL', stock: 2, sku: 'LS2-TGR-RED-XL' },
    ],
  },
  {
    id: '2',
    name: 'LS2 Breeze Yazlık Fileli Mont',
    brand: 'LS2',
    category: 'Mont',
    price: 4500,
    description: 'Yüksek hava akışı sağlayan fileli kumaş, omuz ve dirsek korumalı yazlık motosiklet montu.',
    variants: [
      { id: 'v4', color: 'Siyah', size: 'L', stock: 3, sku: 'LS2-BRZ-BLK-L' },
      { id: 'v5', color: 'Gri-Siyah', size: 'XL', stock: 0, sku: 'LS2-BRZ-GRY-XL' },
    ],
  },
  {
    id: '3',
    name: 'Shoei NXR2 Kapalı Kask',
    brand: 'Shoei',
    category: 'Kask',
    price: 22500,
    description: 'Kompakt aerodinamik tasarım, pinlock uyumlu vizör ve üst düzey güvenlik sertifikası.',
    variants: [
      { id: 'v6', color: 'Mat Siyah', size: 'M', stock: 2, sku: 'SHOEI-NXR2-BLK-M' },
      { id: 'v7', color: 'Parlak Beyaz', size: 'L', stock: 1, sku: 'SHOEI-NXR2-WHT-L' },
    ],
  },
];

const CATEGORIES = ['Tümü', 'Kask', 'Mont', 'Eldiven', 'Yağ & Bakım', 'Yedek Parça', 'Aksesuar'];
const FEATURED_BRANDS = ['CFMOTO', 'Mondial', 'TVS', 'LS2', 'Shoei', "Rev'it", 'Motul', 'Givi', 'Knmaster'];
const ACCESSORY_SUBCATEGORIES = ['Tümü', 'Telefon Tutucu', 'İnterkom'];
const STOCK_FILTERS = [
  { id: 'all', label: 'Tüm Stok' },
  { id: 'in_stock', label: 'Stokta Var' },
  { id: 'critical', label: 'Kritik Stok (Son 3)' },
];
const SORT_OPTIONS = [
  { id: 'default', label: 'Sıralama: Varsayılan' },
  { id: 'stock_first', label: 'Stokta Olanlar Önde' },
  { id: 'price_asc', label: 'Fiyat: Düşükten Yükseğe' },
  { id: 'price_desc', label: 'Fiyat: Yüksekten Düşüğe' },
];
const ORDER_STATUSES = ['Yeni', 'Hazırlanıyor', 'Kargolandı', 'İptal'];

const STORE_PHONE_DISPLAY = '0 (5XX) XXX XX XX';
const STORE_PHONE_WA = '905XXXXXXXXX';

const EMPTY_VARIANT = { color: 'Siyah', size: 'L', stock: '5', sku: '' };

const COLOR_SWATCH_MAP = {
  siyah: '#0f172a',
  'mat siyah': '#1e293b',
  beyaz: '#f8fafc',
  'parlak beyaz': '#ffffff',
  gri: '#64748b',
  'gri-siyah': '#475569',
  kırmızı: '#dc2626',
  'kırmızı-siyah': '#991b1b',
  mavi: '#1d4ed8',
  lacivert: '#1e3a8a',
  yeşil: '#15803d',
  sarı: '#eab308',
  turuncu: '#ea580c',
};

function getColorSwatch(colorName) {
  const key = String(colorName || '').trim().toLowerCase();
  return COLOR_SWATCH_MAP[key] || '#334155';
}

function normalizeProducts(rows) {
  return rows.map((p) => ({
    id: p.id,
    name: p.name,
    brand: p.brand,
    category: p.category,
    description: p.description || '',
    price: Number(p.price),
    image_url: p.image_url || null,
    variants: (p.product_variants || []).map((v) => ({
      id: v.id,
      color: v.color || 'Standart',
      size: v.size || 'Standart',
      stock: Number(v.stock ?? 0),
      sku: v.sku || '',
    })),
  }));
}

async function parseImportRows(file) {
  const lowerName = file.name.toLowerCase();
  if (lowerName.endsWith('.xlsx') || lowerName.endsWith('.xls')) {
    const buffer = await file.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: 'array' });
    const targetSheet = workbook.SheetNames.includes('Urunler')
      ? 'Urunler'
      : workbook.SheetNames[0];
    const sheet = workbook.Sheets[targetSheet];
    const rawObjects = XLSX.utils.sheet_to_json(sheet, { defval: '' });
    return rawObjects.map((obj) => {
      const normalized = {};
      Object.entries(obj).forEach(([k, v]) => {
        normalized[String(k).trim().toLowerCase()] = v;
      });
      return normalized;
    });
  }

  const text = await file.text();
  const cleanText = text.replace(/^\uFEFF/, '').trim();
  if (!cleanText) return [];
  const lines = cleanText.split(/\r?\n/).filter((l) => l.trim());
  const delimiter = lines[0].includes(';') && !lines[0].includes(',') ? ';' : ',';

  const splitLine = (line) => {
    const out = [];
    let cur = '';
    let inQuotes = false;
    for (let i = 0; i < line.length; i += 1) {
      const ch = line[i];
      if (ch === '"') {
        inQuotes = !inQuotes;
      } else if (ch === delimiter && !inQuotes) {
        out.push(cur.trim());
        cur = '';
      } else {
        cur += ch;
      }
    }
    out.push(cur.trim());
    return out;
  };

  const headers = splitLine(lines[0]).map((h) => h.toLowerCase());
  return lines.slice(1).map((line) => {
    const cols = splitLine(line);
    const row = {};
    headers.forEach((h, idx) => {
      row[h] = cols[idx] ?? '';
    });
    return row;
  });
}

function downloadImportTemplate() {
  const rows = [
    {
      name: 'LS2 Rapid 2 Kask',
      brand: 'LS2',
      category: 'Kask',
      price: 4200,
      description: 'Şehir içi kapalı kask',
      color: 'Mat Siyah',
      size: 'M',
      stock: 2,
      sku: 'LS2-R2-BLK-M',
      image_url: '',
    },
    {
      name: 'LS2 Rapid 2 Kask',
      brand: 'LS2',
      category: 'Kask',
      price: 4200,
      description: 'Şehir içi kapalı kask',
      color: 'Mat Siyah',
      size: 'L',
      stock: 5,
      sku: 'LS2-R2-BLK-L',
      image_url: '',
    },
    {
      name: 'Knmaster TT-860 Telefon Tutucu',
      brand: 'Knmaster',
      category: 'Aksesuar',
      price: 1250,
      description: 'Gidon bağlantı telefon tutucu',
      color: 'Siyah',
      size: 'Standart',
      stock: 7,
      sku: 'KNM-TT860-STD',
      image_url: '',
    },
  ];
  const ws = XLSX.utils.json_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Urunler');
  XLSX.writeFile(wb, 'zafer-motor-urunler.xlsx');
}

export default function App() {
  const [products, setProducts] = useState(INITIAL_PRODUCTS);
  const [brokenImages, setBrokenImages] = useState({});
  const [dataSource, setDataSource] = useState('yerel');
  const [loadingProducts, setLoadingProducts] = useState(false);

  const [selectedCategory, setSelectedCategory] = useState('Tümü');
  const [selectedSubCategory, setSelectedSubCategory] = useState('Tümü');
  const [selectedBrand, setSelectedBrand] = useState('Tümü');
  const [stockFilter, setStockFilter] = useState('all');
  const [sortBy, setSortBy] = useState('default');
  const [searchQuery, setSearchQuery] = useState('');

  const [cart, setCart] = useState([]);
  const [isCartOpen, setIsCartOpen] = useState(false);

  const [activeProduct, setActiveProduct] = useState(null);
  const [selectedColor, setSelectedColor] = useState('');
  const [selectedSize, setSelectedSize] = useState('');
  const [copiedProductLink, setCopiedProductLink] = useState(false);
  const [updatingVariantStockId, setUpdatingVariantStockId] = useState(null);

  const [customerForm, setCustomerForm] = useState({ name: '', phone: '', address: '', note: '' });
  const [submittingOrder, setSubmittingOrder] = useState(false);
  const [orderError, setOrderError] = useState('');
  const [orderCompleted, setOrderCompleted] = useState(false);
  const [lastOrderSummary, setLastOrderSummary] = useState('');
  const [copiedSummary, setCopiedSummary] = useState(false);

  // Admin Ürün Ekleme / Düzenleme
  const [isAdminOpen, setIsAdminOpen] = useState(false);
  const [editingProductId, setEditingProductId] = useState(null);
  const [newProduct, setNewProduct] = useState({
    name: '',
    brand: 'LS2',
    category: 'Kask',
    price: '',
    description: '',
  });
  const [variantRows, setVariantRows] = useState([{ ...EMPTY_VARIANT }]);
  const [removedVariantIds, setRemovedVariantIds] = useState([]);
  const [adminMessage, setAdminMessage] = useState('');
  const [savingProduct, setSavingProduct] = useState(false);
  const [imageFile, setImageFile] = useState(null);
  const [imagePreview, setImagePreview] = useState('');

  // Excel / CSV Toplu Yükleme
  const [importingFile, setImportingFile] = useState(false);
  const [importReport, setImportReport] = useState('');
  const [upsertBySku, setUpsertBySku] = useState(true);
  const [importPreview, setImportPreview] = useState(null);

  // Arşiv
  const [isArchiveOpen, setIsArchiveOpen] = useState(false);
  const [archivedProducts, setArchivedProducts] = useState([]);
  const [loadingArchived, setLoadingArchived] = useState(false);
  const [archiveError, setArchiveError] = useState('');
  const [restoringProductId, setRestoringProductId] = useState(null);

  // Admin Siparişler
  const [isOrdersOpen, setIsOrdersOpen] = useState(false);
  const [orders, setOrders] = useState([]);
  const [loadingOrders, setLoadingOrders] = useState(false);
  const [ordersError, setOrdersError] = useState('');
  const [updatingOrderId, setUpdatingOrderId] = useState(null);
  const [orderSearch, setOrderSearch] = useState('');
  const [orderStatusFilter, setOrderStatusFilter] = useState('Tümü');

  // Müşteri Sipariş Takip (RPC)
  const [isTrackOpen, setIsTrackOpen] = useState(false);
  const [trackForm, setTrackForm] = useState({ orderId: '', phone: '' });
  const [trackResult, setTrackResult] = useState(null);
  const [trackError, setTrackError] = useState('');
  const [trackingOrder, setTrackingOrder] = useState(false);

  // Admin Auth
  const [session, setSession] = useState(null);
  const [isLoginOpen, setIsLoginOpen] = useState(false);
  const [loginForm, setLoginForm] = useState({ email: '', password: '' });
  const [loginError, setLoginError] = useState('');
  const [loggingIn, setLoggingIn] = useState(false);

  const handleTrackOrder = async (e) => {
    e.preventDefault();
    setTrackError('');
    setTrackResult(null);
    if (!trackForm.orderId.trim() || !trackForm.phone.trim()) {
      setTrackError('Sipariş numarası ve telefon numaranızı girin.');
      return;
    }
    if (!isSupabaseConfigured || !supabase) {
      setTrackError('Veritabanı bağlantısı kurulu değil.');
      return;
    }
    setTrackingOrder(true);
    try {
      const { data, error } = await supabase.rpc('get_order_status', {
        p_order_id: trackForm.orderId.trim(),
        p_phone: trackForm.phone.trim(),
      });
      if (error) throw error;
      if (!data) {
        setTrackError('Bu bilgilere ait sipariş bulunamadı.');
      } else {
        setTrackResult(data);
      }
    } catch {
      setTrackError('Geçerli bir sipariş numarası girdiğinizden emin olun.');
    } finally {
      setTrackingOrder(false);
    }
  };

  const fetchProducts = async () => {
    if (!isSupabaseConfigured || !supabase) {
      setDataSource('yerel');
      return;
    }
    setLoadingProducts(true);
    const { data, error } = await supabase
      .from('products')
      .select(`
        id, name, brand, category, description, price, image_url,
        product_variants ( id, color, size, stock, sku )
      `)
      .eq('is_active', true)
      .order('created_at', { ascending: false });

    if (!error && data && data.length > 0) {
      setProducts(normalizeProducts(data));
      setDataSource('supabase');
    } else {
      setDataSource('yerel');
    }
    setLoadingProducts(false);
  };

  const fetchArchivedProducts = async () => {
    if (!session || !isSupabaseConfigured || !supabase) return;
    setLoadingArchived(true);
    setArchiveError('');
    try {
      const { data, error } = await supabase
        .from('products')
        .select(`
          id, name, brand, category, description, price, image_url,
          product_variants ( id, color, size, stock, sku )
        `)
        .eq('is_active', false)
        .order('created_at', { ascending: false });
      if (error) throw error;
      setArchivedProducts(normalizeProducts(data || []));
    } catch (err) {
      setArchiveError(err.message || 'Arşivdeki ürünler yüklenemedi.');
    } finally {
      setLoadingArchived(false);
    }
  };

  const handleRestoreProduct = async (productId) => {
    if (!session || !isSupabaseConfigured || !supabase) return;
    setRestoringProductId(productId);
    setArchiveError('');
    try {
      const { error } = await supabase
        .from('products')
        .update({ is_active: true })
        .eq('id', productId);
      if (error) throw error;
      setArchivedProducts((prev) => prev.filter((p) => p.id !== productId));
      await fetchProducts();
    } catch (err) {
      setArchiveError(err.message || 'Ürün geri yüklenemedi.');
    } finally {
      setRestoringProductId(null);
    }
  };

  const fetchOrders = async () => {
    if (!session || !isSupabaseConfigured || !supabase) return;
    setLoadingOrders(true);
    setOrdersError('');
    try {
      const { data, error } = await supabase
        .from('orders')
        .select(`
          id,
          customer_name,
          customer_phone,
          customer_address,
          status,
          total_amount,
          created_at,
          order_items (
            id,
            quantity,
            unit_price,
            product_variants (
              color,
              size,
              products ( name, brand )
            )
          )
        `)
        .order('created_at', { ascending: false })
        .limit(50);

      if (error) throw error;
      setOrders(data || []);
    } catch (err) {
      setOrdersError(err.message || 'Siparişler yüklenemedi.');
    } finally {
      setLoadingOrders(false);
    }
  };

  useEffect(() => {
    fetchProducts();
  }, []);

  useEffect(() => {
    if (!isSupabaseConfigured || !supabase) return;
    supabase.auth.getSession().then(({ data }) => {
      setSession(data.session ?? null);
    });
    const {
      data: { subscription },
    } = supabase.auth.onAuthStateChange((_event, nextSession) => {
      setSession(nextSession);
    });
    return () => subscription.unsubscribe();
  }, []);

  useEffect(() => {
    const params = new URLSearchParams(window.location.search);
    const isAdminPath =
      window.location.pathname === '/admin' || params.get('admin') === '1';

    if (isAdminPath && !session) {
      setLoginError('');
      setIsLoginOpen(true);
    }
  }, [session]);

  useEffect(() => {
    if (products.length === 0) return;
    const params = new URLSearchParams(window.location.search);
    const productId = params.get('product');
    if (productId && !activeProduct) {
      const found = products.find((p) => String(p.id) === String(productId));
      if (found) {
        openProductModal(found);
      }
    }
  }, [products]);

  useEffect(() => {
    if (isOrdersOpen && session) {
      fetchOrders();
    }
  }, [isOrdersOpen, session]);

  useEffect(() => {
    if (isArchiveOpen && session) {
      fetchArchivedProducts();
    }
  }, [isArchiveOpen, session]);

  const orderStatusCounts = useMemo(() => {
    const counts = { Tümü: orders.length };
    ORDER_STATUSES.forEach((st) => {
      counts[st] = 0;
    });
    orders.forEach((o) => {
      const st = o.status || 'Yeni';
      counts[st] = (counts[st] || 0) + 1;
    });
    return counts;
  }, [orders]);

  const filteredOrders = useMemo(() => {
    const q = orderSearch.trim().toLowerCase();
    return orders.filter((o) => {
      const st = o.status || 'Yeni';
      const matchesStatus = orderStatusFilter === 'Tümü' || st === orderStatusFilter;
      const matchesQuery =
        !q ||
        String(o.customer_name || '').toLowerCase().includes(q) ||
        String(o.customer_phone || '').toLowerCase().includes(q) ||
        String(o.customer_address || '').toLowerCase().includes(q);
      return matchesStatus && matchesQuery;
    });
  }, [orders, orderSearch, orderStatusFilter]);

  const handleUpdateOrderStatus = async (orderId, nextStatus) => {
    if (!session || !supabase) return;
    setUpdatingOrderId(orderId);
    setOrdersError('');
    try {
      const { error } = await supabase
        .from('orders')
        .update({ status: nextStatus })
        .eq('id', orderId);
      if (error) throw error;
      setOrders((prev) =>
        prev.map((o) => (o.id === orderId ? { ...o, status: nextStatus } : o))
      );
    } catch (err) {
      setOrdersError(err.message || 'Durum güncellenemedi.');
    } finally {
      setUpdatingOrderId(null);
    }
  };

  const handleAdminLogin = async (e) => {
    e.preventDefault();
    setLoginError('');
    if (!isSupabaseConfigured || !supabase) {
      setLoginError('Supabase bağlantısı kurulu değil.');
      return;
    }
    setLoggingIn(true);
    const { error } = await supabase.auth.signInWithPassword({
      email: loginForm.email.trim(),
      password: loginForm.password,
    });
    setLoggingIn(false);
    if (error) {
      setLoginError('E-posta veya şifre hatalı.');
      return;
    }
    setLoginForm({ email: '', password: '' });
    setIsLoginOpen(false);
    const url = new URL(window.location.href);
    url.searchParams.delete('admin');
    window.history.replaceState({}, '', url);
  };

  const handleAdminLogout = async () => {
    if (!supabase) return;
    await supabase.auth.signOut();
    setIsAdminOpen(false);
    setIsOrdersOpen(false);
    setIsArchiveOpen(false);
    setEditingProductId(null);
  };

  const openAddProductModal = () => {
    setEditingProductId(null);
    setAdminMessage('');
    setImportReport('');
    setImportPreview(null);
    setNewProduct({ name: '', brand: 'LS2', category: 'Kask', price: '', description: '' });
    setVariantRows([{ ...EMPTY_VARIANT }]);
    setRemovedVariantIds([]);
    setImageFile(null);
    setImagePreview('');
    setIsAdminOpen(true);
  };

  const openEditProductModal = (product) => {
    setEditingProductId(product.id);
    setAdminMessage('');
    setImportReport('');
    setImportPreview(null);
    setNewProduct({
      name: product.name,
      brand: product.brand,
      category: product.category,
      price: String(product.price),
      description: product.description || '',
    });
    setVariantRows(
      product.variants.length > 0
        ? product.variants.map((v) => ({
            id: v.id,
            color: v.color,
            size: v.size,
            stock: String(v.stock ?? 0),
            sku: v.sku || '',
          }))
        : [{ ...EMPTY_VARIANT }]
    );
    setRemovedVariantIds([]);
    setImageFile(null);
    setImagePreview(product.image_url || '');
    setIsAdminOpen(true);
  };

  const handleArchiveProduct = async (productId) => {
    if (!session || !isSupabaseConfigured || !supabase) return;
    const { error } = await supabase
      .from('products')
      .update({ is_active: false })
      .eq('id', productId);
    if (error) {
      setAdminMessage(`Silme hatası: ${error.message}`);
      return;
    }
    if (activeProduct?.id === productId) closeProductModal();
    await fetchProducts();
    if (isArchiveOpen) await fetchArchivedProducts();
  };

  const handleQuickStockAdjust = async (variant, delta) => {
    if (!session || !variant?.id || !isSupabaseConfigured || !supabase) return;
    const nextStock = Math.max(0, Number(variant.stock || 0) + delta);
    setUpdatingVariantStockId(variant.id);
    try {
      const { error } = await supabase
        .from('product_variants')
        .update({ stock: nextStock })
        .eq('id', variant.id);
      if (error) throw error;

      setProducts((prev) =>
        prev.map((p) => ({
          ...p,
          variants: p.variants.map((v) =>
            v.id === variant.id ? { ...v, stock: nextStock } : v
          ),
        }))
      );
      setActiveProduct((prev) =>
        prev
          ? {
              ...prev,
              variants: prev.variants.map((v) =>
                v.id === variant.id ? { ...v, stock: nextStock } : v
              ),
            }
          : prev
      );
    } finally {
      setUpdatingVariantStockId(null);
    }
  };

  const handlePrepareBulkImport = async (e) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;

    setImportReport('');
    setImportPreview(null);
    setImportingFile(true);
    try {
      const rows = await parseImportRows(file);
      if (rows.length === 0) throw new Error('Dosyada işlenecek satır bulunamadı.');

      const skuMap = new Map();
      products.forEach((p) => {
        (p.variants || []).forEach((v) => {
          if (v.sku) skuMap.set(v.sku.trim().toLowerCase(), { product: p, variant: v });
        });
      });

      const grouped = new Map();
      const skuUpdates = [];
      let skippedRows = 0;

      rows.forEach((r, idx) => {
        const name = String(r.name || '').trim();
        const brand = String(r.brand || 'Diğer').trim();
        const category = String(r.category || 'Aksesuar').trim();
        const price = Number(String(r.price ?? '').replace(',', '.'));
        const color = String(r.color || 'Standart').trim();
        const size = String(r.size || 'Standart').trim();
        const stock = Math.max(0, Number(r.stock) || 0);
        const sku = String(r.sku || '').trim() || null;
        const description = String(r.description || '').trim();
        const imageUrl = String(r.image_url || '').trim() || null;

        if (!name || !Number.isFinite(price) || price <= 0) {
          skippedRows += 1;
          return;
        }

        const matchedExisting = sku ? skuMap.get(sku.toLowerCase()) : null;
        if (upsertBySku && matchedExisting) {
          skuUpdates.push({
            rowIndex: idx + 2,
            productId: matchedExisting.product.id,
            variantId: matchedExisting.variant.id,
            name,
            sku,
            price,
            stock,
          });
          return;
        }

        const key = `${name.toLowerCase()}__${brand.toLowerCase()}`;
        if (!grouped.has(key)) {
          grouped.set(key, {
            name,
            brand,
            category,
            price,
            description,
            image_url: imageUrl,
            variants: [],
          });
        }
        grouped.get(key).variants.push({ color, size, stock, sku });
      });

      const newProducts = Array.from(grouped.values()).filter((p) => p.variants.length > 0);
      const newVariantsCount = newProducts.reduce((sum, p) => sum + p.variants.length, 0);

      setImportPreview({
        fileName: file.name,
        newProducts,
        newVariantsCount,
        skuUpdates,
        skippedRows,
      });
    } catch (err) {
      setImportReport(`Önizleme hatası: ${err.message}`);
    } finally {
      setImportingFile(false);
    }
  };

  const handleConfirmBulkImport = async () => {
    if (!importPreview) return;
    if (!session || !isSupabaseConfigured || !supabase) {
      setImportReport('Toplu yükleme için önce Admin girişi yap ve Supabase bağlantısını doğrula.');
      return;
    }

    setImportingFile(true);
    setImportReport('');
    try {
      let updatedCount = 0;
      for (const upd of importPreview.skuUpdates) {
        const { error: varErr } = await supabase
          .from('product_variants')
          .update({ stock: upd.stock })
          .eq('id', upd.variantId);
        if (varErr) throw varErr;

        const { error: prodErr } = await supabase
          .from('products')
          .update({ price: upd.price })
          .eq('id', upd.productId);
        if (prodErr) throw prodErr;
        updatedCount += 1;
      }

      let createdCount = 0;
      let variantCount = 0;
      for (const prod of importPreview.newProducts) {
        const { data: created, error: prodErr } = await supabase
          .from('products')
          .insert({
            name: prod.name,
            brand: prod.brand,
            category: prod.category,
            price: prod.price,
            description: prod.description,
            image_url: prod.image_url,
            is_active: true,
          })
          .select('id')
          .single();
        if (prodErr) throw prodErr;

        const payload = prod.variants.map((v, i) => ({
          product_id: created.id,
          color: v.color,
          size: v.size,
          stock: v.stock,
          sku: v.sku || `${created.id.slice(0, 6).toUpperCase()}-${i + 1}`,
        }));

        const { error: varErr } = await supabase.from('product_variants').insert(payload);
        if (varErr) {
          await supabase.from('products').delete().eq('id', created.id);
          throw varErr;
        }

        createdCount += 1;
        variantCount += payload.length;
      }

      await fetchProducts();
      setImportPreview(null);
      setImportReport(
        `${createdCount} yeni ürün (${variantCount} varyant) eklendi, ${updatedCount} SKU güncellendi.`
      );
    } catch (err) {
      setImportReport(`Aktarım hatası: ${err.message}`);
    } finally {
      setImportingFile(false);
    }
  };

  const brandOptions = useMemo(() => {
    const categoryProducts = products.filter((product) => {
      const matchesCategory =
        selectedCategory === 'Tümü' || product.category === selectedCategory;
      const text = `${product.name} ${product.description || ''} ${product.category}`.toLowerCase();
      const matchesSubCategory =
        selectedCategory !== 'Aksesuar' ||
        selectedSubCategory === 'Tümü' ||
        (selectedSubCategory === 'Telefon Tutucu' &&
          (text.includes('telefon') || text.includes('tutucu') || text.includes('tt-'))) ||
        (selectedSubCategory === 'İnterkom' &&
          (text.includes('interkom') ||
            text.includes('kn6100') ||
            text.includes('kn2300') ||
            text.includes('kn1200')));
      return matchesCategory && matchesSubCategory;
    });

    const dynamicBrands = categoryProducts.map((p) => p.brand).filter(Boolean);
    return ['Tümü', ...new Set([...FEATURED_BRANDS, ...dynamicBrands])];
  }, [products, selectedCategory, selectedSubCategory]);

  const handleSelectCategory = (category) => {
    setSelectedCategory(category);
    setSelectedSubCategory('Tümü');
    setSelectedBrand('Tümü');
  };

  const handleSelectSubCategory = (sub) => {
    setSelectedSubCategory(sub);
    setSelectedBrand('Tümü');
  };

  const filteredProducts = useMemo(() => {
    const list = products.filter((product) => {
      const matchesCategory = selectedCategory === 'Tümü' || product.category === selectedCategory;
      const text = `${product.name} ${product.description || ''} ${product.category}`.toLowerCase();
      const matchesSubCategory =
        selectedCategory !== 'Aksesuar' ||
        selectedSubCategory === 'Tümü' ||
        (selectedSubCategory === 'Telefon Tutucu' &&
          (text.includes('telefon') || text.includes('tutucu') || text.includes('tt-'))) ||
        (selectedSubCategory === 'İnterkom' &&
          (text.includes('interkom') ||
            text.includes('kn6100') ||
            text.includes('kn2300') ||
            text.includes('kn1200')));
      const matchesBrand =
        selectedBrand === 'Tümü' ||
        String(product.brand || '').toLowerCase() === selectedBrand.toLowerCase();
      const q = searchQuery.toLowerCase();
      const matchesSearch =
        product.name.toLowerCase().includes(q) ||
        product.brand.toLowerCase().includes(q) ||
        product.category.toLowerCase().includes(q);

      const totalStock = product.variants.reduce((sum, v) => sum + (v.stock || 0), 0);
      const matchesStock =
        stockFilter === 'all' ||
        (stockFilter === 'in_stock' && totalStock > 0) ||
        (stockFilter === 'critical' && totalStock > 0 && totalStock <= 3);

      return (
        matchesCategory &&
        matchesSubCategory &&
        matchesBrand &&
        matchesSearch &&
        matchesStock
      );
    });

    if (sortBy === 'price_asc') {
      return [...list].sort((a, b) => a.price - b.price);
    }
    if (sortBy === 'price_desc') {
      return [...list].sort((a, b) => b.price - a.price);
    }
    if (sortBy === 'stock_first') {
      return [...list].sort((a, b) => {
        const stockA = a.variants.reduce((sum, v) => sum + (v.stock || 0), 0);
        const stockB = b.variants.reduce((sum, v) => sum + (v.stock || 0), 0);
        return (stockB > 0 ? 1 : 0) - (stockA > 0 ? 1 : 0);
      });
    }
    return list;
  }, [products, selectedCategory, selectedSubCategory, selectedBrand, searchQuery, stockFilter, sortBy]);

  const hasActiveFilters =
    selectedCategory !== 'Tümü' ||
    selectedSubCategory !== 'Tümü' ||
    selectedBrand !== 'Tümü' ||
    stockFilter !== 'all' ||
    sortBy !== 'default' ||
    searchQuery.trim() !== '';

  const resetFilters = () => {
    setSelectedCategory('Tümü');
    setSelectedSubCategory('Tümü');
    setSelectedBrand('Tümü');
    setStockFilter('all');
    setSortBy('default');
    setSearchQuery('');
  };

  const openProductModal = (product) => {
    setActiveProduct(product);
    setCopiedProductLink(false);
    const firstAvailable = product.variants.find((v) => v.stock > 0) || product.variants[0];
    setSelectedColor(firstAvailable?.color || 'Standart');
    setSelectedSize(firstAvailable?.size || 'Standart');
    const url = new URL(window.location.href);
    url.searchParams.set('product', product.id);
    window.history.replaceState({}, '', url);
  };

  const closeProductModal = () => {
    setActiveProduct(null);
    const url = new URL(window.location.href);
    url.searchParams.delete('product');
    window.history.replaceState({}, '', url);
  };

  const handleCopyProductLink = async () => {
    if (!activeProduct) return;
    const url = new URL(window.location.href);
    url.searchParams.set('product', activeProduct.id);
    await navigator.clipboard.writeText(url.toString());
    setCopiedProductLink(true);
    setTimeout(() => setCopiedProductLink(false), 2000);
  };

  const modalColors = useMemo(() => {
    if (!activeProduct) return [];
    return [...new Set(activeProduct.variants.map((v) => v.color))];
  }, [activeProduct]);

  const modalSizesForColor = useMemo(() => {
    if (!activeProduct) return [];
    return activeProduct.variants.filter((v) => v.color === selectedColor);
  }, [activeProduct, selectedColor]);

  const selectedVariant = useMemo(() => {
    if (!activeProduct) return null;
    return (
      activeProduct.variants.find(
        (v) => v.color === selectedColor && v.size === selectedSize
      ) || null
    );
  }, [activeProduct, selectedColor, selectedSize]);

  const handleSelectColor = (color) => {
    setSelectedColor(color);
    if (!activeProduct) return;
    const matching = activeProduct.variants.filter((v) => v.color === color);
    const inStockVariant = matching.find((v) => v.stock > 0) || matching[0];
    if (inStockVariant) {
      setSelectedSize(inStockVariant.size);
    }
  };

  const buildProductQuestionUrl = (product) => {
    const variantInfo = selectedColor || selectedSize ? ` [${selectedColor} / ${selectedSize}]` : '';
    const text = `Merhaba Zafer Motor, "${product.brand} ${product.name}"${variantInfo} ürünü hakkında beden/stok bilgisi alabilir miyim?`;
    return `https://wa.me/${STORE_PHONE_WA}?text=${encodeURIComponent(text)}`;
  };

  const addToCart = (product, variant) => {
    if (!variant || variant.stock <= 0) return;
    const cartKey = `${product.id}-${variant.id || `${variant.color}-${variant.size}`}`;

    setCart((prev) => {
      const existing = prev.find((item) => item.cartKey === cartKey);
      const nextQty = existing ? existing.quantity + 1 : 1;
      if (nextQty > variant.stock) return prev;
      if (existing) {
        return prev.map((item) =>
          item.cartKey === cartKey ? { ...item, quantity: nextQty } : item
        );
      }
      return [
        ...prev,
        {
          id: product.id,
          name: product.name,
          brand: product.brand,
          category: product.category,
          price: product.price,
          variantId: variant.id || null,
          color: variant.color,
          size: variant.size,
          maxStock: variant.stock,
          cartKey,
          quantity: 1,
        },
      ];
    });
    closeProductModal();
    setIsCartOpen(true);
  };

  const updateQuantity = (cartKey, delta) => {
    setCart((prev) =>
      prev
        .map((item) => {
          if (item.cartKey !== cartKey) return item;
          const next = item.quantity + delta;
          if (delta > 0 && item.maxStock && next > item.maxStock) return item;
          return { ...item, quantity: next };
        })
        .filter((item) => item.quantity > 0)
    );
  };

  const removeFromCart = (cartKey) => {
    setCart((prev) => prev.filter((item) => item.cartKey !== cartKey));
  };

  const totalItems = cart.reduce((sum, item) => sum + item.quantity, 0);
  const totalPrice = cart.reduce((sum, item) => sum + item.price * item.quantity, 0);

  const addVariantRow = () => {
    setVariantRows((prev) => [...prev, { color: '', size: '', stock: '1', sku: '' }]);
  };

  const removeVariantRow = (index) => {
    setVariantRows((prev) => {
      if (prev.length <= 1) return prev;
      const target = prev[index];
      if (target?.id) {
        setRemovedVariantIds((ids) => [...ids, target.id]);
      }
      return prev.filter((_, i) => i !== index);
    });
  };

  const updateVariantRow = (index, field, value) => {
    setVariantRows((prev) =>
      prev.map((row, i) => (i === index ? { ...row, [field]: value } : row))
    );
  };

  const handleSaveProduct = async (e) => {
    e.preventDefault();
    setAdminMessage('');

    if (!session) {
      setAdminMessage('İşlem yapmak için önce admin girişi yap.');
      return;
    }

    if (!isSupabaseConfigured || !supabase) {
      setAdminMessage('Önce .env dosyasını ekleyip sunucuyu yeniden başlat.');
      return;
    }

    const priceNum = Number(newProduct.price);
    if (!newProduct.name.trim() || !Number.isFinite(priceNum) || priceNum <= 0) {
      setAdminMessage('Ürün adı ve geçerli bir fiyat gir.');
      return;
    }

    const cleanedVariants = variantRows
      .map((row) => ({
        id: row.id || null,
        color: row.color.trim(),
        size: row.size.trim(),
        stock: Math.max(0, Number(row.stock) || 0),
        sku: row.sku.trim() || null,
      }))
      .filter((row) => row.color && row.size);

    if (cleanedVariants.length === 0) {
      setAdminMessage('Varyantsız ürün kaydedilemez: en az 1 varyant için renk ve beden gir.');
      return;
    }

    const comboSet = new Set();
    for (const v of cleanedVariants) {
      const key = `${v.color.toLowerCase()}__${v.size.toLowerCase()}`;
      if (comboSet.has(key)) {
        setAdminMessage(`Aynı varyant tekrarlanamaz: ${v.color} / ${v.size}`);
        return;
      }
      comboSet.add(key);
    }

    setSavingProduct(true);
    try {
      let imageUrl = editingProductId ? imagePreview || null : null;
      if (imageFile) {
        imageUrl = await uploadProductImage(imageFile);
      }

      if (editingProductId) {
        const { error: prodErr } = await supabase
          .from('products')
          .update({
            name: newProduct.name.trim(),
            brand: newProduct.brand.trim() || 'Diğer',
            category: newProduct.category,
            price: priceNum,
            description: newProduct.description.trim(),
            image_url: imageUrl,
          })
          .eq('id', editingProductId);

        if (prodErr) throw prodErr;

        if (removedVariantIds.length > 0) {
          const { error: delErr } = await supabase
            .from('product_variants')
            .delete()
            .in('id', removedVariantIds);
          if (delErr) throw delErr;
        }

        const existingVariants = cleanedVariants.filter((v) => v.id);
        for (const v of existingVariants) {
          const { error: updErr } = await supabase
            .from('product_variants')
            .update({
              color: v.color,
              size: v.size,
              stock: v.stock,
              sku: v.sku,
            })
            .eq('id', v.id);
          if (updErr) throw updErr;
        }

        const newVariants = cleanedVariants.filter((v) => !v.id);
        if (newVariants.length > 0) {
          const newPayload = newVariants.map((v, idx) => ({
            product_id: editingProductId,
            color: v.color,
            size: v.size,
            stock: v.stock,
            sku: v.sku || `${editingProductId.slice(0, 6).toUpperCase()}-N${idx + 1}`,
          }));
          const { error: insErr } = await supabase.from('product_variants').insert(newPayload);
          if (insErr) throw insErr;
        }

        setAdminMessage('Ürün ve varyant stokları güncellendi.');
        setImageFile(null);
        setRemovedVariantIds([]);
      } else {
        const { data: created, error: prodErr } = await supabase
          .from('products')
          .insert({
            name: newProduct.name.trim(),
            brand: newProduct.brand.trim() || 'Diğer',
            category: newProduct.category,
            price: priceNum,
            description: newProduct.description.trim(),
            image_url: imageUrl,
          })
          .select('id')
          .single();

        if (prodErr) throw prodErr;

        const variantsPayload = cleanedVariants.map((v, idx) => ({
          product_id: created.id,
          color: v.color,
          size: v.size,
          stock: v.stock,
          sku: v.sku || `${created.id.slice(0, 6).toUpperCase()}-${idx + 1}`,
        }));

        const { error: varErr } = await supabase.from('product_variants').insert(variantsPayload);
        if (varErr) {
          await supabase.from('products').delete().eq('id', created.id);
          throw varErr;
        }

        setAdminMessage(`Ürün ve ${variantsPayload.length} varyant Supabase'e kaydedildi.`);
        setNewProduct({ name: '', brand: 'LS2', category: 'Kask', price: '', description: '' });
        setVariantRows([{ ...EMPTY_VARIANT }]);
        setImageFile(null);
        setImagePreview('');
      }

      await fetchProducts();
    } catch (err) {
      setAdminMessage(`Hata: ${err.message}`);
    } finally {
      setSavingProduct(false);
    }
  };

  const handleCheckout = async (e) => {
    e.preventDefault();
    setOrderError('');

    if (!customerForm.name.trim() || !customerForm.phone.trim() || !customerForm.address.trim()) {
      setOrderError('Lütfen ad soyad, telefon ve adres bilgilerini doldur.');
      return;
    }

    setSubmittingOrder(true);
    try {
      if (isSupabaseConfigured && supabase) {
        const isUuid = (val) =>
          /^[0-9a-f]{8}-[0-9a-f]{4}-[1-5][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(
            String(val)
          );

        const rpcItems = cart
          .filter((item) => item.variantId && isUuid(item.variantId))
          .map((item) => ({
            variant_id: item.variantId,
            quantity: item.quantity,
          }));

        if (rpcItems.length !== cart.length) {
          throw new Error(
            'Sepette veritabanına bağlı olmayan yerel/örnek ürün var. Sayfayı yenileyip tekrar dene.'
          );
        }

        const { error: rpcErr } = await supabase.rpc('create_order_with_stock', {
          p_customer_name: customerForm.name.trim(),
          p_customer_phone: customerForm.phone.trim(),
          p_customer_address: customerForm.address.trim(),
          p_items: rpcItems,
        });

        if (rpcErr) throw rpcErr;

        await fetchProducts();
      }

      const summaryLines = [
        'Zafer Motor Sipariş Özeti',
        `Müşteri: ${customerForm.name.trim()} (${customerForm.phone.trim()})`,
        `Adres: ${customerForm.address.trim()}`,
        customerForm.note.trim() ? `Not: ${customerForm.note.trim()}` : null,
        'Ürünler:',
        ...cart.map(
          (item) =>
            `- ${item.brand} ${item.name} [${item.color} / ${item.size}] x${item.quantity} = ${(
              item.price * item.quantity
            ).toLocaleString('tr-TR')} ₺`
        ),
        `Toplam: ${totalPrice.toLocaleString('tr-TR')} ₺`,
      ].filter(Boolean);

      setLastOrderSummary(summaryLines.join('\n'));
      setCopiedSummary(false);
      setOrderCompleted(true);
      setCart([]);
      setCustomerForm({ name: '', phone: '', address: '', note: '' });
    } catch (err) {
      setOrderError(err.message || 'Sipariş kaydedilirken bir hata oluştu.');
    } finally {
      setSubmittingOrder(false);
    }
  };

  return (
    <div className="min-h-screen bg-white text-slate-900 font-sans pb-24 md:pb-0">
      <header className="sticky top-0 z-40 border-b border-slate-200 bg-white/95 backdrop-blur-md">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 h-20 flex items-center justify-between gap-4">
          <a href="#" className="flex items-center gap-3 shrink-0">
            <img
              src="/zmalogo.png"
              alt="Zafer Motorlu Araçlar ZMA"
              className="h-14 sm:h-16 w-auto max-w-[230px] sm:max-w-[280px] object-contain"
            />
            <span className="hidden xl:flex items-center gap-1.5 text-[11px] font-medium text-slate-500 border-l border-slate-200 pl-3">
              <Database className="w-3.5 h-3.5 text-blue-700" />
              {dataSource === 'supabase' ? 'Supabase Bağlı' : 'Yerel Liste'}
            </span>
          </a>

          <div className="hidden md:flex flex-1 max-w-md relative">
            <Search className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              placeholder="Kask, eldiven, Motul yağ, parça ara..."
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              className="w-full bg-slate-50 border border-slate-200 rounded-full pl-10 pr-4 py-2 text-sm text-slate-900 placeholder-slate-400 focus:outline-none focus:border-blue-700 focus:bg-white transition"
            />
          </div>

          <div className="flex items-center gap-2">
            {session && (
              <>
                <button
                  type="button"
                  onClick={() => setIsOrdersOpen(true)}
                  className="flex items-center gap-1.5 bg-slate-50 hover:bg-blue-50 border border-slate-200 hover:border-blue-200 text-slate-800 px-3 py-2 rounded-full text-sm font-medium transition cursor-pointer"
                >
                  <ClipboardList className="w-4 h-4 text-blue-700" />
                  <span className="hidden sm:inline">Siparişler</span>
                </button>
                <button
                  type="button"
                  onClick={() => setIsArchiveOpen(true)}
                  className="flex items-center gap-1.5 bg-slate-50 hover:bg-blue-50 border border-slate-200 hover:border-blue-200 text-slate-800 px-3 py-2 rounded-full text-sm font-medium transition cursor-pointer"
                >
                  <ArchiveRestore className="w-4 h-4 text-blue-700" />
                  <span className="hidden sm:inline">Arşiv</span>
                </button>
                <button
                  type="button"
                  onClick={openAddProductModal}
                  className="flex items-center gap-1.5 bg-slate-50 hover:bg-blue-50 border border-slate-200 hover:border-blue-200 text-slate-800 px-3 py-2 rounded-full text-sm font-medium transition cursor-pointer"
                >
                  <PackagePlus className="w-4 h-4 text-blue-700" />
                  <span className="hidden sm:inline">Ürün Ekle</span>
                </button>
                <button
                  type="button"
                  onClick={handleAdminLogout}
                  title="Çıkış Yap"
                  className="flex items-center gap-1.5 bg-slate-50 hover:bg-slate-100 border border-slate-200 text-slate-600 px-3 py-2 rounded-full text-sm transition cursor-pointer"
                >
                  <LogOut className="w-4 h-4" />
                </button>
              </>
            )}

            <button
              type="button"
              onClick={() => {
                setTrackError('');
                setTrackResult(null);
                setIsTrackOpen(true);
              }}
              className="flex items-center gap-1.5 bg-slate-50 hover:bg-blue-50 border border-slate-200 hover:border-blue-200 text-slate-800 px-3 py-2 rounded-full text-sm font-medium transition cursor-pointer"
            >
              <ClipboardList className="w-4 h-4 text-blue-700" />
              <span className="hidden sm:inline">Sipariş Takip</span>
            </button>

            <button
              type="button"
              onClick={() => setIsCartOpen(true)}
              className="relative flex items-center gap-2 bg-blue-700 hover:bg-blue-800 text-white px-4 py-2 rounded-full transition cursor-pointer shadow-sm"
            >
              <ShoppingCart className="w-5 h-5" />
              <span className="text-sm font-semibold hidden sm:inline">Sepet</span>
              {totalItems > 0 && (
                <span className="absolute -top-1.5 -right-1.5 bg-slate-900 text-white text-xs font-bold w-5 h-5 rounded-full flex items-center justify-center ring-2 ring-white">
                  {totalItems}
                </span>
              )}
            </button>
          </div>
        </div>
      </header>

      {/* Hero + Yetkili Bayi Vitrin Kartı */}
      <section className="relative overflow-hidden border-b border-slate-200 bg-gradient-to-br from-slate-50 via-white to-blue-50">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-11 sm:py-14 grid grid-cols-1 lg:grid-cols-12 gap-8 items-center">
          <div className="lg:col-span-7">
            <span className="inline-block px-3 py-1 rounded-full bg-blue-50 border border-blue-200 text-blue-700 text-xs font-semibold tracking-wider mb-4">
              ZAFER MOTORLU ARAÇLAR • KAHRAMANMARAŞ
            </span>
            <h2 className="text-4xl sm:text-5xl font-extrabold tracking-tight text-slate-900 leading-tight">
              Sürüşe Hazır Mısın?
            </h2>
            <p className="mt-4 text-slate-600 text-base sm:text-lg max-w-xl">
              Şeyhadil Mezarlığı Karşısı&apos;nda varyant bazlı stok takibi, orijinal ekipman ve
              yedek parça.
            </p>
            <div className="mt-6 flex flex-wrap gap-6 text-sm text-slate-700 font-medium">
              <div className="flex items-center gap-2">
                <ShieldCheck className="w-5 h-5 text-blue-700" />
                <span>%100 Orijinal Ürün</span>
              </div>
              <div className="flex items-center gap-2">
                <Truck className="w-5 h-5 text-blue-700" />
                <span>Aynı Gün Kargo</span>
              </div>
            </div>
          </div>

          <div className="lg:col-span-5">
            <div className="rounded-2xl bg-slate-950 text-white p-6 border border-blue-900/60 shadow-lg">
              <div className="flex items-center justify-between gap-3 pb-4 border-b border-white/10">
                <img
                  src="/zmalogo.png"
                  alt="ZMA"
                  className="h-11 w-auto object-contain brightness-0 invert"
                />
                <span className="text-[11px] font-semibold px-2.5 py-1 rounded-full bg-blue-600/25 text-blue-200 border border-blue-400/30">
                  Yetkili Bayi
                </span>
              </div>
              <div className="mt-4 flex flex-wrap gap-1.5">
                {FEATURED_BRANDS.map((brand) => (
                  <button
                    key={brand}
                    type="button"
                    onClick={() => {
                      setSelectedBrand(brand);
                      document.getElementById('katalog')?.scrollIntoView({ behavior: 'smooth' });
                    }}
                    className="px-2.5 py-1 rounded-md text-xs font-medium bg-white/5 hover:bg-blue-700 text-slate-200 hover:text-white border border-white/10 transition cursor-pointer"
                  >
                    {brand}
                  </button>
                ))}
              </div>
              <div className="mt-5 pt-3 border-t border-white/10 flex items-center justify-between text-xs text-slate-300">
                <span>09:00–19:00</span>
                <a
                  href="https://instagram.com/zafermotor46"
                  target="_blank"
                  rel="noreferrer"
                  className="text-blue-300 hover:text-white font-semibold"
                >
                  @zafermotor46
                </a>
              </div>
            </div>
          </div>
        </div>
      </section>

      {/* Main Catalog */}
      <main id="katalog" className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-10">
        <div className="md:hidden relative mb-6">
          <Search className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2" />
          <input
            type="text"
            placeholder="Ürün veya marka ara..."
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
            className="w-full bg-slate-50 border border-slate-200 rounded-xl pl-10 pr-4 py-2.5 text-sm text-slate-900 placeholder-slate-400 focus:outline-none focus:border-blue-700 focus:bg-white"
          />
        </div>

        <div className="flex flex-col gap-4 mb-8">
          <div className="flex items-center justify-between gap-2 flex-wrap">
            <div className="flex items-center gap-2 text-sm text-slate-600">
              <SlidersHorizontal className="w-4 h-4 text-blue-700" />
              <span className="font-semibold text-slate-900">Kategoriler</span>
              <span className="text-xs text-slate-400">({filteredProducts.length} ürün)</span>
              {loadingProducts && <span className="text-xs text-slate-400 ml-1">Yükleniyor...</span>}
            </div>
            <div className="flex items-center gap-3">
              <select
                aria-label="Ürün sıralama"
                value={sortBy}
                onChange={(e) => setSortBy(e.target.value)}
                className="bg-slate-50 border border-slate-200 rounded-lg px-3 py-1.5 text-xs font-semibold text-slate-700 focus:outline-none focus:border-blue-700 cursor-pointer"
              >
                {SORT_OPTIONS.map((opt) => (
                  <option key={opt.id} value={opt.id}>
                    {opt.label}
                  </option>
                ))}
              </select>
              {hasActiveFilters && (
                <button
                  type="button"
                  onClick={resetFilters}
                  className="text-xs font-semibold text-blue-700 hover:underline cursor-pointer"
                >
                  Filtreleri Temizle
                </button>
              )}
            </div>
          </div>

          <div className="flex flex-wrap gap-2">
            {CATEGORIES.map((category) => (
              <button
                key={category}
                type="button"
                onClick={() => handleSelectCategory(category)}
                className={`px-4 py-2 rounded-full text-sm font-medium transition cursor-pointer ${
                  selectedCategory === category
                    ? 'bg-blue-700 text-white shadow-sm'
                    : 'bg-slate-50 text-slate-700 border border-slate-200 hover:border-blue-300 hover:text-blue-700'
                }`}
              >
                {category}
              </button>
            ))}
          </div>

          {selectedCategory === 'Aksesuar' && (
            <div className="flex flex-wrap items-center gap-2">
              <span className="text-xs text-slate-500 font-medium mr-1">Aksesuar Türü:</span>
              {ACCESSORY_SUBCATEGORIES.map((sub) => (
                <button
                  key={sub}
                  type="button"
                  onClick={() => handleSelectSubCategory(sub)}
                  className={`px-3 py-1 rounded-full text-xs font-semibold transition cursor-pointer ${
                    selectedSubCategory === sub
                      ? 'bg-blue-700 text-white'
                      : 'bg-blue-50 text-blue-700 border border-blue-200 hover:bg-blue-100'
                  }`}
                >
                  {sub}
                </button>
              ))}
            </div>
          )}

          <div className="flex flex-wrap items-center justify-between gap-3 mt-1">
            <div className="flex flex-wrap items-center gap-2">
              <span className="text-xs text-slate-500 font-medium mr-1">Marka:</span>
              {brandOptions.map((brand) => (
                <button
                  key={brand}
                  type="button"
                  onClick={() => setSelectedBrand(brand)}
                  className={`px-3 py-1 rounded-md text-xs font-medium transition cursor-pointer ${
                    selectedBrand === brand
                      ? 'bg-slate-900 text-white'
                      : 'bg-white text-slate-600 border border-slate-200 hover:border-slate-400 hover:text-slate-900'
                  }`}
                >
                  {brand}
                </button>
              ))}
            </div>

            <div className="flex flex-wrap items-center gap-1.5">
              {STOCK_FILTERS.map((sf) => (
                <button
                  key={sf.id}
                  type="button"
                  onClick={() => setStockFilter(sf.id)}
                  className={`px-2.5 py-1 rounded-md text-xs font-medium transition cursor-pointer ${
                    stockFilter === sf.id
                      ? 'bg-blue-50 text-blue-800 border border-blue-300 font-semibold'
                      : 'bg-white text-slate-500 border border-slate-200 hover:text-slate-800'
                  }`}
                >
                  {sf.label}
                </button>
              ))}
            </div>
          </div>
        </div>

        {filteredProducts.length === 0 ? (
          <div className="text-center py-20 border border-dashed border-slate-300 bg-slate-50 rounded-2xl">
            <p className="text-slate-600 text-lg">Aradığınız kriterlere uygun ürün bulunamadı.</p>
            <button
              type="button"
              onClick={resetFilters}
              className="mt-4 px-5 py-2 bg-blue-700 hover:bg-blue-800 text-white rounded-lg text-sm font-medium transition cursor-pointer"
            >
              Filtreleri Temizle
            </button>
          </div>
        ) : (
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-6">
            {filteredProducts.map((product) => {
              const totalStock = product.variants.reduce((sum, v) => sum + (v.stock || 0), 0);
              const showImage = Boolean(product.image_url) && !brokenImages[product.id];
              return (
                <div
                  key={product.id}
                  className="group bg-white border border-slate-200 hover:border-blue-300 hover:shadow-md rounded-2xl overflow-hidden flex flex-col justify-between transition"
                >
                  <div className="aspect-[4/3] bg-slate-50 flex items-center justify-center relative overflow-hidden border-b border-slate-100 p-4">
                    {showImage ? (
                      <img
                        src={product.image_url}
                        alt={product.name}
                        loading="lazy"
                        decoding="async"
                        onError={() =>
                          setBrokenImages((prev) => ({ ...prev, [product.id]: true }))
                        }
                        className="w-full h-full object-contain group-hover:scale-105 transition"
                      />
                    ) : (
                      <div className="text-center p-4">
                        <div className="w-16 h-16 mx-auto rounded-2xl bg-gradient-to-br from-slate-900 to-blue-800 text-white shadow-xs flex items-center justify-center font-black text-xl group-hover:scale-105 transition">
                          {product.brand.slice(0, 2).toUpperCase()}
                        </div>
                        <span className="mt-2.5 block text-xs font-semibold text-slate-600">
                          {product.brand} • {product.category}
                        </span>
                      </div>
                    )}
                    <span className="absolute top-3 left-3 px-2.5 py-1 rounded-md bg-white/95 text-xs font-semibold text-slate-700 border border-slate-200 shadow-xs">
                      {product.brand}
                    </span>
                    <span className="absolute top-3 right-3 px-2.5 py-1 rounded-md bg-blue-50 text-xs font-semibold text-blue-700 border border-blue-100">
                      {product.category}
                    </span>
                  </div>

                  <div className="p-5 flex-1 flex flex-col">
                    <div className="flex items-start justify-between gap-2">
                      <h3 className="text-lg font-bold text-slate-900 leading-snug">{product.name}</h3>
                      <span
                        className={`shrink-0 text-[11px] font-semibold px-2 py-0.5 rounded-full ${
                          totalStock === 0
                            ? 'bg-red-50 text-red-700 border border-red-200'
                            : totalStock <= 3
                              ? 'bg-amber-50 text-amber-800 border border-amber-200'
                              : 'bg-slate-50 text-slate-600 border border-slate-200'
                        }`}
                      >
                        {totalStock === 0
                          ? 'Tükendi'
                          : totalStock <= 3
                            ? `Son ${totalStock}`
                            : `Stok: ${totalStock}`}
                      </span>
                    </div>
                    <p className="mt-2 text-sm text-slate-600 line-clamp-2 flex-1">
                      {product.description}
                    </p>

                    <div className="mt-5 flex items-center justify-between pt-4 border-t border-slate-100">
                      <div>
                        <span className="text-xs text-slate-500 block">Fiyat</span>
                        <span className="text-xl font-extrabold text-slate-900">
                          {product.price.toLocaleString('tr-TR')} ₺
                        </span>
                      </div>
                      <div className="flex items-center gap-2">
                        {session && (
                          <>
                            <button
                              type="button"
                              onClick={() => openEditProductModal(product)}
                              title="Ürünü ve Stokları Düzenle"
                              className="p-2.5 bg-slate-50 hover:bg-blue-50 border border-slate-200 hover:border-blue-300 text-slate-600 hover:text-blue-700 rounded-xl transition cursor-pointer"
                            >
                              <Pencil className="w-4 h-4" />
                            </button>
                            <button
                              type="button"
                              onClick={() => handleArchiveProduct(product.id)}
                              title="Ürünü Arşivle / Gizle"
                              className="p-2.5 bg-slate-50 hover:bg-red-50 border border-slate-200 hover:border-red-300 text-slate-500 hover:text-red-600 rounded-xl transition cursor-pointer"
                            >
                              <Trash2 className="w-4 h-4" />
                            </button>
                          </>
                        )}
                        <button
                          type="button"
                          onClick={() => openProductModal(product)}
                          className="px-4 py-2.5 bg-blue-700 hover:bg-blue-800 text-white text-sm font-semibold rounded-xl transition cursor-pointer shadow-xs"
                        >
                          Varyant Seç
                        </button>
                      </div>
                    </div>
                  </div>
                </div>
              );
            })}
          </div>
        )}
      </main>

      {/* Mobil Alt Sepet Çubuğu */}
      {totalItems > 0 && !isCartOpen && (
        <div className="md:hidden fixed bottom-0 inset-x-0 z-40 bg-white/95 backdrop-blur-md border-t border-slate-200 px-4 py-3 flex items-center justify-between gap-3 shadow-lg">
          <div>
            <span className="text-xs text-slate-500 block">{totalItems} ürün sepette</span>
            <span className="text-base font-extrabold text-slate-900">
              {totalPrice.toLocaleString('tr-TR')} ₺
            </span>
          </div>
          <button
            type="button"
            onClick={() => setIsCartOpen(true)}
            className="px-5 py-2.5 bg-blue-700 hover:bg-blue-800 text-white text-sm font-semibold rounded-xl cursor-pointer"
          >
            Sepeti Gör
          </button>
        </div>
      )}

      {/* Varyant Seçim Modalı */}
      {activeProduct && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 backdrop-blur-xs p-4">
          <div className="bg-white border border-slate-200 rounded-2xl max-w-md w-full p-6 relative shadow-2xl overflow-hidden max-h-[90vh] overflow-y-auto">
            <button
              type="button"
              onClick={closeProductModal}
              className="absolute top-4 right-4 z-10 bg-slate-100 hover:bg-slate-200 text-slate-600 p-1.5 rounded-full cursor-pointer"
            >
              <X className="w-5 h-5" />
            </button>

            {activeProduct.image_url && !brokenImages[activeProduct.id] && (
              <img
                src={activeProduct.image_url}
                alt={activeProduct.name}
                onError={() =>
                  setBrokenImages((prev) => ({ ...prev, [activeProduct.id]: true }))
                }
                className="w-full h-48 object-contain bg-slate-50 rounded-xl mb-4 border border-slate-100 p-2"
              />
            )}

            <span className="text-xs font-semibold text-blue-700 uppercase tracking-wider">
              {activeProduct.brand} • {activeProduct.category}
            </span>
            <h3 className="text-xl font-bold text-slate-900 mt-1">{activeProduct.name}</h3>
            <p className="text-2xl font-extrabold text-slate-900 mt-2">
              {activeProduct.price.toLocaleString('tr-TR')} ₺
            </p>
            <p className="text-sm text-slate-600 mt-2">{activeProduct.description}</p>

            <div className="mt-5">
              <label className="text-xs font-semibold text-slate-700 block mb-2">Renk</label>
              <div className="flex flex-wrap gap-2">
                {modalColors.map((color) => (
                  <button
                    key={color}
                    type="button"
                    onClick={() => handleSelectColor(color)}
                    className={`inline-flex items-center gap-2 px-3 py-1.5 rounded-lg text-sm font-medium border transition cursor-pointer ${
                      selectedColor === color
                        ? 'bg-blue-700 text-white border-blue-700'
                        : 'bg-slate-50 text-slate-700 border-slate-200 hover:border-blue-300'
                    }`}
                  >
                    <span
                      className="w-3 h-3 rounded-full border border-black/15 shrink-0"
                      style={{ backgroundColor: getColorSwatch(color) }}
                    />
                    {color}
                  </button>
                ))}
              </div>
            </div>

            <div className="mt-4">
              <label className="text-xs font-semibold text-slate-700 block mb-2">Beden</label>
              <div className="flex flex-wrap gap-2">
                {modalSizesForColor.map((v) => (
                  <button
                    key={v.id || v.size}
                    type="button"
                    onClick={() => setSelectedSize(v.size)}
                    className={`px-3 py-1.5 rounded-lg text-sm font-medium border transition cursor-pointer ${
                      selectedSize === v.size
                        ? 'bg-blue-700 text-white border-blue-700'
                        : 'bg-slate-50 text-slate-700 border-slate-200 hover:border-blue-300'
                    } ${v.stock <= 0 ? 'opacity-50 line-through' : ''}`}
                  >
                    {v.size}
                  </button>
                ))}
              </div>
            </div>

            <div className="mt-6 flex items-center justify-between text-sm gap-2">
              <div className="flex items-center gap-2">
                <span
                  className={
                    selectedVariant?.stock > 0 ? 'text-emerald-700 font-medium' : 'text-red-600 font-medium'
                  }
                >
                  {selectedVariant?.stock > 0 ? `Stokta ${selectedVariant.stock} adet var` : 'Stokta yok'}
                </span>
                {session && selectedVariant?.id && (
                  <div className="inline-flex items-center gap-1 ml-1">
                    <button
                      type="button"
                      disabled={updatingVariantStockId === selectedVariant.id}
                      onClick={() => handleQuickStockAdjust(selectedVariant, -1)}
                      className="p-1 bg-slate-100 hover:bg-slate-200 border border-slate-200 rounded cursor-pointer"
                      title="Stoğu 1 azalt"
                    >
                      <Minus className="w-3 h-3" />
                    </button>
                    <button
                      type="button"
                      disabled={updatingVariantStockId === selectedVariant.id}
                      onClick={() => handleQuickStockAdjust(selectedVariant, 1)}
                      className="p-1 bg-slate-100 hover:bg-slate-200 border border-slate-200 rounded cursor-pointer"
                      title="Stoğu 1 artır"
                    >
                      <Plus className="w-3 h-3" />
                    </button>
                  </div>
                )}
              </div>
              <button
                type="button"
                disabled={!selectedVariant || selectedVariant.stock <= 0}
                onClick={() => addToCart(activeProduct, selectedVariant)}
                className="px-5 py-2.5 bg-blue-700 hover:bg-blue-800 disabled:bg-slate-300 text-white font-semibold rounded-xl transition cursor-pointer"
              >
                Sepete Ekle
              </button>
            </div>

            <div className="mt-3 grid grid-cols-1 sm:grid-cols-2 gap-2">
              <a
                href={buildProductQuestionUrl(activeProduct)}
                target="_blank"
                rel="noreferrer"
                className="inline-flex items-center justify-center gap-2 py-2.5 bg-emerald-50 hover:bg-emerald-100 text-emerald-800 border border-emerald-200 text-xs font-semibold rounded-xl transition"
              >
                <MessageCircle className="w-4 h-4" />
                WhatsApp&apos;tan Sor
              </a>
              <button
                type="button"
                onClick={handleCopyProductLink}
                className="inline-flex items-center justify-center gap-2 py-2.5 bg-slate-50 hover:bg-slate-100 text-slate-700 border border-slate-200 text-xs font-semibold rounded-xl transition cursor-pointer"
              >
                <Share2 className="w-4 h-4" />
                {copiedProductLink ? 'Link Kopyalandı' : 'Linki Kopyala'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Sepet Çekmecesi */}
      {isCartOpen && (
        <div className="fixed inset-0 z-50 flex justify-end bg-slate-900/50 backdrop-blur-xs">
          <div className="bg-white border-l border-slate-200 w-full max-w-md h-full flex flex-col shadow-2xl">
            <div className="p-5 border-b border-slate-200 flex items-center justify-between">
              <h3 className="text-lg font-bold text-slate-900">Sepetim ({totalItems})</h3>
              <button
                type="button"
                onClick={() => {
                  setIsCartOpen(false);
                  setOrderCompleted(false);
                }}
                className="text-slate-500 hover:text-slate-900 cursor-pointer"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <div className="flex-1 overflow-y-auto p-5 space-y-4">
              {orderCompleted ? (
                <div className="text-center py-8 space-y-4">
                  <CheckCircle2 className="w-12 h-12 text-emerald-600 mx-auto" />
                  <div>
                    <p className="text-lg font-bold text-slate-900">Siparişiniz Alındı!</p>
                    <p className="text-sm text-slate-600 mt-1">
                      Stok düşümü yapıldı; dilerseniz sipariş özetini kopyalayın veya WhatsApp ile paylaşın.
                    </p>
                  </div>
                  {lastOrderSummary && (
                    <>
                      <pre className="text-left text-xs bg-slate-50 border border-slate-200 rounded-xl p-3.5 whitespace-pre-wrap text-slate-700 font-sans">
                        {lastOrderSummary}
                      </pre>
                      <div className="flex flex-col gap-2">
                        <button
                          type="button"
                          onClick={async () => {
                            await navigator.clipboard.writeText(lastOrderSummary);
                            setCopiedSummary(true);
                            setTimeout(() => setCopiedSummary(false), 2000);
                          }}
                          className="w-full py-2.5 bg-slate-100 hover:bg-slate-200 text-slate-900 text-sm font-semibold rounded-xl transition cursor-pointer"
                        >
                          {copiedSummary ? 'Özet Kopyalandı' : 'Sipariş Özetini Kopyala'}
                        </button>
                        <a
                          href={`https://wa.me/${STORE_PHONE_WA}?text=${encodeURIComponent(lastOrderSummary)}`}
                          target="_blank"
                          rel="noreferrer"
                          className="w-full py-2.5 bg-emerald-600 hover:bg-emerald-700 text-white text-sm font-semibold rounded-xl transition"
                        >
                          WhatsApp ile Gönder
                        </a>
                      </div>
                    </>
                  )}
                </div>
              ) : cart.length === 0 ? (
                <p className="text-center text-slate-500 py-12">Sepetiniz şu an boş.</p>
              ) : (
                <>
                  {cart.map((item) => (
                    <div
                      key={item.cartKey}
                      className="p-3.5 bg-slate-50 border border-slate-200 rounded-xl flex items-center justify-between gap-3"
                    >
                      <div>
                        <p className="font-semibold text-slate-900 text-sm">{item.name}</p>
                        <p className="text-xs text-slate-500">
                          {item.color} / {item.size}
                        </p>
                        <p className="text-sm font-bold text-blue-700 mt-1">
                          {(item.price * item.quantity).toLocaleString('tr-TR')} ₺
                        </p>
                      </div>
                      <div className="flex items-center gap-1.5">
                        <button
                          type="button"
                          onClick={() => updateQuantity(item.cartKey, -1)}
                          className="p-1.5 bg-white border border-slate-200 rounded-lg cursor-pointer"
                        >
                          <Minus className="w-3.5 h-3.5" />
                        </button>
                        <span className="w-6 text-center text-sm font-semibold">{item.quantity}</span>
                        <button
                          type="button"
                          onClick={() => updateQuantity(item.cartKey, 1)}
                          className="p-1.5 bg-white border border-slate-200 rounded-lg cursor-pointer"
                        >
                          <Plus className="w-3.5 h-3.5" />
                        </button>
                        <button
                          type="button"
                          onClick={() => removeFromCart(item.cartKey)}
                          className="p-1.5 text-red-600 hover:bg-red-50 rounded-lg ml-1 cursor-pointer"
                        >
                          <Trash2 className="w-4 h-4" />
                        </button>
                      </div>
                    </div>
                  ))}

                  <form onSubmit={handleCheckout} className="pt-4 border-t border-slate-200 space-y-3">
                    <input
                      type="text"
                      placeholder="Ad Soyad"
                      value={customerForm.name}
                      onChange={(e) => setCustomerForm({ ...customerForm, name: e.target.value })}
                      className="w-full bg-slate-50 border border-slate-200 rounded-lg px-3 py-2 text-sm text-slate-900 focus:outline-none focus:border-blue-700"
                    />
                    <input
                      type="tel"
                      placeholder="Telefon"
                      value={customerForm.phone}
                      onChange={(e) => setCustomerForm({ ...customerForm, phone: e.target.value })}
                      className="w-full bg-slate-50 border border-slate-200 rounded-lg px-3 py-2 text-sm text-slate-900 focus:outline-none focus:border-blue-700"
                    />
                    <textarea
                      placeholder="Teslimat Adresi"
                      rows={2}
                      value={customerForm.address}
                      onChange={(e) => setCustomerForm({ ...customerForm, address: e.target.value })}
                      className="w-full bg-slate-50 border border-slate-200 rounded-lg px-3 py-2 text-sm text-slate-900 focus:outline-none focus:border-blue-700"
                    />
                    <input
                      type="text"
                      placeholder="Teslimat notu (ör. kargo / mağazadan teslim)"
                      value={customerForm.note}
                      onChange={(e) => setCustomerForm({ ...customerForm, note: e.target.value })}
                      className="w-full bg-slate-50 border border-slate-200 rounded-lg px-3 py-2 text-sm text-slate-900 focus:outline-none focus:border-blue-700"
                    />
                    {orderError && <p className="text-xs text-red-600 font-medium">{orderError}</p>}
                    <div className="flex items-center justify-between pt-2">
                      <span className="text-sm text-slate-600">Toplam:</span>
                      <span className="text-xl font-extrabold text-slate-900">
                        {totalPrice.toLocaleString('tr-TR')} ₺
                      </span>
                    </div>
                    <button
                      type="submit"
                      disabled={submittingOrder}
                      className="w-full py-3 bg-blue-700 hover:bg-blue-800 disabled:bg-slate-400 text-white font-semibold rounded-xl transition cursor-pointer"
                    >
                      {submittingOrder ? 'Gönderiliyor...' : 'Siparişi Tamamla'}
                    </button>
                  </form>
                </>
              )}
            </div>
          </div>
        </div>
      )}

      {/* Admin Arşivlenen Ürünler Modalı */}
      {isArchiveOpen && session && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 backdrop-blur-xs p-4">
          <div className="bg-white border border-slate-200 rounded-2xl max-w-2xl w-full p-6 shadow-2xl max-h-[90vh] overflow-y-auto relative">
            <div className="flex items-center justify-between gap-3 pb-4 border-b border-slate-200">
              <div className="flex items-center gap-2">
                <ArchiveRestore className="w-5 h-5 text-blue-700" />
                <h3 className="text-lg font-bold text-slate-900">Arşivlenen Ürünler</h3>
              </div>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={fetchArchivedProducts}
                  disabled={loadingArchived}
                  className="flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold bg-slate-50 hover:bg-slate-100 border border-slate-200 rounded-lg cursor-pointer"
                >
                  <RefreshCw className={`w-3.5 h-3.5 ${loadingArchived ? 'animate-spin' : ''}`} />
                  Yenile
                </button>
                <button
                  type="button"
                  onClick={() => setIsArchiveOpen(false)}
                  className="text-slate-400 hover:text-slate-700 p-1 cursor-pointer"
                >
                  <X className="w-5 h-5" />
                </button>
              </div>
            </div>

            {archiveError && (
              <p className="mt-4 text-xs font-medium text-red-600 bg-red-50 border border-red-200 rounded-lg p-3">
                {archiveError}
              </p>
            )}

            {loadingArchived ? (
              <p className="text-sm text-slate-500 py-10 text-center">Arşiv yükleniyor...</p>
            ) : archivedProducts.length === 0 ? (
              <p className="text-sm text-slate-500 py-10 text-center">Arşivde gizlenmiş ürün yok.</p>
            ) : (
              <div className="mt-4 space-y-3">
                {archivedProducts.map((product) => (
                  <div
                    key={product.id}
                    className="border border-slate-200 rounded-xl p-4 bg-slate-50/60 flex items-center justify-between gap-4"
                  >
                    <div>
                      <p className="font-bold text-slate-900 text-sm">{product.name}</p>
                      <p className="text-xs text-slate-500 mt-0.5">
                        {product.brand} • {product.category} •{' '}
                        {product.price.toLocaleString('tr-TR')} ₺
                      </p>
                    </div>
                    <button
                      type="button"
                      disabled={restoringProductId === product.id}
                      onClick={() => handleRestoreProduct(product.id)}
                      className="flex items-center gap-1.5 px-3.5 py-2 bg-blue-700 hover:bg-blue-800 disabled:bg-slate-400 text-white text-xs font-semibold rounded-xl transition cursor-pointer shrink-0"
                    >
                      <ArchiveRestore className="w-4 h-4" />
                      {restoringProductId === product.id ? 'Alınıyor...' : 'Geri Al'}
                    </button>
                  </div>
                ))}
              </div>
            )}
          </div>
        </div>
      )}

      {/* Admin Sipariş Listesi Modalı */}
      {isOrdersOpen && session && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 backdrop-blur-xs p-4">
          <div className="bg-white border border-slate-200 rounded-2xl max-w-3xl w-full p-6 shadow-2xl max-h-[90vh] overflow-y-auto relative">
            <div className="flex items-center justify-between gap-3 pb-4 border-b border-slate-200">
              <div className="flex items-center gap-2">
                <ClipboardList className="w-5 h-5 text-blue-700" />
                <h3 className="text-lg font-bold text-slate-900">
                  Gelen Siparişler ({filteredOrders.length}/{orders.length})
                </h3>
              </div>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={fetchOrders}
                  disabled={loadingOrders}
                  className="flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold bg-slate-50 hover:bg-slate-100 border border-slate-200 rounded-lg cursor-pointer"
                >
                  <RefreshCw className={`w-3.5 h-3.5 ${loadingOrders ? 'animate-spin' : ''}`} />
                  Yenile
                </button>
                <button
                  type="button"
                  onClick={() => setIsOrdersOpen(false)}
                  className="text-slate-400 hover:text-slate-700 p-1 cursor-pointer"
                >
                  <X className="w-5 h-5" />
                </button>
              </div>
            </div>

            <div className="mt-4 space-y-3">
              <div className="relative">
                <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                <input
                  type="text"
                  placeholder="Müşteri adı, telefon veya adres ara..."
                  value={orderSearch}
                  onChange={(e) => setOrderSearch(e.target.value)}
                  className="w-full bg-slate-50 border border-slate-200 rounded-lg pl-9 pr-3 py-2 text-xs text-slate-900 focus:outline-none focus:border-blue-700"
                />
              </div>

              <div className="flex flex-wrap gap-1.5">
                {['Tümü', ...ORDER_STATUSES].map((st) => (
                  <button
                    key={st}
                    type="button"
                    onClick={() => setOrderStatusFilter(st)}
                    className={`px-2.5 py-1 rounded-full text-xs font-semibold border transition cursor-pointer ${
                      orderStatusFilter === st
                        ? 'bg-blue-700 text-white border-blue-700'
                        : 'bg-slate-50 text-slate-700 border-slate-200 hover:border-blue-300'
                    }`}
                  >
                    {st} ({orderStatusCounts[st] ?? 0})
                  </button>
                ))}
              </div>
            </div>

            {ordersError && (
              <p className="mt-4 text-xs font-medium text-red-600 bg-red-50 border border-red-200 rounded-lg p-3">
                {ordersError}
              </p>
            )}

            {loadingOrders ? (
              <p className="text-sm text-slate-500 py-10 text-center">Siparişler yükleniyor...</p>
            ) : filteredOrders.length === 0 ? (
              <p className="text-sm text-slate-500 py-10 text-center">
                Filtreye uygun sipariş bulunamadı.
              </p>
            ) : (
              <div className="mt-4 space-y-3">
                {filteredOrders.map((order) => (
                  <div
                    key={order.id}
                    className="border border-slate-200 rounded-xl p-4 bg-slate-50/60 space-y-2.5"
                  >
                    <div className="flex flex-wrap items-start justify-between gap-3">
                      <div>
                        <p className="font-bold text-slate-900 text-sm">
                          {order.customer_name} •{' '}
                          <a
                            href={`tel:${order.customer_phone}`}
                            className="font-medium text-blue-700 hover:underline"
                          >
                            {order.customer_phone}
                          </a>
                        </p>
                        <p className="text-xs text-slate-500 mt-0.5">{order.customer_address}</p>
                        {order.created_at && (
                          <p className="text-[11px] text-slate-400 mt-0.5">
                            {new Date(order.created_at).toLocaleString('tr-TR')}
                          </p>
                        )}
                      </div>

                      <div className="flex items-center gap-2">
                        <select
                          aria-label="Sipariş durumu"
                          value={order.status || 'Yeni'}
                          disabled={updatingOrderId === order.id}
                          onChange={(e) => handleUpdateOrderStatus(order.id, e.target.value)}
                          className="bg-white border border-slate-200 rounded-lg px-2.5 py-1.5 text-xs font-semibold text-slate-800 focus:outline-none focus:border-blue-700 cursor-pointer"
                        >
                          {ORDER_STATUSES.map((st) => (
                            <option key={st} value={st}>
                              {st}
                            </option>
                          ))}
                        </select>
                        <span className="text-sm font-extrabold text-blue-700">
                          {Number(order.total_amount || 0).toLocaleString('tr-TR')} ₺
                        </span>
                      </div>
                    </div>

                    {Array.isArray(order.order_items) && order.order_items.length > 0 && (
                      <div className="pt-2 border-t border-slate-200/80 flex flex-wrap gap-1.5">
                        {order.order_items.map((item) => {
                          const prodName = item.product_variants?.products?.name || 'Ürün';
                          const brand = item.product_variants?.products?.brand || '';
                          const color = item.product_variants?.color || '';
                          const size = item.product_variants?.size || '';
                          return (
                            <span
                              key={item.id}
                              className="text-xs bg-white border border-slate-200 rounded-md px-2 py-1 text-slate-700"
                            >
                              {brand ? `${brand} ` : ''}
                              {prodName} ({color}/{size}) x{item.quantity}
                            </span>
                          );
                        })}
                      </div>
                    )}
                  </div>
                ))}
              </div>
            )}
          </div>
        </div>
      )}

      {/* Admin Giriş Modalı */}
      {isLoginOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 backdrop-blur-xs p-4">
          <div className="bg-white border border-slate-200 rounded-2xl max-w-sm w-full p-6 shadow-2xl relative">
            <button
              type="button"
              onClick={() => setIsLoginOpen(false)}
              className="absolute top-4 right-4 text-slate-400 hover:text-slate-700 cursor-pointer"
            >
              <X className="w-5 h-5" />
            </button>
            <h3 className="text-lg font-bold text-slate-900 mb-4">Admin Girişi</h3>
            <form onSubmit={handleAdminLogin} className="space-y-3">
              <input
                type="email"
                placeholder="E-posta"
                value={loginForm.email}
                onChange={(e) => setLoginForm({ ...loginForm, email: e.target.value })}
                className="w-full bg-slate-50 border border-slate-200 rounded-lg px-3 py-2 text-sm text-slate-900 focus:outline-none focus:border-blue-700"
              />
              <input
                type="password"
                placeholder="Şifre"
                value={loginForm.password}
                onChange={(e) => setLoginForm({ ...loginForm, password: e.target.value })}
                className="w-full bg-slate-50 border border-slate-200 rounded-lg px-3 py-2 text-sm text-slate-900 focus:outline-none focus:border-blue-700"
              />
              {loginError && <p className="text-xs text-red-600">{loginError}</p>}
              <button
                type="submit"
                disabled={loggingIn}
                className="w-full py-2.5 bg-blue-700 hover:bg-blue-800 text-white font-semibold rounded-xl transition cursor-pointer"
              >
                {loggingIn ? 'Giriş yapılıyor...' : 'Giriş Yap'}
              </button>
            </form>
          </div>
        </div>
      )}

      {/* Admin Ürün Ekle / Düzenle Modalı */}
      {isAdminOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 backdrop-blur-xs p-4">
          <div className="bg-white border border-slate-200 rounded-2xl max-w-lg w-full p-6 shadow-2xl max-h-[90vh] overflow-y-auto relative">
            <button
              type="button"
              onClick={() => setIsAdminOpen(false)}
              className="absolute top-4 right-4 text-slate-400 hover:text-slate-700 cursor-pointer"
            >
              <X className="w-5 h-5" />
            </button>
            <h3 className="text-lg font-bold text-slate-900 mb-4">
              {editingProductId ? 'Ürünü Düzenle' : 'Yeni Ürün Ekle'}
            </h3>

            {!editingProductId && (
              <div className="mb-4 p-3 rounded-xl bg-blue-50/70 border border-blue-200 space-y-2.5">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="text-xs text-slate-700">
                    <p className="font-semibold text-blue-900">Excel / CSV Toplu Yükleme</p>
                    <p className="text-slate-600">Kolonlar: name, brand, category, price, color, size, stock, sku</p>
                  </div>
                  <div className="flex items-center gap-1.5">
                    <button
                      type="button"
                      onClick={downloadImportTemplate}
                      className="inline-flex items-center gap-1 px-2.5 py-1.5 bg-white hover:bg-slate-50 text-slate-700 border border-slate-200 text-xs font-semibold rounded-lg cursor-pointer"
                    >
                      <Download className="w-3.5 h-3.5" />
                      Şablon
                    </button>
                    <label className="inline-flex items-center gap-1.5 px-3 py-1.5 bg-blue-700 hover:bg-blue-800 text-white text-xs font-semibold rounded-lg cursor-pointer">
                      <Upload className="w-3.5 h-3.5" />
                      {importingFile ? 'Okunuyor...' : 'Excel / CSV Seç'}
                      <input
                        type="file"
                        accept=".xlsx,.xls,.csv,text/csv"
                        disabled={importingFile}
                        onChange={handlePrepareBulkImport}
                        className="hidden"
                      />
                    </label>
                  </div>
                </div>

                <label className="inline-flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={upsertBySku}
                    onChange={(e) => setUpsertBySku(e.target.checked)}
                    className="rounded border-slate-300 text-blue-700"
                  />
                  <span>SKU eşleşirse kopya açma, stok ve fiyatı güncelle</span>
                </label>

                {importPreview && (
                  <div className="p-2.5 rounded-lg bg-white border border-blue-200 text-xs space-y-2">
                    <p className="font-semibold text-slate-900">{importPreview.fileName} Önizleme</p>
                    <div className="flex flex-wrap gap-3 text-slate-600">
                      <span>Yeni ürün: <strong>{importPreview.newProducts.length}</strong></span>
                      <span>Yeni varyant: <strong>{importPreview.newVariantsCount}</strong></span>
                      <span>SKU güncelleme: <strong>{importPreview.skuUpdates.length}</strong></span>
                      <span>Atlanan: <strong>{importPreview.skippedRows}</strong></span>
                    </div>
                    <div className="flex items-center gap-2">
                      <button
                        type="button"
                        disabled={importingFile}
                        onClick={handleConfirmBulkImport}
                        className="px-3 py-1.5 bg-emerald-600 hover:bg-emerald-700 text-white font-semibold rounded-lg cursor-pointer"
                      >
                        İçe Aktarmayı Onayla
                      </button>
                      <button
                        type="button"
                        onClick={() => setImportPreview(null)}
                        className="px-3 py-1.5 bg-slate-100 hover:bg-slate-200 text-slate-700 font-semibold rounded-lg cursor-pointer"
                      >
                        İptal
                      </button>
                    </div>
                  </div>
                )}
              </div>
            )}

            {importReport && (
              <p className="mb-3 text-xs font-semibold text-blue-800">{importReport}</p>
            )}

            <form onSubmit={handleSaveProduct} className="space-y-3">
              <input
                type="text"
                placeholder="Ürün Adı"
                value={newProduct.name}
                onChange={(e) => setNewProduct({ ...newProduct, name: e.target.value })}
                className="w-full bg-slate-50 border border-slate-200 rounded-lg px-3 py-2 text-sm text-slate-900 focus:outline-none focus:border-blue-700"
              />
              <div className="grid grid-cols-2 gap-3">
                <input
                  type="text"
                  placeholder="Marka"
                  value={newProduct.brand}
                  onChange={(e) => setNewProduct({ ...newProduct, brand: e.target.value })}
                  className="bg-slate-50 border border-slate-200 rounded-lg px-3 py-2 text-sm text-slate-900 focus:outline-none focus:border-blue-700"
                />
                <select
                  value={newProduct.category}
                  onChange={(e) => setNewProduct({ ...newProduct, category: e.target.value })}
                  className="bg-slate-50 border border-slate-200 rounded-lg px-3 py-2 text-sm text-slate-900 focus:outline-none focus:border-blue-700"
                >
                  {CATEGORIES.filter((c) => c !== 'Tümü').map((cat) => (
                    <option key={cat} value={cat}>
                      {cat}
                    </option>
                  ))}
                </select>
              </div>
              <input
                type="number"
                placeholder="Fiyat (TL)"
                value={newProduct.price}
                onChange={(e) => setNewProduct({ ...newProduct, price: e.target.value })}
                className="w-full bg-slate-50 border border-slate-200 rounded-lg px-3 py-2 text-sm text-slate-900 focus:outline-none focus:border-blue-700"
              />
              <textarea
                placeholder="Açıklama"
                rows={2}
                value={newProduct.description}
                onChange={(e) => setNewProduct({ ...newProduct, description: e.target.value })}
                className="w-full bg-slate-50 border border-slate-200 rounded-lg px-3 py-2 text-sm text-slate-900 focus:outline-none focus:border-blue-700"
              />

              <div className="space-y-2">
                <label className="text-xs font-semibold text-slate-700 block">Ürün Görseli</label>
                <input
                  type="file"
                  accept="image/*"
                  onChange={(e) => {
                    const file = e.target.files?.[0] || null;
                    setImageFile(file);
                    if (file) setImagePreview(URL.createObjectURL(file));
                  }}
                  className="text-xs text-slate-600"
                />
                {imagePreview && (
                  <img
                    src={imagePreview}
                    alt="Önizleme"
                    className="w-24 h-24 object-cover rounded-lg border border-slate-200"
                  />
                )}
              </div>

              <div className="pt-2 space-y-2">
                <div className="flex items-center justify-between">
                  <span className="text-xs font-semibold text-slate-700">Varyantlar</span>
                  <button
                    type="button"
                    onClick={addVariantRow}
                    className="text-xs text-blue-700 font-semibold hover:underline cursor-pointer"
                  >
                    + Satır Ekle
                  </button>
                </div>
                {variantRows.map((row, index) => (
                  <div key={index} className="grid grid-cols-12 gap-2 items-center">
                    <input
                      type="text"
                      placeholder="Renk"
                      value={row.color}
                      onChange={(e) => updateVariantRow(index, 'color', e.target.value)}
                      className="col-span-4 bg-slate-50 border border-slate-200 rounded-lg px-2 py-1.5 text-xs"
                    />
                    <input
                      type="text"
                      placeholder="Beden"
                      value={row.size}
                      onChange={(e) => updateVariantRow(index, 'size', e.target.value)}
                      className="col-span-3 bg-slate-50 border border-slate-200 rounded-lg px-2 py-1.5 text-xs"
                    />
                    <input
                      type="number"
                      placeholder="Stok"
                      value={row.stock}
                      onChange={(e) => updateVariantRow(index, 'stock', e.target.value)}
                      className="col-span-3 bg-slate-50 border border-slate-200 rounded-lg px-2 py-1.5 text-xs"
                    />
                    <button
                      type="button"
                      onClick={() => removeVariantRow(index)}
                      className="col-span-2 p-1.5 text-red-600 hover:bg-red-50 rounded-lg flex justify-center cursor-pointer"
                    >
                      <Trash2 className="w-4 h-4" />
                    </button>
                  </div>
                ))}
              </div>

              {adminMessage && <p className="text-xs font-medium text-blue-700">{adminMessage}</p>}
              <button
                type="submit"
                disabled={savingProduct}
                className="w-full py-2.5 bg-blue-700 hover:bg-blue-800 text-white font-semibold rounded-xl transition cursor-pointer"
              >
                {savingProduct ? 'Kaydediliyor...' : 'Kaydet'}
              </button>
            </form>
          </div>
        </div>
      )}

      {/* Müşteri Sipariş Takip Modalı */}
      {isTrackOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 backdrop-blur-xs p-4">
          <div className="bg-white border border-slate-200 rounded-2xl max-w-md w-full p-6 shadow-2xl relative">
            <button
              type="button"
              onClick={() => setIsTrackOpen(false)}
              className="absolute top-4 right-4 text-slate-400 hover:text-slate-700 cursor-pointer"
            >
              <X className="w-5 h-5" />
            </button>
            <h3 className="text-lg font-bold text-slate-900 mb-1">Sipariş Takip</h3>
            <p className="text-xs text-slate-500 mb-4">
              Sipariş numaranızı ve siparişte kullandığınız telefon numarasını girin.
            </p>
            <form onSubmit={handleTrackOrder} className="space-y-3">
              <input
                type="text"
                placeholder="Sipariş No (UUID)"
                value={trackForm.orderId}
                onChange={(e) => setTrackForm({ ...trackForm, orderId: e.target.value })}
                className="w-full bg-slate-50 border border-slate-200 rounded-lg px-3 py-2 text-sm text-slate-900 focus:outline-none focus:border-blue-700"
              />
              <input
                type="tel"
                placeholder="Telefon Numarası"
                value={trackForm.phone}
                onChange={(e) => setTrackForm({ ...trackForm, phone: e.target.value })}
                className="w-full bg-slate-50 border border-slate-200 rounded-lg px-3 py-2 text-sm text-slate-900 focus:outline-none focus:border-blue-700"
              />
              {trackError && <p className="text-xs text-red-600 font-medium">{trackError}</p>}
              <button
                type="submit"
                disabled={trackingOrder}
                className="w-full py-2.5 bg-blue-700 hover:bg-blue-800 disabled:bg-slate-400 text-white font-semibold rounded-xl transition cursor-pointer"
              >
                {trackingOrder ? 'Sorgulanıyor...' : 'Siparişi Sorgula'}
              </button>
            </form>

            {trackResult && (
              <div className="mt-4 p-4 rounded-xl bg-slate-50 border border-slate-200 space-y-2 text-sm">
                <div className="flex items-center justify-between">
                  <span className="font-bold text-slate-900">{trackResult.customer_name}</span>
                  <span className="px-2.5 py-0.5 rounded-full text-xs font-semibold bg-blue-100 text-blue-800">
                    {trackResult.status}
                  </span>
                </div>
                <p className="text-xs text-slate-500">
                  {new Date(trackResult.created_at).toLocaleString('tr-TR')}
                </p>
                <div className="pt-2 border-t border-slate-200 space-y-1">
                  {trackResult.items.map((item, idx) => (
                    <div key={idx} className="flex justify-between text-xs text-slate-700">
                      <span>
                        {item.brand} {item.name} ({item.color}/{item.size}) x{item.quantity}
                      </span>
                      <span className="font-semibold">
                        {(Number(item.unit_price) * Number(item.quantity)).toLocaleString('tr-TR')} ₺
                      </span>
                    </div>
                  ))}
                </div>
                <div className="pt-2 border-t border-slate-200 flex justify-between font-bold text-slate-900">
                  <span>Toplam</span>
                  <span>{Number(trackResult.total_amount).toLocaleString('tr-TR')} ₺</span>
                </div>
              </div>
            )}
          </div>
        </div>
      )}

      {/* Footer */}
      <footer className="border-t border-slate-200 bg-slate-50 mt-16">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-8 flex flex-col sm:flex-row items-center justify-between gap-4 text-sm text-slate-600">
          <div className="flex items-center gap-2 text-center sm:text-left">
            <MapPin className="w-4 h-4 text-blue-700 shrink-0" />
            <span>Şeyhadil Mezarlığı Karşısı, Kahramanmaraş • 09:00–19:00</span>
          </div>
          <div className="flex flex-wrap items-center justify-center gap-5">
            <a
              href={`tel:+${STORE_PHONE_WA}`}
              className="flex items-center gap-1.5 hover:text-blue-700 transition"
            >
              <Phone className="w-4 h-4 text-blue-700" />
              {STORE_PHONE_DISPLAY}
            </a>
            <a
              href={`https://wa.me/${STORE_PHONE_WA}`}
              target="_blank"
              rel="noreferrer"
              className="font-medium text-emerald-700 hover:text-emerald-800 transition"
            >
              WhatsApp Hat
            </a>
            <a
              href="https://instagram.com/zafermotor46"
              target="_blank"
              rel="noreferrer"
              className="flex items-center gap-1.5 hover:text-blue-700 transition"
            >
              <Instagram className="w-4 h-4 text-blue-700" />
              @zafermotor46
            </a>
          </div>
        </div>
      </footer>
    </div>
  );
}
