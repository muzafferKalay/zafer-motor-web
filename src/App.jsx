import React, { useState, useMemo, useEffect } from 'react';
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
  LogIn,
  LogOut,
  Pencil,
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
      { id: 'v1', color: 'Siyah', size: 'M', stock: 4 },
      { id: 'v2', color: 'Siyah', size: 'L', stock: 6 },
      { id: 'v3', color: 'Kırmızı-Siyah', size: 'XL', stock: 2 },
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
      { id: 'v4', color: 'Siyah', size: 'L', stock: 3 },
      { id: 'v5', color: 'Gri-Siyah', size: 'XL', stock: 0 },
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
      { id: 'v6', color: 'Mat Siyah', size: 'M', stock: 2 },
      { id: 'v7', color: 'Parlak Beyaz', size: 'L', stock: 1 },
    ],
  },
];

const CATEGORIES = ['Tümü', 'Kask', 'Mont', 'Eldiven', 'Yağ & Bakım', 'Yedek Parça', 'Aksesuar'];
const BRANDS = ['Tümü', 'LS2', 'Shoei', 'Revit', 'Motul', 'CFMOTO', 'Mondial', 'TVS', 'Knmaster'];

const EMPTY_VARIANT = { color: 'Siyah', size: 'L', stock: '5', sku: '' };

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

export default function App() {
  const [products, setProducts] = useState(INITIAL_PRODUCTS);
  const [dataSource, setDataSource] = useState('yerel');
  const [loadingProducts, setLoadingProducts] = useState(false);

  const [selectedCategory, setSelectedCategory] = useState('Tümü');
  const [selectedBrand, setSelectedBrand] = useState('Tümü');
  const [searchQuery, setSearchQuery] = useState('');

  const [cart, setCart] = useState([]);
  const [isCartOpen, setIsCartOpen] = useState(false);

  const [activeProduct, setActiveProduct] = useState(null);
  const [selectedColor, setSelectedColor] = useState('');
  const [selectedSize, setSelectedSize] = useState('');

  const [customerForm, setCustomerForm] = useState({ name: '', phone: '', address: '' });
  const [submittingOrder, setSubmittingOrder] = useState(false);
  const [orderError, setOrderError] = useState('');
  const [orderCompleted, setOrderCompleted] = useState(false);

  // Ürün Ekleme / Düzenleme modal state'leri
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

  // Admin oturum (Supabase Auth) state'leri
  const [session, setSession] = useState(null);
  const [isLoginOpen, setIsLoginOpen] = useState(false);
  const [loginForm, setLoginForm] = useState({ email: '', password: '' });
  const [loginError, setLoginError] = useState('');
  const [loggingIn, setLoggingIn] = useState(false);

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
  };

  const handleAdminLogout = async () => {
    if (!supabase) return;
    await supabase.auth.signOut();
    setIsAdminOpen(false);
    setEditingProductId(null);
  };

  const openAddProductModal = () => {
    setEditingProductId(null);
    setAdminMessage('');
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
    if (activeProduct?.id === productId) setActiveProduct(null);
    await fetchProducts();
  };

  const brandOptions = useMemo(() => {
    const dynamicBrands = products.map((p) => p.brand).filter(Boolean);
    return ['Tümü', ...new Set([...BRANDS.filter((b) => b !== 'Tümü'), ...dynamicBrands])];
  }, [products]);

  const filteredProducts = useMemo(() => {
    return products.filter((product) => {
      const matchesCategory = selectedCategory === 'Tümü' || product.category === selectedCategory;
      const matchesBrand = selectedBrand === 'Tümü' || product.brand === selectedBrand;
      const q = searchQuery.toLowerCase();
      const matchesSearch =
        product.name.toLowerCase().includes(q) ||
        product.brand.toLowerCase().includes(q) ||
        product.category.toLowerCase().includes(q);
      return matchesCategory && matchesBrand && matchesSearch;
    });
  }, [products, selectedCategory, selectedBrand, searchQuery]);

  const openProductModal = (product) => {
    setActiveProduct(product);
    const firstAvailable = product.variants.find((v) => v.stock > 0) || product.variants[0];
    setSelectedColor(firstAvailable?.color || 'Standart');
    setSelectedSize(firstAvailable?.size || 'Standart');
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
    setActiveProduct(null);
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

      setOrderCompleted(true);
      setCart([]);
      setCustomerForm({ name: '', phone: '', address: '' });
      setTimeout(() => {
        setOrderCompleted(false);
        setIsCartOpen(false);
      }, 3000);
    } catch (err) {
      setOrderError(err.message || 'Sipariş kaydedilirken bir hata oluştu.');
    } finally {
      setSubmittingOrder(false);
    }
  };

  return (
    <div className="min-h-screen bg-zinc-950 text-zinc-100 font-sans">
      <header className="sticky top-0 z-40 border-b border-zinc-800 bg-zinc-950/90 backdrop-blur-md">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 h-16 flex items-center justify-between gap-4">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 rounded-lg bg-red-600 flex items-center justify-center font-black text-white text-lg tracking-tighter shadow-lg shadow-red-600/20">
              ZM
            </div>
            <div>
              <h1 className="font-bold text-lg leading-none tracking-tight text-white">ZAFER MOTOR</h1>
              <p className="text-[11px] text-zinc-400 tracking-wider mt-0.5 flex items-center gap-1.5">
                <Database className="w-3 h-3 text-red-500" />
                {dataSource === 'supabase' ? 'Supabase Bağlı' : 'Yerel Liste'}
              </p>
            </div>
          </div>

          <div className="hidden md:flex flex-1 max-w-md relative">
            <Search className="w-4 h-4 text-zinc-400 absolute left-3.5 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              placeholder="Kask, eldiven, Motul yağ, parça ara..."
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              className="w-full bg-zinc-900 border border-zinc-800 rounded-full pl-10 pr-4 py-2 text-sm text-white placeholder-zinc-500 focus:outline-none focus:border-red-600 transition"
            />
          </div>

          <div className="flex items-center gap-2">
            {session ? (
              <>
                <button
                  onClick={openAddProductModal}
                  className="flex items-center gap-1.5 bg-zinc-900 hover:bg-zinc-800 border border-zinc-700 px-3 py-2 rounded-full text-sm transition cursor-pointer"
                >
                  <PackagePlus className="w-4 h-4 text-red-500" />
                  <span className="hidden sm:inline">Ürün Ekle</span>
                </button>
                <button
                  onClick={handleAdminLogout}
                  title="Çıkış Yap"
                  className="flex items-center gap-1.5 bg-zinc-900 hover:bg-zinc-800 border border-zinc-700 px-3 py-2 rounded-full text-sm transition cursor-pointer"
                >
                  <LogOut className="w-4 h-4 text-zinc-400" />
                </button>
              </>
            ) : (
              <button
                onClick={() => {
                  setLoginError('');
                  setIsLoginOpen(true);
                }}
                className="flex items-center gap-1.5 bg-zinc-900 hover:bg-zinc-800 border border-zinc-700 px-3 py-2 rounded-full text-sm transition cursor-pointer"
              >
                <LogIn className="w-4 h-4 text-zinc-400" />
                <span className="hidden sm:inline">Admin</span>
              </button>
            )}

            <button
              onClick={() => setIsCartOpen(true)}
              className="relative flex items-center gap-2 bg-zinc-900 hover:bg-zinc-800 border border-zinc-700 px-4 py-2 rounded-full transition cursor-pointer"
            >
              <ShoppingCart className="w-5 h-5 text-red-500" />
              <span className="text-sm font-medium hidden sm:inline">Sepet</span>
              {totalItems > 0 && (
                <span className="absolute -top-2 -right-2 bg-red-600 text-white text-xs font-bold w-5 h-5 rounded-full flex items-center justify-center">
                  {totalItems}
                </span>
              )}
            </button>
          </div>
        </div>
      </header>

      <section className="relative overflow-hidden border-b border-zinc-800 bg-gradient-to-br from-zinc-900 via-zinc-950 to-red-950/30">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-14 sm:py-20">
          <div className="max-w-2xl">
            <span className="inline-block px-3 py-1 rounded-full bg-red-600/10 border border-red-600/30 text-red-500 text-xs font-semibold tracking-wider mb-4">
              CFMOTO • MONDIAL • TVS • LS2 • SHOEI • REV&apos;IT
            </span>
            <h2 className="text-4xl sm:text-5xl font-extrabold tracking-tight text-white leading-tight">
              Sürüşe Hazır Mısın?
            </h2>
            <p className="mt-4 text-zinc-400 text-base sm:text-lg">
              Kahramanmaraş&apos;ın güvenilir motosiklet ekipman ve yedek parça mağazası. Varyant bazlı
              stok takibi, orijinal ürünler ve hızlı kargo.
            </p>
            <div className="mt-8 flex flex-wrap gap-6 text-sm text-zinc-300">
              <div className="flex items-center gap-2">
                <ShieldCheck className="w-5 h-5 text-red-500" />
                <span>%100 Orijinal Ürün</span>
              </div>
              <div className="flex items-center gap-2">
                <Truck className="w-5 h-5 text-red-500" />
                <span>Aynı Gün Kargo</span>
              </div>
            </div>
          </div>
        </div>
      </section>

      <main className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-10">
        <div className="md:hidden relative mb-6">
          <Search className="w-4 h-4 text-zinc-400 absolute left-3.5 top-1/2 -translate-y-1/2" />
          <input
            type="text"
            placeholder="Ürün veya marka ara..."
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
            className="w-full bg-zinc-900 border border-zinc-800 rounded-xl pl-10 pr-4 py-2.5 text-sm text-white placeholder-zinc-500 focus:outline-none focus:border-red-600"
          />
        </div>

        <div className="flex flex-col gap-4 mb-8">
          <div className="flex items-center gap-2 text-sm text-zinc-400">
            <SlidersHorizontal className="w-4 h-4 text-red-500" />
            <span className="font-medium text-zinc-200">Kategoriler</span>
            {loadingProducts && <span className="text-xs text-zinc-500 ml-2">Yükleniyor...</span>}
          </div>
          <div className="flex flex-wrap gap-2">
            {CATEGORIES.map((category) => (
              <button
                key={category}
                onClick={() => setSelectedCategory(category)}
                className={`px-4 py-2 rounded-full text-sm font-medium transition cursor-pointer ${
                  selectedCategory === category
                    ? 'bg-red-600 text-white shadow-lg shadow-red-600/20'
                    : 'bg-zinc-900 text-zinc-300 border border-zinc-800 hover:border-zinc-600'
                }`}
              >
                {category}
              </button>
            ))}
          </div>

          <div className="flex flex-wrap items-center gap-2 mt-1">
            <span className="text-xs text-zinc-500 mr-2">Marka:</span>
            {brandOptions.map((brand) => (
              <button
                key={brand}
                onClick={() => setSelectedBrand(brand)}
                className={`px-3 py-1 rounded-md text-xs font-medium transition cursor-pointer ${
                  selectedBrand === brand
                    ? 'bg-zinc-100 text-zinc-950'
                    : 'bg-zinc-900/60 text-zinc-400 border border-zinc-800 hover:text-white'
                }`}
              >
                {brand}
              </button>
            ))}
          </div>
        </div>

        {filteredProducts.length === 0 ? (
          <div className="text-center py-20 border border-dashed border-zinc-800 rounded-2xl">
            <p className="text-zinc-400 text-lg">Aradığınız kriterlere uygun ürün bulunamadı.</p>
            <button
              onClick={() => {
                setSelectedCategory('Tümü');
                setSelectedBrand('Tümü');
                setSearchQuery('');
              }}
              className="mt-4 px-5 py-2 bg-red-600 hover:bg-red-700 text-white rounded-lg text-sm font-medium transition cursor-pointer"
            >
              Filtreleri Temizle
            </button>
          </div>
        ) : (
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-6">
            {filteredProducts.map((product) => {
              const totalStock = product.variants.reduce((sum, v) => sum + (v.stock || 0), 0);
              return (
                <div
                  key={product.id}
                  className="group bg-zinc-900/70 border border-zinc-800 hover:border-red-600/50 rounded-2xl overflow-hidden flex flex-col justify-between transition"
                >
                  <div className="h-48 bg-gradient-to-br from-zinc-800 to-zinc-900 flex items-center justify-center relative overflow-hidden">
                    {product.image_url ? (
                      <img
                        src={product.image_url}
                        alt={product.name}
                        className="w-full h-full object-cover group-hover:scale-105 transition"
                      />
                    ) : (
                      <div className="text-center p-6">
                        <div className="w-16 h-16 mx-auto rounded-2xl bg-zinc-950/60 border border-zinc-700/60 flex items-center justify-center text-red-500 font-black text-xl group-hover:scale-105 transition">
                          {product.brand.slice(0, 2).toUpperCase()}
                        </div>
                        <span className="mt-2 inline-block text-[11px] text-zinc-400">
                          {product.variants.length} varyant • Toplam stok: {totalStock}
                        </span>
                      </div>
                    )}
                    <span className="absolute top-3 left-3 px-2.5 py-1 rounded-md bg-zinc-950/80 text-xs font-semibold text-zinc-300 border border-zinc-700">
                      {product.brand}
                    </span>
                    <span className="absolute top-3 right-3 px-2.5 py-1 rounded-md bg-red-600/15 text-xs font-medium text-red-400">
                      {product.category}
                    </span>
                  </div>

                  <div className="p-5 flex-1 flex flex-col">
                    <h3 className="text-lg font-bold text-white leading-snug">{product.name}</h3>
                    <p className="mt-2 text-sm text-zinc-400 line-clamp-2 flex-1">
                      {product.description}
                    </p>

                    <div className="mt-5 flex items-center justify-between pt-4 border-t border-zinc-800">
                      <div>
                        <span className="text-xs text-zinc-500 block">Fiyat</span>
                        <span className="text-xl font-extrabold text-white">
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
                              className="p-2.5 bg-zinc-950 hover:bg-zinc-800 border border-zinc-800 hover:border-zinc-600 text-zinc-300 hover:text-white rounded-xl transition cursor-pointer"
                            >
                              <Pencil className="w-4 h-4" />
                            </button>
                            <button
                              type="button"
                              onClick={() => handleArchiveProduct(product.id)}
                              title="Ürünü Gizle / Sil"
                              className="p-2.5 bg-zinc-950 hover:bg-red-950/60 border border-zinc-800 hover:border-red-600/50 text-zinc-400 hover:text-red-400 rounded-xl transition cursor-pointer"
                            >
                              <Trash2 className="w-4 h-4" />
                            </button>
                          </>
                        )}
                        <button
                          type="button"
                          onClick={() => openProductModal(product)}
                          className="px-4 py-2.5 bg-red-600 hover:bg-red-700 text-white text-sm font-semibold rounded-xl transition cursor-pointer"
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

      {activeProduct && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/75 backdrop-blur-sm p-4">
          <div className="bg-zinc-900 border border-zinc-700 rounded-2xl max-w-md w-full p-6 relative shadow-2xl overflow-hidden max-h-[90vh] overflow-y-auto">
            <button
              onClick={() => setActiveProduct(null)}
              className="absolute top-4 right-4 z-10 bg-zinc-950/80 text-zinc-300 hover:text-white p-1.5 rounded-full cursor-pointer"
            >
              <X className="w-5 h-5" />
            </button>

            {activeProduct.image_url && (
              <img
                src={activeProduct.image_url}
                alt={activeProduct.name}
                className="w-full h-48 object-cover rounded-xl mb-4 border border-zinc-800"
              />
            )}

            <span className="text-xs font-bold text-red-500 uppercase tracking-wider">
              {activeProduct.brand} • {activeProduct.category}
            </span>
            <h3 className="text-2xl font-bold text-white mt-1">{activeProduct.name}</h3>
            <p className="text-zinc-400 text-sm mt-2">{activeProduct.description}</p>

            <div className="mt-5">
              <label className="text-xs font-medium text-zinc-300 block mb-2">Renk</label>
              <div className="flex flex-wrap gap-2">
                {modalColors.map((color) => (
                  <button
                    key={color}
                    onClick={() => handleSelectColor(color)}
                    className={`px-3 py-1.5 rounded-lg text-sm font-medium border transition cursor-pointer ${
                      selectedColor === color
                        ? 'bg-red-600/20 border-red-500 text-white'
                        : 'bg-zinc-950 border-zinc-800 text-zinc-400 hover:border-zinc-600'
                    }`}
                  >
                    {color}
                  </button>
                ))}
              </div>
            </div>

            <div className="mt-4">
              <label className="text-xs font-medium text-zinc-300 block mb-2">Beden / Seçenek</label>
              <div className="flex flex-wrap gap-2">
                {modalSizesForColor.map((variant) => {
                  const isSelected = selectedSize === variant.size;
                  const outOfStock = variant.stock <= 0;
                  return (
                    <button
                      key={`${variant.color}-${variant.size}`}
                      onClick={() => setSelectedSize(variant.size)}
                      className={`px-3 py-1.5 rounded-lg text-sm font-medium border transition cursor-pointer ${
                        isSelected
                          ? 'bg-red-600/20 border-red-500 text-white'
                          : 'bg-zinc-950 border-zinc-800 text-zinc-400 hover:border-zinc-600'
                      } ${outOfStock ? 'opacity-60' : ''}`}
                    >
                      {variant.size}{' '}
                      <span className="text-[11px] text-zinc-400">
                        ({outOfStock ? 'Tükendi' : `${variant.stock} adet`})
                      </span>
                    </button>
                  );
                })}
              </div>
            </div>

            <div className="mt-6 pt-5 border-t border-zinc-800 flex items-center justify-between">
              <div>
                <span className="text-2xl font-extrabold text-white block">
                  {activeProduct.price.toLocaleString('tr-TR')} ₺
                </span>
                <span className="text-xs text-zinc-400">
                  {selectedVariant && selectedVariant.stock > 0
                    ? `Seçili varyant stoğu: ${selectedVariant.stock}`
                    : 'Seçili varyant stokta yok'}
                </span>
              </div>
              <button
                disabled={!selectedVariant || selectedVariant.stock <= 0}
                onClick={() => addToCart(activeProduct, selectedVariant)}
                className="flex items-center gap-2 px-5 py-3 bg-red-600 hover:bg-red-700 disabled:bg-zinc-700 disabled:cursor-not-allowed text-white font-semibold rounded-xl transition cursor-pointer"
              >
                <ShoppingCart className="w-4 h-4" />
                Sepete Ekle
              </button>
            </div>
          </div>
        </div>
      )}

      {isAdminOpen && session && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/75 backdrop-blur-sm p-4">
          <form
            onSubmit={handleSaveProduct}
            className="bg-zinc-900 border border-zinc-700 rounded-2xl max-w-2xl w-full p-6 relative shadow-2xl space-y-4 max-h-[90vh] overflow-y-auto"
          >
            <button
              type="button"
              onClick={() => {
                setIsAdminOpen(false);
                setEditingProductId(null);
              }}
              className="absolute top-4 right-4 text-zinc-400 hover:text-white cursor-pointer"
            >
              <X className="w-5 h-5" />
            </button>

            <h3 className="text-xl font-bold text-white">
              {editingProductId ? 'Ürünü ve Stokları Düzenle' : 'Varyantlı Ürün Ekle'}
            </h3>

            <input
              type="text"
              placeholder="Ürün adı (örn. LS2 Rapid II Kask)"
              value={newProduct.name}
              onChange={(e) => setNewProduct({ ...newProduct, name: e.target.value })}
              className="w-full bg-zinc-950 border border-zinc-800 rounded-xl px-3.5 py-2.5 text-sm text-white"
            />

            <div className="grid grid-cols-3 gap-3">
              <input
                type="text"
                placeholder="Marka"
                value={newProduct.brand}
                onChange={(e) => setNewProduct({ ...newProduct, brand: e.target.value })}
                className="bg-zinc-950 border border-zinc-800 rounded-xl px-3.5 py-2.5 text-sm text-white"
              />
              <select
                value={newProduct.category}
                onChange={(e) => setNewProduct({ ...newProduct, category: e.target.value })}
                className="bg-zinc-950 border border-zinc-800 rounded-xl px-3.5 py-2.5 text-sm text-white"
              >
                {CATEGORIES.filter((c) => c !== 'Tümü').map((cat) => (
                  <option key={cat} value={cat}>
                    {cat}
                  </option>
                ))}
              </select>
              <input
                type="number"
                placeholder="Fiyat (₺)"
                value={newProduct.price}
                onChange={(e) => setNewProduct({ ...newProduct, price: e.target.value })}
                className="bg-zinc-950 border border-zinc-800 rounded-xl px-3.5 py-2.5 text-sm text-white"
              />
            </div>

            <textarea
              rows={2}
              placeholder="Açıklama"
              value={newProduct.description}
              onChange={(e) => setNewProduct({ ...newProduct, description: e.target.value })}
              className="w-full bg-zinc-950 border border-zinc-800 rounded-xl px-3.5 py-2.5 text-sm text-white"
            />

            <div className="space-y-2">
              <label className="text-xs font-medium text-zinc-300 block">
                Ürün Görseli (JPG, PNG, WEBP)
              </label>
              <input
                type="file"
                accept="image/jpeg,image/png,image/webp"
                onChange={(e) => {
                  const file = e.target.files?.[0] || null;
                  setImageFile(file);
                  if (file) setImagePreview(URL.createObjectURL(file));
                }}
                className="w-full bg-zinc-950 border border-zinc-800 rounded-xl px-3 py-2 text-sm text-zinc-300"
              />
              {imagePreview && (
                <img
                  src={imagePreview}
                  alt="Önizleme"
                  className="h-32 w-full object-cover rounded-xl border border-zinc-800"
                />
              )}
            </div>

            <div className="space-y-2.5 pt-2 border-t border-zinc-800">
              <div className="flex items-center justify-between">
                <span className="text-sm font-semibold text-zinc-200">
                  Varyantlar (En az 1 zorunlu)
                </span>
                <button
                  type="button"
                  onClick={addVariantRow}
                  className="text-xs px-3 py-1.5 rounded-lg bg-zinc-800 hover:bg-zinc-700 text-white cursor-pointer"
                >
                  + Varyant Satırı Ekle
                </button>
              </div>

              {variantRows.map((row, idx) => (
                <div key={row.id || idx} className="grid grid-cols-12 gap-2 items-center">
                  <input
                    type="text"
                    placeholder="Renk"
                    value={row.color}
                    onChange={(e) => updateVariantRow(idx, 'color', e.target.value)}
                    className="col-span-4 bg-zinc-950 border border-zinc-800 rounded-xl px-3 py-2 text-sm text-white"
                  />
                  <input
                    type="text"
                    placeholder="Beden"
                    value={row.size}
                    onChange={(e) => updateVariantRow(idx, 'size', e.target.value)}
                    className="col-span-3 bg-zinc-950 border border-zinc-800 rounded-xl px-3 py-2 text-sm text-white"
                  />
                  <input
                    type="number"
                    min="0"
                    placeholder="Stok"
                    value={row.stock}
                    onChange={(e) => updateVariantRow(idx, 'stock', e.target.value)}
                    className="col-span-2 bg-zinc-950 border border-zinc-800 rounded-xl px-3 py-2 text-sm text-white"
                  />
                  <input
                    type="text"
                    placeholder="SKU"
                    value={row.sku}
                    onChange={(e) => updateVariantRow(idx, 'sku', e.target.value)}
                    className="col-span-2 bg-zinc-950 border border-zinc-800 rounded-xl px-2.5 py-2 text-sm text-white"
                  />
                  <button
                    type="button"
                    onClick={() => removeVariantRow(idx)}
                    disabled={variantRows.length === 1}
                    className="col-span-1 text-zinc-500 hover:text-red-500 disabled:opacity-30 flex justify-center cursor-pointer"
                  >
                    <Trash2 className="w-4 h-4" />
                  </button>
                </div>
              ))}
            </div>

            {adminMessage && <p className="text-sm text-amber-400">{adminMessage}</p>}

            <button
              type="submit"
              disabled={savingProduct}
              className="w-full py-3 bg-red-600 hover:bg-red-700 disabled:opacity-60 text-white font-semibold rounded-xl transition cursor-pointer"
            >
              {savingProduct
                ? 'Kaydediliyor...'
                : editingProductId
                ? 'Değişiklikleri Kaydet'
                : 'Ürünü ve Varyantları Kaydet'}
            </button>
          </form>
        </div>
      )}

      {isCartOpen && (
        <div className="fixed inset-0 z-50 flex justify-end bg-black/70 backdrop-blur-sm">
          <div className="bg-zinc-900 border-l border-zinc-800 w-full max-w-md h-full flex flex-col">
            <div className="p-5 border-b border-zinc-800 flex items-center justify-between">
              <h3 className="text-lg font-bold text-white flex items-center gap-2">
                <ShoppingCart className="w-5 h-5 text-red-500" />
                Sepetim ({totalItems})
              </h3>
              <button
                onClick={() => setIsCartOpen(false)}
                className="text-zinc-400 hover:text-white cursor-pointer"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <div className="flex-1 overflow-y-auto p-5 space-y-4">
              {orderCompleted ? (
                <div className="h-full flex flex-col items-center justify-center text-center py-12">
                  <CheckCircle2 className="w-16 h-16 text-emerald-500 mb-4" />
                  <h4 className="text-xl font-bold text-white">Siparişiniz Alındı!</h4>
                  <p className="text-sm text-zinc-400 mt-2">
                    Teşekkürler. Sipariş ve stok güncellemesi kaydedildi.
                  </p>
                </div>
              ) : cart.length === 0 ? (
                <div className="h-full flex flex-col items-center justify-center text-zinc-500">
                  <ShoppingCart className="w-12 h-12 mb-3 opacity-30" />
                  <p>Sepetiniz şu an boş.</p>
                </div>
              ) : (
                <>
                  {cart.map((item) => (
                    <div
                      key={item.cartKey}
                      className="bg-zinc-950 border border-zinc-800 rounded-xl p-4 flex items-center justify-between gap-3"
                    >
                      <div className="flex-1">
                        <h4 className="text-sm font-bold text-white">{item.name}</h4>
                        <p className="text-xs text-zinc-400 mt-0.5">
                          {item.color} • {item.size}
                        </p>
                        <p className="text-sm font-semibold text-red-400 mt-1">
                          {(item.price * item.quantity).toLocaleString('tr-TR')} ₺
                        </p>
                      </div>

                      <div className="flex items-center gap-2">
                        <button
                          onClick={() => updateQuantity(item.cartKey, -1)}
                          className="w-7 h-7 rounded-lg bg-zinc-900 border border-zinc-700 flex items-center justify-center hover:bg-zinc-800 cursor-pointer"
                        >
                          <Minus className="w-3.5 h-3.5" />
                        </button>
                        <span className="text-sm font-semibold w-5 text-center">{item.quantity}</span>
                        <button
                          onClick={() => updateQuantity(item.cartKey, 1)}
                          className="w-7 h-7 rounded-lg bg-zinc-900 border border-zinc-700 flex items-center justify-center hover:bg-zinc-800 cursor-pointer"
                        >
                          <Plus className="w-3.5 h-3.5" />
                        </button>
                        <button
                          onClick={() => removeFromCart(item.cartKey)}
                          className="ml-1 text-zinc-500 hover:text-red-500 cursor-pointer"
                        >
                          <Trash2 className="w-4 h-4" />
                        </button>
                      </div>
                    </div>
                  ))}

                  <form onSubmit={handleCheckout} className="space-y-3 pt-2 border-t border-zinc-800">
                    <input
                      type="text"
                      placeholder="Ad Soyad"
                      value={customerForm.name}
                      onChange={(e) => setCustomerForm({ ...customerForm, name: e.target.value })}
                      className="w-full bg-zinc-950 border border-zinc-800 rounded-xl px-3.5 py-2.5 text-sm text-white"
                    />
                    <input
                      type="tel"
                      placeholder="Telefon"
                      value={customerForm.phone}
                      onChange={(e) => setCustomerForm({ ...customerForm, phone: e.target.value })}
                      className="w-full bg-zinc-950 border border-zinc-800 rounded-xl px-3.5 py-2.5 text-sm text-white"
                    />
                    <textarea
                      rows={2}
                      placeholder="Teslimat adresi"
                      value={customerForm.address}
                      onChange={(e) => setCustomerForm({ ...customerForm, address: e.target.value })}
                      className="w-full bg-zinc-950 border border-zinc-800 rounded-xl px-3.5 py-2.5 text-sm text-white"
                    />
                    {orderError && <p className="text-xs text-red-400">{orderError}</p>}
                    <div className="flex items-center justify-between pt-2">
                      <span className="text-zinc-400 text-sm">Toplam Tutar</span>
                      <span className="text-xl font-extrabold text-white">
                        {totalPrice.toLocaleString('tr-TR')} ₺
                      </span>
                    </div>
                    <button
                      type="submit"
                      disabled={submittingOrder}
                      className="w-full py-3.5 bg-red-600 hover:bg-red-700 disabled:opacity-60 text-white font-bold rounded-xl transition cursor-pointer"
                    >
                      {submittingOrder ? 'Kaydediliyor...' : 'Siparişi Tamamla'}
                    </button>
                  </form>
                </>
              )}
            </div>
          </div>
        </div>
      )}

      {isLoginOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/75 backdrop-blur-sm p-4">
          <form
            onSubmit={handleAdminLogin}
            className="bg-zinc-900 border border-zinc-700 rounded-2xl max-w-sm w-full p-6 relative shadow-2xl space-y-4"
          >
            <button
              type="button"
              onClick={() => setIsLoginOpen(false)}
              className="absolute top-4 right-4 text-zinc-400 hover:text-white cursor-pointer"
            >
              <X className="w-5 h-5" />
            </button>
            <h3 className="text-xl font-bold text-white">Admin Girişi</h3>
            <input
              type="email"
              required
              placeholder="E-posta"
              value={loginForm.email}
              onChange={(e) => setLoginForm({ ...loginForm, email: e.target.value })}
              className="w-full bg-zinc-950 border border-zinc-800 rounded-xl px-3.5 py-2.5 text-sm text-white"
            />
            <input
              type="password"
              required
              placeholder="Şifre"
              value={loginForm.password}
              onChange={(e) => setLoginForm({ ...loginForm, password: e.target.value })}
              className="w-full bg-zinc-950 border border-zinc-800 rounded-xl px-3.5 py-2.5 text-sm text-white"
            />
            {loginError && <p className="text-xs text-red-400">{loginError}</p>}
            <button
              type="submit"
              disabled={loggingIn}
              className="w-full py-3 bg-red-600 hover:bg-red-700 disabled:opacity-60 text-white font-semibold rounded-xl transition cursor-pointer"
            >
              {loggingIn ? 'Giriş yapılıyor...' : 'Giriş Yap'}
            </button>
          </form>
        </div>
      )}

      <footer className="border-t border-zinc-800 bg-zinc-950 mt-16 py-10">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 flex flex-col md:flex-row items-start md:items-center justify-between gap-6">
          <div>
            <h4 className="font-bold text-white text-lg">Zafer Motorlu Araçlar</h4>
            <p className="text-sm text-zinc-400 mt-1 flex items-center gap-2">
              <MapPin className="w-4 h-4 text-red-500" />
              Menderes Mah. Girne Cad. No:70, Dulkadiroğlu / Kahramanmaraş
            </p>
          </div>
          <div className="flex items-center gap-6 text-sm text-zinc-400">
            <a
              href="https://instagram.com/zafermotor46"
              target="_blank"
              rel="noreferrer"
              className="flex items-center gap-2 hover:text-white transition"
            >
              <Instagram className="w-4 h-4 text-red-500" />
              @zafermotor46
            </a>
            <span className="flex items-center gap-2">
              <Phone className="w-4 h-4 text-red-500" />
              Mağaza Destek
            </span>
          </div>
        </div>
      </footer>
    </div>
  );
}
