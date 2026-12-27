import { supabase, isSupabaseConfigured } from './supabaseClient';

export async function uploadProductImage(file) {
  if (!isSupabaseConfigured || !supabase) {
    throw new Error('Supabase bağlantısı kurulu değil.');
  }
  if (!file) return null;

  const allowedTypes = ['image/jpeg', 'image/png', 'image/webp'];
  if (!allowedTypes.includes(file.type)) {
    throw new Error('Yalnızca JPG, PNG veya WEBP görseller yüklenebilir.');
  }

  const maxBytes = 5 * 1024 * 1024; // 5 MB
  if (file.size > maxBytes) {
    throw new Error('Görsel boyutu en fazla 5 MB olabilir.');
  }

  const ext = file.name.split('.').pop()?.toLowerCase() || 'jpg';
  const fileName = `${Date.now()}-${Math.random().toString(36).slice(2, 8)}.${ext}`;
  const filePath = `products/${fileName}`;

  const { error: uploadError } = await supabase.storage
    .from('product-images')
    .upload(filePath, file, {
      cacheControl: '3600',
      upsert: false,
    });

  if (uploadError) throw uploadError;

  const { data } = supabase.storage.from('product-images').getPublicUrl(filePath);
  return data?.publicUrl || null;
}
