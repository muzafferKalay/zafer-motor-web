import { supabase } from './supabaseClient';

async function compressImage(file, maxWidth = 1200, quality = 0.8) {
  if (!file.type.startsWith('image/') || file.type === 'image/gif') {
    return { blob: file, ext: file.name.split('.').pop() || 'bin', contentType: file.type };
  }

  const bitmap = await createImageBitmap(file);
  const scale = Math.min(1, maxWidth / bitmap.width);
  const width = Math.round(bitmap.width * scale);
  const height = Math.round(bitmap.height * scale);

  const canvas = document.createElement('canvas');
  canvas.width = width;
  canvas.height = height;
  const ctx = canvas.getContext('2d');
  ctx.drawImage(bitmap, 0, 0, width, height);
  bitmap.close?.();

  const blob = await new Promise((resolve) =>
    canvas.toBlob(resolve, 'image/webp', quality)
  );

  if (!blob) {
    return { blob: file, ext: file.name.split('.').pop() || 'jpg', contentType: file.type };
  }

  return { blob, ext: 'webp', contentType: 'image/webp' };
}

export async function uploadProductImage(file) {
  const { blob, ext, contentType } = await compressImage(file);
  const fileName = `${Date.now()}-${Math.random().toString(36).slice(2, 8)}.${ext}`;
  const filePath = `products/${fileName}`;

  const { error: uploadErr } = await supabase.storage
    .from('product-images')
    .upload(filePath, blob, {
      contentType,
      cacheControl: '31536000',
      upsert: false,
    });

  if (uploadErr) throw uploadErr;

  const { data } = supabase.storage.from('product-images').getPublicUrl(filePath);
  return data.publicUrl;
}
