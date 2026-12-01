// PowerPoint既定の立体バブルを、拡散光と白い反射光に分けた球面上の補間。
// 合成資料の直接PNGから5次までの係数を求め、未使用の赤・緑・黄と負値の白でも照合した。
// 系列色そのものや画素画像を保存せず、同じ照明を任意の系列色に適用する。
const LIGHT: readonly (readonly [number, number])[] = [
  [-7.429640898, 92.600023204],
  [-26.122127389, -46.649574842],
  [7.839723534, -165.344899243],
  [32.979200061, 60.964721719],
  [0.107525479, 72.590928722],
  [-7.477036928, -15.533785319],
  [-1.221798096, 1.355038418],
  [-1.73371477, -11.479283615],
  [-0.128390824, -1.432347805],
  [1.358415543, 10.36501222],
  [0.913408106, -0.118793119],
  [12.821157204, -140.330027173],
  [34.237529125, 61.081904673],
  [-4.897318578, 121.970962972],
  [-16.289618198, -31.117733733],
  [1.331473261, -0.137119096],
  [1.932680522, 10.965905275],
  [0.485088643, -1.068671603],
  [-5.15152547, 49.231962519],
  [-8.653390534, -15.636494594],
  [-0.349610926, -0.993326851],
  [8.468866898, -92.576970432],
  [25.821337244, 46.234874573],
  [-4.110955269, 120.549992308],
  [-20.213838823, -35.700484623],
  [-1.371821317, -29.450159793],
  [1.052797204, -1.521803586],
  [1.676390618, 12.716069424],
  [0.218865403, 1.187626523],
  [0.086905818, -7.358383409],
  [-9.087747119, 93.933028492],
  [-21.006176351, -35.868288907],
  [-0.117116825, -43.870224765],
  [-0.805018701, 0.142730942],
  [-1.037957498, -8.510671671],
  [1.476963865, -14.143137612],
];

export function bubbleShade(rgb: readonly number[], x: number, y: number): number[] {
  const length = Math.hypot(x, y);
  // 輪郭付近はアンチエイリアスと背景が混ざるので、内側で確認した照明を端まで延ばす。
  if (length > 0.96) {
    x *= 0.96 / length;
    y *= 0.96 / length;
  }
  const z = Math.sqrt(Math.max(0, 1 - x * x - y * y));
  const xs = [1],
    ys = [1];
  for (let i = 1; i <= 5; i++) {
    xs.push(xs[i - 1]! * x);
    ys.push(ys[i - 1]! * y);
  }
  let diffuse = 0,
    specular = 0,
    term = 0;
  for (let k = 0; k <= 1; k++)
    for (let i = 0; i <= 5 - k; i++)
      for (let j = 0; j <= 5 - k - i; j++) {
        const weight = xs[i]! * ys[j]! * (k ? z : 1),
          light = LIGHT[term++]!;
        diffuse += weight * light[0];
        specular += weight * light[1];
      }
  return rgb.map((c) => Math.round(Math.min(255, Math.max(0, c * diffuse + 255 * specular))));
}

const textures = new WeakMap<Document, Map<string, string | undefined>>();

/** 半径によらず同じ照明を使う。多数のバブルでも同色のテクスチャは共有する。 */
export function bubbleTexture(doc: Document, hex: string): string | undefined {
  let cache = textures.get(doc);
  if (!cache) {
    cache = new Map();
    textures.set(doc, cache);
  }
  if (cache.has(hex)) return cache.get(hex);
  let texture: string | undefined;
  try {
    const canvas = doc.createElement("canvas");
    const resolution = 256;
    canvas.width = canvas.height = resolution;
    const ctx = canvas.getContext("2d");
    if (ctx) {
      const pixels = ctx.createImageData(resolution, resolution);
      const rgb = [0, 2, 4].map((i) => Number.parseInt(hex.slice(i, i + 2), 16));
      for (let y = 0; y < resolution; y++)
        for (let x = 0; x < resolution; x++) {
          const u = ((x + 0.5) * 2) / resolution - 1,
            v = ((y + 0.5) * 2) / resolution - 1;
          const radius = Math.hypot(u, v);
          if (radius >= 1) continue;
          const offset = (y * resolution + x) * 4;
          pixels.data.set(bubbleShade(rgb, u, v), offset);
          pixels.data[offset + 3] = Math.round(Math.min(1, ((1 - radius) * resolution) / 2) * 255);
        }
      ctx.putImageData(pixels, 0, 0);
      texture = canvas.toDataURL("image/png");
    }
  } catch {
    // CanvasのないDOM環境では平面の描画を残す。
  }
  if (cache.size >= 64) cache.delete(cache.keys().next().value!);
  cache.set(hex, texture);
  return texture;
}
