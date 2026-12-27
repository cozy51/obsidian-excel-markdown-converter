/** Vaultへの保存先が決まった後に置き換える目印（私用領域の文字を使い、本文と衝突しないようにする） */
export const imageToken = (i: number, ext: string): string => `\uE000img${i}\uE001.${ext}`;
export const META_TOKEN = "\uE000meta\uE001";
