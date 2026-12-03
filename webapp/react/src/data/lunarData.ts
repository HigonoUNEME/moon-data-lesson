import { LunarFeature } from '../types';

/**
 * 3D月球儀の「地点名ヒント」に出す地点。持つのは名前と座標だけ（2026-12-03）。
 * 座標は、各行の右に示した出典の値（北緯・東経が正）。値を足したり直したりするときは、
 * 出典を開いて確かめ、確かめられないものは載せない。
 *
 * LROC   : https://lroc.im-ldi.com/images/<番号>（938 は Spacecraft Related Coordinates - 2016 Update）
 * NSSDC  : https://nssdc.gsfc.nasa.gov/planetary/lunar/<ページ名>.html
 * GAZ    : IAU/USGS 地名辞典 https://planetarynames.wr.usgs.gov/Feature/<番号>（各ページの1組目の値）
 * BULOW  : Bulow ほか (2005) JGR, Table 6 の Nakamura (2005) の推定値
 */
export const LUNAR_SITES: LunarFeature[] = [
  // 着陸地点
  { id: 'apollo-11', name: 'Apollo 11', nameJa: 'アポロ11号', category: 'missions', latitude: 0.67416, longitude: 23.47314 }, // LROC 938
  { id: 'apollo-12', name: 'Apollo 12', nameJa: 'アポロ12号', category: 'missions', latitude: -3.0128, longitude: -23.4219 }, // LROC 938
  { id: 'apollo-14', name: 'Apollo 14', nameJa: 'アポロ14号', category: 'missions', latitude: -3.64589, longitude: -17.47194 }, // LROC 938
  { id: 'apollo-15', name: 'Apollo 15', nameJa: 'アポロ15号', category: 'missions', latitude: 26.13239, longitude: 3.6333 }, // LROC 938
  { id: 'apollo-16', name: 'Apollo 16', nameJa: 'アポロ16号', category: 'missions', latitude: -8.9734, longitude: 15.5011 }, // LROC 938
  { id: 'apollo-17', name: 'Apollo 17', nameJa: 'アポロ17号', category: 'missions', latitude: 20.1911, longitude: 30.7723 }, // LROC 938
  { id: 'slim-jaxa', name: 'SLIM', nameJa: 'SLIM', category: 'missions', latitude: -13.316, longitude: 25.251 }, // LROC 1358
  { id: 'change-4', name: "Chang'e 4", nameJa: '嫦娥4号', category: 'missions', latitude: -45.457, longitude: 177.589 }, // LROC 1087
  { id: 'change-5', name: "Chang'e 5", nameJa: '嫦娥5号', category: 'missions', latitude: 43.0576, longitude: -51.9161 }, // LROC 1172
  { id: 'change-6', name: "Chang'e 6", nameJa: '嫦娥6号', category: 'missions', latitude: -41.6385, longitude: -153.9852 }, // LROC 1374
  { id: 'chandrayaan-3', name: 'Chandrayaan-3', nameJa: 'チャンドラヤーン3号', category: 'missions', latitude: -69.3741, longitude: 32.32 }, // LROC 1314
  { id: 'luna-9', name: 'Luna 9', nameJa: 'ルナ9号', category: 'missions', latitude: 7.08, longitude: -64.37 }, // NSSDC lunarussr
  { id: 'luna-16', name: 'Luna 16', nameJa: 'ルナ16号', category: 'missions', latitude: -0.5137, longitude: 56.3638 }, // LROC 938
  { id: 'surveyor-3', name: 'Surveyor 3', nameJa: 'サーベイヤー3号', category: 'missions', latitude: -3.0162, longitude: -23.418 }, // LROC 938

  // クレーター
  { id: 'crater-tycho', name: 'Tycho', nameJa: 'ティコ・クレーター', category: 'craters', latitude: -43.3, longitude: -11.22 }, // GAZ 6163
  { id: 'crater-copernicus', name: 'Copernicus', nameJa: 'コペルニクス・クレーター', category: 'craters', latitude: 9.62, longitude: -20.08 }, // GAZ 1296
  { id: 'crater-kepler', name: 'Kepler', nameJa: 'ケプラー・クレーター', category: 'craters', latitude: 8.12, longitude: -38.01 }, // GAZ 2990
  { id: 'crater-aristarchus', name: 'Aristarchus', nameJa: 'アリスタルコス・クレーター', category: 'craters', latitude: 23.73, longitude: -47.49 }, // GAZ 380
  { id: 'crater-clavius', name: 'Clavius', nameJa: 'クラビウス・クレーター', category: 'craters', latitude: -58.62, longitude: -14.73 }, // GAZ 1236
  { id: 'crater-shackleton', name: 'Shackleton', nameJa: 'シャックルトン・クレーター', category: 'craters', latitude: -89.67, longitude: 129.78 }, // GAZ 5450
  { id: 'crater-plato', name: 'Plato', nameJa: 'プラトー・クレーター', category: 'craters', latitude: 51.62, longitude: -9.38 }, // GAZ 4757
  { id: 'crater-giordano-bruno', name: 'Giordano Bruno', nameJa: 'ジョルダーノ・ブルーノ・クレーター', category: 'craters', latitude: 35.97, longitude: 102.89 }, // GAZ 2172
  { id: 'res-cabeus', name: 'Cabeus', nameJa: 'カベウス・クレーター', category: 'craters', latitude: -85.33, longitude: -42.13 }, // GAZ 953
  { id: 'res-shoemaker', name: 'Shoemaker', nameJa: 'シューメーカー・クレーター', category: 'craters', latitude: -88.14, longitude: 45.91 }, // GAZ 5494
  { id: 'res-faustini', name: 'Faustini', nameJa: 'ファウスティーニ・クレーター', category: 'craters', latitude: -87.18, longitude: 84.31 }, // GAZ 1919

  // 月の海
  { id: 'mare-tranquillitatis', name: 'Mare Tranquillitatis', nameJa: '静かの海', category: 'maria', latitude: 8.35, longitude: 30.83 }, // GAZ 3691
  { id: 'mare-imbrium', name: 'Mare Imbrium', nameJa: '雨の海', category: 'maria', latitude: 34.72, longitude: -14.91 }, // GAZ 3678
  { id: 'oceanus-procellarum', name: 'Oceanus Procellarum', nameJa: '嵐の大洋', category: 'maria', latitude: 20.67, longitude: -56.68 }, // GAZ 4395
  { id: 'mare-serenitatis', name: 'Mare Serenitatis', nameJa: '晴れの海', category: 'maria', latitude: 27.29, longitude: 18.36 }, // GAZ 3686
  { id: 'mare-crisium', name: 'Mare Crisium', nameJa: '危機の海', category: 'maria', latitude: 16.18, longitude: 59.1 }, // GAZ 3671
  { id: 'mare-orientale', name: 'Mare Orientale', nameJa: '東の海', category: 'maria', latitude: -19.87, longitude: -94.67 }, // GAZ 3685

  // 月震の震源と人工衝突
  { id: 'quake-a1-deep', name: 'Deep moonquake nest A1', nameJa: '深発月震の震源 A1', category: 'moonquakes', latitude: -15.7, longitude: -36.6 }, // BULOW
  { id: 'quake-sivb-13-impact', name: 'Apollo 13 S-IVB impact', nameJa: 'アポロ13号 S-IVB の衝突地点', category: 'moonquakes', latitude: -2.555, longitude: -27.8875 }, // NSSDC apollo_impact
];
