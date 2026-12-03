/** 地点名ヒントに出す地点。持つのは名前と座標だけ。 */
export interface LunarFeature {
  id: string;
  name: string;
  nameJa: string;
  category: string;
  latitude: number;
  longitude: number;
}

export interface MoonViewerSettings {
  autoRotate: boolean;
  rotationSpeed: number;
  wireframe: boolean;
  lightIntensity: number;
  /** 月の自転角（0〜360度）。太陽は世界座標で固定し、この角度だけ月本体を回すことで昼夜が
   *  移り変わる（＝「1日の温度アニメーション」のどのフレームを見せるかも、この角度から決まる）。
   *  旧「太陽光照射角」を統合したもの（自転と昼夜を別々の概念にしないための単純化）。 */
  moonRotationDeg: number;
  selectedCategoryFilter: string | 'all';
  /** 月面にデータ層（例：1日の温度差）を半透明で重ねるか（requirements_v3.3 続き・地球の風 Phase1） */
  showDataLayer: boolean;
  /** 表示中のデータ層のキー（site_environment.csv の列名、または 'diurnal_temp'＝1日のアニメーション） */
  dataLayerKey: string;
  /** 月の実写テクスチャ（色）を表示するか。オフにすると素の灰色の球になり、データ層の色が
   *  月面写真自体の色と紛れない（「月の色なのかデータなのか分からない」という指摘への対応）。 */
  showMoonTexture: boolean;
  /** 既知地点の名前・カテゴリ（「🌕 衝突クレーター」など）をホバー・ピンカードに出すか。
   *  既定はオフ（授業で「氷＝南極」を先に見せないため）。オフの間は、既知地点の近くをクリックしたときの
   *  カメラの自動ズームも行わない。 */
  showFeatureHints: boolean;
}
