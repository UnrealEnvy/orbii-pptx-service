const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");

// Icon library imports
const fa = require("react-icons/fa");
const gi = require("react-icons/gi");
const hi = require("react-icons/hi");
const md = require("react-icons/md");
const bs = require("react-icons/bs");

const ICON_MAP = {
  // Font Awesome
  FaAtom: fa.FaAtom, FaBook: fa.FaBook, FaFlask: fa.FaFlask,
  FaMicroscope: fa.FaMicroscope, FaBrain: fa.FaBrain, FaRocket: fa.FaRocket,
  FaStar: fa.FaStar, FaHeart: fa.FaHeart, FaTree: fa.FaTree,
  FaGlobe: fa.FaGlobe, FaMusic: fa.FaMusic, FaPalette: fa.FaPalette,
  FaCode: fa.FaCode, FaCalculator: fa.FaCalculator, FaHistory: fa.FaHistory,
  FaLandmark: fa.FaLandmark, FaLeaf: fa.FaLeaf, FaFire: fa.FaFire,
  FaDog: fa.FaDog, FaBug: fa.FaBug, FaSeedling: fa.FaSeedling,
  FaSun: fa.FaSun, FaMoon: fa.FaMoon, FaSnowflake: fa.FaSnowflake,
  FaBolt: fa.FaBolt, FaShieldAlt: fa.FaShieldAlt, FaTrophy: fa.FaTrophy,
  FaMedal: fa.FaMedal, FaClock: fa.FaClock, FaFlag: fa.FaFlag,
  FaChartBar: fa.FaChartBar, FaGraduationCap: fa.FaGraduationCap,
  FaSchool: fa.FaSchool, FaPencilAlt: fa.FaPencilAlt,
  FaLightbulb: fa.FaLightbulb, FaSearch: fa.FaSearch,
  FaUsers: fa.FaUsers, FaChild: fa.FaChild, FaHandshake: fa.FaHandshake,
  FaMapMarker: fa.FaMapMarkerAlt, FaPaw: fa.FaPaw, FaDna: fa.FaDna,
  FaWater: fa.FaWater, FaMountain: fa.FaMountain,
  // Game Icons
  GiLion: gi.GiLion, GiElephant: gi.GiElephant, GiDolphin: gi.GiDolphin,
  GiButterfly: gi.GiButterfly, GiDinosaur: gi.GiDinosaur,
  GiVolcano: gi.GiVolcano, GiPlanet: gi.GiPlanet, GiDna2: gi.GiDna2,
  GiMicroscope: gi.GiMicroscope, GiChemicalDrop: gi.GiChemicalDrop,
  GiSolarSystem: gi.GiSolarSystem, GiAncientColumns: gi.GiAncientColumns,
  // Hero Icons
  HiLightBulb: hi.HiLightBulb, HiAcademicCap: hi.HiAcademicCap,
  HiBeaker: hi.HiBeaker, HiGlobe: hi.HiGlobe, HiUsers: hi.HiUsers,
  HiStar: hi.HiStar,
  // Material Design
  MdScience: md.MdScience, MdHistory: md.MdHistory, MdNature: md.MdNature,
  MdMusicNote: md.MdMusicNote, MdSportsBasketball: md.MdSportsBasketball,
};

async function iconToBase64(iconName, color = "#FFFFFF", size = 256) {
  const IconComponent = ICON_MAP[iconName] || fa.FaStar;
  const svg = ReactDOMServer.renderToStaticMarkup(
    React.createElement(IconComponent, { color, size: String(size) })
  );
  const pngBuffer = await sharp(Buffer.from(svg)).png().toBuffer();
  return "image/png;base64," + pngBuffer.toString("base64");
}

module.exports = { iconToBase64 };
