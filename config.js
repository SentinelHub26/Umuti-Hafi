// Nom affiché dans l'application, et adresse du script Apps Script (se termine par /exec).
const APP_NOM = 'Umuti Hafi';
const API_URL = 'https://script.google.com/macros/s/AKfycbxq6Z_5NWx_XCEyaOPK_NBcDe7bLHEa8ch8e91t4mZSZ1T1ar1RltdGIapP_FCa4qLW/exec';
// Numéro de version, affiché dans le Guide et utilisé par sw.js : à augmenter à chaque mise en ligne.
const APP_VERSION = 29;
// Lieux proposés aux pharmacies : zones de Bujumbura, puis villes. Ajoutez ou retirez une ligne selon le besoin.
const QUARTIERS = [
  'Buterere, Bujumbura', 'Buyenzi, Bujumbura', 'Bwiza, Bujumbura', 'Cibitoke, Bujumbura', 'Gihosha, Bujumbura', 'Kamenge, Bujumbura', 'Kanyosha, Bujumbura', 'Kinama, Bujumbura', 'Kinindo, Bujumbura', 'Musaga, Bujumbura', 'Ngagara, Bujumbura', 'Nyakabiga, Bujumbura', 'Rohero, Bujumbura',
  'Bubanza', 'Bururi', 'Cankuzo', 'Cibitoke (ville)', 'Gitega', 'Karusi', 'Kayanza', 'Kirundo', 'Makamba', 'Muramvya', 'Muyinga', 'Mwaro', 'Ngozi', 'Rumonge', 'Rutana', 'Ruyigi'
];
