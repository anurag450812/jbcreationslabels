// Priority label list
let PRIORITY_LABELS = [
    '0baby_1',
    '0baby_1,2,11,12',
    '0baby_2,3,8,13',
    '0baby_30',
    '0baby_7,22,25,31',
    '0baby_8',
    'bd18',
    'bd21',
    'bd25',
    'bd31',
    'bd33',
    'bd34',
    'bd35',
    'bd39',
    'bd40',
    'bd46',
    'bd53',
    'bd57',
    'ch-bd58',
    'ch-bd62',
    'ch-bd64',
    'ch-bd78',
    'ch-bd84',
    'ch-fk21',
    'ch-fk28',
    'ch-fk30',
    'ch-fk45',
    'ch-fk48',
    'ch-hr31',
    'ch-ml24',
    'ch-ml26',
    'ch-ml33',
    'ch-ml38',
    'ch-ml40',
    'ch-ml41',
    'ch-ml46',
    'ch-pr01',
    'ch-pr02',
    'ch-pr03',
    'ch-rk31',
    'ch-sv21',
    'fk04',
    'gn31',
    'gn35',
    'gn42',
    'gn46',
    'hanuman01',
    'hanuman02',
    'hanuman03',
    'hr28',
    'jesus08',
    'jesus26',
    'jesus27',
    'kn13',
    'md23',
    'ml03',
    'ml05',
    'ml08',
    'ml09',
    'ml16',
    'ml17',
    'ml19',
    'ml53',
    'ml55',
    'rk028',
    'rk07',
    'rk09',
    'rk10',
    'rk15',
    'rk20',
    'rk21',
    'rk27',
    'rk29',
    'sv01',
    'sv04',
    'sv12',
    'sv19',
    'sv23',
    'sv24',
    'bd38',
    'ch-rk33',
    'hr25',
    'rk23',
    'rk69',
    'rk77',
    'rk88'
];

// SKU list for Daily Parchi extraction
let SKU_LIST = [
    '0baby_1', '0baby_1,12,19,24', '0baby_1,2,11,12', '0baby_1,2,12,19', '0baby_1,2,12,24', '0baby_1,2,19,24', '0baby_1,2,8,12', '0baby_1,2,8,19', '0baby_1,2,8,24', '0baby_1,21,27,30', '0baby_1,8,12,19', '0baby_1,8,12,24', '0baby_1,8,19,24',
    '0baby_10', '0baby_11', '0baby_12,14,23,24', '0baby_12', '0baby_13', '0baby_14', '0baby_15,18,24,28', '0baby_15', '0baby_16', '0baby_17', '0baby_18,25,29,30', '0baby_18', '0baby_19',
    '0baby_2', '0baby_2,12,19,24', '0baby_2,3,8,13', '0baby_2,8,12,19', '0baby_2,8,12,24', '0baby_2,8,19,24', '0baby_20', '0baby_21', '0baby_22', '0baby_23', '0baby_24', '0baby_25', '0baby_26', '0baby_27', '0baby_28', '0baby_29',
    '0baby_3', '0baby_30', '0baby_31', '0baby_32', '0baby_33', '0baby_4', '0baby_5', '0baby_6', '0baby_7,22,25,31', '0baby_7', '0baby_8,12,19,24', '0baby_8', '0baby_9',
    '0shopbaby_1', '0shopbaby_1,12,19,24', '0shopbaby_1,2,11,12', '0shopbaby_1,2,12,19', '0shopbaby_1,2,12,24', '0shopbaby_1,2,19,24', '0shopbaby_1,2,8,12', '0shopbaby_1,2,8,19', '0shopbaby_1,2,8,24', '0shopbaby_1,21,27,30', '0shopbaby_1,8,12,19', '0shopbaby_1,8,12,24', '0shopbaby_1,8,19,24',
    '0shopbaby_10', '0shopbaby_11', '0shopbaby_12,14,23,24', '0shopbaby_12', '0shopbaby_13', '0shopbaby_14', '0shopbaby_15,18,24,28', '0shopbaby_15', '0shopbaby_16', '0shopbaby_17', '0shopbaby_18,25,29,30', '0shopbaby_18', '0shopbaby_19',
    '0shopbaby_2', '0shopbaby_2,12,19,24', '0shopbaby_2,3,8,13', '0shopbaby_2,8,12,19', '0shopbaby_2,8,12,24', '0shopbaby_2,8,19,24', '0shopbaby_20', '0shopbaby_21', '0shopbaby_22', '0shopbaby_23', '0shopbaby_24', '0shopbaby_25', '0shopbaby_26', '0shopbaby_27', '0shopbaby_28', '0shopbaby_29',
    '0shopbaby_3', '0shopbaby_30', '0shopbaby_31', '0shopbaby_32', '0shopbaby_33', '0shopbaby_4', '0shopbaby_5', '0shopbaby_6', '0shopbaby_7,22,25,31', '0shopbaby_7', '0shopbaby_8,12,19,24', '0shopbaby_8', '0shopbaby_9',
    '1Moti_10,11,17,23,25,29', '1Moti_12,21,22,23,25,28', '1Moti_15,21,22,28,29,31', '1Moti_2,3,5,11,27,33', '1Moti_4,6,8,16,18,19', '1Moti_9,13,15,21,26,32', '1Moti_9,17,20,25,30,31',
    '1shopmoti_10,11,17,23,25,29', '1shopmoti_12,21,22,23,25,28', '1shopmoti_15,21,22,28,29,31', '1shopmoti_2,3,5,11,27,33', '1shopmoti_4,6,8,16,18,19', '1shopmoti_9,13,15,21,26,32', '1shopmoti_9,17,20,25,30,31',
    'art01', 'art02', 'art03', 'art04',
    'bd01', 'bd02', 'bd03', 'bd04', 'bd05', 'bd06', 'bd07', 'bd08', 'bd09', 'bd10', 'bd100', 'bd11', 'bd12', 'bd13', 'bd14', 'bd15', 'bd16', 'bd17', 'bd18', 'bd19', 'bd20', 'bd21', 'bd22', 'bd23', 'bd24', 'bd25', 'bd26', 'bd27', 'bd28', 'bd29', 'bd30', 'bd31', 'bd32', 'bd33', 'bd34', 'bd35', 'bd36', 'bd37', 'bd38', 'bd39', 'bd40', 'bd41', 'bd42', 'bd43', 'bd44', 'bd45', 'bd46', 'bd47', 'bd48', 'bd49', 'bd50', 'bd51', 'bd52', 'bd53', 'bd54', 'bd55', 'bd56', 'bd57', 'bd97', 'bd98', 'bd99',
    'ch-bd101', 'ch-bd102', 'ch-bd103', 'ch-bd104', 'ch-bd58', 'ch-bd59', 'ch-bd60', 'ch-bd61', 'ch-bd62', 'ch-bd63', 'ch-bd64', 'ch-bd65', 'ch-bd66', 'ch-bd67', 'ch-bd68', 'ch-bd69', 'ch-bd70', 'ch-bd71', 'ch-bd72', 'ch-bd73', 'ch-bd74', 'ch-bd75', 'ch-bd76', 'ch-bd77', 'ch-bd78', 'ch-bd79', 'ch-bd80', 'ch-bd81', 'ch-bd82', 'ch-bd83', 'ch-bd84', 'ch-bd85', 'ch-bd86', 'ch-bd87', 'ch-bd88', 'ch-bd89', 'ch-bd90', 'ch-bd91', 'ch-bd92', 'ch-bd93', 'ch-bd94', 'ch-bd95', 'ch-bd96',
    'ch-fk11', 'ch-fk12', 'ch-fk13', 'ch-fk14', 'ch-fk15', 'ch-fk16', 'ch-fk17', 'ch-fk18', 'ch-fk19', 'ch-fk20', 'ch-fk21', 'ch-fk22', 'ch-fk23', 'ch-fk24', 'ch-fk25', 'ch-fk26', 'ch-fk27', 'ch-fk28', 'ch-fk29', 'ch-fk30', 'ch-fk31', 'ch-fk32', 'ch-fk33', 'ch-fk34', 'ch-fk35', 'ch-fk36', 'ch-fk37', 'ch-fk38', 'ch-fk39', 'ch-fk40', 'ch-fk41', 'ch-fk42', 'ch-fk43', 'ch-fk44', 'ch-fk45', 'ch-fk46', 'ch-fk47', 'ch-fk48', 'ch-fk49', 'ch-fk50', 'ch-fk51', 'ch-fk52', 'ch-fk53', 'ch-fk54', 'ch-fk55', 'ch-fk56', 'ch-fk57', 'ch-fk58', 'ch-fk59', 'ch-fk60', 'ch-fk61', 'ch-fk62', 'ch-fk63', 'ch-fk64', 'ch-fk65',
    'ch-gn49', 'ch-gn50', 'ch-gn51', 'ch-gn52', 'ch-gn53', 'ch-gn54',
    'ch-hr30', 'ch-hr31', 'ch-hr32', 'ch-hr33', 'ch-hr34', 'ch-hr35',
    'ch-kn21', 'ch-kn22', 'ch-kn23', 'ch-kn24', 'ch-kn25', 'ch-kn26', 'ch-kn27',
    'ch-mata20',
    'ch-md24', 'ch-md25', 'ch-md26', 'ch-md27', 'ch-md28', 'ch-md29', 'ch-md30', 'ch-md31', 'ch-md32', 'ch-md33', 'ch-md34', 'ch-md35', 'ch-md36', 'ch-md37', 'ch-md38', 'ch-md39', 'ch-md40', 'ch-md41', 'ch-md42', 'ch-md43', 'ch-md44', 'ch-md45', 'ch-md46', 'ch-md47', 'ch-md48', 'ch-md49', 'ch-md50', 'ch-md51', 'ch-md52', 'ch-md53', 'ch-md54', 'ch-md55', 'ch-md56', 'ch-md57', 'ch-md58', 'ch-md59', 'ch-md60', 'ch-md61', 'ch-md62', 'ch-md63', 'ch-md64', 'ch-md65', 'ch-md66', 'ch-md67', 'ch-md68', 'ch-md69',
    'ch-ml24', 'ch-ml25', 'ch-ml26', 'ch-ml27', 'ch-ml28', 'ch-ml29', 'ch-ml30', 'ch-ml31', 'ch-ml32', 'ch-ml33', 'ch-ml34', 'ch-ml35', 'ch-ml36', 'ch-ml37', 'ch-ml38', 'ch-ml39', 'ch-ml40', 'ch-ml41', 'ch-ml42', 'ch-ml43', 'ch-ml44', 'ch-ml45', 'ch-ml46', 'ch-ml47', 'ch-ml48', 'ch-ml49', 'ch-ml50', 'ch-ml51', 'ch-ml58', 'ch-ml59',
    'ch-pr01', 'ch-pr02', 'ch-pr03',
    'ch-rk31', 'ch-rk32', 'ch-rk33', 'ch-rk34', 'ch-rk35', 'ch-rk36', 'ch-rk37', 'ch-rk38', 'ch-rk39', 'ch-rk40', 'ch-rk41', 'ch-rk42', 'ch-rk43', 'ch-rk44', 'ch-rk45', 'ch-rk46', 'ch-rk47', 'ch-rk48', 'ch-rk49', 'ch-rk50', 'ch-rk51', 'ch-rk52', 'ch-rk53', 'ch-rk69', 'ch-rk70', 'ch-rk71', 'ch-rk72', 'ch-rk73', 'ch-rk74', 'ch-rk76', 'ch-rk77', 'ch-rk78', 'ch-rk79', 'ch-rk80', 'ch-rk81', 'ch-rk82',
    'ch-saras11', 'ch-saras12',
    'ch-sv21', 'ch-sv22', 'ch-sv26', 'ch-sv27', 'ch-sv28',
    'dr01', 'dr02', 'dr03', 'dr04', 'dr05', 'dr06', 'dr07', 'dr08', 'dr09', 'dr10', 'dr11', 'dr12', 'dr13', 'dr14', 'dr15', 'dr16', 'dr17', 'dr18', 'dr19', 'dr20', 'dr21', 'dr22', 'dr23', 'dr24', 'dr25', 'dr26', 'dr27', 'dr28', 'dr29', 'dr30', 'dr31', 'dr32', 'dr33', 'dr34', 'dr35', 'dr36', 'dr37', 'dr38', 'dr39', 'dr40', 'dr41', 'dr42', 'dr43',
    'fk01', 'fk02', 'fk03', 'fk04', 'fk05', 'fk06', 'fk07', 'fk08', 'fk09', 'fk10',
    'fr-bd105', 'fr-bd106', 'fr-bd107', 'fr-bd108', 'fr-bd109', 'fr-bd110', 'fr-bd111', 'fr-bd112', 'fr-bd113', 'fr-bd114', 'fr-bd115', 'fr-bd116', 'fr-bd117', 'fr-bd118', 'fr-bd119', 'fr-bd120', 'fr-bd121', 'fr-bd122', 'fr-bd123', 'fr-bd124', 'fr-bd125', 'fr-bd126', 'fr-bd127', 'fr-bd128', 'fr-bd129', 'fr-bd130', 'fr-bd131', 'fr-bd132', 'fr-bd133', 'fr-bd134', 'fr-bd135', 'fr-bd136', 'fr-bd137', 'fr-bd138', 'fr-bd139', 'fr-bd140', 'fr-bd141', 'fr-bd142', 'fr-bd143', 'fr-bd144',
    'fr-fk100', 'fr-fk101', 'fr-fk102', 'fr-fk103', 'fr-fk104', 'fr-fk105', 'fr-fk106', 'fr-fk107', 'fr-fk108', 'fr-fk109', 'fr-fk110', 'fr-fk111', 'fr-fk112', 'fr-fk113', 'fr-fk114', 'fr-fk115', 'fr-fk66', 'fr-fk67', 'fr-fk68', 'fr-fk69', 'fr-fk70', 'fr-fk71', 'fr-fk72', 'fr-fk73', 'fr-fk74', 'fr-fk75', 'fr-fk76', 'fr-fk77', 'fr-fk78', 'fr-fk79', 'fr-fk80', 'fr-fk81', 'fr-fk82', 'fr-fk83', 'fr-fk84', 'fr-fk85', 'fr-fk86', 'fr-fk87', 'fr-fk88', 'fr-fk89', 'fr-fk90', 'fr-fk91', 'fr-fk92', 'fr-fk93', 'fr-fk94', 'fr-fk95', 'fr-fk96', 'fr-fk97', 'fr-fk98', 'fr-fk99',
    'fr-gn55', 'fr-gn56', 'fr-gn57', 'fr-gn58', 'fr-gn59', 'fr-gn60',
    'fr-kn28', 'fr-kn29', 'fr-kn30', 'fr-kn31', 'fr-kn32', 'fr-kn33', 'fr-kn34',
    'fr-mata21',
    'fr-md70', 'fr-md71', 'fr-md72', 'fr-md73', 'fr-md74', 'fr-md75', 'fr-md76', 'fr-md77', 'fr-md78', 'fr-md79', 'fr-md80', 'fr-md81',
    'fr-ml60', 'fr-ml61', 'fr-ml62', 'fr-ml63', 'fr-ml64', 'fr-ml65', 'fr-ml66', 'fr-ml67', 'fr-ml68', 'fr-ml69', 'fr-ml70', 'fr-ml71', 'fr-ml72', 'fr-ml73', 'fr-ml74', 'fr-ml75', 'fr-ml76',
    'fr-pr13', 'fr-pr14', 'fr-pr15',
    'fr-rk100', 'fr-rk101', 'fr-rk102', 'fr-rk103', 'fr-rk104', 'fr-rk105', 'fr-rk106', 'fr-rk107', 'fr-rk108', 'fr-rk109', 'fr-rk110', 'fr-rk111', 'fr-rk112', 'fr-rk113', 'fr-rk114', 'fr-rk115', 'fr-rk116', 'fr-rk117', 'fr-rk118', 'fr-rk92', 'fr-rk93', 'fr-rk94', 'fr-rk95', 'fr-rk96', 'fr-rk97', 'fr-rk98', 'fr-rk99',
    'fr-sv69', 'fr-sv70', 'fr-sv71', 'fr-sv72', 'fr-sv73',
    'gn01', 'gn02', 'gn03', 'gn04', 'gn05', 'gn06', 'gn07', 'gn08', 'gn09', 'gn10', 'gn11', 'gn12', 'gn13', 'gn14', 'gn15', 'gn16', 'gn17', 'gn18', 'gn19', 'gn20', 'gn21', 'gn22', 'gn23', 'gn24', 'gn25', 'gn26', 'gn27', 'gn28', 'gn29', 'gn30', 'gn31', 'gn32', 'gn33', 'gn34', 'gn35', 'gn36', 'gn37', 'gn38', 'gn39', 'gn40', 'gn41', 'gn42', 'gn43', 'gn44', 'gn45', 'gn46', 'gn47',
    'hanuman01', 'hanuman02', 'hanuman03', 'hanuman04', 'hanuman05', 'hanuman06', 'hanuman07', 'hanuman08', 'hanuman09', 'hanuman10', 'hanuman11', 'hanuman12', 'hanuman13', 'hanuman14', 'hanuman15', 'hanuman16', 'hanuman17', 'hanuman18', 'hanuman19', 'hanuman20', 'hanuman21', 'hanuman22', 'hanuman23',
    'hr01', 'hr02', 'hr03', 'hr04', 'hr05', 'hr06', 'hr07', 'hr08', 'hr09', 'hr10', 'hr11', 'hr12', 'hr13', 'hr14', 'hr15', 'hr16', 'hr17', 'hr18', 'hr19', 'hr20', 'hr21', 'hr22', 'hr23', 'hr24', 'hr25', 'hr26', 'hr27', 'hr28', 'hr29', 'hr36', 'hr37', 'hr38', 'hr39', 'hr40', 'hr41', 'hr42', 'hr43', 'hr44', 'hr45', 'hr46', 'hr47', 'hr48', 'hr49', 'hr50', 'hr51', 'hr52',
    'jesus01', 'jesus02', 'jesus03', 'jesus04', 'jesus05', 'jesus06', 'jesus07', 'jesus08', 'jesus09', 'jesus10', 'jesus11', 'jesus12', 'jesus13', 'jesus14', 'jesus15', 'jesus16', 'jesus17', 'jesus18', 'jesus19', 'jesus20', 'jesus21', 'jesus22', 'jesus23', 'jesus24', 'jesus25', 'jesus26', 'jesus27',
    'kn01', 'kn02', 'kn03', 'kn04', 'kn09', 'kn10', 'kn11', 'kn12', 'kn13', 'kn14', 'kn15', 'kn16', 'kn17', 'kn18', 'kn19', 'kn20',
    'ld01',
    'mata01', 'mata02', 'mata03', 'mata04', 'mata05', 'mata06', 'mata07', 'mata08', 'mata09', 'mata10', 'mata11', 'mata12', 'mata13', 'mata14', 'mata15', 'mata16', 'mata17', 'mata18', 'mata19',
    'md01', 'md02', 'md03', 'md04', 'md05', 'md06', 'md07', 'md08', 'md09', 'md10', 'md11', 'md12', 'md13', 'md14', 'md15', 'md16', 'md17', 'md18', 'md19', 'md20', 'md21', 'md22', 'md23',
    'ml01', 'ml02', 'ml03', 'ml04', 'ml05', 'ml06', 'ml07', 'ml08', 'ml09', 'ml10', 'ml11', 'ml12', 'ml13', 'ml14', 'ml15', 'ml16', 'ml17', 'ml18', 'ml19', 'ml20', 'ml21', 'ml22', 'ml23', 'ml52', 'ml53', 'ml54', 'ml55',
    'pr04', 'pr05', 'pr06', 'pr07', 'pr08', 'pr09', 'pr10', 'pr11', 'pr12',
    'ram01', 'ram02', 'ram03', 'ram04',
    'rk01', 'rk02', 'rk028', 'rk03', 'rk04', 'rk05', 'rk06', 'rk07', 'rk08', 'rk09', 'rk10', 'rk11', 'rk12', 'rk13', 'rk14', 'rk15', 'rk16', 'rk17', 'rk18', 'rk19', 'rk20', 'rk21', 'rk22', 'rk23', 'rk24', 'rk25', 'rk26', 'rk27', 'rk28', 'rk29', 'rk30', 'rk54', 'rk55', 'rk56', 'rk57', 'rk58', 'rk59', 'rk60', 'rk61', 'rk62', 'rk63', 'rk64', 'rk65', 'rk66', 'rk67', 'rk68', 'rk69', 'rk70', 'rk71', 'rk72', 'rk73', 'rk74', 'rk75', 'rk76', 'rk77', 'rk78', 'rk79', 'rk80', 'rk81', 'rk82', 'rk83', 'rk84', 'rk85', 'rk86', 'rk87', 'rk88', 'rk89', 'rk90', 'rk91',
    'sai01',
    'saras01', 'saras02', 'saras03', 'saras04', 'saras05', 'saras06', 'saras07', 'saras08', 'saras09', 'saras10',
    'shop0baby_2,3,8,13',
    'sv01', 'sv02', 'sv03', 'sv04', 'sv05', 'sv06', 'sv07', 'sv08', 'sv09', 'sv10', 'sv11', 'sv12', 'sv13', 'sv14', 'sv15', 'sv16', 'sv17', 'sv18', 'sv19', 'sv20', 'sv23', 'sv24', 'sv25', 'sv26', 'sv27', 'sv28', 'sv29', 'sv30', 'sv31', 'sv32', 'sv33', 'sv34', 'sv35', 'sv36', 'sv37', 'sv38', 'sv39', 'sv40', 'sv41', 'sv42', 'sv43', 'sv44', 'sv45', 'sv46', 'sv47', 'sv48', 'sv49', 'sv50', 'sv51', 'sv52', 'sv53', 'sv54', 'sv55', 'sv56', 'sv57', 'sv58', 'sv59', 'sv60', 'sv61', 'sv62', 'sv63', 'sv64', 'sv65', 'sv66', 'sv67', 'sv68'
];

// Password for editing
const PASSWORD_HASH = '324eb71224711aac2b97284a8451afb1092333f44f8ded50c0aa2d0a83a501cf';
const DEVICE_AUTH_STORAGE_KEY = 'jb_device_authorized_v1';

// Default Label Detection Criteria
const DEFAULT_LABEL_CRITERIA = {
    meesho: {
        returnAddressPattern: /if\s+undelivered,?\s+return\s+to:?\s*([A-Za-z0-9_-]+)/i,
        returnAddressPatternString: "if\\s+undelivered,?\\s+return\\s+to:?\\s*([A-Za-z0-9_-]+)",
        returnAddressFlags: "i",
        couriers: ['DELHIVERY', 'SHADOWFAX', 'VALMO', 'XPRESS BEES'],
        pickupKeyword: 'PICKUP'
    },
    flipkart: {
        shippingAddressKeyword: 'Shipping/Customer address:',
        soldByPattern: /Sold\s*By\s*:?\s*([A-Za-z][A-Za-z0-9\s._&'()\/-]+?)\s*(?:,|\n|$)/i,
        soldByPatternString: "Sold\\s*By\\s*:?\\s*([A-Za-z][A-Za-z0-9\\s._&'()\\/-]+?)\\s*(?:,|\\n|$)",
        soldByFlags: "i"
    }
};

// Load or initialize label detection criteria
let LABEL_CRITERIA = loadLabelCriteria();

function loadLabelCriteria() {
    const stored = localStorage.getItem('labelDetectionCriteria');
    if (stored) {
        try {
            const parsed = JSON.parse(stored);
            
            // Auto-upgrade old/buggy Flipkart patterns to the current simplified version
            const CURRENT_PATTERN = DEFAULT_LABEL_CRITERIA.flipkart.soldByPatternString;
            if (parsed.flipkart && parsed.flipkart.soldByPatternString && 
                parsed.flipkart.soldByPatternString !== CURRENT_PATTERN) {
                console.log('Upgrading old Flipkart seller detection pattern to simplified version');
                parsed.flipkart.soldByPatternString = CURRENT_PATTERN;
                parsed.flipkart.soldByFlags = DEFAULT_LABEL_CRITERIA.flipkart.soldByFlags;
                localStorage.setItem('labelDetectionCriteria', JSON.stringify(parsed));
            }
            
            // Reconstruct regex patterns from strings
            if (parsed.meesho && parsed.meesho.returnAddressPatternString) {
                parsed.meesho.returnAddressPattern = new RegExp(
                    parsed.meesho.returnAddressPatternString,
                    parsed.meesho.returnAddressFlags || 'i'
                );
            }
            if (parsed.flipkart && parsed.flipkart.soldByPatternString) {
                parsed.flipkart.soldByPattern = new RegExp(
                    parsed.flipkart.soldByPatternString,
                    parsed.flipkart.soldByFlags || 'i'
                );
            }
            return parsed;
        } catch (e) {
            console.error('Error loading criteria:', e);
            return JSON.parse(JSON.stringify(DEFAULT_LABEL_CRITERIA));
        }
    }
    return JSON.parse(JSON.stringify(DEFAULT_LABEL_CRITERIA));
}

function saveLabelCriteria(criteria) {
    // Store in localStorage
    localStorage.setItem('labelDetectionCriteria', JSON.stringify(criteria));
    LABEL_CRITERIA = criteria;
    
    // Also sync to Google Sheets if configured
    syncCriteriaToGoogleSheets(criteria);
}

function resetLabelCriteriaToDefaults() {
    const defaults = JSON.parse(JSON.stringify(DEFAULT_LABEL_CRITERIA));
    saveLabelCriteria(defaults);
    return defaults;
}

async function syncCriteriaToGoogleSheets(criteria) {
    if (!GOOGLE_SHEETS_CONFIG.webAppUrl) {
        console.log('Google Sheets not configured, skipping criteria sync');
        return;
    }
    
    try {
        const response = await fetch(GOOGLE_SHEETS_CONFIG.webAppUrl, {
            method: 'POST',
            mode: 'no-cors',
            headers: {
                'Content-Type': 'application/json',
            },
            body: JSON.stringify({
                action: 'saveLabelCriteria',
                criteria: criteria
            })
        });
        console.log('Criteria synced to Google Sheets');
    } catch (error) {
        console.error('Error syncing criteria to Google Sheets:', error);
    }
}

async function loadCriteriaFromGoogleSheets() {
    if (!GOOGLE_SHEETS_CONFIG.webAppUrl) {
        return null;
    }
    
    try {
        const response = await fetch(
            `${GOOGLE_SHEETS_CONFIG.webAppUrl}?action=getLabelCriteria`,
            {
                method: 'GET',
                mode: 'cors'
            }
        );
        
        if (response.ok) {
            const data = await response.json();
            if (data.success && data.criteria) {
                return data.criteria;
            }
        }
    } catch (error) {
        console.error('Error loading criteria from Google Sheets:', error);
    }
    
    return null;
}

const LEGACY_GOOGLE_WEB_APP_URL = 'https://script.google.com/macros/s/AKfycbzg9p0y97cBGrd0DuD5SShk5f6AL7gClq7xRvM05gCc0oDYzTKuYD2mfKC6Jop5EBCm/exec';
const DEFAULT_GOOGLE_WEB_APP_URL = 'https://script.google.com/macros/s/AKfycbxX59bEwN1kRh_HKpks3m3fyYX06FwSKgIm8J42pRpgLeAnGKWJ4wGF8XS8sTdVg12t/exec';
function migrateGoogleWebAppUrl(url) { return String(url || '').trim() === LEGACY_GOOGLE_WEB_APP_URL ? DEFAULT_GOOGLE_WEB_APP_URL : url; }
(function migrateStoredGoogleWebAppUrl() { try { const stored = localStorage.getItem('googleWebAppUrl'); if (stored && stored.trim() === LEGACY_GOOGLE_WEB_APP_URL) localStorage.setItem('googleWebAppUrl', DEFAULT_GOOGLE_WEB_APP_URL); } catch (e) {} })();

// Google Sheets Configuration
let GOOGLE_SHEETS_CONFIG = {
    spreadsheetId: localStorage.getItem('googleSheetsId') || '',
    sheetName: localStorage.getItem('googleSheetName') || 'STOCK COUNT',
    apiKey: localStorage.getItem('googleApiKey') || '',
    // For write access, we'll use Google Apps Script Web App
    // Defaults to the live Apps Script web app so fresh browsers/origins work; a URL saved in Settings overrides it
    webAppUrl: localStorage.getItem('googleWebAppUrl') || DEFAULT_GOOGLE_WEB_APP_URL
};

// Global variables
let uploadedFiles = [];
let processedPDF = null;
let sortedPages = []; // Store sorted page objects for SKU extraction
let labelOccurrences = {}; // Store label counts globally for use during download
let pendingPasswordAction = null; // Track which action requires password ('editLabels' or 'googleSheets')
let pendingFinderDeleteEntryId = null;
let stockAlreadyDeducted = false; // Prevent duplicate stock deductions on multiple download clicks
let finderCapturedForBatch = false; // Track finder capture state for current processed batch
let currentProcessedBatchToken = '';
let lastFinderCapturedBatchToken = '';
let latestSortedPdfName = '';
let pendingFinderCaptureJob = null;
let finderUploadRetryTimer = null;
let isStockUpdateInProgress = false;
let skuAutomationSettingsUnlocked = false;
let skuAutomationSettings = null;
let skuAutomationSelectedFiles = [];

// Label Counter specific variables
let counterUploadedFiles = [];

// Label Finder state
const LABEL_FINDER_DB = 'jb-label-finder-db';
const LABEL_FINDER_STORE = 'finderEntries';
const LABEL_FINDER_LIMIT = 10;
const LABEL_FINDER_CACHE = 'finder-pdf-cache-v1';
const FINDER_CAN_USE_CACHE_API = false;
const FINDER_COURIER_KEYS = ['ekart', 'xpressbees', 'shadowfax', 'delhivery', 'valmo'];
const LABEL_FINDER_UPLOAD_RETRY_DELAYS_MS = [0, 1500, 4000, 8000];
let finderEntries = [];
let finderPdfCache = new Map();
let finderIndex = [];
let finderCurrentSelection = null;
let finderSearchDebounceTimer = null;
let finderPrintFrame = null;
let finderPrintUrlToRevoke = null;
let finderSelectedCourier = '';
let hasAppStarted = false;

// Cancelled Items state (kept separate from Label Finder state)
const CANCELLED_ITEMS_SUB_ORDER_HEADERS = ['suborderno', 'subordernumber', 'subordernum', 'suborderid'];
const CANCELLED_ITEMS_REASON_HEADERS = ['reasonforcreditentry'];
const CANCELLED_ITEMS_AWB_HEADERS = [
    'awb',
    'awbno',
    'awbnumber',
    'awbcode',
    'tracking',
    'trackingid',
    'trackingno',
    'trackingnumber',
    'shipmentid',
    'waybill',
    'waybillno'
];
let cancelledItemsUploadedFile = null;
let cancelledItemsInFlight = false;
let cancelledItemsPageTextCache = new Map();
let cancelledItemsRenderedMatches = [];
let cancelledItemsPrintUrlToRevoke = null;

function isDesktopApp() {
    return typeof window.desktopAPI !== 'undefined';
}

function matchesFileExtension(fileName, pattern) {
    return pattern.test(String(fileName || ''));
}

function isPdfLikeFile(file) {
    const fileName = file?.name || file?.path || '';
    const fileType = String(file?.type || '').toLowerCase();

    return matchesFileExtension(fileName, /\.pdf$/i)
        || fileType === 'application/pdf'
        || fileType === 'application/x-pdf';
}

function isSupportedOrderFile(file) {
    const fileName = file?.name || file?.path || '';
    return matchesFileExtension(fileName, /\.(xlsx|xls|csv|txt)$/i);
}

function getDroppedFiles(dataTransfer, predicate) {
    return Array.from(dataTransfer?.files || []).filter(file => predicate(file));
}

function updateUploadAreaCopy(uploadAreaElement, title, subtitle) {
    if (!uploadAreaElement) return;

    const titleElement = uploadAreaElement.querySelector('h2');
    const subtitleElement = uploadAreaElement.querySelector('p');

    if (titleElement) {
        titleElement.textContent = title;
    }

    if (subtitleElement) {
        subtitleElement.textContent = subtitle;
    }
}

function setupDesktopWindowDropGuard() {
    const preventWindowFileDrop = event => {
        const dragTypes = Array.from(event.dataTransfer?.types || []);
        if (!dragTypes.includes('Files')) {
            return;
        }

        event.preventDefault();
    };

    window.addEventListener('dragover', preventWindowFileDrop);
    window.addEventListener('drop', preventWindowFileDrop);
}

function clearFinderUploadRetryTimer() {
    if (!finderUploadRetryTimer) {
        return;
    }

    window.clearTimeout(finderUploadRetryTimer);
    finderUploadRetryTimer = null;
}

function shouldWarnBeforeClose() {
    return Boolean(pendingFinderCaptureJob)
        && !['awaiting-stock', 'success'].includes(pendingFinderCaptureJob.status);
}

function handlePendingFinderBeforeUnload(event) {
    if (!shouldWarnBeforeClose()) {
        return undefined;
    }

    const message = 'Label Finder update is still pending. Closing now can stop the sorted PDF from appearing in Label Finder.';
    event.preventDefault();
    event.returnValue = message;
    return message;
}

function renderFinderUploadStatus() {
    if (!finderUploadSection || !finderUploadProgressFill || !finderUploadStatusText) {
        return;
    }

    if (!processedPDF && !pendingFinderCaptureJob) {
        finderUploadSection.style.display = 'none';
        finderUploadProgressFill.style.width = '0%';
        finderUploadProgressFill.textContent = '';
        finderUploadStatusText.textContent = '';
        finderUploadStatusText.className = 'finder-upload-status-text';
        return;
    }

    let percent = 0;
    let message = 'Label Finder upload will start after Google Sheets update.';
    let tone = 'neutral';

    if (pendingFinderCaptureJob) {
        percent = Number.isFinite(pendingFinderCaptureJob.percent)
            ? Math.max(0, Math.min(100, pendingFinderCaptureJob.percent))
            : 0;

        switch (pendingFinderCaptureJob.status) {
            case 'running':
                tone = 'info';
                message = pendingFinderCaptureJob.message || 'Uploading sorted PDF to Label Finder...';
                break;
            case 'retrying':
                tone = 'warning';
                message = pendingFinderCaptureJob.message || 'Retrying Label Finder upload...';
                break;
            case 'failed':
                tone = 'error';
                percent = 0;
                message = pendingFinderCaptureJob.message || 'Label Finder upload is still pending. Keep this page open and click Update Stock to retry.';
                break;
            case 'success':
                tone = 'success';
                percent = 100;
                message = pendingFinderCaptureJob.message || 'Sorted PDF uploaded to Label Finder.';
                break;
            case 'awaiting-stock':
            default:
                tone = 'neutral';
                percent = 0;
                message = pendingFinderCaptureJob.message || 'Label Finder upload will start after Google Sheets update.';
                break;
        }
    }

    finderUploadSection.style.display = 'block';
    finderUploadProgressFill.style.width = `${percent}%`;
    finderUploadProgressFill.textContent = percent > 0 ? `${Math.round(percent)}%` : '';
    finderUploadStatusText.textContent = message;
    finderUploadStatusText.className = `finder-upload-status-text finder-upload-status-${tone}`;
}

function initializeFinderUploadForCurrentBatch() {
    clearFinderUploadRetryTimer();

    if (!currentProcessedBatchToken || !processedPDF) {
        pendingFinderCaptureJob = null;
        renderFinderUploadStatus();
        return;
    }

    pendingFinderCaptureJob = {
        batchToken: currentProcessedBatchToken,
        fileName: latestSortedPdfName || `sorted_labels_${Date.now()}.pdf`,
        pdfBytes: null,
        attempts: 0,
        maxAttempts: LABEL_FINDER_UPLOAD_RETRY_DELAYS_MS.length,
        status: 'awaiting-stock',
        percent: 0,
        message: 'Label Finder upload will start after Google Sheets update.',
        lastError: ''
    };

    renderFinderUploadStatus();
}

function setPendingFinderCaptureJob(patch) {
    pendingFinderCaptureJob = {
        ...(pendingFinderCaptureJob || {
            batchToken: currentProcessedBatchToken,
            fileName: latestSortedPdfName || `sorted_labels_${Date.now()}.pdf`,
            pdfBytes: null,
            attempts: 0,
            maxAttempts: LABEL_FINDER_UPLOAD_RETRY_DELAYS_MS.length,
            status: 'awaiting-stock',
            percent: 0,
            message: 'Label Finder upload will start after Google Sheets update.',
            lastError: ''
        }),
        ...patch
    };

    renderFinderUploadStatus();
    return pendingFinderCaptureJob;
}

async function ensureFinderCaptureSnapshot() {
    if (!pendingFinderCaptureJob) {
        initializeFinderUploadForCurrentBatch();
    }

    if (pendingFinderCaptureJob && pendingFinderCaptureJob.pdfBytes) {
        return pendingFinderCaptureJob;
    }

    if (!processedPDF) {
        throw new Error('Sorted PDF is no longer available. Please process the labels again.');
    }

    const attemptLabel = `Attempt ${Math.max(1, pendingFinderCaptureJob?.attempts || 1)}/${pendingFinderCaptureJob?.maxAttempts || LABEL_FINDER_UPLOAD_RETRY_DELAYS_MS.length}`;
    setPendingFinderCaptureJob({
        status: 'running',
        percent: 12,
        message: `${attemptLabel}: preparing sorted PDF for Label Finder...`
    });

    const pdfBytes = await processedPDF.save();
    return setPendingFinderCaptureJob({
        pdfBytes: new Uint8Array(pdfBytes),
        fileName: latestSortedPdfName || pendingFinderCaptureJob.fileName || `sorted_labels_${Date.now()}.pdf`
    });
}

window.__shouldWarnBeforeClose = shouldWarnBeforeClose;

async function hashPassword(value) {
    const encoder = new TextEncoder();
    const digest = await crypto.subtle.digest('SHA-256', encoder.encode(String(value)));
    return Array.from(new Uint8Array(digest)).map(byte => byte.toString(16).padStart(2, '0')).join('');
}

async function isValidPassword(value) {
    return (await hashPassword(value)) === PASSWORD_HASH;
}

// Tab switching function
function switchTab(tabName) {
    // Update tab buttons
    const tabButtons = document.querySelectorAll('.tab-btn');
    tabButtons.forEach(btn => {
        if (btn.dataset.tab === tabName) {
            btn.classList.add('active');
        } else {
            btn.classList.remove('active');
        }
    });

    // Update tab content
    const tabContents = document.querySelectorAll('.tab-content');
    tabContents.forEach(content => {
        if (content.id === `${tabName}-tab-content`) {
            content.classList.add('active');
        } else {
            content.classList.remove('active');
        }
    });

    if (document.body) {
        document.body.classList.toggle('finder-tab-active', tabName === 'finder');
    }
    
    // Save active tab to localStorage
    localStorage.setItem('activeTab', tabName);
}

// PDF.js worker setup
pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';

// DOM Elements
const uploadArea = document.getElementById('uploadArea');
const fileInput = document.getElementById('fileInput');
const processBtn = document.getElementById('processBtn');
const clearBtn = document.getElementById('clearBtn');
const statusSection = document.getElementById('statusSection');
const resultsSection = document.getElementById('resultsSection');
const progressFill = document.getElementById('progressFill');
const statusText = document.getElementById('statusText');
const downloadBtn = document.getElementById('downloadBtn');
const updateStockBtn = document.getElementById('updateStockBtn');
const finderUploadSection = document.getElementById('finderUploadSection');
const finderUploadProgressFill = document.getElementById('finderUploadProgressFill');
const finderUploadStatusText = document.getElementById('finderUploadStatusText');
const priorityList = document.getElementById('priorityList');
const platformInfo = document.getElementById('platformInfo');
const platformStats = document.getElementById('platformStats');
const editLabelsBtn = document.getElementById('editLabelsBtn');
const passwordModal = document.getElementById('passwordModal');
const passwordInput = document.getElementById('passwordInput');
const submitPasswordBtn = document.getElementById('submitPasswordBtn');
const cancelPasswordBtn = document.getElementById('cancelPasswordBtn');
const passwordError = document.getElementById('passwordError');
const editLabelsModal = document.getElementById('editLabelsModal');
const labelsTextarea = document.getElementById('labelsTextarea');
const saveLabelsBtn = document.getElementById('saveLabelsBtn');
const cancelEditBtn = document.getElementById('cancelEditBtn');

// SKU List DOM Elements
const skuListDisplay = document.getElementById('skuListDisplay');
const editSkuListBtn = document.getElementById('editSkuListBtn');
const editSkuListModal = document.getElementById('editSkuListModal');
const skuListTextarea = document.getElementById('skuListTextarea');
const saveSkuListBtn = document.getElementById('saveSkuListBtn');
const cancelEditSkuListBtn = document.getElementById('cancelEditSkuListBtn');
const extractSkuToParchiBtn = document.getElementById('extractSkuToParchiBtn');
const extractSkuStatus = document.getElementById('extractSkuStatus');

// Label Counter DOM Elements
const counterUploadArea = document.getElementById('counterUploadArea');
const counterFileInput = document.getElementById('counterFileInput');
const counterProcessBtn = document.getElementById('counterProcessBtn');
const counterClearBtn = document.getElementById('counterClearBtn');
const counterFilesInfo = document.getElementById('counterFilesInfo');
const counterFilesList = document.getElementById('counterFilesList');
const counterStatusSection = document.getElementById('counterStatusSection');
const counterProgressFill = document.getElementById('counterProgressFill');
const counterStatusText = document.getElementById('counterStatusText');
const counterResultsSection = document.getElementById('counterResultsSection');
const counterTotalLabels = document.getElementById('counterTotalLabels');
const counterTotalGroups = document.getElementById('counterTotalGroups');
const counterGroupsContainer = document.getElementById('counterGroupsContainer');
const counterTextOutput = document.getElementById('counterTextOutput');
const copyCounterResultsBtn = document.getElementById('copyCounterResultsBtn');
const copyFeedback = document.getElementById('copyFeedback');

// Label Criteria Settings DOM Elements
const labelCriteriaSettingsBtn = document.getElementById('labelCriteriaSettingsBtn');
const labelCriteriaModal = document.getElementById('labelCriteriaModal');
const meeshoReturnAddressPattern = document.getElementById('meeshoReturnAddressPattern');
const meeshoCouriers = document.getElementById('meeshoCouriers');
const flipkartShippingAddressKeyword = document.getElementById('flipkartShippingAddressKeyword');
const flipkartSoldByPattern = document.getElementById('flipkartSoldByPattern');
const saveCriteriaBtn = document.getElementById('saveCriteriaBtn');
const cancelCriteriaBtn = document.getElementById('cancelCriteriaBtn');
const resetCriteriaBtn = document.getElementById('resetCriteriaBtn');

// Label Finder DOM Elements
const finderSearchInput = document.getElementById('finderSearchInput');
const finderPrintBtn = document.getElementById('finderPrintBtn');
const finderIncludeInvoiceToggle = document.getElementById('finderIncludeInvoiceToggle');
const finderCourierFilterRow = document.getElementById('finderCourierFilterRow');
const finderSearchHelp = document.getElementById('finderSearchHelp');
const finderHistoryList = document.getElementById('finderHistoryList');
const finderResultsList = document.getElementById('finderResultsList');
const finderSelectedMeta = document.getElementById('finderSelectedMeta');
const finderLabelCanvas = document.getElementById('finderLabelCanvas');

// Cancelled Items DOM Elements
const cancelledItemsUploadArea = document.getElementById('cancelledItemsUploadArea');
const cancelledItemsFileInput = document.getElementById('cancelledItemsFileInput');
const cancelledItemsClearBtn = document.getElementById('cancelledItemsClearBtn');
const cancelledItemsProcessBtn = document.getElementById('cancelledItemsProcessBtn');
const cancelledItemsFileInfo = document.getElementById('cancelledItemsFileInfo');
const cancelledItemsStatusSection = document.getElementById('cancelledItemsStatusSection');
const cancelledItemsProgressFill = document.getElementById('cancelledItemsProgressFill');
const cancelledItemsStatusText = document.getElementById('cancelledItemsStatusText');
const cancelledItemsResultsSection = document.getElementById('cancelledItemsResultsSection');
const cancelledItemsCancelledCount = document.getElementById('cancelledItemsCancelledCount');
const cancelledItemsMatchCount = document.getElementById('cancelledItemsMatchCount');
const cancelledItemsCourierCount = document.getElementById('cancelledItemsCourierCount');
const cancelledItemsResultsList = document.getElementById('cancelledItemsResultsList');

const packetParchiMakerInput = document.getElementById('packetParchiMakerName');
const packetParchiCheckerInput = document.getElementById('packetParchiCheckerName');
const packetParchiPageCountInput = document.getElementById('packetParchiPageCount');
const packetParchiGenerateBtn = document.getElementById('packetParchiGenerateBtn');
const packetParchiDateBtn = document.getElementById('packetParchiDateBtn');
const packetParchiDateModal = document.getElementById('packetParchiDateModal');
const packetParchiDateCountInput = document.getElementById('packetParchiDateCount');
const packetParchiDateCancelBtn = document.getElementById('packetParchiDateCancelBtn');
const packetParchiDateConfirmBtn = document.getElementById('packetParchiDateConfirmBtn');
const packetParchiDateModalError = document.getElementById('packetParchiDateModalError');
const packetParchiStatus = document.getElementById('packetParchiStatus');
const packetParchiResultSection = document.getElementById('packetParchiResultSection');
const packetParchiResultSummary = document.getElementById('packetParchiResultSummary');
const deviceAuthModal = document.getElementById('deviceAuthModal');
const deviceAuthInput = document.getElementById('deviceAuthInput');
const deviceAuthSubmitBtn = document.getElementById('deviceAuthSubmitBtn');
const deviceAuthError = document.getElementById('deviceAuthError');

// Return Extractor DOM Elements
const returnExtractorUploadArea = document.getElementById('returnExtractorUploadArea');
const returnExtractorFileInput = document.getElementById('returnExtractorFileInput');
const returnExtractorClearBtn = document.getElementById('returnExtractorClearBtn');
const returnExtractorProcessBtn = document.getElementById('returnExtractorProcessBtn');
const returnExtractorFilesInfo = document.getElementById('returnExtractorFilesInfo');
const returnExtractorFilesList = document.getElementById('returnExtractorFilesList');
const returnExtractorDateInput = document.getElementById('returnExtractorDateInput');
const returnExtractorStatusSection = document.getElementById('returnExtractorStatusSection');
const returnExtractorProgressFill = document.getElementById('returnExtractorProgressFill');
const returnExtractorStatusText = document.getElementById('returnExtractorStatusText');
const returnExtractorResultsSection = document.getElementById('returnExtractorResultsSection');
const returnExtractorTotalReturns = document.getElementById('returnExtractorTotalReturns');
const returnExtractorUniqueCouriers = document.getElementById('returnExtractorUniqueCouriers');
const returnExtractorTextOutput = document.getElementById('returnExtractorTextOutput');
const copyReturnExtractorBtn = document.getElementById('copyReturnExtractorBtn');
const returnExtractorCopyFeedback = document.getElementById('returnExtractorCopyFeedback');
const returnExtractorPerFileBreakdown = document.getElementById('returnExtractorPerFileBreakdown');

// FBF Order to Sheets DOM Elements
const fbfOrdersUploadArea = document.getElementById('fbfOrdersUploadArea');
const fbfOrdersFileInput = document.getElementById('fbfOrdersFileInput');
const fbfOrdersClearBtn = document.getElementById('fbfOrdersClearBtn');
const fbfOrdersProcessBtn = document.getElementById('fbfOrdersProcessBtn');
const fbfOrdersFilesInfo = document.getElementById('fbfOrdersFilesInfo');
const fbfOrdersFilesList = document.getElementById('fbfOrdersFilesList');
const fbfOrdersStatusSection = document.getElementById('fbfOrdersStatusSection');
const fbfOrdersProgressFill = document.getElementById('fbfOrdersProgressFill');
const fbfOrdersStatusText = document.getElementById('fbfOrdersStatusText');
const fbfOrdersResultsSection = document.getElementById('fbfOrdersResultsSection');
const fbfOrdersTotalSkus = document.getElementById('fbfOrdersTotalSkus');
const fbfOrdersRowsAdded = document.getElementById('fbfOrdersRowsAdded');
const fbfOrdersRowsCopied = document.getElementById('fbfOrdersRowsCopied');
const fbfOrdersDestSheet = document.getElementById('fbfOrdersDestSheet');
const fbfSendToParchiBtn = document.getElementById('fbfSendToParchiBtn');
const fbfSendToParchiStatus = document.getElementById('fbfSendToParchiStatus');

let returnExtractorUploadedFiles = [];

// FBF Order to Sheets state
let fbfOrdersUploadedFiles = [];
let fbfOrdersDragDepth = 0;
let fbfFileTextCache = new Map();
let fbfProcessStartedAt = 0;
let fbfOrdersInFlight = false;

// Initialize
document.addEventListener('DOMContentLoaded', () => {
    initializeDeviceAccess();
});

function initializeDeviceAccess() {
    if (!isDesktopApp()) {
        // Website access is enforced server-side by the Netlify Edge device gate
        // (approve with authenticator app; manage devices at /_auth/devices).
        // Drop the old client-side passcode flag and modal so there is no double login.
        try { localStorage.removeItem(DEVICE_AUTH_STORAGE_KEY); } catch (_) {}
        if (deviceAuthModal) deviceAuthModal.remove();
        setAppLockState(false);
        startApplicationOnce();
        return;
    }

    // Desktop (Electron) loads local files, so the Edge gate does not apply: keep the passcode there.
    document.querySelectorAll('.devices-link').forEach((el) => el.remove());

    if (deviceAuthSubmitBtn) {
        deviceAuthSubmitBtn.addEventListener('click', submitDeviceAccessCode);
    }

    if (deviceAuthInput) {
        deviceAuthInput.addEventListener('keypress', (e) => {
            if (e.key === 'Enter') {
                submitDeviceAccessCode();
            }
        });
    }

    if (isDeviceAuthorized()) {
        setAppLockState(false);
        startApplicationOnce();
        return;
    }

    setAppLockState(true);
    showDeviceAccessModal();
}

function startApplicationOnce() {
    if (hasAppStarted) return;
    hasAppStarted = true;
    initializeApp();
    initCroppingTab();
    initSkuAutomationTab();
}

function isDeviceAuthorized() {
    try {
        return localStorage.getItem(DEVICE_AUTH_STORAGE_KEY) === 'true';
    } catch (error) {
        console.warn('Could not read device authorization from localStorage:', error);
        return false;
    }
}

function authorizeThisDevice() {
    try {
        localStorage.setItem(DEVICE_AUTH_STORAGE_KEY, 'true');
    } catch (error) {
        console.warn('Could not persist device authorization in localStorage:', error);
    }
}

function setAppLockState(isLocked) {
    if (!document.body) return;
    document.body.classList.toggle('app-auth-locked', isLocked);
}

function showDeviceAccessModal() {
    if (!deviceAuthModal) {
        alert('Device verification is required to access this website.');
        return;
    }

    deviceAuthModal.style.display = 'flex';
    if (deviceAuthInput) {
        deviceAuthInput.value = '';
        deviceAuthInput.focus();
    }
    if (deviceAuthError) {
        deviceAuthError.style.display = 'none';
    }
}

function hideDeviceAccessModal() {
    if (deviceAuthModal) {
        deviceAuthModal.style.display = 'none';
    }
}

async function submitDeviceAccessCode() {
    if (!deviceAuthInput) return;

    if (await isValidPassword(deviceAuthInput.value)) {
        authorizeThisDevice();
        hideDeviceAccessModal();
        setAppLockState(false);
        startApplicationOnce();
        return;
    }

    if (deviceAuthError) {
        deviceAuthError.style.display = 'block';
    }
    deviceAuthInput.value = '';
    deviceAuthInput.focus();
}

function configureDesktopSkuOnlyMode() {
    if (!isDesktopApp()) {
        return;
    }

    document.title = 'JB Creations - SKU To New3 Automation';

    const headerTitle = document.querySelector('header h1');
    const headerSubtitle = document.querySelector('header > p');

    if (headerTitle) {
        headerTitle.textContent = '📦 JB Creations - SKU To New3 Automation';
    }

    if (headerSubtitle) {
        headerSubtitle.textContent = 'Desktop app mode: only the SKU To New3 workflow is available here. Label sorting, counter, cropping, finder, and packet parchi stay on the website.';
    }

    document.querySelectorAll('.tab-btn').forEach(button => {
        const isSkuTab = button.dataset.tab === 'sku-automation';
        button.style.display = isSkuTab ? '' : 'none';
        button.classList.toggle('active', isSkuTab);
    });

    document.querySelectorAll('.tab-content').forEach(content => {
        const isSkuContent = content.id === 'sku-automation-tab-content';
        content.style.display = isSkuContent ? 'block' : 'none';
        content.classList.toggle('active', isSkuContent);
    });

    localStorage.setItem('activeTab', 'sku-automation');
}

function configureWebsiteMode() {
    if (isDesktopApp()) {
        return;
    }

    const skuTabButton = document.getElementById('skuAutomationTabBtn');
    const skuTabContent = document.getElementById('sku-automation-tab-content');

    if (skuTabButton) {
        skuTabButton.remove();
    }

    if (skuTabContent) {
        skuTabContent.remove();
    }

    if (localStorage.getItem('activeTab') === 'sku-automation') {
        localStorage.setItem('activeTab', 'sorting');
    }
}

function initializeApp() {
    setupDesktopWindowDropGuard();
    configureWebsiteMode();
    configureDesktopSkuOnlyMode();

    // Display priority list (with default labels first)
    displayPriorityList();
    
    // Setup event listeners
    setupEventListeners();
    
    // Restore active tab from localStorage
    const savedTab = isDesktopApp() ? 'sku-automation' : localStorage.getItem('activeTab');
    if (savedTab && (savedTab === 'sorting' || savedTab === 'counter' || savedTab === 'cropping' || savedTab === 'finder' || savedTab === 'cancelled-items' || savedTab === 'packet-parchi' || savedTab === 'sku-automation' || savedTab === 'return-extractor' || savedTab === 'fbf-orders')) {
        switchTab(savedTab);
    }
    
    // Load priority labels from cloud (async, will update UI when loaded)
    loadPriorityLabelsFromCloud();
    
    // Load SKU list from cloud (async, will update UI when loaded)
    loadSkuListFromCloud();
    
    // Load app configuration from cloud (async, will update settings when loaded)
    loadAppConfigFromCloud();

    // Initialize label finder state
    initializeLabelFinder();
}

function displayPriorityList() {
    priorityList.innerHTML = PRIORITY_LABELS.map(label => 
        `<div class="priority-item">${label}</div>`
    ).join('');
}

// Load priority labels from Google Sheets
async function loadPriorityLabelsFromCloud() {
    if (!GOOGLE_SHEETS_CONFIG.webAppUrl) {
        console.log('Google Sheets not configured, using default priority labels');
        return;
    }
    
    try {
        // Add action parameter to URL for GET request
        const url = `${GOOGLE_SHEETS_CONFIG.webAppUrl}?action=getPriorityLabels`;
        
        const response = await fetch(url, {
            method: 'GET',
            headers: {
                'Accept': 'application/json',
            }
        });
        
        if (response.ok) {
            const data = await response.json();
            
            if (data.success && data.labels && data.labels.length > 0) {
                PRIORITY_LABELS = data.labels;
                displayPriorityList();
                console.log(`✅ Loaded ${PRIORITY_LABELS.length} priority labels from cloud`);
                
                // Show brief notification
                showCloudSyncNotification('✅ Priority labels synced from cloud');
            } else {
                console.log('No priority labels found in cloud, using defaults');
            }
        }
    } catch (error) {
        console.error('Error loading priority labels from cloud:', error);
        // Silently use default labels if load fails
    }
}

// ============================================
// SKU LIST MANAGEMENT (Daily Parchi)
// ============================================

function displaySkuList() {
    if (skuListDisplay) {
        skuListDisplay.innerHTML = SKU_LIST.map(sku =>
            `<div class="priority-item">${sku}</div>`
        ).join('');
    }
}

async function loadSkuListFromCloud() {
    if (!GOOGLE_SHEETS_CONFIG.webAppUrl) {
        console.log('Google Sheets not configured, using default SKU list');
        displaySkuList();
        return;
    }

    try {
        const url = `${GOOGLE_SHEETS_CONFIG.webAppUrl}?action=getSkuList`;
        const response = await fetch(url, {
            method: 'GET',
            headers: { 'Accept': 'application/json' }
        });

        if (response.ok) {
            const data = await response.json();
            if (data.success && data.skus && data.skus.length > 0) {
                SKU_LIST = data.skus;
                displaySkuList();
                console.log(`✅ Loaded ${SKU_LIST.length} SKUs from cloud`);
                showCloudSyncNotification('✅ SKU list synced from cloud');
            } else {
                console.log('No SKU list found in cloud, using defaults');
                displaySkuList();
            }
        }
    } catch (error) {
        console.error('Error loading SKU list from cloud:', error);
        displaySkuList();
    }
}

function showEditSkuListModal() {
    editSkuListModal.style.display = 'flex';
    skuListTextarea.value = SKU_LIST.join('\n');
    skuListTextarea.focus();
}

function hideEditSkuListModal() {
    editSkuListModal.style.display = 'none';
}

async function saveSkuList() {
    const newSkus = skuListTextarea.value
        .split('\n')
        .map(sku => sku.trim())
        .filter(sku => sku.length > 0);

    if (newSkus.length === 0) {
        alert('Please enter at least one SKU!');
        return;
    }

    if (!GOOGLE_SHEETS_CONFIG.webAppUrl) {
        alert('⚠️ Google Sheets is not configured!\n\nPlease configure Google Sheets integration first to save SKU list globally.');
        return;
    }

    saveSkuListBtn.disabled = true;
    saveSkuListBtn.textContent = '⏳ Saving...';

    try {
        const response = await fetch(GOOGLE_SHEETS_CONFIG.webAppUrl, {
            method: 'POST',
            mode: 'no-cors',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
                action: 'saveSkuList',
                skus: newSkus
            })
        });

        SKU_LIST = newSkus;
        displaySkuList();
        hideEditSkuListModal();
        alert(`✅ SKU list saved globally!\n\nTotal SKUs: ${SKU_LIST.length}\n\nAll users will now see these updated SKUs.`);
    } catch (error) {
        console.error('Error saving SKU list to Google Sheets:', error);
        alert(`❌ Error saving SKU list: ${error.message}\n\nSKU list was updated locally but may not persist.`);
        SKU_LIST = newSkus;
        displaySkuList();
        hideEditSkuListModal();
    } finally {
        saveSkuListBtn.disabled = false;
        saveSkuListBtn.textContent = '💾 Save SKU List';
    }
}

// ============================================
// SKU EXTRACTION FROM LABELS (Daily Parchi)
// ============================================

// The sorted PDF download is gated on this append. If the append does not finish
// (success or hard failure) within this budget, the download proceeds anyway.
const PARCHI_APPEND_DEADLINE_MS = 30000;
// Backoff before each retry. Total wall clock stays inside PARCHI_APPEND_DEADLINE_MS.
const PARCHI_APPEND_RETRY_DELAYS_MS = [0, 3000, 8000, 14000];
// Hard cap for a single POST so a hung Apps Script request cannot stall forever.
const PARCHI_APPEND_REQUEST_TIMEOUT_MS = 20000;
// Minimum per-request timeout, so a nearly-exhausted budget still gets one real try.
const PARCHI_APPEND_MIN_REQUEST_TIMEOUT_MS = 1000;
const PARCHI_APPEND_EXTRACT_BTN_LABEL = '📤 Extract SKUs to Daily Parchi';

let isSortedPdfDownloadInProgress = false;

function sleep(ms) {
    return new Promise(resolve => window.setTimeout(resolve, Math.max(0, ms || 0)));
}

// fetch() with a real abort-based timeout. Apps Script can hang without ever
// settling, so an AbortController is the only way to bound a single attempt.
function fetchWithTimeout(url, options, timeoutMs) {
    if (typeof AbortController === 'undefined' || !(timeoutMs > 0)) {
        return fetch(url, options);
    }

    const controller = new AbortController();
    const timer = window.setTimeout(() => {
        try {
            controller.abort(new Error(`Request timed out after ${Math.round(timeoutMs / 1000)}s`));
        } catch (abortError) {
            controller.abort();
        }
    }, timeoutMs);

    return fetch(url, { ...options, signal: controller.signal })
        .finally(() => window.clearTimeout(timer));
}

function normalizeAppendError(error) {
    if (!error) return new Error('Daily Parchi append did not complete in time.');
    if (error.name === 'AbortError' || /timed out|abort/i.test(error.message || '')) {
        return new Error('Daily Parchi request timed out.');
    }
    return error instanceof Error ? error : new Error(String(error));
}

// Single POST to the "Daily Parchi Sku Prints" append action.
async function postSkuPairsToDailyParchi(pairs, options = {}) {
    const { useYesterdayDate = false, timeoutMs = 0 } = options;

    const payload = {
        action: 'appendDailyParchiSkuPrints',
        pairs
    };
    if (useYesterdayDate) payload.useYesterdayDate = true;

    const requestInit = {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain' },
        body: JSON.stringify(payload),
        redirect: 'follow'
    };

    const response = timeoutMs > 0
        ? await fetchWithTimeout(GOOGLE_SHEETS_CONFIG.webAppUrl, requestInit, timeoutMs)
        : await fetch(GOOGLE_SHEETS_CONFIG.webAppUrl, requestInit);

    let result;
    try {
        const text = await response.text();
        result = JSON.parse(text);
    } catch (parseError) {
        if (response.ok) {
            result = { success: true, rowsAdded: pairs.length, duplicatesSkipped: 0 };
        } else {
            throw new Error('Failed to send data: ' + response.status);
        }
    }

    if (!result.success) {
        throw new Error(result.message || 'Unknown error');
    }

    return result;
}

// Retries the append with backoff but never runs past the budget. The backend
// de-duplicates by tracking ID, so a retry can never double-append.
async function sendPairsToDailyParchiWithRetry(pairs, options = {}) {
    const {
        useYesterdayDate = false,
        retryDelaysMs = PARCHI_APPEND_RETRY_DELAYS_MS,
        timeoutMs = PARCHI_APPEND_DEADLINE_MS,
        onAttempt = null
    } = options;

    const startedAt = Date.now();
    let lastError = null;
    let attempts = 0;

    for (let index = 0; index < retryDelaysMs.length; index++) {
        const plannedDelay = retryDelaysMs[index] || 0;

        if (plannedDelay > 0) {
            const wait = Math.min(plannedDelay, Math.max(0, timeoutMs - (Date.now() - startedAt)));
            if (wait <= 0) break;
            await sleep(wait);
        }

        const remaining = timeoutMs - (Date.now() - startedAt);
        if (remaining <= 0) break;

        attempts++;
        if (typeof onAttempt === 'function') {
            onAttempt({ attempt: attempts, remaining, error: lastError });
        }

        const attemptTimeout = Math.max(
            PARCHI_APPEND_MIN_REQUEST_TIMEOUT_MS,
            Math.min(PARCHI_APPEND_REQUEST_TIMEOUT_MS, remaining)
        );

        try {
            const result = await postSkuPairsToDailyParchi(pairs, { useYesterdayDate, timeoutMs: attemptTimeout });
            return { ok: true, result, attempts, elapsedMs: Date.now() - startedAt };
        } catch (error) {
            lastError = normalizeAppendError(error);
            console.warn(`Daily Parchi append attempt ${attempts} failed:`, lastError);
            if (Date.now() - startedAt >= timeoutMs) break;
        }
    }

    return {
        ok: false,
        attempts,
        error: lastError || new Error('Daily Parchi append did not complete in time.'),
        elapsedMs: Date.now() - startedAt
    };
}

// Scan the sorted label pages once and return unique SKU -> tracking pairs,
// sorted alphabetically by SKU.
function collectSkuTrackingPairsFromSortedPages(status) {
    const skuTrackingPairs = [];
    const seenPairs = new Set();
    let scannedPages = 0;
    let labelPagesScanned = 0;

    for (const page of sortedPages) {
        scannedPages++;
        if (status) status.innerHTML = `<p>Scanning page ${scannedPages}/${sortedPages.length}...</p>`;

        // Only process label pages — skip invoice and non-label pages
        if (!isSorterLabelPage(page)) continue;
        labelPagesScanned++;

        const pageText = page.text || '';
        const pageTextUpper = pageText.toUpperCase();

        // Extract tracking IDs from this page
        const trackingCandidates = extractTrackingCandidates(pageTextUpper);
        if (trackingCandidates.length === 0) continue;

        const firstTracking = trackingCandidates[0];

        // Match SKUs from this page text
        for (const sku of SKU_LIST) {
            const skuLower = sku.toLowerCase();
            const index = pageText.indexOf(skuLower);
            if (index !== -1) {
                const charAfterSku = pageText.charAt(index + skuLower.length);
                if (charAfterSku !== ',' && !/\d/.test(charAfterSku)) {
                    const pairKey = `${sku}::${firstTracking}`;
                    if (!seenPairs.has(pairKey)) {
                        seenPairs.add(pairKey);
                        skuTrackingPairs.push({ sku, tracking: firstTracking });
                    }
                }
            }
        }
    }

    // Sort pairs alphabetically by SKU
    skuTrackingPairs.sort((a, b) => a.sku.localeCompare(b.sku, undefined, { sensitivity: 'base' }));

    return { pairs: skuTrackingPairs, scannedPages, labelPagesScanned };
}

async function extractSkuToDailyParchi(automatic = false) {
    if (!processedPDF || sortedPages.length === 0) {
        if (!automatic) alert('⚠️ No processed labels available. Please process labels first.');
        return false;
    }

    if (!GOOGLE_SHEETS_CONFIG.webAppUrl) {
        if (!automatic) alert('⚠️ Google Sheets is not configured!\n\nPlease configure Google Sheets integration first.');
        return false;
    }

    const btn = extractSkuToParchiBtn;
    const status = extractSkuStatus;

    if (!automatic && btn) {
        btn.disabled = true;
        btn.textContent = '⏳ Extracting...';
    }
    if (status) status.style.display = 'block';

    try {
        const { pairs: skuTrackingPairs, labelPagesScanned } = collectSkuTrackingPairsFromSortedPages(status);

        if (status) status.innerHTML = `<p>Scanned ${labelPagesScanned} label page(s) of ${sortedPages.length} total.</p>`;

        if (skuTrackingPairs.length === 0) {
            if (status) status.innerHTML += '<p>⚠️ No SKU matches found in the processed labels.</p>';
            if (!automatic && btn) {
                btn.disabled = false;
                btn.textContent = PARCHI_APPEND_EXTRACT_BTN_LABEL;
            }
            return false;
        }

        // Show confirmation dialog (skip in automatic mode)
        if (!automatic) {
            const pairLines = skuTrackingPairs.map(p => `${p.sku}  →  ${p.tracking}`).join('\n');
            const confirmed = confirm(
                `📤 Found ${skuTrackingPairs.length} SKU+Tracking pair(s) from ${labelPagesScanned} label page(s):\n\n` +
                `${pairLines}\n\n` +
                `Send these to "Daily Parchi Sku Prints" tab?\n` +
                `Column A = SKU, Column B = Tracking ID`
            );

            if (!confirmed) {
                if (status) status.innerHTML = '<p>Cancelled by user.</p>';
                if (btn) {
                    btn.disabled = false;
                    btn.textContent = PARCHI_APPEND_EXTRACT_BTN_LABEL;
                }
                return false;
            }
        }

        if (status) status.innerHTML = `<p>Sending ${skuTrackingPairs.length} pair(s) to Google Sheets...</p>`;

        const outcome = await sendPairsToDailyParchiWithRetry(skuTrackingPairs, {
            onAttempt: ({ attempt, error }) => {
                if (!status) return;
                if (attempt > 1) {
                    status.innerHTML = `<p>Attempt ${attempt}: ${error ? error.message : 'retrying'}…</p>`;
                }
            }
        });

        if (!outcome.ok) throw outcome.error;

        const result = outcome.result;
        if (status) status.innerHTML = `<p>✅ Done! ${result.rowsAdded} new row(s) appended to "Daily Parchi Sku Prints".${result.duplicatesSkipped > 0 ? ` (${result.duplicatesSkipped} duplicate tracking ID(s) skipped)` : ''}</p>`;
        if (!automatic) setTimeout(() => { if (status) status.style.display = 'none'; }, 4000);
        return true;

    } catch (error) {
        console.error('Error extracting SKUs to Daily Parchi:', error);
        if (status) status.innerHTML = `<p>❌ Error: ${error.message}</p>`;
        return false;
    } finally {
        if (!automatic && btn) {
            btn.disabled = false;
            btn.textContent = PARCHI_APPEND_EXTRACT_BTN_LABEL;
        }
    }
}

// Runs as the pre-download gate: appends the sorted SKUs to
// "Daily Parchi Sku Prints". Never rejects — the caller gets a result object so
// a failure can never prevent the PDF download.
async function appendSortedSkusToDailyParchiBeforeDownload() {
    if (!processedPDF || sortedPages.length === 0) {
        return { ok: true, skipped: true, rowsAdded: 0 };
    }

    if (!GOOGLE_SHEETS_CONFIG.webAppUrl) {
        console.warn('Google Sheets is not configured — skipping Daily Parchi SKU append.');
        return { ok: true, skipped: true, rowsAdded: 0 };
    }

    const status = extractSkuStatus;
    if (status) status.style.display = 'block';

    let collected;
    try {
        collected = collectSkuTrackingPairsFromSortedPages(status);
    } catch (error) {
        console.error('Failed to scan sorted pages for SKUs:', error);
        return { ok: false, error: normalizeAppendError(error) };
    }

    if (collected.pairs.length === 0) {
        if (status) status.innerHTML = '<p>⚠️ No SKU matches found in the processed labels.</p>';
        return { ok: true, skipped: true, rowsAdded: 0 };
    }

    if (status) {
        status.innerHTML = `<p>Saving ${collected.pairs.length} SKU row(s) to "Daily Parchi Sku Prints" before download…</p>`;
    }

    const outcome = await sendPairsToDailyParchiWithRetry(collected.pairs, {
        onAttempt: ({ attempt }) => {
            if (status) {
                status.innerHTML = `<p>Saving ${collected.pairs.length} SKU row(s) to "Daily Parchi Sku Prints"… (attempt ${attempt})</p>`;
            }
        }
    });

    if (outcome.ok) {
        const result = outcome.result;
        if (status) {
            status.innerHTML = `<p>✅ Done! ${result.rowsAdded} new row(s) appended to "Daily Parchi Sku Prints"${result.duplicatesSkipped > 0 ? ` (${result.duplicatesSkipped} duplicate tracking ID(s) skipped)` : ''}</p>`;
        }
    } else if (status) {
        status.innerHTML = `<p>⚠️ SKU rows were not saved (${outcome.error.message}). The PDF is downloading anyway — use "Extract SKUs to Daily Parchi" to retry.</p>`;
    }

    return outcome;
}

// Waits for the SKU append to finish, but never longer than the 30s budget.
// A hung promise cannot stall the download because the race always settles.
async function waitForDailyParchiAppendBeforeDownload(timeoutMs = PARCHI_APPEND_DEADLINE_MS) {
    let timer = null;

    const appendTask = appendSortedSkusToDailyParchiBeforeDownload()
        .catch(error => ({ ok: false, error: normalizeAppendError(error) }));

    const timeoutTask = new Promise(resolve => {
        timer = window.setTimeout(() => {
            resolve({
                ok: false,
                timedOut: true,
                attempts: 0,
                error: new Error(`Daily Parchi SKU append did not finish within ${Math.round(timeoutMs / 1000)}s.`)
            });
        }, timeoutMs);
    });

    const outcome = await Promise.race([appendTask, timeoutTask]);
    window.clearTimeout(timer);

    if (outcome.timedOut) {
        console.warn(outcome.error.message, '— proceeding with the PDF download.');
    }

    return outcome;
}

// Load app configuration from Google Sheets
async function loadAppConfigFromCloud() {
    // First check if we have a webAppUrl in localStorage to bootstrap
    const bootstrapUrl = localStorage.getItem('googleWebAppUrl') || GOOGLE_SHEETS_CONFIG.webAppUrl;
    if (!bootstrapUrl) {
        console.log('No Google Sheets URL configured, skipping cloud config load');
        return;
    }
    
    // Temporarily use the bootstrap URL to fetch the full config
    const tempUrl = bootstrapUrl;
    
    try {
        const url = `${tempUrl}?action=getAppConfig`;
        
        const response = await fetch(url, {
            method: 'GET',
            headers: {
                'Accept': 'application/json',
            }
        });
        
        if (response.ok) {
            const data = await response.json();
            
            if (data.success && data.config && Object.keys(data.config).length > 0) {
                // Update GOOGLE_SHEETS_CONFIG with cloud values
                if (data.config.spreadsheetId) {
                    GOOGLE_SHEETS_CONFIG.spreadsheetId = data.config.spreadsheetId;
                    localStorage.setItem('googleSheetsId', data.config.spreadsheetId);
                }
                if (data.config.sheetName) {
                    GOOGLE_SHEETS_CONFIG.sheetName = data.config.sheetName;
                    localStorage.setItem('googleSheetName', data.config.sheetName);
                }
                if (data.config.apiKey) {
                    GOOGLE_SHEETS_CONFIG.apiKey = data.config.apiKey;
                    localStorage.setItem('googleApiKey', data.config.apiKey);
                }
                if (data.config.webAppUrl) {
                    const migratedWebAppUrl = migrateGoogleWebAppUrl(data.config.webAppUrl);
                    GOOGLE_SHEETS_CONFIG.webAppUrl = migratedWebAppUrl;
                    localStorage.setItem('googleWebAppUrl', migratedWebAppUrl);
                }
                
                // Update status display
                updateGoogleSheetsStatus();
                
                console.log('✅ Loaded app configuration from cloud');
                showCloudSyncNotification('✅ Google Sheets config synced from cloud');
            } else {
                console.log('No app configuration found in cloud, using local settings');
            }
        }
    } catch (error) {
        console.error('Error loading app configuration from cloud:', error);
        // Silently use local settings if load fails
    }
}

// Save app configuration to Google Sheets
async function saveAppConfigToCloud(config) {
    if (!config.webAppUrl) {
        console.log('No webAppUrl configured, skipping cloud sync');
        return;
    }
    
    try {
        const response = await fetch(config.webAppUrl, {
            method: 'POST',
            headers: {
                'Content-Type': 'text/plain',
            },
            body: JSON.stringify({
                action: 'saveAppConfig',
                config: config
            }),
            redirect: 'follow'
        });
        
        let result;
        try {
            const text = await response.text();
            result = JSON.parse(text);
        } catch (parseError) {
            if (response.ok) {
                result = { success: true };
            } else {
                throw new Error('Failed to save config: ' + response.status);
            }
        }
        
        if (result.success) {
            console.log('✅ App configuration saved to cloud');
            showCloudSyncNotification('✅ Config synced to cloud');
        }
    } catch (error) {
        console.error('Error saving app configuration to cloud:', error);
    }
}

// Show a brief notification for cloud sync status
function showCloudSyncNotification(message) {
    // Create notification element if it doesn't exist
    let notification = document.getElementById('cloudSyncNotification');
    if (!notification) {
        notification = document.createElement('div');
        notification.id = 'cloudSyncNotification';
        notification.style.cssText = `
            position: fixed;
            bottom: 20px;
            right: 20px;
            background: linear-gradient(135deg, #10b981, #059669);
            color: white;
            padding: 12px 20px;
            border-radius: 8px;
            box-shadow: 0 4px 15px rgba(0,0,0,0.2);
            z-index: 10000;
            font-size: 14px;
            font-weight: 500;
            transform: translateY(100px);
            opacity: 0;
            transition: all 0.3s ease;
        `;
        document.body.appendChild(notification);
    }
    
    notification.textContent = message;
    
    // Show notification
    setTimeout(() => {
        notification.style.transform = 'translateY(0)';
        notification.style.opacity = '1';
    }, 100);
    
    // Hide after 3 seconds
    setTimeout(() => {
        notification.style.transform = 'translateY(100px)';
        notification.style.opacity = '0';
    }, 3000);
}

function mmToPoints(mm) {
    return (Number(mm) * 72) / 25.4;
}

function sanitizeFilePart(value) {
    return String(value || '')
        .trim()
        .toLowerCase()
        .replace(/[^a-z0-9]+/g, '_')
        .replace(/^_+|_+$/g, '') || 'staff';
}

function downloadBlobFile(blob, filename) {
    const url = URL.createObjectURL(blob);
    const anchor = document.createElement('a');

    anchor.href = url;
    anchor.download = filename;
    document.body.appendChild(anchor);
    anchor.click();
    document.body.removeChild(anchor);

    setTimeout(() => URL.revokeObjectURL(url), 5000);
}

function setPacketParchiStatus(message, type = 'info') {
    if (!packetParchiStatus) return;

    packetParchiStatus.textContent = message;
    packetParchiStatus.className = `packet-parchi-status packet-parchi-status-${type}`;
    packetParchiStatus.style.display = 'block';
}

function setPacketParchiDateModalError(message = '') {
    if (!packetParchiDateModalError) return;

    packetParchiDateModalError.textContent = message;
    packetParchiDateModalError.style.display = message ? 'block' : 'none';
}

function parsePacketParchiPageCount(value) {
    const pageCount = Number.parseInt(value, 10);

    if (!Number.isInteger(pageCount) || pageCount < 1 || pageCount > 5000) {
        return null;
    }

    return pageCount;
}

function formatPacketParchiTimestamp(referenceDate = new Date()) {
    return [
        referenceDate.getFullYear(),
        String(referenceDate.getMonth() + 1).padStart(2, '0'),
        String(referenceDate.getDate()).padStart(2, '0')
    ].join('') + '_' + [
        String(referenceDate.getHours()).padStart(2, '0'),
        String(referenceDate.getMinutes()).padStart(2, '0'),
        String(referenceDate.getSeconds()).padStart(2, '0')
    ].join('');
}

function showPacketParchiResult(message) {
    if (packetParchiResultSection) {
        packetParchiResultSection.style.display = 'block';
    }

    if (packetParchiResultSummary) {
        packetParchiResultSummary.textContent = message;
    }
}

function showPacketParchiDateModal() {
    if (!packetParchiDateModal || !packetParchiDateCountInput) {
        return;
    }

    const currentPageCount = parsePacketParchiPageCount(packetParchiPageCountInput?.value);
    packetParchiDateCountInput.value = String(currentPageCount || 1);
    setPacketParchiDateModalError('');
    packetParchiDateModal.style.display = 'flex';

    requestAnimationFrame(() => {
        packetParchiDateCountInput.focus();
        packetParchiDateCountInput.select();
    });
}

function hidePacketParchiDateModal() {
    if (!packetParchiDateModal) {
        return;
    }

    packetParchiDateModal.style.display = 'none';
    setPacketParchiDateModalError('');
}

function normalizePacketParchiName(value) {
    return String(value || '').trim().toLocaleUpperCase();
}

function enforcePacketParchiUppercase(input) {
    if (!input) return;

    const normalizedValue = normalizePacketParchiName(input.value);
    if (input.value === normalizedValue) {
        return;
    }

    const selectionStart = input.selectionStart;
    const selectionEnd = input.selectionEnd;
    input.value = normalizedValue;

    if (typeof selectionStart === 'number' && typeof selectionEnd === 'number') {
        input.setSelectionRange(selectionStart, selectionEnd);
    }
}

function drawCenteredFittedText(page, text, font, startSize, minSize, maxWidth, maxHeight, centerX, centerY, color) {
    let fontSize = startSize;
    const safeText = String(text || '').trim();

    if (!safeText) {
        return;
    }

    while (
        fontSize > minSize
        && (
            font.widthOfTextAtSize(safeText, fontSize) > maxWidth
            || font.heightAtSize(fontSize) > maxHeight
        )
    ) {
        fontSize -= 0.5;
    }

    const textWidth = font.widthOfTextAtSize(safeText, fontSize);
    const textHeight = font.heightAtSize(fontSize);
    page.drawText(safeText, {
        x: centerX - (textWidth / 2),
        y: centerY - (textHeight / 2),
        size: fontSize,
        font,
        color
    });
}

function drawRotatedFittedText(page, text, font, startSize, minSize, sectionLeft, sectionRight, sectionTop, sectionBottom, color) {
    let fontSize = startSize;
    const safeText = String(text || '').trim();

    if (!safeText) {
        return;
    }

    const sectionWidth = sectionRight - sectionLeft;
    const sectionHeight = sectionTop - sectionBottom;
    const maxTextLength = Math.max(sectionHeight - mmToPoints(1.6), mmToPoints(4));
    const maxTextThickness = Math.max(sectionWidth - mmToPoints(1.2), mmToPoints(4));

    while (
        fontSize > minSize
        && (
            font.widthOfTextAtSize(safeText, fontSize) > maxTextLength
            || font.heightAtSize(fontSize) > maxTextThickness
        )
    ) {
        fontSize -= 0.5;
    }

    const textLength = font.widthOfTextAtSize(safeText, fontSize);
    const textThickness = font.heightAtSize(fontSize);
    const centerX = (sectionLeft + sectionRight) / 2;
    const centerY = (sectionTop + sectionBottom) / 2;

    page.drawText(safeText, {
        x: centerX - (textThickness / 2),
        y: centerY + (textLength / 2),
        size: fontSize,
        font,
        color,
        rotate: PDFLib.degrees(270)
    });
}

function getPacketParchiDateParts(referenceDate = new Date()) {
    const monthLabels = ['JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN', 'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC'];

    return {
        day: String(referenceDate.getDate()).padStart(2, '0'),
        month: monthLabels[referenceDate.getMonth()]
    };
}

function drawPacketParchiSection(page, sectionTop, sectionBottom, sectionLeft, sectionRight, value, boldFont, colors, options = {}) {
    const centerX = (sectionLeft + sectionRight) / 2;
    const sectionHeight = sectionTop - sectionBottom;
    const sectionWidth = sectionRight - sectionLeft;
    const centerY = (sectionTop + sectionBottom) / 2;
    const horizontalPadding = mmToPoints(options.horizontalPaddingMm ?? 0.8);
    const verticalPadding = mmToPoints(options.verticalPaddingMm ?? 0.8);
    const maxTextWidth = Math.max(sectionWidth - (horizontalPadding * 2), mmToPoints(4));
    const maxTextHeight = Math.max(sectionHeight - (verticalPadding * 2), mmToPoints(4));

    drawCenteredFittedText(
        page,
        value,
        boldFont,
        options.startSize ?? 30,
        options.minSize ?? 7,
        maxTextWidth,
        maxTextHeight,
        centerX,
        centerY,
        colors.text
    );
}

async function buildPacketParchiPdfBlob(makerName, checkerName, pageCount, labelDate = new Date(), options = {}) {
    const { PDFDocument, StandardFonts, rgb } = PDFLib;
    const pdfDoc = await PDFDocument.create();
    const boldFont = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
    const pageWidth = mmToPoints(50);
    const pageHeight = mmToPoints(25);
    const gutter = mmToPoints(1.2);
    const dividerY = pageHeight / 2;
    const leftColumnWidth = mmToPoints(10.5);
    const separatorInset = mmToPoints(0.5);
    const includeMakerChecker = options.includeMakerChecker !== false;
    const dateScale = Number.isFinite(options.dateScale) && options.dateScale > 0 ? options.dateScale : 1;
    const dateParts = getPacketParchiDateParts(labelDate);
    const dateMonthLabel = `${dateParts.day} ${dateParts.month}`;
    const colors = {
        border: rgb(0.83, 0.87, 0.94),
        separator: rgb(0.34, 0.38, 0.45),
        text: rgb(0.12, 0.16, 0.22)
    };

    for (let index = 0; index < pageCount; index += 1) {
        const page = pdfDoc.addPage([pageWidth, pageHeight]);

        page.drawRectangle({
            x: 0.75,
            y: 0.75,
            width: pageWidth - 1.5,
            height: pageHeight - 1.5,
            borderColor: colors.border,
            borderWidth: 1
        });

        if (includeMakerChecker) {
            page.drawLine({
                start: { x: leftColumnWidth, y: dividerY },
                end: { x: pageWidth - gutter, y: dividerY },
                thickness: 0.8,
                color: colors.separator
            });
        }

        page.drawLine({
            start: { x: leftColumnWidth, y: gutter },
            end: { x: leftColumnWidth, y: pageHeight - gutter },
            thickness: 0.8,
            color: colors.separator
        });

        drawRotatedFittedText(
            page,
            dateMonthLabel,
            boldFont,
            20 * dateScale,
            9 * dateScale,
            gutter,
            leftColumnWidth - separatorInset,
            pageHeight - gutter,
            gutter,
            colors.text
        );

        if (includeMakerChecker) {
            drawPacketParchiSection(
                page,
                pageHeight - gutter,
                dividerY + 1,
                leftColumnWidth + separatorInset,
                pageWidth - gutter,
                makerName,
                boldFont,
                colors,
                { startSize: 28, minSize: 7, horizontalPaddingMm: 1.2, verticalPaddingMm: 0.8 }
            );
            drawPacketParchiSection(
                page,
                dividerY - 1,
                gutter,
                leftColumnWidth + separatorInset,
                pageWidth - gutter,
                checkerName,
                boldFont,
                colors,
                { startSize: 28, minSize: 7, horizontalPaddingMm: 1.2, verticalPaddingMm: 0.8 }
            );
        }
    }

    const pdfBytes = await pdfDoc.save();
    return new Blob([pdfBytes], { type: 'application/pdf' });
}

async function generatePacketParchiPdf() {
    if (!packetParchiMakerInput || !packetParchiCheckerInput || !packetParchiPageCountInput || !packetParchiGenerateBtn) {
        return;
    }

    enforcePacketParchiUppercase(packetParchiMakerInput);
    enforcePacketParchiUppercase(packetParchiCheckerInput);

    const makerName = normalizePacketParchiName(packetParchiMakerInput.value);
    const checkerName = normalizePacketParchiName(packetParchiCheckerInput.value);
    const pageCount = parsePacketParchiPageCount(packetParchiPageCountInput.value);

    packetParchiMakerInput.value = makerName;
    packetParchiCheckerInput.value = checkerName;

    if (!makerName) {
        setPacketParchiStatus('Enter the name of the staff making the order.', 'error');
        packetParchiMakerInput.focus();
        return;
    }

    if (!checkerName) {
        setPacketParchiStatus('Enter the name of the staff checking the order.', 'error');
        packetParchiCheckerInput.focus();
        return;
    }

    if (pageCount === null) {
        setPacketParchiStatus('Enter a whole number of pages between 1 and 5000.', 'error');
        packetParchiPageCountInput.focus();
        return;
    }

    const originalButtonLabel = packetParchiGenerateBtn.textContent;
    packetParchiGenerateBtn.disabled = true;
    packetParchiGenerateBtn.textContent = 'Preparing PDF...';
    setPacketParchiStatus(`Generating ${pageCount} packet parchi page${pageCount === 1 ? '' : 's'}...`, 'info');

    try {
        const now = new Date();
        const labelDate = getPacketParchiDateParts(now);
        const pdfBlob = await buildPacketParchiPdfBlob(makerName, checkerName, pageCount, now);
        const timestamp = formatPacketParchiTimestamp(now);
        const filename = `packet_parchi_${sanitizeFilePart(makerName)}_${sanitizeFilePart(checkerName)}_${timestamp}.pdf`;

        downloadBlobFile(pdfBlob, filename);

        showPacketParchiResult(`Generated ${pageCount} page${pageCount === 1 ? '' : 's'} at 50 mm × 25 mm with ${labelDate.day} ${labelDate.month} rotated on the left, ${makerName} on top, and ${checkerName} on the bottom.`);

        setPacketParchiStatus(`Generated ${pageCount} page${pageCount === 1 ? '' : 's'} and started the PDF download.`, 'success');
    } catch (error) {
        console.error('Error generating packet parchi PDF:', error);
        setPacketParchiStatus(`Could not generate the packet parchi PDF: ${error.message}`, 'error');
    } finally {
        packetParchiGenerateBtn.disabled = false;
        packetParchiGenerateBtn.textContent = originalButtonLabel;
    }
}

async function generateDateParchiPdf() {
    if (!packetParchiDateCountInput || !packetParchiDateConfirmBtn) {
        return;
    }

    const pageCount = parsePacketParchiPageCount(packetParchiDateCountInput.value);

    if (pageCount === null) {
        setPacketParchiDateModalError('Enter a whole number of pages between 1 and 5000.');
        packetParchiDateCountInput.focus();
        return;
    }

    packetParchiDateCountInput.value = String(pageCount);

    if (packetParchiPageCountInput) {
        packetParchiPageCountInput.value = String(pageCount);
    }

    const originalConfirmLabel = packetParchiDateConfirmBtn.textContent;
    const originalTriggerLabel = packetParchiDateBtn ? packetParchiDateBtn.textContent : '';

    packetParchiDateConfirmBtn.disabled = true;
    packetParchiDateConfirmBtn.textContent = 'Preparing PDF...';

    if (packetParchiDateBtn) {
        packetParchiDateBtn.disabled = true;
        packetParchiDateBtn.textContent = 'Preparing...';
    }

    setPacketParchiDateModalError('');
    setPacketParchiStatus(`Generating ${pageCount} date parchi page${pageCount === 1 ? '' : 's'}...`, 'info');

    try {
        const now = new Date();
        const labelDate = getPacketParchiDateParts(now);
        const pdfBlob = await buildPacketParchiPdfBlob('', '', pageCount, now, {
            includeMakerChecker: false,
            dateScale: 1
        });
        const filename = `date_parchi_${formatPacketParchiTimestamp(now)}.pdf`;

        downloadBlobFile(pdfBlob, filename);
        hidePacketParchiDateModal();
        showPacketParchiResult(`Generated ${pageCount} date parchi page${pageCount === 1 ? '' : 's'} at 50 mm × 25 mm with today's date ${labelDate.day} ${labelDate.month} on every label in the same rotated left position as the regular packet parchi.`);
        setPacketParchiStatus(`Generated ${pageCount} date parchi page${pageCount === 1 ? '' : 's'} and started the PDF download.`, 'success');
    } catch (error) {
        console.error('Error generating date parchi PDF:', error);
        setPacketParchiStatus(`Could not generate the date parchi PDF: ${error.message}`, 'error');
        setPacketParchiDateModalError(`Could not generate the PDF: ${error.message}`);
    } finally {
        packetParchiDateConfirmBtn.disabled = false;
        packetParchiDateConfirmBtn.textContent = originalConfirmLabel;

        if (packetParchiDateBtn) {
            packetParchiDateBtn.disabled = false;
            packetParchiDateBtn.textContent = originalTriggerLabel;
        }
    }
}

function setupEventListeners() {
    // File input
    fileInput.addEventListener('change', handleFileSelect);
    
    // Drag and drop
    uploadArea.addEventListener('dragover', (e) => {
        e.preventDefault();
        uploadArea.classList.add('dragover');
    });
    
    uploadArea.addEventListener('dragleave', () => {
        uploadArea.classList.remove('dragover');
    });
    
    uploadArea.addEventListener('drop', (e) => {
        e.preventDefault();
        uploadArea.classList.remove('dragover');
        const files = getDroppedFiles(e.dataTransfer, isPdfLikeFile);
        if (files.length > 0) {
            handleFiles(files);
        }
    });
    
    // Process button
    processBtn.addEventListener('click', processLabels);
    
    // Download button
    downloadBtn.addEventListener('click', downloadSortedPDF);

    // Manual stock update button
    if (updateStockBtn) {
        updateStockBtn.addEventListener('click', updateStockToGoogleSheets);
    }

    window.removeEventListener('beforeunload', handlePendingFinderBeforeUnload);
    window.addEventListener('beforeunload', handlePendingFinderBeforeUnload);
    window.__shouldWarnBeforeClose = shouldWarnBeforeClose;
    
    // Clear button
    clearBtn.addEventListener('click', clearFiles);
    
    // Edit labels button
    editLabelsBtn.addEventListener('click', () => showPasswordModal('editLabels'));
    
    // Password modal buttons
    submitPasswordBtn.addEventListener('click', checkPassword);
    cancelPasswordBtn.addEventListener('click', hidePasswordModal);
    
    // Edit labels modal buttons
    saveLabelsBtn.addEventListener('click', saveLabels);
    cancelEditBtn.addEventListener('click', hideEditLabelsModal);
    
    // Enter key on password input
    passwordInput.addEventListener('keypress', (e) => {
        if (e.key === 'Enter') {
            checkPassword();
        }
    });
    
    // Click outside modal to close
    passwordModal.addEventListener('click', (e) => {
        if (e.target === passwordModal) {
            hidePasswordModal();
        }
    });
    
    editLabelsModal.addEventListener('click', (e) => {
        if (e.target === editLabelsModal) {
            hideEditLabelsModal();
        }
    });

    // Edit SKU list button
    if (editSkuListBtn) {
        editSkuListBtn.addEventListener('click', () => showPasswordModal('editSkuList'));
    }

    // Edit SKU list modal buttons
    if (saveSkuListBtn) {
        saveSkuListBtn.addEventListener('click', saveSkuList);
    }
    if (cancelEditSkuListBtn) {
        cancelEditSkuListBtn.addEventListener('click', hideEditSkuListModal);
    }

    // Click outside SKU list modal to close
    if (editSkuListModal) {
        editSkuListModal.addEventListener('click', (e) => {
            if (e.target === editSkuListModal) {
                hideEditSkuListModal();
            }
        });
    }

    // Extract SKU to Daily Parchi button
    if (extractSkuToParchiBtn) {
        // Wrap in an arrow function so the click Event is not passed as the `automatic` flag
        extractSkuToParchiBtn.addEventListener('click', () => { void extractSkuToDailyParchi(false); });
    }

    if (packetParchiGenerateBtn) {
        packetParchiGenerateBtn.addEventListener('click', generatePacketParchiPdf);
    }

    if (packetParchiDateBtn) {
        packetParchiDateBtn.addEventListener('click', showPacketParchiDateModal);
    }

    if (packetParchiDateCancelBtn) {
        packetParchiDateCancelBtn.addEventListener('click', hidePacketParchiDateModal);
    }

    if (packetParchiDateConfirmBtn) {
        packetParchiDateConfirmBtn.addEventListener('click', generateDateParchiPdf);
    }

    if (packetParchiDateModal) {
        packetParchiDateModal.addEventListener('click', (event) => {
            if (event.target === packetParchiDateModal && !packetParchiDateConfirmBtn?.disabled) {
                hidePacketParchiDateModal();
            }
        });
    }

    [packetParchiMakerInput, packetParchiCheckerInput].forEach(input => {
        if (!input) return;

        input.addEventListener('input', () => {
            enforcePacketParchiUppercase(input);
        });

        input.addEventListener('blur', () => {
            enforcePacketParchiUppercase(input);
        });
    });

    [packetParchiMakerInput, packetParchiCheckerInput, packetParchiPageCountInput].forEach(input => {
        if (!input) return;

        input.addEventListener('keydown', (event) => {
            if (event.key === 'Enter') {
                event.preventDefault();
                generatePacketParchiPdf();
            }
        });
    });

    if (packetParchiDateCountInput) {
        packetParchiDateCountInput.addEventListener('keydown', (event) => {
            if (event.key === 'Enter') {
                event.preventDefault();
                generateDateParchiPdf();
            }

            if (event.key === 'Escape' && !packetParchiDateConfirmBtn?.disabled) {
                event.preventDefault();
                hidePacketParchiDateModal();
            }
        });
    }

    // ===============================
    // LABEL COUNTER EVENT LISTENERS
    // ===============================
    
    // Label Criteria Settings Button
    labelCriteriaSettingsBtn.addEventListener('click', () => showPasswordModal('labelCriteria'));
    
    // Criteria modal buttons
    saveCriteriaBtn.addEventListener('click', saveLabelCriteriaSettings);
    cancelCriteriaBtn.addEventListener('click', hideLabelCriteriaModal);
    resetCriteriaBtn.addEventListener('click', resetLabelCriteriaSettings);
    
    // Click outside criteria modal to close
    labelCriteriaModal.addEventListener('click', (e) => {
        if (e.target === labelCriteriaModal) {
            hideLabelCriteriaModal();
        }
    });
    
    // Counter file input
    counterFileInput.addEventListener('change', handleCounterFileSelect);
    
    // Counter drag and drop
    counterUploadArea.addEventListener('click', () => counterFileInput.click());
    
    counterUploadArea.addEventListener('dragover', (e) => {
        e.preventDefault();
        counterUploadArea.classList.add('dragover');
    });
    
    counterUploadArea.addEventListener('dragleave', () => {
        counterUploadArea.classList.remove('dragover');
    });
    
    counterUploadArea.addEventListener('drop', (e) => {
        e.preventDefault();
        counterUploadArea.classList.remove('dragover');
        const files = getDroppedFiles(e.dataTransfer, isPdfLikeFile);
        if (files.length > 0) {
            handleCounterFiles(files);
        }
    });
    
    // Counter process button
    counterProcessBtn.addEventListener('click', processCounterLabels);
    
    // Counter clear button
    counterClearBtn.addEventListener('click', clearCounterFiles);
    
    // Copy results button
    copyCounterResultsBtn.addEventListener('click', copyCounterResults);

    // ===============================
    // RETURN EXTRACTOR EVENT LISTENERS
    // ===============================

    if (returnExtractorFileInput) {
        returnExtractorFileInput.addEventListener('change', handleReturnExtractorFileSelect);
    }

    if (returnExtractorUploadArea) {
        returnExtractorUploadArea.addEventListener('click', () => returnExtractorFileInput.click());

        returnExtractorUploadArea.addEventListener('dragover', (e) => {
            e.preventDefault();
            returnExtractorUploadArea.classList.add('dragover');
        });

        returnExtractorUploadArea.addEventListener('dragleave', () => {
            returnExtractorUploadArea.classList.remove('dragover');
        });

        returnExtractorUploadArea.addEventListener('drop', (e) => {
            e.preventDefault();
            returnExtractorUploadArea.classList.remove('dragover');
            const files = getDroppedFiles(e.dataTransfer, isCsvLikeFile);
            if (files.length > 0) {
                handleReturnExtractorFiles(files);
            }
        });
    }

    if (returnExtractorClearBtn) {
        returnExtractorClearBtn.addEventListener('click', clearReturnExtractorFiles);
    }

    if (returnExtractorProcessBtn) {
        returnExtractorProcessBtn.addEventListener('click', processReturnExtractorData);
    }

    if (copyReturnExtractorBtn) {
        copyReturnExtractorBtn.addEventListener('click', copyReturnExtractorResults);
    }

    // ===============================
    // FBF ORDER TO SHEETS EVENT LISTENERS
    // ===============================

    if (fbfOrdersFileInput) {
        fbfOrdersFileInput.addEventListener('change', handleFbfOrdersFileSelect);
    }

    if (fbfOrdersUploadArea) {
        fbfOrdersUploadArea.addEventListener('click', () => fbfOrdersFileInput.click());

        fbfOrdersUploadArea.addEventListener('dragenter', (e) => {
            e.preventDefault();
            fbfOrdersDragDepth += 1;
            fbfOrdersUploadArea.classList.add('dragover');
        });

        fbfOrdersUploadArea.addEventListener('dragover', (e) => {
            e.preventDefault();
            if (e.dataTransfer) {
                e.dataTransfer.dropEffect = 'copy';
            }
            fbfOrdersUploadArea.classList.add('dragover');
        });

        fbfOrdersUploadArea.addEventListener('dragleave', () => {
            fbfOrdersDragDepth -= 1;
            if (fbfOrdersDragDepth <= 0) {
                fbfOrdersDragDepth = 0;
                fbfOrdersUploadArea.classList.remove('dragover');
            }
        });

        fbfOrdersUploadArea.addEventListener('drop', (e) => {
            e.preventDefault();
            fbfOrdersDragDepth = 0;
            fbfOrdersUploadArea.classList.remove('dragover');
            const files = getDroppedFiles(e.dataTransfer, isCsvLikeFile);
            if (files.length > 0) {
                handleFbfOrdersFiles(files);
            }
        });
    }

    if (fbfOrdersClearBtn) {
        fbfOrdersClearBtn.addEventListener('click', clearFbfOrdersFiles);
    }

    if (fbfOrdersProcessBtn) {
        fbfOrdersProcessBtn.addEventListener('click', sendFbfOrdersToSheets);
    }

    if (fbfSendToParchiBtn) {
        fbfSendToParchiBtn.addEventListener('click', () => sendFbfSkuToDailyParchi(false));
    }

    // ===============================
    // CANCELLED ITEMS EVENT LISTENERS
    // ===============================

    if (cancelledItemsFileInput) {
        cancelledItemsFileInput.addEventListener('change', handleCancelledItemsFileSelect);
    }

    if (cancelledItemsUploadArea) {
        cancelledItemsUploadArea.addEventListener('click', () => cancelledItemsFileInput.click());

        cancelledItemsUploadArea.addEventListener('dragover', (e) => {
            e.preventDefault();
            cancelledItemsUploadArea.classList.add('dragover');
        });

        cancelledItemsUploadArea.addEventListener('dragleave', () => {
            cancelledItemsUploadArea.classList.remove('dragover');
        });

        cancelledItemsUploadArea.addEventListener('drop', (e) => {
            e.preventDefault();
            cancelledItemsUploadArea.classList.remove('dragover');
            const files = getDroppedFiles(e.dataTransfer, isSupportedOrderFile);
            if (files.length > 0) {
                handleCancelledItemsFiles(files);
            }
        });
    }

    if (cancelledItemsClearBtn) {
        cancelledItemsClearBtn.addEventListener('click', clearCancelledItemsFile);
    }

    if (cancelledItemsProcessBtn) {
        cancelledItemsProcessBtn.addEventListener('click', processCancelledItems);
    }

    // Label finder
    if (finderSearchInput) {
        finderSearchInput.addEventListener('input', handleFinderSearchInput);
    }
    if (finderPrintBtn) {
        finderPrintBtn.addEventListener('click', printFinderSelection);
    }
    if (finderCourierFilterRow) {
        finderCourierFilterRow.addEventListener('click', event => {
            const button = event.target.closest('[data-finder-courier]');
            if (!button) return;

            const key = normalizeFinderCourierKey(button.getAttribute('data-finder-courier'));
            if (key === finderSelectedCourier) return;

            finderSelectedCourier = key;
            renderFinderCourierFilters();

            if (finderSearchInput) {
                finderSearchInput.dispatchEvent(new Event('input', { bubbles: true }));
            }
        });
    }

    document.addEventListener('keydown', handleFinderGlobalKeydown);
}

// ===============================
// LABEL COUNTER FUNCTIONS
// ===============================

function handleCounterFileSelect(e) {
    const files = Array.from(e.target.files);
    if (files.length > 0) {
        handleCounterFiles(files);
    }
}

function handleCounterFiles(files) {
    // Merge with existing files instead of replacing
    const existingFileNames = new Set(counterUploadedFiles.map(f => f.name));
    const newFiles = files.filter(f => !existingFileNames.has(f.name));
    
    counterUploadedFiles = [...counterUploadedFiles, ...newFiles];
    
    if (counterUploadedFiles.length > 0) {
        counterProcessBtn.disabled = false;
        counterClearBtn.style.display = 'inline-flex';
        
        // Update upload area text
        const uploadText = counterUploadArea.querySelector('h2');
        const uploadSubtext = counterUploadArea.querySelector('p');
        uploadText.textContent = `${counterUploadedFiles.length} file(s) ready`;
        uploadSubtext.textContent = 'Drop more files or click to add more';
        
        // Show files info
        displayCounterFilesInfo();
    }
}

function displayCounterFilesInfo() {
    counterFilesInfo.style.display = 'block';
    counterFilesList.innerHTML = counterUploadedFiles.map(file => 
        `<div class="counter-file-item">📄 ${file.name}</div>`
    ).join('');
}

function clearCounterFiles() {
    counterUploadedFiles = [];
    counterFileInput.value = '';
    counterProcessBtn.disabled = true;
    counterClearBtn.style.display = 'none';
    counterFilesInfo.style.display = 'none';
    counterResultsSection.style.display = 'none';
    counterStatusSection.style.display = 'none';
    
    // Revoke skipped pages PDF URL
    if (skippedPagesPdfUrl) {
        URL.revokeObjectURL(skippedPagesPdfUrl);
        skippedPagesPdfUrl = null;
    }
    
    // Reset upload area text
    const uploadText = counterUploadArea.querySelector('h2');
    const uploadSubtext = counterUploadArea.querySelector('p');
    uploadText.textContent = 'Drop your PDF label files here';
    uploadSubtext.textContent = 'Upload labels from multiple platforms to count by courier and return address';
}

async function processCounterLabels() {
    if (counterUploadedFiles.length === 0) return;
    
    counterStatusSection.style.display = 'block';
    counterResultsSection.style.display = 'none';
    counterProgressFill.style.width = '0%';
    counterStatusText.textContent = 'Starting processing...';
    
    try {
        const allLabelsData = [];
        const skippedPages = []; // Track pages that don't match any criteria
        let totalPages = 0;
        
        for (let fileIdx = 0; fileIdx < counterUploadedFiles.length; fileIdx++) {
            const file = counterUploadedFiles[fileIdx];
            counterStatusText.textContent = `Processing file ${fileIdx + 1} of ${counterUploadedFiles.length}: ${file.name}`;
            
            const arrayBuffer = await file.arrayBuffer();
            const sourceBytes = new Uint8Array(arrayBuffer);

            // Use separate byte copies per library to avoid detached ArrayBuffer issues
            const sourcePdfJsBytes = new Uint8Array(sourceBytes);
            const sourcePdf = await pdfjsLib.getDocument({ data: sourcePdfJsBytes }).promise;
            const barcodePageNumbers = [];

            // Pass 1: identify pages that contain barcode-like content
            for (let pageNum = 1; pageNum <= sourcePdf.numPages; pageNum++) {
                const page = await sourcePdf.getPage(pageNum);
                const textContent = await page.getTextContent();
                const textVariants = extractTextWithRotationSupport(textContent);
                const rawItems = textContent.items;

                const hasBarcodeLikeContent = hasBarcodeLikeContentForCounter(textVariants, rawItems);

                if (hasBarcodeLikeContent) {
                    barcodePageNumbers.push(pageNum);
                }

                const scanProgress = ((fileIdx * 100 / counterUploadedFiles.length) +
                    (pageNum / sourcePdf.numPages * 50 / counterUploadedFiles.length));
                counterProgressFill.style.width = `${scanProgress}%`;
            }

            // No label pages in this file
            if (barcodePageNumbers.length === 0) {
                continue;
            }

            // Pass 2: create barcode-only PDF by removing non-barcode pages
            counterStatusText.textContent = `Filtering barcode pages in ${file.name}...`;
            const sourcePdfLibBytes = sourceBytes.slice();
            const sourcePdfLib = await PDFLib.PDFDocument.load(sourcePdfLibBytes);
            const filteredPdfDoc = await PDFLib.PDFDocument.create();
            const pageIndexesToKeep = barcodePageNumbers.map(pageNum => pageNum - 1);
            const copiedPages = await filteredPdfDoc.copyPages(sourcePdfLib, pageIndexesToKeep);
            for (const copiedPage of copiedPages) {
                filteredPdfDoc.addPage(copiedPage);
            }

            // Pass 3: process only pages from barcode-only PDF
            const filteredPdfBytes = await filteredPdfDoc.save();
            const barcodeOnlyPdf = await pdfjsLib.getDocument({ data: filteredPdfBytes }).promise;

            counterStatusText.textContent = `Counting barcode pages in ${file.name}...`;
            for (let filteredPageNum = 1; filteredPageNum <= barcodeOnlyPdf.numPages; filteredPageNum++) {
                const page = await barcodeOnlyPdf.getPage(filteredPageNum);
                const textContent = await page.getTextContent();
                const textVariants = extractTextWithRotationSupport(textContent);
                const rawItems = textContent.items;
                const originalPageNum = barcodePageNumbers[filteredPageNum - 1] || filteredPageNum;

                if (!hasBarcodeLikeContentForCounter(textVariants, rawItems)) {
                    continue;
                }

                // Match label info only on barcode pages
                const labelInfo = extractLabelInfoMulti(textVariants, file.name, originalPageNum, rawItems);
                if (labelInfo) {
                    allLabelsData.push(labelInfo);
                } else {
                    const combinedText = textVariants.join(' ');
                    const isInvoiceLikePage = /TAX\s+INVOICE|\bINVOICE\b|\bHSN\b|AMOUNT\s+IN\s+WORDS|TOTAL\s+AMOUNT|NET\s+AMOUNT|UNIT\s+PRICE|DESCRIPTION/i.test(combinedText);
                    if (isInvoiceLikePage) {
                        continue;
                    }
                    const reason = determineSkipReason(combinedText);
                    skippedPages.push({
                        fileName: file.name,
                        pageNum: originalPageNum,
                        fileIndex: fileIdx,
                        reason: reason
                    });
                }

                totalPages++;
                const parseProgress = ((fileIdx * 100 / counterUploadedFiles.length) +
                    (50 / counterUploadedFiles.length) +
                    (filteredPageNum / barcodeOnlyPdf.numPages * 50 / counterUploadedFiles.length));
                counterProgressFill.style.width = `${Math.min(parseProgress, 100)}%`;
            }
        }
        
        counterStatusText.textContent = 'Counting labels...';
        counterProgressFill.style.width = '100%';
        
        // Group and count labels
        const groupedResults = countLabelsByGroup(allLabelsData);
        
        // Display results
        displayCounterResults(groupedResults, totalPages, skippedPages);
        
        counterStatusSection.style.display = 'none';
        counterResultsSection.style.display = 'block';
        
    } catch (error) {
        console.error('Error processing labels:', error);
        counterStatusText.textContent = `Error: ${error.message}`;
        counterProgressFill.style.backgroundColor = '#ef4444';
    }
}

/**
 * Extract text from PDF page with rotation support.
 * Groups text items by rotation angle (0°, 90°, 180°, 270°),
 * sorts each group into proper reading order, and returns
 * an array of text variants to try for pattern matching.
 */
function extractTextWithRotationSupport(textContent) {
    const items = textContent.items;
    if (!items || items.length === 0) return [''];
    
    // Default text (simple join - works for normal non-rotated content)
    const defaultText = items.map(item => item.str).join(' ');
    
    // Collect items with position and rotation info
    const textItems = [];
    for (const item of items) {
        if (!item.str || !item.str.trim()) continue;
        
        let angle = 0;
        let x = 0, y = 0;
        
        if (item.transform && item.transform.length >= 6) {
            const [a, b, c, d, e, f] = item.transform;
            x = e;
            y = f;
            // Calculate rotation from transform matrix
            angle = Math.round(Math.atan2(b, a) * 180 / Math.PI);
            angle = ((angle % 360) + 360) % 360;
            // Snap to nearest 90°
            angle = Math.round(angle / 90) * 90 % 360;
        }
        
        textItems.push({ str: item.str, x, y, angle });
    }
    
    // Get unique rotation angles actually present in items
    const detectedAngles = [...new Set(textItems.map(item => item.angle))];
    
    // If all items are at 0° (normal), just return the default text
    if (detectedAngles.length === 1 && detectedAngles[0] === 0) return [defaultText];
    
    const texts = [defaultText];
    const LINE_THRESHOLD = 8; // pixels threshold for "same line" grouping
    
    // Build properly-ordered text for each detected rotation group
    for (const targetAngle of detectedAngles) {
        const groupItems = textItems.filter(item => item.angle === targetAngle);
        if (groupItems.length === 0) continue;
        
        const sorted = sortItemsByReadingOrder(groupItems, targetAngle, LINE_THRESHOLD);
        const text = sorted.map(item => item.str).join(' ');
        if (text.trim() && text !== defaultText) {
            texts.push(text);
        }
    }
    
    // For 90° rotated content with two spatial columns (common in Meesho labels),
    // try splitting items into left/right columns by Y-coordinate and joining each separately
    if (detectedAngles.includes(90) || detectedAngles.includes(270)) {
        const rotAngle = detectedAngles.includes(90) ? 90 : 270;
        const groupItems = textItems.filter(item => item.angle === rotAngle);
        if (groupItems.length > 4) {
            // Find the median Y to split left/right columns
            const yValues = groupItems.map(item => item.y).sort((a, b) => a - b);
            const medianY = yValues[Math.floor(yValues.length / 2)];
            const yGap = (yValues[yValues.length - 1] - yValues[0]);
            
            // Only split if there's a clear gap (columns are far apart)
            if (yGap > 200) {
                const leftCol = groupItems.filter(item => item.y < medianY);
                const rightCol = groupItems.filter(item => item.y >= medianY);
                
                if (leftCol.length > 0 && rightCol.length > 0) {
                    const leftSorted = sortItemsByReadingOrder(leftCol, rotAngle, LINE_THRESHOLD);
                    const rightSorted = sortItemsByReadingOrder(rightCol, rotAngle, LINE_THRESHOLD);
                    
                    // Left column first, then right column
                    const colText = [...leftSorted, ...rightSorted].map(item => item.str).join(' ');
                    if (colText.trim() && colText !== defaultText && !texts.includes(colText)) {
                        texts.push(colText);
                    }
                }
            }
        }
    }
    
    // Also try re-sorting ALL items assuming the entire page is at each rotation
    // This handles cases where the page rotation isn't in the transform but in layout
    for (const assumedAngle of [90, 180, 270]) {
        if (detectedAngles.length === 1 && detectedAngles[0] === assumedAngle) continue;
        
        const sorted = sortItemsByReadingOrder([...textItems], assumedAngle, LINE_THRESHOLD);
        const text = sorted.map(item => item.str).join(' ');
        if (text.trim() && text !== defaultText && !texts.includes(text)) {
            texts.push(text);
        }
    }
    
    return texts;
}

/**
 * Sort text items into reading order based on rotation angle.
 */
function sortItemsByReadingOrder(items, angle, lineThreshold) {
    return [...items].sort((a, b) => {
        switch (angle) {
            case 0: // Normal: top-to-bottom (high Y first), left-to-right
                if (Math.abs(a.y - b.y) < lineThreshold) return a.x - b.x;
                return b.y - a.y;
            case 90: // 90° CW: left-to-right (low X first), bottom-to-top
                if (Math.abs(a.x - b.x) < lineThreshold) return a.y - b.y;
                return a.x - b.x;
            case 180: // Upside down: bottom-to-top (low Y first), right-to-left
                if (Math.abs(a.y - b.y) < lineThreshold) return b.x - a.x;
                return a.y - b.y;
            case 270: // 270° CW (90° CCW): right-to-left (high X first), top-to-bottom
                if (Math.abs(a.x - b.x) < lineThreshold) return b.y - a.y;
                return b.x - a.x;
            default:
                return 0;
        }
    });
}

/**
 * Try extracting label info from multiple text variants (rotation support).
 * Falls back to item-level detection if joined text matching fails.
 */
function extractLabelInfoMulti(textVariants, fileName, pageNum, rawItems) {
    // Try each text variant (simple join, rotation-sorted, etc.)
    let bestResult = null;
    for (const text of textVariants) {
        const result = extractLabelInfo(text, fileName, pageNum);
        if (result) {
            // If we got a complete result (seller identified), return immediately
            if (result.subGroup !== 'UNKNOWN SELLER') return result;
            // Otherwise save it as fallback but keep trying
            if (!bestResult) bestResult = result;
        }
    }
    // Fallback: item-level detection (works regardless of text ordering)
    if (rawItems && rawItems.length > 0) {
        const result = extractLabelInfoFromItems(rawItems, fileName, pageNum);
        if (result) return result;
    }
    // Return the UNKNOWN SELLER result if nothing better found
    return bestResult;
}

/**
 * Try detecting platform from multiple text variants (rotation support).
 * Falls back to item-level detection if joined text matching fails.
 */
function detectPlatformFromTextMulti(textVariants, rawItems) {
    let bestResult = null;
    for (const text of textVariants) {
        const result = detectPlatformFromText(text);
        if (result.platform !== 'unknown') {
            // If seller is identified, return immediately
            if (result.subGroup !== 'UNKNOWN SELLER') return result;
            // Otherwise save as fallback
            if (!bestResult) bestResult = result;
        }
    }
    // Fallback: item-level detection
    if (rawItems && rawItems.length > 0) {
        const result = detectPlatformFromItems(rawItems);
        if (result.platform !== 'unknown') return result;
    }
    // Return best result found so far, or try combined text
    if (bestResult) return bestResult;
    const combined = textVariants.join(' ');
    return detectPlatformFromText(combined);
}

/**
 * Item-level Meesho/Flipkart detection.
 * Scans individual text items for platform patterns regardless of ordering.
 * This handles 90°/180°/270° rotated labels where joined text may be garbled.
 */
function extractLabelInfoFromItems(rawItems, fileName, pageNum) {
    // Collect all item strings (trimmed, non-empty)
    const itemStrings = rawItems
        .filter(item => item.str && item.str.trim())
        .map(item => item.str.trim());
    const allTextUpper = itemStrings.join(' ').toUpperCase();
    
    // ========================================
    // MEESHO: Look for "return to:" in individual items,
    // then find the seller ID in the NEXT item
    // ========================================
    let meeshoReturnAddress = null;
    
    for (let i = 0; i < itemStrings.length; i++) {
        const s = itemStrings[i];
        // Check if this item ends with "return to:" pattern
        const retMatch = s.match(/(?:return\s+to|undelivered.*return.*to):?\s*$/i);
        if (retMatch) {
            // Seller ID is likely the NEXT non-empty item
            // Skip single-char items (e.g., "P" from split destination codes like "DP")
            for (let j = i + 1; j < Math.min(i + 5, itemStrings.length); j++) {
                const candidate = itemStrings[j].trim();
                if (candidate && candidate.length >= 2 && /^[A-Za-z][A-Za-z0-9_-]*$/.test(candidate)) {
                    meeshoReturnAddress = candidate;
                    break;
                }
            }
            if (meeshoReturnAddress) break;
        }
        // Also check if item CONTAINS the full pattern "return to: XXXX"
        const fullMatch = s.match(/return\s+to:?\s+([A-Za-z][A-Za-z0-9_-]+)/i);
        if (fullMatch) {
            meeshoReturnAddress = fullMatch[1];
            break;
        }
        // Check for "If undelivered, return to: XXXX" across items
        const partialMatch = s.match(/if\s+undelivered.*return\s+to:?\s*([A-Za-z][A-Za-z0-9_-]+)/i);
        if (partialMatch && partialMatch[1]) {
            meeshoReturnAddress = partialMatch[1];
            break;
        }
    }
    
    if (meeshoReturnAddress) {
        // Check for courier + PICKUP across ALL items
        const couriers = LABEL_CRITERIA.meesho.couriers || ['DELHIVERY', 'SHADOWFAX', 'VALMO', 'XPRESS BEES'];
        const pickupKeyword = (LABEL_CRITERIA.meesho.pickupKeyword || 'PICKUP').toUpperCase();
        let detectedCourier = null;
        
        const hasPickup = allTextUpper.includes(pickupKeyword);
        if (hasPickup) {
            for (const courier of couriers) {
                if (allTextUpper.includes(courier.toUpperCase())) {
                    detectedCourier = courier;
                    break;
                }
            }
        }
        
        if (detectedCourier) {
            return {
                platform: 'MEESHO',
                subGroup: meeshoReturnAddress.toUpperCase(),
                courier: detectedCourier
            };
        }
    }
    
    // ========================================
    // FLIPKART: Look for "Shipping/Customer address:" and "Sold By/by" in items
    // ========================================
    const shippingKeyword = (LABEL_CRITERIA.flipkart.shippingAddressKeyword || 'Shipping/Customer address:').toUpperCase();
    const hasShippingAddr = allTextUpper.includes(shippingKeyword);
    
    if (hasShippingAddr) {
        console.log('[Flipkart Detection] Found shipping keyword, looking for seller...');
        // Look for "Sold By" or "Sold by" in individual items
        let sellerName = null;
        for (let i = 0; i < itemStrings.length; i++) {
            const s = itemStrings[i];
            // Check if item contains "Sold By: XXXX" or "Sold by : XXXX" with the name inline
            const soldByInlineMatch = s.match(/Sold\s*[Bb]y\s*:\s*([A-Za-z].+)/i);
            if (soldByInlineMatch && soldByInlineMatch[1].trim()) {
                sellerName = soldByInlineMatch[1].trim();
                console.log(`[Flipkart] Inline match at [${i}]: "${s}" -> captured: "${sellerName}"`);
                // Clean up: remove trailing address parts
                sellerName = sellerName.replace(/\s*,.*$/, '').replace(/\s+\d{2,}.*$/, '').trim();
                console.log(`[Flipkart] After cleanup: "${sellerName}"`);
                if (sellerName.length > 0) break;
            }
            // Check if item is "Sold By", "Sold By:", "Sold by :" etc. WITHOUT name inline
            // Then look at next items for the actual name
            if (/^Sold\s*[Bb]y\s*:?\s*$/i.test(s) || /^Sold\s*[Bb]y\s*$/i.test(s)) {
                console.log(`[Flipkart] Split match at [${i}]: "${s}"`);
                for (let j = i + 1; j < Math.min(i + 4, itemStrings.length); j++) {
                    let candidate = itemStrings[j].trim();
                    console.log(`[Flipkart] Checking [${j}]: "${candidate}"`);
                    // Skip colons, empty strings, short punctuation
                    if (!candidate || candidate.length < 2 || /^[:\s.,]+$/.test(candidate)) {
                        console.log(`[Flipkart] -> Skipped (empty/short/punctuation)`);
                        continue;
                    }
                    // Remove leading colon if present (e.g., ": JB CREATIONS")
                    candidate = candidate.replace(/^[:\s]+/, '').trim();
                    if (candidate.length >= 2 && /^[A-Za-z]/.test(candidate)) {
                        sellerName = candidate.replace(/\s*,.*$/, '').replace(/\s+\d{2,}.*$/, '').trim();
                        console.log(`[Flipkart] -> Accepted: "${sellerName}"`);
                        break;
                    } else {
                        console.log(`[Flipkart] -> Rejected (doesn't start with letter or too short)`);
                    }
                }
                if (sellerName) break;
            }
        }
        
        console.log(`[Flipkart] Final seller name: "${sellerName || 'UNKNOWN SELLER'}"`);
        
        return {
            platform: 'FLIPKART',
            subGroup: sellerName ? sellerName.toUpperCase() : 'UNKNOWN SELLER',
            seller: sellerName || 'Unknown'
        };
    }
    
    return null;
}

/**
 * Item-level platform detection for the sorter tab.
 */
function detectPlatformFromItems(rawItems) {
    const itemStrings = rawItems
        .filter(item => item.str && item.str.trim())
        .map(item => item.str.trim());
    const allTextUpper = itemStrings.join(' ').toUpperCase();
    
    // Meesho check: return address + courier + pickup
    let meeshoReturnAddress = null;
    for (let i = 0; i < itemStrings.length; i++) {
        const s = itemStrings[i];
        const retMatch = s.match(/(?:return\s+to|undelivered.*return.*to):?\s*$/i);
        if (retMatch) {
            for (let j = i + 1; j < Math.min(i + 5, itemStrings.length); j++) {
                const candidate = itemStrings[j].trim();
                if (candidate && candidate.length >= 2 && /^[A-Za-z][A-Za-z0-9_-]*$/.test(candidate)) {
                    meeshoReturnAddress = candidate;
                    break;
                }
            }
            if (meeshoReturnAddress) break;
        }
        const fullMatch = s.match(/return\s+to:?\s+([A-Za-z][A-Za-z0-9_-]+)/i);
        if (fullMatch) { meeshoReturnAddress = fullMatch[1]; break; }
        const partialMatch = s.match(/if\s+undelivered.*return\s+to:?\s*([A-Za-z][A-Za-z0-9_-]+)/i);
        if (partialMatch && partialMatch[1]) { meeshoReturnAddress = partialMatch[1]; break; }
    }
    
    if (meeshoReturnAddress) {
        const couriers = LABEL_CRITERIA.meesho.couriers || ['DELHIVERY', 'SHADOWFAX', 'VALMO', 'XPRESS BEES'];
        const pickupKeyword = (LABEL_CRITERIA.meesho.pickupKeyword || 'PICKUP').toUpperCase();
        const hasPickup = allTextUpper.includes(pickupKeyword);
        let hasCourier = false;
        if (hasPickup) {
            for (const courier of couriers) {
                if (allTextUpper.includes(courier.toUpperCase())) { hasCourier = true; break; }
            }
        }
        if (hasCourier) {
            return { platform: 'meesho', subGroup: meeshoReturnAddress.toUpperCase() };
        }
    }
    
    // Flipkart check
    const shippingKeyword = (LABEL_CRITERIA.flipkart.shippingAddressKeyword || 'Shipping/Customer address:').toUpperCase();
    if (allTextUpper.includes(shippingKeyword)) {
        console.log('[FK Sorter] Found shipping keyword, searching for seller...');
        let sellerName = null;
        for (let i = 0; i < itemStrings.length; i++) {
            const soldByInlineMatch = itemStrings[i].match(/Sold\s*[Bb]y\s*:\s*([A-Za-z].+)/i);
            if (soldByInlineMatch && soldByInlineMatch[1].trim()) {
                sellerName = soldByInlineMatch[1].trim().replace(/\s*,.*$/, '').replace(/\s+\d{2,}.*$/, '').trim();
                console.log(`[FK Sorter] Inline match: "${sellerName}"`);
                if (sellerName.length > 0) break;
            }
            if (/^Sold\s*[Bb]y\s*:?\s*$/i.test(itemStrings[i]) || /^Sold\s*[Bb]y\s*$/i.test(itemStrings[i])) {
                console.log(`[FK Sorter] Split match at [${i}]: "${itemStrings[i]}"`);
                for (let j = i + 1; j < Math.min(i + 4, itemStrings.length); j++) {
                    let candidate = itemStrings[j].trim();
                    if (!candidate || candidate.length < 2 || /^[:\s.,]+$/.test(candidate)) continue;
                    candidate = candidate.replace(/^[:\s]+/, '').trim();
                    if (candidate.length >= 2 && /^[A-Za-z]/.test(candidate)) {
                        sellerName = candidate.replace(/\s*,.*$/, '').replace(/\s+\d{2,}.*$/, '').trim();
                        console.log(`[FK Sorter] Split seller: "${sellerName}"`);
                        break;
                    }
                }
                if (sellerName) break;
            }
        }
        console.log(`[FK Sorter] Final: "${sellerName || 'UNKNOWN SELLER'}"`);
        return { platform: 'flipkart', subGroup: sellerName ? sellerName.toUpperCase() : 'UNKNOWN SELLER' };
    }
    
    // Amazon check
    if (allTextUpper.includes('AMAZON') || allTextUpper.includes('AMAZON.IN')) {
        return { platform: 'amazon', subGroup: 'AMAZON' };
    }
    
    return { platform: 'unknown', subGroup: 'UNKNOWN' };
}

function extractLabelInfo(text, fileName, pageNum) {
    const textUpper = text.toUpperCase();
    
    // ========================================
    // CHECK FOR MEESHO LABELS
    // Pattern: "If undelivered, return to: XXXXX" + courier with PICKUP
    // ========================================
    // Use configurable pattern
    const returnAddressPattern = LABEL_CRITERIA.meesho.returnAddressPattern;
    const returnMatch = text.match(returnAddressPattern);
    
    if (returnMatch && returnMatch[1]) {
        // This is a Meesho label - check for courier with PICKUP
        const couriers = LABEL_CRITERIA.meesho.couriers;
        const pickupKeyword = LABEL_CRITERIA.meesho.pickupKeyword;
        let detectedCourier = null;
        
        for (const courier of couriers) {
            if (textUpper.includes(courier) && textUpper.includes(pickupKeyword)) {
                detectedCourier = courier;
                break;
            }
        }
        
        if (detectedCourier) {
            return {
                platform: 'MEESHO',
                subGroup: returnMatch[1].toUpperCase(), // G-XID, XIDXID, etc.
                courier: detectedCourier
            };
        }
    }
    
    // ========================================
    // CHECK FOR FLIPKART LABELS
    // Pattern: "Shipping/Customer address:" + "Sold By: XXXXX"
    // ========================================
    const shippingKeyword = LABEL_CRITERIA.flipkart.shippingAddressKeyword;
    if (text.includes(shippingKeyword) || textUpper.includes(shippingKeyword.toUpperCase())) {
        // This is a Flipkart label - look for Sold By
        const soldByPattern = LABEL_CRITERIA.flipkart.soldByPattern;
        const soldByMatch = text.match(soldByPattern);
        
        if (soldByMatch && soldByMatch[1]) {
            const sellerName = soldByMatch[1].trim();
            return {
                platform: 'FLIPKART',
                subGroup: sellerName.toUpperCase(),
                seller: sellerName
            };
        } else {
            // Flipkart label but no seller found
            return {
                platform: 'FLIPKART',
                subGroup: 'UNKNOWN SELLER',
                seller: 'Unknown'
            };
        }
    }
    
    // No match found
    return null;
}

function determineSkipReason(text) {
    const textUpper = text.toUpperCase();
    
    // Check what patterns were found (use flexible patterns to catch rotated text)
    const hasReturnAddress = /if\s+undelivered,?\s+return\s+to:/i.test(text);
    const hasShippingAddress = text.includes('Shipping/Customer address:') || textUpper.includes('SHIPPING/CUSTOMER ADDRESS:');
    const hasCourier = textUpper.includes('DELHIVERY') || textUpper.includes('SHADOWFAX') || 
                       textUpper.includes('VALMO') || textUpper.includes('XPRESS BEES');
    const hasPickup = textUpper.includes('PICKUP');
    const hasSoldBy = /Sold\s*By\s*:/i.test(text);
    
    // Check for partial platform indicators (might be rotated/garbled)
    const hasMeeshoKeywords = textUpper.includes('MEESHO') || textUpper.includes('UNDELIVERED');
    const hasFlipkartKeywords = textUpper.includes('FLIPKART') || textUpper.includes('EKART') || 
                                 textUpper.includes('SOLD BY');
    
    // Determine most likely reason
    if (hasReturnAddress && hasCourier && !hasPickup) {
        return 'Meesho return address found, but missing "PICKUP" with courier';
    } else if (hasReturnAddress && !hasCourier) {
        return 'Meesho return address found, but no valid courier detected';
    } else if (hasShippingAddress && !hasSoldBy) {
        return 'Flipkart shipping address found, but missing "Sold By" field';
    } else if (hasShippingAddress && hasSoldBy) {
        return 'Flipkart label detected but seller name could not be extracted';
    } else if (hasCourier && !hasReturnAddress && !hasShippingAddress) {
        return 'Courier found but missing platform identifiers';
    } else if (hasMeeshoKeywords && !hasReturnAddress) {
        return 'Possible Meesho label but text may be rotated/unreadable';
    } else if (hasFlipkartKeywords && !hasShippingAddress) {
        return 'Possible Flipkart label but text may be rotated/unreadable';
    } else if (text.trim().length < 50) {
        return 'Page content too short or mostly blank';
    } else {
        return 'No Meesho or Flipkart identifiers found (may be rotated or different format)';
    }
}

function countLabelsByGroup(labelsData) {
    const results = {
        MEESHO: {
            total: 0,
            subGroups: {} // e.g., { 'XIDXID': { total: 5, couriers: { 'DELHIVERY': 3, 'SHADOWFAX': 2 } } }
        },
        FLIPKART: {
            total: 0,
            sellers: {} // e.g., { 'JB CREATIONS': 3, 'XIDLZZ': 2 }
        }
    };
    
    for (const label of labelsData) {
        if (label.platform === 'MEESHO') {
            results.MEESHO.total++;
            
            const subGroup = label.subGroup;
            if (!results.MEESHO.subGroups[subGroup]) {
                results.MEESHO.subGroups[subGroup] = {
                    total: 0,
                    couriers: {}
                };
            }
            results.MEESHO.subGroups[subGroup].total++;
            
            const courier = label.courier;
            if (!results.MEESHO.subGroups[subGroup].couriers[courier]) {
                results.MEESHO.subGroups[subGroup].couriers[courier] = 0;
            }
            results.MEESHO.subGroups[subGroup].couriers[courier]++;
            
        } else if (label.platform === 'FLIPKART') {
            results.FLIPKART.total++;
            
            const seller = label.subGroup;
            if (!results.FLIPKART.sellers[seller]) {
                results.FLIPKART.sellers[seller] = 0;
            }
            results.FLIPKART.sellers[seller]++;
        }
    }
    
    return results;
}

function displayCounterResults(groupedResults, totalPages, skippedPages) {
    const meeshoTotal = groupedResults.MEESHO.total;
    const flipkartTotal = groupedResults.FLIPKART.total;
    const grandTotal = meeshoTotal + flipkartTotal;
    
    counterTotalLabels.textContent = grandTotal;
    
    // Count unique sub-groups
    const meeshoSubGroups = Object.keys(groupedResults.MEESHO.subGroups).length;
    const flipkartSellers = Object.keys(groupedResults.FLIPKART.sellers).length;
    counterTotalGroups.textContent = meeshoSubGroups + flipkartSellers;
    
    // Generate HTML and text output
    let groupsHTML = '';
    let textOutput = '';
    
    // ========================================
    // MEESHO SECTION
    // ========================================
    if (meeshoTotal > 0) {
        groupsHTML += `
            <div class="counter-platform-section">
                <div class="platform-header meesho-header">
                    <h3>🛒 MEESHO</h3>
                    <span class="platform-total">Total: ${meeshoTotal}</span>
                </div>
        `;
        textOutput += `=== MEESHO ===\n`;
        textOutput += `MEESHO TOTAL - ${meeshoTotal}\n\n`;
        
        // Sort sub-groups: XIDXID and G-XID first, then alphabetically
        const sortedSubGroups = Object.keys(groupedResults.MEESHO.subGroups).sort((a, b) => {
            if (a === 'XIDXID') return -1;
            if (b === 'XIDXID') return 1;
            if (a === 'G-XID' || a === 'G_XID') return -1;
            if (b === 'G-XID' || b === 'G_XID') return 1;
            return a.localeCompare(b);
        });
        
        for (const subGroupName of sortedSubGroups) {
            const subGroup = groupedResults.MEESHO.subGroups[subGroupName];
            
            groupsHTML += `
                <div class="counter-group">
                    <div class="counter-group-header">
                        <h4>${subGroupName}</h4>
                        <span class="counter-group-total">TOTAL - ${subGroup.total}</span>
                    </div>
                    <div class="counter-group-items">
            `;
            
            textOutput += `${subGroupName} TOTAL - ${subGroup.total}\n`;
            
            // Sort couriers alphabetically
            const sortedCouriers = Object.keys(subGroup.couriers).sort();
            
            for (const courier of sortedCouriers) {
                const count = subGroup.couriers[courier];
                groupsHTML += `
                    <div class="counter-item">
                        <span class="courier-name">${courier}</span>
                        <span class="courier-count">${count}</span>
                    </div>
                `;
                textOutput += `  ${courier} - ${count}\n`;
            }
            
            groupsHTML += `
                    </div>
                </div>
            `;
            textOutput += '\n';
        }
        
        groupsHTML += `</div>`;
    }
    
    // ========================================
    // FLIPKART SECTION
    // ========================================
    if (flipkartTotal > 0) {
        groupsHTML += `
            <div class="counter-platform-section">
                <div class="platform-header flipkart-header">
                    <h3>🛍️ FLIPKART</h3>
                    <span class="platform-total">Total: ${flipkartTotal}</span>
                </div>
                <div class="counter-group">
                    <div class="counter-group-header flipkart-group-header">
                        <h4>Sellers</h4>
                        <span class="counter-group-total">TOTAL - ${flipkartTotal}</span>
                    </div>
                    <div class="counter-group-items">
        `;
        
        textOutput += `=== FLIPKART ===\n`;
        textOutput += `FLIPKART TOTAL - ${flipkartTotal}\n\n`;
        
        // Sort sellers alphabetically, but put JB CREATIONS first
        const sortedSellers = Object.keys(groupedResults.FLIPKART.sellers).sort((a, b) => {
            if (a.includes('JB CREATIONS') || a.includes('JB CREATION')) return -1;
            if (b.includes('JB CREATIONS') || b.includes('JB CREATION')) return 1;
            return a.localeCompare(b);
        });
        
        for (const seller of sortedSellers) {
            const count = groupedResults.FLIPKART.sellers[seller];
            groupsHTML += `
                <div class="counter-item">
                    <span class="seller-name">${seller}</span>
                    <span class="courier-count">${count}</span>
                </div>
            `;
            textOutput += `${seller} - ${count}\n`;
        }
        
        groupsHTML += `
                    </div>
                </div>
            </div>
        `;
        textOutput += '\n';
    }
    
    // ========================================
    // GRAND TOTAL
    // ========================================
    textOutput += `==============================\n`;
    textOutput += `TODAYS TOTAL - ${grandTotal}\n`;
    textOutput += `==============================\n`;
    
    // ========================================
    // SKIPPED PAGES / ERRORS
    // ========================================
    if (skippedPages.length > 0) {
        groupsHTML += `
            <div class="counter-errors-section">
                <div class="errors-header">
                    <div>
                        <h4>⚠️ Skipped Pages (${skippedPages.length})</h4>
                        <p>These pages did not match Meesho or Flipkart criteria</p>
                    </div>
                    <button class="btn btn-view-all-skipped" id="viewAllSkippedBtn" disabled>
                        📄 Creating PDF...
                    </button>
                </div>
                <div class="errors-list">
        `;
        
        textOutput += `\n⚠️ SKIPPED PAGES (${skippedPages.length}):\n`;
        
        for (const skipped of skippedPages) {
            groupsHTML += `
                <div class="error-item">
                    <span class="error-file">📄 ${skipped.fileName}</span>
                    <span class="error-page">Page ${skipped.pageNum}</span>
                    <span class="error-reason">${skipped.reason || 'Unknown criteria'}</span>
                </div>
            `;
            textOutput += `  - ${skipped.fileName}, Page ${skipped.pageNum} (${skipped.reason || 'Unknown'})\n`;
        }
        
        groupsHTML += `
                </div>
            </div>
        `;
    }
    
    counterGroupsContainer.innerHTML = groupsHTML;
    counterTextOutput.textContent = textOutput.trim();
    
    // Create PDF after DOM is rendered
    if (skippedPages.length > 0) {
        setTimeout(() => createSkippedPagesPDF(skippedPages), 100);
    }
}

// Global variable to store skipped pages PDF URL
let skippedPagesPdfUrl = null;

// Function to create a merged PDF of all skipped pages with reasons
async function createSkippedPagesPDF(skippedPages) {
    const viewBtn = document.getElementById('viewAllSkippedBtn');
    
    if (!viewBtn) {
        console.error('View button not found');
        return;
    }
    
    try {
        viewBtn.textContent = '📄 Creating PDF...';
        viewBtn.disabled = true;
        
        // Create a new PDF document
        const mergedPdfDoc = await PDFLib.PDFDocument.create();
        
        // Embed a font for adding text
        const helveticaFont = await mergedPdfDoc.embedFont(PDFLib.StandardFonts.Helvetica);
        const helveticaBold = await mergedPdfDoc.embedFont(PDFLib.StandardFonts.HelveticaBold);
        
        for (let i = 0; i < skippedPages.length; i++) {
            const skipped = skippedPages[i];
            const file = counterUploadedFiles[skipped.fileIndex];
            
            if (!file) continue;
            
            // Update button with progress
            viewBtn.textContent = `📄 Processing ${i + 1}/${skippedPages.length}...`;
            
            // Load the source PDF
            const arrayBuffer = await file.arrayBuffer();
            const sourcePdf = await PDFLib.PDFDocument.load(arrayBuffer);
            
            // Copy the specific page (pages are 0-indexed in pdf-lib)
            const [copiedPage] = await mergedPdfDoc.copyPages(sourcePdf, [skipped.pageNum - 1]);
            const addedPage = mergedPdfDoc.addPage(copiedPage);
            
            // Get page dimensions
            const { width, height } = addedPage.getSize();
            
            // Add a red banner at the top with the reason
            const bannerHeight = 60;
            const padding = 10;
            
            // Draw red background banner
            addedPage.drawRectangle({
                x: 0,
                y: height - bannerHeight,
                width: width,
                height: bannerHeight,
                color: PDFLib.rgb(0.937, 0.267, 0.267), // #ef4444
            });
            
            // Draw white text - Title (no emoji - WinAnsi encoding limitation)
            addedPage.drawText('! SKIPPED PAGE !', {
                x: padding,
                y: height - bannerHeight + 35,
                size: 14,
                font: helveticaBold,
                color: PDFLib.rgb(1, 1, 1),
            });
            
            // Draw reason text (ensure no special characters)
            const reasonText = `Reason: ${(skipped.reason || 'No Meesho/Flipkart criteria matched').replace(/[^\x00-\x7F]/g, '')}`;
            addedPage.drawText(reasonText, {
                x: padding,
                y: height - bannerHeight + 15,
                size: 10,
                font: helveticaFont,
                color: PDFLib.rgb(1, 1, 1),
            });
            
            // Draw file info
            const fileInfo = `File: ${skipped.fileName} | Page: ${skipped.pageNum}`;
            const fileInfoWidth = helveticaFont.widthOfTextAtSize(fileInfo, 8);
            addedPage.drawText(fileInfo, {
                x: width - fileInfoWidth - padding,
                y: height - bannerHeight + 25,
                size: 8,
                font: helveticaFont,
                color: PDFLib.rgb(1, 1, 1),
            });
            
            // Allow UI to update
            await new Promise(resolve => setTimeout(resolve, 0));
        }
        
        // Save the merged PDF
        viewBtn.textContent = '💾 Saving PDF...';
        const mergedPdfBytes = await mergedPdfDoc.save();
        const blob = new Blob([mergedPdfBytes], { type: 'application/pdf' });
        
        // Revoke old URL if exists
        if (skippedPagesPdfUrl) {
            URL.revokeObjectURL(skippedPagesPdfUrl);
        }
        
        // Create new URL
        skippedPagesPdfUrl = URL.createObjectURL(blob);
        
        // Update button to view the PDF
        viewBtn.textContent = `👁️ View All ${skippedPages.length} Skipped Pages`;
        viewBtn.disabled = false;
        viewBtn.onclick = () => {
            window.open(skippedPagesPdfUrl, '_blank');
        };
        
    } catch (error) {
        console.error('Error creating skipped pages PDF:', error);
        if (viewBtn) {
            viewBtn.textContent = '❌ Error creating PDF';
            viewBtn.disabled = true;
        }
        alert('Error creating skipped pages PDF: ' + error.message);
    }
}

function copyCounterResults() {
    const text = counterTextOutput.textContent;
    navigator.clipboard.writeText(text).then(() => {
        copyFeedback.style.display = 'inline';
        setTimeout(() => {
            copyFeedback.style.display = 'none';
        }, 2000);
    }).catch(err => {
        console.error('Failed to copy:', err);
        alert('Failed to copy results. Please select and copy manually.');
    });
}

// ===============================
// ORIGINAL LABEL SORTING FUNCTIONS
// ===============================

function clearFiles() {
    clearFinderUploadRetryTimer();
    uploadedFiles = [];
    processedPDF = null;
    sortedPages = [];
    fileInput.value = '';
    processBtn.disabled = true;
    clearBtn.style.display = 'none';
    platformInfo.style.display = 'none';
    resultsSection.style.display = 'none';
    statusSection.style.display = 'none';
    
    // Reset stock deduction flag for new batch
    stockAlreadyDeducted = false;
    finderCapturedForBatch = false;
    currentProcessedBatchToken = '';
    latestSortedPdfName = '';
    labelOccurrences = {};
    pendingFinderCaptureJob = null;
    isStockUpdateInProgress = false;

    if (updateStockBtn) {
        updateStockBtn.disabled = false;
    }

    if (stockUpdateStatus) {
        stockUpdateStatus.innerHTML = '';
        stockUpdateStatus.style.display = 'none';
    }

    renderFinderUploadStatus();
    
    // Reset upload area text
    const uploadText = uploadArea.querySelector('h2');
    const uploadSubtext = uploadArea.querySelector('p');
    uploadText.textContent = 'Drop your PDF files here';
    uploadSubtext.textContent = 'or click to browse (Ctrl+Click or Shift+Click to select multiple)';
}

function handleFileSelect(e) {
    const files = Array.from(e.target.files);
    if (files.length > 0) {
        handleFiles(files);
    }
}

async function handleFiles(files) {
    // Merge with existing files instead of replacing
    const existingFileNames = new Set(uploadedFiles.map(f => f.name));
    const newFiles = files.filter(f => !existingFileNames.has(f.name));
    
    // Add only new files to avoid duplicates
    uploadedFiles = [...uploadedFiles, ...newFiles];
    
    if (uploadedFiles.length > 0) {
        processBtn.disabled = false;
        clearBtn.style.display = 'block';
        
        // Update upload area text
        const uploadText = uploadArea.querySelector('h2');
        const uploadSubtext = uploadArea.querySelector('p');
        uploadText.textContent = `${uploadedFiles.length} file(s) selected`;
        
        // Show file names (limit display to avoid overflow)
        const displayNames = uploadedFiles.slice(0, 3).map(f => f.name);
        if (uploadedFiles.length > 3) {
            displayNames.push(`... and ${uploadedFiles.length - 3} more`);
        }
        uploadSubtext.textContent = displayNames.join(', ');
        
        // Get file info with page counts
        const fileInfoList = await detectPlatforms(uploadedFiles);
        
        // Display file info
        displayPlatformInfo(fileInfoList);
    }
}

async function detectPlatforms(files) {
    // Get page counts for each file
    const fileInfoPromises = files.map(async (file) => {
        try {
            const arrayBuffer = await file.arrayBuffer();
            const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
            return {
                name: file.name,
                pageCount: pdf.numPages
            };
        } catch (error) {
            console.error(`Error reading ${file.name}:`, error);
            return {
                name: file.name,
                pageCount: 0
            };
        }
    });
    
    return await Promise.all(fileInfoPromises);
}

function displayPlatformInfo(fileInfoList) {
    let html = '';
    
    fileInfoList.forEach(fileInfo => {
        html += `
            <div class="platform-stat">
                <div class="platform-stat-icon">📄</div>
                <div class="platform-stat-content">
                    <span class="platform-stat-name">${fileInfo.name}</span>
                    <span class="platform-stat-count">${fileInfo.pageCount} page${fileInfo.pageCount !== 1 ? 's' : ''}</span>
                </div>
            </div>
        `;
    });
    
    platformStats.innerHTML = html;
    platformInfo.style.display = 'block';
}

async function processLabels() {
    if (uploadedFiles.length === 0) return;
    
    // Show status section
    statusSection.style.display = 'block';
    resultsSection.style.display = 'none';
    processBtn.disabled = true;
    
    try {
        updateProgress(0, 'Starting processing...');
        
        // Process all PDFs
        const allPages = [];
        let fileIndex = 0;
        
        for (const file of uploadedFiles) {
            fileIndex++;
            updateProgress(
                (fileIndex / uploadedFiles.length) * 50,
                `Processing ${file.name} (${fileIndex}/${uploadedFiles.length})...`
            );
            
            const pages = await extractPagesFromPDF(file);
            allPages.push(...pages);
        }
        
        updateProgress(60, 'Analyzing labels...');
        
        // Sort pages based on priority
        const { priorityPages, otherPages, outputPages, matchedLabels, labelCounts, labelStatPages } = sortPages(allPages);
        
        // Store sorted pages globally for SKU extraction
        sortedPages = outputPages;
        
        // Store label counts globally for use during download
        labelOccurrences = labelCounts;
        
        // Reset stock deduction flag for this new processing batch
        stockAlreadyDeducted = false;
        finderCapturedForBatch = false;
        currentProcessedBatchToken = `batch_${Date.now()}_${Math.random().toString(36).slice(2, 9)}`;
        
        updateProgress(80, 'Creating sorted PDF...');
        
        // Create new PDF with sorted pages
        processedPDF = await createSortedPDF(outputPages, uploadedFiles);
        latestSortedPdfName = `sorted_labels_${new Date().getTime()}.pdf`;
        initializeFinderUploadForCurrentBatch();
        
        updateProgress(100, 'Complete!');
        
        // Display results with barcode-label-only counts
        const totalLabelPages = labelStatPages.length;
        const matchedLabelPages = priorityPages.length;
        const unmatchedLabelPages = Math.max(0, totalLabelPages - matchedLabelPages);
        displayResults(totalLabelPages, matchedLabelPages, unmatchedLabelPages, matchedLabels, labelStatPages, labelCounts);
        
    } catch (error) {
        console.error('Error processing PDFs:', error);
        statusText.textContent = `Error: ${error.message}`;
        statusText.style.color = 'red';
        processBtn.disabled = false;
    }
}

async function extractPagesFromPDF(file) {
    const arrayBuffer = await file.arrayBuffer();
    const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
    const pages = [];
    
    for (let i = 1; i <= pdf.numPages; i++) {
        const page = await pdf.getPage(i);
        const textContent = await page.getTextContent();
        const rawItems = textContent.items;
        
        // Extract text with rotation support (handles 90°, 180°, 270° rotated labels)
        const textVariants = extractTextWithRotationSupport(textContent);
        const isBarcodeLabel = hasBarcodeLikeContentForCounter(textVariants, rawItems);
        
        // Detect platform from text content trying all rotation variants
        // Pass raw items for item-level fallback detection (handles rotated labels)
        const textDetection = detectPlatformFromTextMulti(textVariants, rawItems);

        // Only page-level detection determines label platform. Non-detected pages stay unknown.
        const platform = textDetection.platform;
        const subGroup = textDetection.subGroup;
        
        // Combine all text variants for priority label search (handles rotated text)
        const combinedText = textVariants.join(' ');
        
        pages.push({
            fileName: file.name,
            pageNumber: i,
            text: combinedText.toLowerCase(),
            isBarcodeLabel,
            platform: platform,
            subGroup: subGroup,  // Store sub-group info (XID, JBCREATIONS, seller name, etc.)
            fileRef: file  // Store file reference instead of ArrayBuffer
        });
    }

    for (let i = 0; i < pages.length; i++) {
        const currentPage = pages[i];
        const nextPage = pages[i + 1];

        if (!nextPage) continue;
        if (!hasAmazonInvoicePageMarkerForSorter(nextPage.text)) continue;

        currentPage.platform = 'amazon';
        currentPage.subGroup = 'AMAZON';
        currentPage.isAmazonPairedLabel = true;

        if (!isRecognizedSorterPlatform(nextPage.platform)) {
            nextPage.platform = 'amazon';
            nextPage.subGroup = 'AMAZON';
        }
    }
    
    return pages;
}

/**
 * Detect platform from page text content (more accurate than filename)
 * Uses same logic as label counter section with configurable criteria
 */
function detectPlatformFromText(text) {
    const textUpper = text.toUpperCase();
    
    // CHECK FOR MEESHO LABELS
    // Pattern: "If undelivered, return to: XXXXX" + courier with PICKUP
    const returnAddressPattern = LABEL_CRITERIA.meesho.returnAddressPattern;
    const returnMatch = text.match(returnAddressPattern);
    
    if (returnMatch && returnMatch[1]) {
        // Check for courier with PICKUP to confirm it's Meesho
        const couriers = LABEL_CRITERIA.meesho.couriers;
        const pickupKeyword = LABEL_CRITERIA.meesho.pickupKeyword;
        let hasCourier = false;
        
        for (const courier of couriers) {
            if (textUpper.includes(courier) && textUpper.includes(pickupKeyword)) {
                hasCourier = true;
                break;
            }
        }
        
        if (hasCourier) {
            const returnAddress = returnMatch[1].toUpperCase();
            
            // Identify sub-group: G-XID, XIDXID, JBCREATIONS, etc.
            if (returnAddress.includes('XID') || returnAddress === 'XIDXID') {
                return { platform: 'meesho', subGroup: returnAddress };
            } else if (returnAddress.includes('JB') || returnAddress.includes('JBCREATION')) {
                return { platform: 'meesho', subGroup: returnAddress };
            } else if (returnAddress.startsWith('G-')) {
                return { platform: 'meesho', subGroup: returnAddress };
            } else {
                return { platform: 'meesho', subGroup: returnAddress };
            }
        }
    }
    
    // CHECK FOR FLIPKART LABELS
    // Pattern: "Shipping/Customer address:" + "Sold By: XXXXX"
    const shippingKeyword = LABEL_CRITERIA.flipkart.shippingAddressKeyword;
    if (text.includes(shippingKeyword) || textUpper.includes(shippingKeyword.toUpperCase())) {
        const soldByPattern = LABEL_CRITERIA.flipkart.soldByPattern;
        const soldByMatch = text.match(soldByPattern);
        
        if (soldByMatch && soldByMatch[1]) {
            const sellerName = soldByMatch[1].trim().toUpperCase();
            
            // Check if it's JB CREATIONS or similar
            if (sellerName.includes('JB CREATION') || sellerName.includes('JB CREATION')) {
                return { platform: 'flipkart', subGroup: sellerName };
            } else {
                return { platform: 'flipkart', subGroup: sellerName };
            }
        } else {
            return { platform: 'flipkart', subGroup: 'UNKNOWN SELLER' };
        }
    }
    
    // CHECK FOR AMAZON (basic detection)
    if (textUpper.includes('AMAZON') || textUpper.includes('AMAZON.IN')) {
        return { platform: 'amazon', subGroup: 'AMAZON' };
    }
    
    // No platform detected
    return { platform: 'unknown', subGroup: 'UNKNOWN' };
}

function sortPages(pages) {
    const priorityPages = [];
    const otherPages = [];
    const matchedLabels = new Set();
    const priorityMap = new Map();
    const labelCounts = {}; // Count occurrences of each label
    
    // Initialize label counts
    PRIORITY_LABELS.forEach(label => {
        labelCounts[label] = 0;
    });
    
    // Create priority index map
    PRIORITY_LABELS.forEach((label, index) => {
        priorityMap.set(label.toLowerCase(), index);
    });
    
    // Step 1: pair label + invoice pages first (same file, immediate next page)
    const pageOrders = buildPageOrdersByAdjacency(pages);

    // Step 2: sort based on priority using only the LABEL page text in each order
    const priorityOrders = [];
    const otherOrders = [];

    for (const order of pageOrders) {
        const page = order.labelPage;
        const isCountableLabelPage = isSorterLabelPage(page);

        // Only barcode-identified label pages participate in label matching/counting stats
        if (!isCountableLabelPage) {
            otherOrders.push(order);
            continue;
        }

        let matched = false;
        let matchedLabel = null;
        let priorityIndex = Infinity;

        for (const label of PRIORITY_LABELS) {
            const labelLower = label.toLowerCase();
            const textLower = page.text || '';
            const index = textLower.indexOf(labelLower);

            if (index !== -1) {
                const charAfterLabel = textLower.charAt(index + labelLower.length);
                if (charAfterLabel !== ',' && !/\d/.test(charAfterLabel)) {
                    matched = true;
                    const currentIndex = priorityMap.get(labelLower);
                    if (currentIndex < priorityIndex) {
                        priorityIndex = currentIndex;
                        matchedLabel = label;
                    }
                }
            }
        }

        if (matched) {
            const enrichedLabelPage = { ...page, priorityIndex, matchedLabel };
            priorityPages.push(enrichedLabelPage);
            priorityOrders.push({
                ...order,
                labelPage: enrichedLabelPage,
                priorityIndex,
                matchedLabel,
            });
            matchedLabels.add(matchedLabel);
            labelCounts[matchedLabel] = (labelCounts[matchedLabel] || 0) + 1;
        } else {
            otherPages.push(page);
            otherOrders.push(order);
        }
    }

    priorityOrders.sort((a, b) => a.priorityIndex - b.priorityIndex);

    const outputPages = [];
    for (const order of [...priorityOrders, ...otherOrders]) {
        for (const leadingPage of order.leadingPages || []) {
            outputPages.push(leadingPage);
        }

        if (order.labelPage) {
            outputPages.push(order.labelPage);
        }

        for (const invoicePage of order.invoicePages) {
            outputPages.push(invoicePage);
        }
    }

    const labelStatPages = pageOrders
        .filter(order => isSorterLabelPage(order.labelPage))
        .map(order => order.labelPage);
    
    // Filter to only labels that were found
    const foundLabelCounts = {};
    for (const label of matchedLabels) {
        foundLabelCounts[label] = labelCounts[label];
    }
    
    return {
        priorityPages,
        otherPages,
        outputPages,
        labelStatPages,
        matchedLabels: Array.from(matchedLabels),
        labelCounts: foundLabelCounts // Return the counts
    };
}

function extractOverlayNumberFromText(text) {
    if (!text || typeof text !== 'string') return null;
    const match = text.match(/#\s*(\d{1,8})\b/);
    return match ? match[1] : null;
}

function hasBarcodeLikeTextForSorter(text) {
    if (!text || typeof text !== 'string') return false;
    const upper = text.toUpperCase();

    if (upper.includes('BARCODE')) return true;
    if (/\*[A-Z0-9\-]{6,}\*/.test(upper)) return true;

    // Compact alphanumeric barcode-like tokens
    const tokens = upper.split(/\s+/).filter(Boolean);
    for (const token of tokens) {
        const compact = token.replace(/[^A-Z0-9\-]/g, '');
        if (compact.length >= 10 && /\d/.test(compact) && /[A-Z]/.test(compact)) {
            return true;
        }
        if (/^\d{12,}$/.test(compact)) {
            return true;
        }
    }

    return false;
}

function isBarcodeLabelPageForSorter(page) {
    if (page && typeof page.isBarcodeLabel === 'boolean') {
        return page.isBarcodeLabel;
    }

    return hasBarcodeLikeTextForSorter(page && typeof page.text === 'string' ? page.text : '');
}

function hasAmazonInvoicePageMarkerForSorter(text) {
    if (!text || typeof text !== 'string') return false;

    return /tax\s+invoice\s*\/\s*bill\s+of\s+supply\s*\/\s*cash\s+memo/i.test(text);
}

function hasAmazonLabelLikeTextForSorter(text) {
    if (!text || typeof text !== 'string') return false;

    if (!/amazon(?:\.in)?/i.test(text)) return false;
    if (hasAmazonInvoicePageMarkerForSorter(text)) return false;

    return /ship(?:ping)?|delivery|track(?:ing)?|awb|customer\s+address|ship\s+to|dispatch|barcode|qr\s*code/i.test(text);
}

function isRecognizedSorterPlatform(platform) {
    return platform === 'flipkart' || platform === 'meesho' || platform === 'amazon';
}

function isSorterLabelPage(page) {
    if (!page || !isRecognizedSorterPlatform(page.platform)) {
        return false;
    }

    if (page.platform === 'amazon') {
        const pageText = typeof page.text === 'string' ? page.text : '';
        if (hasAmazonInvoicePageMarkerForSorter(pageText)) {
            return false;
        }

        return page.isAmazonPairedLabel || isBarcodeLabelPageForSorter(page) || hasAmazonLabelLikeTextForSorter(pageText);
    }

    return isBarcodeLabelPageForSorter(page);
}

function hasBarcodeLikeContentForCounter(textVariants, rawItems) {
    const variants = Array.isArray(textVariants) ? textVariants : [];
    const combinedText = variants.join(' ');
    const combinedUpper = combinedText.toUpperCase();

    const hasInvoiceHeavyMarkers =
        /TAX\s+INVOICE|\bINVOICE\b|\bHSN\b|AMOUNT\s+IN\s+WORDS|TOTAL\s+AMOUNT|NET\s+AMOUNT/i.test(combinedText);

    const hasStrongBarcodeKeywords =
        /\bBARCODE\b|\bAWB\b|TRACKING\s*(ID|NO|NUMBER)?/i.test(combinedText);

    const hasStarWrappedBarcode = /\*[A-Z0-9\-]{6,}\*/.test(combinedUpper);

    const tokens = (rawItems || [])
        .map(item => (item && item.str ? String(item.str).trim().toUpperCase() : ''))
        .filter(Boolean);

    let hasLongMixedToken = false;
    let longNumericTokenCount = 0;

    for (const token of tokens) {
        const compact = token.replace(/[^A-Z0-9\-]/g, '');
        if (!compact) continue;

        if (compact.length >= 10 && /[A-Z]/.test(compact) && /\d/.test(compact)) {
            hasLongMixedToken = true;
        }
        if (/^\d{12,}$/.test(compact)) {
            longNumericTokenCount++;
        }
    }

    const hasShippingLabelMarkers =
        /SHIPPING|DELIVERY|PICKUP|SOLD\s*BY|RETURN\s+TO|SHIP\s+TO|CUSTOMER\s+ADDRESS|AWB\s*NO/i.test(combinedText);

    if (hasStrongBarcodeKeywords || hasStarWrappedBarcode) {
        if (hasInvoiceHeavyMarkers && !hasShippingLabelMarkers) return false;
        return true;
    }

    // Mixed long tokens can appear in invoices (SKU/order ids), so require label context when invoice markers exist
    if (hasLongMixedToken) {
        if (hasInvoiceHeavyMarkers && !hasShippingLabelMarkers) return false;
        return true;
    }

    if (longNumericTokenCount > 0) {
        if (hasInvoiceHeavyMarkers) return false;
        return hasShippingLabelMarkers;
    }

    return false;
}

function buildPageOrdersByAdjacency(pages) {
    const orders = [];
    const usedPages = new Set();

    function getPageKey(page) {
        return `${page.fileName}::${page.pageNumber}`;
    }

    // Group by source file first
    const byFile = new Map();
    for (const page of pages) {
        if (!byFile.has(page.fileName)) byFile.set(page.fileName, []);
        byFile.get(page.fileName).push(page);
    }

    for (const filePages of byFile.values()) {
        filePages.sort((a, b) => a.pageNumber - b.pageNumber);

        for (let i = 0; i < filePages.length; i++) {
            const currentPage = filePages[i];
            const currentPageKey = getPageKey(currentPage);
            if (usedPages.has(currentPageKey)) continue;

            const isLabelPage = isSorterLabelPage(currentPage);
            const previousPage = i > 0 ? filePages[i - 1] : null;
            const nextPage = filePages[i + 1];

            if (!isLabelPage) {
                const nextPageIsLabel = nextPage && isSorterLabelPage(nextPage);
                if (nextPageIsLabel) continue;

                usedPages.add(currentPageKey);
                orders.push({ labelPage: null, leadingPages: [currentPage], invoicePages: [], isBarcodeLabel: false });
                continue;
            }

            const leadingPages = [];
            const invoicePages = [];

            if (previousPage) {
                const previousPageKey = getPageKey(previousPage);
                const previousPageIsLabel = isSorterLabelPage(previousPage);
                if (!previousPageIsLabel && !usedPages.has(previousPageKey)) {
                    leadingPages.push(previousPage);
                    usedPages.add(previousPageKey);
                }
            }

            if (nextPage) {
                const nextPageKey = getPageKey(nextPage);
                const nextPageIsBarcodeLabel = isSorterLabelPage(nextPage);
                if (!nextPageIsBarcodeLabel && !usedPages.has(nextPageKey)) {
                    invoicePages.push(nextPage);
                    usedPages.add(nextPageKey);
                }
            }

            // Amazon orders can span multiple invoice pages: consume following invoice
            // continuation pages (i+2, i+3, ...) until the next label page.
            if (currentPage.platform === 'amazon') {
                for (let j = i + 2; j < filePages.length; j++) {
                    const followingPage = filePages[j];
                    const followingPageKey = getPageKey(followingPage);
                    if (usedPages.has(followingPageKey)) break;
                    if (isSorterLabelPage(followingPage)) break;
                    const followingText = followingPage && typeof followingPage.text === 'string' ? followingPage.text : '';
                    if (!hasAmazonInvoicePageMarkerForSorter(followingText)) break;
                    invoicePages.push(followingPage);
                    usedPages.add(followingPageKey);
                }
            }

            usedPages.add(currentPageKey);
            orders.push({ labelPage: currentPage, leadingPages, invoicePages, isBarcodeLabel: true });
        }
    }

    return orders;
}

async function createSortedPDF(sortedPages, originalFiles) {
    const { PDFDocument } = PDFLib;
    const mergedPdf = await PDFDocument.create();
    
    // Create a map of filename to file object
    const fileMap = new Map();
    originalFiles.forEach(file => {
        fileMap.set(file.name, file);
    });
    
    // Group pages by source file
    const fileGroups = new Map();
    for (const page of sortedPages) {
        if (!fileGroups.has(page.fileName)) {
            fileGroups.set(page.fileName, []);
        }
        fileGroups.get(page.fileName).push(page);
    }
    
    // Load each unique source PDF once
    const loadedPdfs = new Map();
    
    for (const [fileName, pages] of fileGroups.entries()) {
        try {
            const file = fileMap.get(fileName);
            if (file) {
                const arrayBuffer = await file.arrayBuffer();
                const sourcePdf = await PDFDocument.load(arrayBuffer);
                loadedPdfs.set(fileName, sourcePdf);
            }
        } catch (error) {
            console.error(`Error loading PDF ${fileName}:`, error);
        }
    }
    
    // Copy pages in sorted order
    for (const page of sortedPages) {
        try {
            const sourcePdf = loadedPdfs.get(page.fileName);
            if (sourcePdf) {
                const [copiedPage] = await mergedPdf.copyPages(sourcePdf, [page.pageNumber - 1]);
                mergedPdf.addPage(copiedPage);
            }
        } catch (error) {
            console.error(`Error copying page ${page.pageNumber} from ${page.fileName}:`, error);
        }
    }
    
    return mergedPdf;
}

function displayResults(total, matched, unmatched, labels, allPages, labelCounts = {}) {
    const barcodeLabelPages = (Array.isArray(allPages) ? allPages : []).filter(
        page => isSorterLabelPage(page)
    );
    const matchedLabelCountFromLabels = Object.values(labelCounts).reduce((sum, count) => sum + (Number(count) || 0), 0);
    const totalBarcodeLabelCount = barcodeLabelPages.length;
    const matchedBarcodeLabelCount = Math.min(totalBarcodeLabelCount, matchedLabelCountFromLabels || matched || 0);
    const unmatchedBarcodeLabelCount = Math.max(0, totalBarcodeLabelCount - matchedBarcodeLabelCount);

    // Update stats
    document.getElementById('totalPages').textContent = totalBarcodeLabelCount;
    document.getElementById('matchedPages').textContent = matchedBarcodeLabelCount;
    document.getElementById('unmatchedPages').textContent = unmatchedBarcodeLabelCount;
    
    // Calculate comprehensive platform breakdown with sub-groups
    const platformCounts = {
        flipkart: 0,
        amazon: 0,
        meesho: 0,
        unknown: 0
    };
    
    const subGroupCounts = {
        flipkart: {},
        meesho: {},
        amazon: {}
    };
    
    barcodeLabelPages.forEach(page => {
        if (platformCounts.hasOwnProperty(page.platform)) {
            platformCounts[page.platform]++;
            
            // Count sub-groups (XID, JB CREATIONS, seller names, etc.)
            if (page.subGroup && page.subGroup !== 'UNKNOWN') {
                if (!subGroupCounts[page.platform][page.subGroup]) {
                    subGroupCounts[page.platform][page.subGroup] = 0;
                }
                subGroupCounts[page.platform][page.subGroup]++;
            }
        }
    });
    
    // Display comprehensive platform breakdown
    const platformBreakdownStats = document.getElementById('platformBreakdownStats');
    let breakdownHtml = '';
    
    // MEESHO Section with sub-groups
    if (platformCounts.meesho > 0) {
        breakdownHtml += `<div class="platform-section meesho-section">`;
        breakdownHtml += `
            <div class="platform-breakdown-item platform-breakdown-main">
                <div class="platform-breakdown-icon">🛍️</div>
                <span class="platform-breakdown-name">Meesho</span>
                <span class="platform-breakdown-count">${platformCounts.meesho}</span>
                <span class="platform-breakdown-label">labels processed</span>
            </div>
        `;
        
        // Show sub-groups (XID, JBCREATIONS, G-XID, etc.)
        const meeshoSubGroups = Object.entries(subGroupCounts.meesho);
        if (meeshoSubGroups.length > 0) {
            // Sort sub-groups: JB-related first, then alphabetically
            meeshoSubGroups.sort((a, b) => {
                const aIsJB = a[0].includes('JB') || a[0].includes('JBCREATION');
                const bIsJB = b[0].includes('JB') || b[0].includes('JBCREATION');
                if (aIsJB && !bIsJB) return -1;
                if (!aIsJB && bIsJB) return 1;
                return a[0].localeCompare(b[0]);
            });
            
            meeshoSubGroups.forEach(([subGroup, count]) => {
                breakdownHtml += `
                    <div class="platform-breakdown-item platform-breakdown-sub">
                        <div class="platform-breakdown-icon">↳</div>
                        <span class="platform-breakdown-name">${subGroup}</span>
                        <span class="platform-breakdown-count">${count}</span>
                        <span class="platform-breakdown-label">labels</span>
                    </div>
                `;
            });
        }
        breakdownHtml += `</div>`; // Close meesho-section
    }
    
    // FLIPKART Section with sellers
    if (platformCounts.flipkart > 0) {
        breakdownHtml += `<div class="platform-section flipkart-section">`;
        breakdownHtml += `
            <div class="platform-breakdown-item platform-breakdown-main">
                <div class="platform-breakdown-icon">🛒</div>
                <span class="platform-breakdown-name">Flipkart</span>
                <span class="platform-breakdown-count">${platformCounts.flipkart}</span>
                <span class="platform-breakdown-label">labels processed</span>
            </div>
        `;
        
        // Show sellers
        const flipkartSellers = Object.entries(subGroupCounts.flipkart);
        if (flipkartSellers.length > 0) {
            // Sort sellers: JB CREATIONS first, then alphabetically
            flipkartSellers.sort((a, b) => {
                const aIsJB = a[0].includes('JB CREATION');
                const bIsJB = b[0].includes('JB CREATION');
                if (aIsJB && !bIsJB) return -1;
                if (!aIsJB && bIsJB) return 1;
                return a[0].localeCompare(b[0]);
            });
            
            flipkartSellers.forEach(([seller, count]) => {
                breakdownHtml += `
                    <div class="platform-breakdown-item platform-breakdown-sub">
                        <div class="platform-breakdown-icon">↳</div>
                        <span class="platform-breakdown-name">${seller}</span>
                        <span class="platform-breakdown-count">${count}</span>
                        <span class="platform-breakdown-label">labels</span>
                    </div>
                `;
            });
        }
        breakdownHtml += `</div>`; // Close flipkart-section
    }
    
    // AMAZON Section
    if (platformCounts.amazon > 0) {
        breakdownHtml += `<div class="platform-section amazon-section">`;
        breakdownHtml += `
            <div class="platform-breakdown-item platform-breakdown-main">
                <div class="platform-breakdown-icon">📦</div>
                <span class="platform-breakdown-name">Amazon</span>
                <span class="platform-breakdown-count">${platformCounts.amazon}</span>
                <span class="platform-breakdown-label">labels processed</span>
            </div>
        `;
        breakdownHtml += `</div>`; // Close amazon-section
    }
    
    // UNKNOWN Section
    if (platformCounts.unknown > 0) {
        breakdownHtml += `<div class="platform-section unknown-section">`;
        breakdownHtml += `
            <div class="platform-breakdown-item platform-breakdown-main">
                <div class="platform-breakdown-icon">❓</div>
                <span class="platform-breakdown-name">Unknown</span>
                <span class="platform-breakdown-count">${platformCounts.unknown}</span>
                <span class="platform-breakdown-label">labels processed</span>
            </div>
        `;
        breakdownHtml += `</div>`; // Close unknown-section
    }
    
    platformBreakdownStats.innerHTML = breakdownHtml;
    
    // Display matched labels WITH COUNTS (sorted by count, high to low)
    const labelChips = document.getElementById('labelChips');
    // Sort labels by count in descending order
    const sortedLabels = labels.sort((a, b) => (labelCounts[b] || 0) - (labelCounts[a] || 0));
    labelChips.innerHTML = sortedLabels.map(label => {
        const count = labelCounts[label] || 0;
        return `<span class="label-chip">${label} <span class="label-count">×${count}</span></span>`;
    }).join('');

    renderFinderUploadStatus();
    
    // Show results section
    resultsSection.style.display = 'block';
    
    // Show extract SKU button
    if (extractSkuToParchiBtn) {
        extractSkuToParchiBtn.style.display = 'inline-block';
    }
    
    // Scroll to results
    resultsSection.scrollIntoView({ behavior: 'smooth' });
}

function updateProgress(percent, message) {
    progressFill.style.width = `${percent}%`;
    progressFill.textContent = `${Math.round(percent)}%`;
    statusText.textContent = message;
}

// Password and Edit Modal Functions
function showPasswordModal(action) {
    pendingPasswordAction = action;
    passwordModal.style.display = 'flex';
    passwordInput.value = '';
    passwordError.style.display = 'none';
    
    // Update the message based on action
    const messageEl = document.getElementById('passwordModalMessage');
    if (messageEl) {
        if (action === 'editLabels') {
            messageEl.textContent = 'Enter password to edit priority labels';
        } else if (action === 'googleSheets') {
            messageEl.textContent = 'Enter password to configure Google Sheets';
        } else if (action === 'labelCriteria') {
            messageEl.textContent = 'Enter password to configure label detection settings';
        } else if (action === 'finderDelete') {
            messageEl.textContent = 'Enter password to delete this history file';
        } else if (action === 'skuAutomationSettings') {
            messageEl.textContent = 'Enter password to unlock SKU automation settings';
        } else if (action === 'editSkuList') {
            messageEl.textContent = 'Enter password to edit SKU list';
        }
    }
    
    passwordInput.focus();
}

function hidePasswordModal() {
    passwordModal.style.display = 'none';
    passwordInput.value = '';
    passwordError.style.display = 'none';
}

async function checkPassword() {
    const enteredPassword = passwordInput.value;
    
    if (await isValidPassword(enteredPassword)) {
        hidePasswordModal();
        // Execute the pending action based on what was requested
        if (pendingPasswordAction === 'editLabels') {
            showEditLabelsModal();
        } else if (pendingPasswordAction === 'googleSheets') {
            showGoogleSheetsModal();
        } else if (pendingPasswordAction === 'labelCriteria') {
            showLabelCriteriaModal();
        } else if (pendingPasswordAction === 'finderDelete') {
            await confirmFinderHistoryDelete();
        } else if (pendingPasswordAction === 'skuAutomationSettings') {
            skuAutomationSettingsUnlocked = true;
            updateSkuAutomationSettingsLock();
        } else if (pendingPasswordAction === 'editSkuList') {
            showEditSkuListModal();
        }
        pendingPasswordAction = null;
    } else {
        passwordError.style.display = 'block';
        passwordInput.value = '';
        passwordInput.focus();
    }
}

function showEditLabelsModal() {
    editLabelsModal.style.display = 'flex';
    labelsTextarea.value = PRIORITY_LABELS.join('\n');
    labelsTextarea.focus();
}

function hideEditLabelsModal() {
    editLabelsModal.style.display = 'none';
}

async function saveLabels() {
    const newLabels = labelsTextarea.value
        .split('\n')
        .map(label => label.trim())
        .filter(label => label.length > 0);
    
    if (newLabels.length === 0) {
        alert('Please enter at least one label!');
        return;
    }
    
    // Check if Google Sheets is configured
    if (!GOOGLE_SHEETS_CONFIG.webAppUrl) {
        alert('⚠️ Google Sheets is not configured!\n\nPlease configure Google Sheets integration first to save priority labels globally.');
        return;
    }
    
    // Show saving indicator
    saveLabelsBtn.disabled = true;
    saveLabelsBtn.textContent = '⏳ Saving...';
    
    try {
        // Save to Google Sheets
        const response = await fetch(GOOGLE_SHEETS_CONFIG.webAppUrl, {
            method: 'POST',
            mode: 'no-cors',
            headers: {
                'Content-Type': 'application/json',
            },
            body: JSON.stringify({
                action: 'savePriorityLabels',
                labels: newLabels
            })
        });
        
        // Update local state
        PRIORITY_LABELS = newLabels;
        displayPriorityList();
        hideEditLabelsModal();
        
        // Show success message
        alert(`✅ Priority labels saved globally!\n\nTotal labels: ${PRIORITY_LABELS.length}\n\nAll users will now see these updated labels.`);
        
    } catch (error) {
        console.error('Error saving labels to Google Sheets:', error);
        alert(`❌ Error saving labels: ${error.message}\n\nLabels were updated locally but may not persist.`);
        
        // Still update locally even if save fails
        PRIORITY_LABELS = newLabels;
        displayPriorityList();
        hideEditLabelsModal();
    } finally {
        saveLabelsBtn.disabled = false;
        saveLabelsBtn.textContent = '💾 Save Labels';
    }
}

// Cropping functions for different platforms (to be implemented)
const croppingLogic = {
    flipkart: {
        // Placeholder for Flipkart-specific cropping logic
        cropPage: async (page) => {
            // You can add custom cropping dimensions here
            console.log('Applying Flipkart cropping logic');
            return page;
        }
    },
    amazon: {
        // Placeholder for Amazon-specific cropping logic
        cropPage: async (page) => {
            console.log('Applying Amazon cropping logic');
            return page;
        }
    },
    meesho: {
        // Placeholder for Meesho-specific cropping logic
        cropPage: async (page) => {
            console.log('Applying Meesho cropping logic');
            return page;
        }
    }
};

// Export for future use
window.croppingLogic = croppingLogic;

// ============================================
// GOOGLE SHEETS INTEGRATION
// ============================================

// DOM elements for Google Sheets (will be initialized after DOM loads)
let googleSheetsModal, sheetsIdInput, sheetNameInput, webAppUrlInput;
let saveSheetsConfigBtn, cancelSheetsConfigBtn, configureGoogleSheetsBtn;
let stockUpdateStatus;

// Initialize Google Sheets elements after DOM is loaded
function initializeGoogleSheetsElements() {
    googleSheetsModal = document.getElementById('googleSheetsModal');
    sheetsIdInput = document.getElementById('sheetsIdInput');
    sheetNameInput = document.getElementById('sheetNameInput');
    webAppUrlInput = document.getElementById('webAppUrlInput');
    saveSheetsConfigBtn = document.getElementById('saveSheetsConfigBtn');
    cancelSheetsConfigBtn = document.getElementById('cancelSheetsConfigBtn');
    configureGoogleSheetsBtn = document.getElementById('configureGoogleSheetsBtn');
    stockUpdateStatus = document.getElementById('stockUpdateStatus');
    
    // Setup Google Sheets event listeners
    if (configureGoogleSheetsBtn) {
        configureGoogleSheetsBtn.addEventListener('click', () => showPasswordModal('googleSheets'));
    }
    if (saveSheetsConfigBtn) {
        saveSheetsConfigBtn.addEventListener('click', saveGoogleSheetsConfig);
    }
    if (cancelSheetsConfigBtn) {
        cancelSheetsConfigBtn.addEventListener('click', hideGoogleSheetsModal);
    }
    if (googleSheetsModal) {
        googleSheetsModal.addEventListener('click', (e) => {
            if (e.target === googleSheetsModal) {
                hideGoogleSheetsModal();
            }
        });
    }
}

// Call this from initializeApp
const originalInitializeApp = initializeApp;
initializeApp = function() {
    originalInitializeApp();
    initializeGoogleSheetsElements();
    updateGoogleSheetsStatus();
};

function showGoogleSheetsModal() {
    if (!googleSheetsModal) return;
    googleSheetsModal.style.display = 'flex';
    if (sheetsIdInput) sheetsIdInput.value = GOOGLE_SHEETS_CONFIG.spreadsheetId;
    if (sheetNameInput) sheetNameInput.value = GOOGLE_SHEETS_CONFIG.sheetName;
    if (webAppUrlInput) webAppUrlInput.value = GOOGLE_SHEETS_CONFIG.webAppUrl;
}

function hideGoogleSheetsModal() {
    if (!googleSheetsModal) return;
    googleSheetsModal.style.display = 'none';
}

function saveGoogleSheetsConfig() {
    GOOGLE_SHEETS_CONFIG.spreadsheetId = sheetsIdInput.value.trim();
    GOOGLE_SHEETS_CONFIG.sheetName = sheetNameInput.value.trim() || 'STOCK COUNT';
    GOOGLE_SHEETS_CONFIG.webAppUrl = webAppUrlInput.value.trim();
    
    // Save to localStorage
    localStorage.setItem('googleSheetsId', GOOGLE_SHEETS_CONFIG.spreadsheetId);
    localStorage.setItem('googleSheetName', GOOGLE_SHEETS_CONFIG.sheetName);
    localStorage.setItem('googleWebAppUrl', GOOGLE_SHEETS_CONFIG.webAppUrl);
    
    // Save to cloud (async, non-blocking)
    saveAppConfigToCloud(GOOGLE_SHEETS_CONFIG);
    
    hideGoogleSheetsModal();
    updateGoogleSheetsStatus();
    alert('✅ Google Sheets configuration saved and syncing to cloud!');
}

function updateGoogleSheetsStatus() {
    const statusEl = document.getElementById('googleSheetsConnectionStatus');
    if (!statusEl) return;
    
    if (GOOGLE_SHEETS_CONFIG.webAppUrl) {
        statusEl.innerHTML = '<span class="status-connected">✅ Connected</span>';
    } else {
        statusEl.innerHTML = '<span class="status-disconnected">⚠️ Not Configured</span>';
    }
}

function escapeHtml(value) {
    return String(value == null ? '' : value)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');
}

function formatStockDeductionStatus(result, labelCounts) {
    const updatedCount = (result && Number.isFinite(result.totalUpdated))
        ? result.totalUpdated
        : Object.keys(labelCounts).length;
    const errors = result && Array.isArray(result.errors) ? result.errors : [];

    if (errors.length === 0) {
        return `<span class="status-success">✅ Stock updated! (${updatedCount} labels deducted)</span>`;
    }

    const items = errors.map((err) => {
        const label = escapeHtml(err && err.label != null && String(err.label) !== '' ? err.label : 'Unknown label');
        const kind = err && err.code === 'duplicate'
            ? 'Duplicate'
            : (err && err.code === 'not_found' ? 'Not found' : 'Not deducted');
        const message = escapeHtml(err && err.message ? err.message : 'Stock was not deducted');
        return `<li><strong>${kind}:</strong> ${label} — ${message}</li>`;
    }).join('');

    const summary = updatedCount > 0
        ? `Stock updated for ${updatedCount} label(s). ${errors.length} label(s) were not deducted:`
        : `No stock was deducted. ${errors.length} label(s) need attention:`;

    return `<span class="status-error">❌ ${escapeHtml(summary)}</span><ul class="stock-update-errors">${items}</ul>`;
}

// Function to deduct stock from Google Sheets
async function deductStockFromGoogleSheets(labelCounts) {
    if (!GOOGLE_SHEETS_CONFIG.webAppUrl) {
        console.log('Google Sheets not configured, skipping stock update');
        return { success: false, message: 'Google Sheets not configured' };
    }
    
    if (Object.keys(labelCounts).length === 0) {
        return { success: false, message: 'No labels to update' };
    }
    
    try {
        // Show updating status
        if (stockUpdateStatus) {
            stockUpdateStatus.innerHTML = '<span class="status-updating">⏳ Updating stock...</span>';
            stockUpdateStatus.style.display = 'block';
        }
        
        // Prepare the data to send
        const updateData = {
            action: 'deductStock',
            sheetName: GOOGLE_SHEETS_CONFIG.sheetName,
            labelCounts: labelCounts
        };
        
        // Use POST with redirect:follow for Google Apps Script
        // Google Apps Script returns a redirect, so we need to follow it
        const response = await fetch(GOOGLE_SHEETS_CONFIG.webAppUrl, {
            method: 'POST',
            headers: {
                'Content-Type': 'text/plain', // Use text/plain to avoid CORS preflight
            },
            body: JSON.stringify(updateData),
            redirect: 'follow'
        });
        
        // Try to parse the response
        let result;
        try {
            const text = await response.text();
            result = JSON.parse(text);
        } catch (parseError) {
            // If parsing fails, check if response was ok
            if (response.ok) {
                result = { success: true };
            } else {
                throw new Error('Failed to update stock: ' + response.status);
            }
        }
        
        if (result.success) {
            if (stockUpdateStatus) {
                stockUpdateStatus.innerHTML = formatStockDeductionStatus(result, labelCounts);
            }
            console.log('Stock deduction successful:', result);
            return { success: true, message: 'Stock updated successfully', data: result };
        } else {
            throw new Error(result.message || 'Unknown error');
        }
        
    } catch (error) {
        console.error('Error updating Google Sheets:', error);
        if (stockUpdateStatus) {
            stockUpdateStatus.innerHTML = `<span class="status-error">❌ Error: ${escapeHtml(error.message)}</span>`;
        }
        return { success: false, message: error.message };
    }
}

// Updated download function with stock deduction
async function downloadSortedPDF() {
    if (!processedPDF) return;

    if (isSortedPdfDownloadInProgress) {
        console.log('Sorted PDF download already in progress — ignoring duplicate click.');
        return;
    }

    isSortedPdfDownloadInProgress = true;
    const originalBtnLabel = downloadBtn ? downloadBtn.textContent : '';
    if (downloadBtn) {
        downloadBtn.disabled = true;
        downloadBtn.textContent = '⏳ Saving SKUs to Daily Parchi…';
    }

    try {
        // Append the SKU rows to "Daily Parchi Sku Prints" BEFORE downloading.
        // Success -> download immediately. Failure or stall -> download anyway
        // once the 30s budget expires, so the PDF is never held hostage.
        const parchiOutcome = await waitForDailyParchiAppendBeforeDownload();

        if (downloadBtn) {
            downloadBtn.textContent = parchiOutcome.ok
                ? '⬇️ Downloading Sorted PDF…'
                : '⬇️ Downloading PDF (SKUs not saved)…';
        }

        const pdfBytes = await processedPDF.save();
        const blob = new Blob([pdfBytes], { type: 'application/pdf' });
        const url = URL.createObjectURL(blob);
        
        const a = document.createElement('a');
        a.href = url;
        a.download = `sorted_labels_${new Date().getTime()}.pdf`;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        URL.revokeObjectURL(url);

        if (!parchiOutcome.ok) {
            console.warn('Sorted PDF downloaded, but the Daily Parchi SKU append did not complete:', parchiOutcome.error);
        }

    } catch (error) {
        console.error('Error downloading PDF:', error);
        alert('Error downloading PDF. Please try again.');
    } finally {
        isSortedPdfDownloadInProgress = false;
        if (downloadBtn) {
            downloadBtn.disabled = false;
            downloadBtn.textContent = originalBtnLabel || '⬇️ Download Sorted PDF';
        }
    }
}

async function updateStockToGoogleSheets() {
    if (!processedPDF) {
        alert('Please process labels first before updating stock.');
        return;
    }

    if (!GOOGLE_SHEETS_CONFIG.webAppUrl) {
        alert('⚠️ Google Sheets is not configured. Please configure it first.');
        return;
    }

    if (!labelOccurrences || Object.keys(labelOccurrences).length === 0) {
        alert('No matched labels found to update stock.');
        return;
    }

    if (isStockUpdateInProgress) {
        return;
    }

    isStockUpdateInProgress = true;
    if (updateStockBtn) {
        updateStockBtn.disabled = true;
    }

    try {
        if (!pendingFinderCaptureJob || pendingFinderCaptureJob.batchToken !== currentProcessedBatchToken) {
            initializeFinderUploadForCurrentBatch();
        }

        if (stockAlreadyDeducted) {
            if (!finderCapturedForBatch) {
                await captureFinderEntryFromCurrentBatch();
            }
            if (stockUpdateStatus) {
                stockUpdateStatus.innerHTML = '<span class="status-success">✅ Stock already updated for this batch</span>';
                stockUpdateStatus.style.display = 'block';
            }
            return;
        }

        const result = await deductStockFromGoogleSheets(labelOccurrences);
        if (result.success) {
            stockAlreadyDeducted = true;
            await captureFinderEntryFromCurrentBatch();
        }
    } finally {
        isStockUpdateInProgress = false;
        if (updateStockBtn) {
            updateStockBtn.disabled = false;
        }
    }
}

function formatFinderTimestamp(dateInput) {
    const date = dateInput instanceof Date ? dateInput : new Date(dateInput);
    return date.toLocaleString('en-IN', {
        day: '2-digit',
        month: 'short',
        year: 'numeric',
        hour: '2-digit',
        minute: '2-digit',
        hour12: true
    });
}

function normalizeFinderText(text) {
    return String(text || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
}

function normalizeFinderCourierKey(key) {
    const normalized = String(key || '').toLowerCase().replace(/[^a-z]/g, '');
    if (FINDER_COURIER_KEYS.includes(normalized)) {
        return normalized;
    }
    return '';
}

function detectFinderCourierKey(pageText) {
    const text = String(pageText || '').toUpperCase();

    if (/\bE\s*[- ]?\s*KART\b|\bEKART\b/.test(text)) return 'ekart';
    if (/\bXPRESS\s*[- ]?\s*BEES\b|\bXPRESSBEES\b/.test(text)) return 'xpressbees';
    if (/\bSHADOW\s*[- ]?\s*FAX\b|\bSHADOWFAX\b/.test(text)) return 'shadowfax';
    if (/\bDELHIVERY\b/.test(text)) return 'delhivery';
    if (/\bVALMO\b/.test(text)) return 'valmo';

    return 'unknown';
}

function getFinderCourierLabel(courierKey) {
    switch (courierKey) {
        case 'ekart': return 'E-Kart';
        case 'xpressbees': return 'Xpress Bees';
        case 'shadowfax': return 'Shadowfax';
        case 'delhivery': return 'Delhivery';
        case 'valmo': return 'Valmo';
        default: return 'Unknown Courier';
    }
}

function renderFinderCourierFilters() {
    if (!finderCourierFilterRow) return;

    finderCourierFilterRow.querySelectorAll('[data-finder-courier]').forEach(button => {
        const key = normalizeFinderCourierKey(button.getAttribute('data-finder-courier'));
        button.classList.toggle('active', key === finderSelectedCourier);
    });
}

function getFinderEntryMeta(entry) {
    return {
        id: entry.id,
        fileName: entry.fileName,
        createdAt: entry.createdAt,
        createdAtDisplay: entry.createdAtDisplay,
        pageCount: entry.pageCount || 0,
        trackingCount: Array.isArray(entry.trackings) ? entry.trackings.length : 0,
        trackings: Array.isArray(entry.trackings) ? entry.trackings : []
    };
}

function openFinderDb() {
    return new Promise((resolve, reject) => {
        const request = indexedDB.open(LABEL_FINDER_DB, 1);

        request.onupgradeneeded = (event) => {
            const db = event.target.result;
            if (!db.objectStoreNames.contains(LABEL_FINDER_STORE)) {
                db.createObjectStore(LABEL_FINDER_STORE, { keyPath: 'id' });
            }
        };

        request.onsuccess = () => resolve(request.result);
        request.onerror = () => reject(request.error || new Error('Failed to open finder DB'));
    });
}

function idbRequestToPromise(request) {
    return new Promise((resolve, reject) => {
        request.onsuccess = () => resolve(request.result);
        request.onerror = () => reject(request.error || new Error('IndexedDB request failed'));
    });
}

function isFinderQuotaError(error) {
    const errorText = String((error && error.message) || error || '').toLowerCase();
    return (error && error.name === 'QuotaExceededError') || errorText.includes('quota') || errorText.includes('space');
}

function getFinderPdfCacheKey(entryId) {
    return `${window.location.origin}/__finder_pdf__/${encodeURIComponent(entryId)}.pdf`;
}

async function putFinderPdfInCache(entryId, pdfBlob) {
    if (!FINDER_CAN_USE_CACHE_API) return;
    const cache = await caches.open(LABEL_FINDER_CACHE);
    await cache.put(
        getFinderPdfCacheKey(entryId),
        new Response(pdfBlob, {
            headers: {
                'Content-Type': 'application/pdf'
            }
        })
    );
}

async function getFinderPdfFromCache(entryId) {
    if (!FINDER_CAN_USE_CACHE_API) return null;
    const cache = await caches.open(LABEL_FINDER_CACHE);
    const response = await cache.match(getFinderPdfCacheKey(entryId));
    if (!response) return null;
    return await response.blob();
}

async function deleteFinderPdfFromCache(entryId) {
    if (!FINDER_CAN_USE_CACHE_API) return;
    const cache = await caches.open(LABEL_FINDER_CACHE);
    await cache.delete(getFinderPdfCacheKey(entryId));
}

async function saveFinderEntryAndPdfWithEviction(entry, pdfBlob) {
    let lastError = null;

    for (let attempt = 0; attempt <= LABEL_FINDER_LIMIT; attempt++) {
        try {
            if (FINDER_CAN_USE_CACHE_API) {
                await putFinderPdfInCache(entry.id, pdfBlob);
                await saveFinderEntryWithEviction(entry);
            } else {
                await saveFinderEntryWithEviction({ ...entry, pdfBlob });
            }
            return;
        } catch (error) {
            lastError = error;
            if (!isFinderQuotaError(error)) {
                throw error;
            }

            const existing = await getAllFinderEntries();
            if (!existing.length) {
                throw error;
            }

            const oldest = existing
                .sort((a, b) => new Date(a.createdAt) - new Date(b.createdAt))[0];

            if (!oldest || !oldest.id) {
                throw error;
            }

            await deleteFinderEntry(oldest.id);
            finderPdfCache.delete(oldest.id);
        }
    }

    throw lastError || new Error('Unable to save finder entry and PDF');
}

async function saveFinderEntry(entry) {
    const db = await openFinderDb();
    try {
        const tx = db.transaction(LABEL_FINDER_STORE, 'readwrite');
        const store = tx.objectStore(LABEL_FINDER_STORE);
        await idbRequestToPromise(store.put(entry));
        await new Promise((resolve, reject) => {
            tx.oncomplete = () => resolve();
            tx.onerror = () => reject(tx.error || new Error('Failed saving finder entry'));
            tx.onabort = () => reject(tx.error || new Error('Finder entry save aborted'));
        });
    } finally {
        db.close();
    }
}

async function saveFinderEntryWithEviction(entry) {
    let lastError = null;

    for (let attempt = 0; attempt <= LABEL_FINDER_LIMIT; attempt++) {
        try {
            await saveFinderEntry(entry);
            return;
        } catch (error) {
            lastError = error;
            const isQuotaIssue = isFinderQuotaError(error);

            if (!isQuotaIssue) {
                throw error;
            }

            const existing = await getAllFinderEntries();
            if (!existing.length) {
                throw error;
            }

            const oldest = existing
                .sort((a, b) => new Date(a.createdAt) - new Date(b.createdAt))[0];

            if (!oldest || !oldest.id) {
                throw error;
            }

            await deleteFinderEntry(oldest.id);
            finderPdfCache.delete(oldest.id);
        }
    }

    throw lastError || new Error('Unable to save finder entry');
}

async function getAllFinderEntries() {
    const db = await openFinderDb();
    try {
        const tx = db.transaction(LABEL_FINDER_STORE, 'readonly');
        const store = tx.objectStore(LABEL_FINDER_STORE);
        const result = await idbRequestToPromise(store.getAll());
        return Array.isArray(result) ? result : [];
    } finally {
        db.close();
    }
}

async function deleteFinderEntry(entryId) {
    await deleteFinderPdfFromCache(entryId);
    const db = await openFinderDb();
    try {
        const tx = db.transaction(LABEL_FINDER_STORE, 'readwrite');
        const store = tx.objectStore(LABEL_FINDER_STORE);
        await idbRequestToPromise(store.delete(entryId));
        await new Promise((resolve, reject) => {
            tx.oncomplete = () => resolve();
            tx.onerror = () => reject(tx.error || new Error('Failed deleting finder entry'));
            tx.onabort = () => reject(tx.error || new Error('Finder entry delete aborted'));
        });
    } finally {
        db.close();
    }
}

async function buildFinderCourierMapFromPdf(entryBlob, trackings) {
    const pageIndexes = Array.from(new Set(
        (Array.isArray(trackings) ? trackings : [])
            .map(item => item && item.labelPageIndex)
            .filter(pageIndex => Number.isInteger(pageIndex) && pageIndex >= 0)
    ));

    if (!pageIndexes.length) {
        return new Map();
    }

    const bytes = await entryBlob.arrayBuffer();
    const pdfDoc = await pdfjsLib.getDocument({ data: new Uint8Array(bytes) }).promise;
    const courierMap = new Map();

    for (const pageIndex of pageIndexes) {
        if (pageIndex >= pdfDoc.numPages) {
            continue;
        }

        const page = await pdfDoc.getPage(pageIndex + 1);
        const textContent = await page.getTextContent();
        const pageText = textContent.items.map(item => item.str || '').join(' ');
        courierMap.set(pageIndex, detectFinderCourierKey(pageText));
    }

    return courierMap;
}

let finderCourierBackfillRunId = 0;

function syncFinderStateFromRawEntries(rawEntries) {
    finderPdfCache.clear();
    finderEntries = rawEntries.map(entry => {
        if (entry.pdfBlob) {
            finderPdfCache.set(entry.id, entry.pdfBlob);
        }
        return getFinderEntryMeta(entry);
    });

    buildFinderIndex();
    renderFinderHistory();
}

function scheduleFinderCourierBackfill(entries) {
    if (!Array.isArray(entries) || !entries.length) return;

    const runId = ++finderCourierBackfillRunId;
    const targets = entries.filter(entry => {
        const trackings = Array.isArray(entry.trackings) ? entry.trackings : [];
        if (!trackings.length || !entry.pdfBlob) return false;
        return trackings.some(item => !item || !item.courierKey || item.courierKey === 'unknown');
    });

    if (!targets.length) return;

    const schedule = window.requestIdleCallback
        ? (callback) => window.requestIdleCallback(callback, { timeout: 180 })
        : (callback) => setTimeout(callback, 0);

    let index = 0;

    const processChunk = async () => {
        if (runId !== finderCourierBackfillRunId) return;

        let changedAny = false;
        let processed = 0;

        while (index < targets.length && processed < 1) {
            const entry = targets[index++];
            const trackings = Array.isArray(entry.trackings) ? entry.trackings : [];

            try {
                const courierMap = await buildFinderCourierMapFromPdf(entry.pdfBlob, trackings);
                if (!courierMap.size) {
                    processed++;
                    continue;
                }

                let changed = false;
                entry.trackings = trackings.map(item => {
                    if (!item || !Number.isInteger(item.labelPageIndex)) {
                        return item;
                    }

                    const detectedCourier = courierMap.get(item.labelPageIndex);
                    if (!detectedCourier || item.courierKey === detectedCourier) {
                        return item;
                    }

                    changed = true;
                    return {
                        ...item,
                        courierKey: detectedCourier
                    };
                });

                if (changed) {
                    await saveFinderEntry(entry);
                    changedAny = true;
                }
            } catch (error) {
                console.warn('Finder courier backfill skipped for entry:', entry.id, error);
            }

            processed++;
        }

        if (runId !== finderCourierBackfillRunId) return;

        if (changedAny) {
            syncFinderStateFromRawEntries(entries);

            if (finderSearchInput && finderSearchInput.value.trim()) {
                finderSearchInput.dispatchEvent(new Event('input', { bubbles: true }));
            }
        }

        if (index < targets.length) {
            schedule(() => {
                processChunk().catch(error => {
                    console.error('Finder courier backfill chunk failed:', error);
                });
            });
        }
    };

    schedule(() => {
        processChunk().catch(error => {
            console.error('Finder courier backfill start failed:', error);
        });
    });
}

async function refreshFinderFromStorage() {
    const entries = await getAllFinderEntries();
    const sortedEntries = entries.sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt));

    syncFinderStateFromRawEntries(sortedEntries);
    scheduleFinderCourierBackfill(sortedEntries);
}

async function confirmFinderHistoryDelete() {
    if (!pendingFinderDeleteEntryId) return;

    const entryId = pendingFinderDeleteEntryId;
    pendingFinderDeleteEntryId = null;

    await deleteFinderEntry(entryId);
    await refreshFinderFromStorage();

    if (finderCurrentSelection && finderCurrentSelection.entryId === entryId) {
        resetFinderSearchStateAfterPrint();
    }
}

function buildFinderIndex() {
    finderIndex = [];

    finderEntries.forEach(entry => {
        const timestampMs = new Date(entry.createdAt).getTime();
        entry.trackings.forEach(trackingInfo => {
            const normalized = normalizeFinderText(trackingInfo.tracking);
            if (!normalized) return;

            finderIndex.push({
                entryId: entry.id,
                fileName: entry.fileName,
                createdAt: entry.createdAt,
                createdAtDisplay: entry.createdAtDisplay,
                timestampMs,
                tracking: trackingInfo.tracking,
                trackingNormalized: normalized,
                courierKey: String(trackingInfo.courierKey || 'unknown').toLowerCase(),
                courierLabel: getFinderCourierLabel(String(trackingInfo.courierKey || 'unknown').toLowerCase()),
                labelPageIndex: trackingInfo.labelPageIndex,
                invoicePageIndex: typeof trackingInfo.invoicePageIndex === 'number' ? trackingInfo.invoicePageIndex : null
            });
        });
    });

    finderIndex.sort((a, b) => b.timestampMs - a.timestampMs);
}

function renderFinderHistory() {
    if (!finderHistoryList) return;

    if (finderEntries.length === 0) {
        finderHistoryList.innerHTML = '';
        return;
    }

    finderHistoryList.innerHTML = finderEntries
        .map(entry => `
            <div class="finder-history-item">
                <div class="finder-item-meta">
                    <div class="finder-item-title">${entry.fileName}</div>
                    <div class="finder-item-subtitle">${entry.createdAtDisplay} · ${entry.pageCount} pages · ${entry.trackingCount} tracking numbers</div>
                </div>
                <div class="finder-history-actions">
                    <button class="btn btn-secondary" data-finder-entry-open="${entry.id}">Open</button>
                    <button class="btn btn-secondary" data-finder-entry-delete="${entry.id}">Delete</button>
                </div>
            </div>
        `)
        .join('');

    finderHistoryList.querySelectorAll('[data-finder-entry-open]').forEach(button => {
        button.addEventListener('click', async event => {
            event.preventDefault();
            const entryId = button.getAttribute('data-finder-entry-open');
            if (!entryId) return;
            await openFinderEntryPdf(entryId);
        });
    });

    finderHistoryList.querySelectorAll('[data-finder-entry-delete]').forEach(button => {
        button.addEventListener('click', event => {
            event.preventDefault();
            const entryId = button.getAttribute('data-finder-entry-delete');
            if (!entryId) return;
            window.requestFinderHistoryDelete(entryId);
        });
    });
}

function renderFinderResults(matches, query) {
    if (!finderResultsList) return;

    if (!query || query.length < 3) {
        finderRenderedMatches = [];
        finderResultsList.innerHTML = '';
        return;
    }

    if (!matches.length) {
        finderRenderedMatches = [];
        finderResultsList.innerHTML = '';
        return;
    }

    finderRenderedMatches = matches.slice();

    finderResultsList.innerHTML = matches
        .map((match, index) => `
            <div class="finder-result-item">
                <div class="finder-item-meta">
                    <div class="finder-item-title">${match.tracking}</div>
                    <div class="finder-item-subtitle">${match.fileName} · ${match.createdAtDisplay} · ${match.courierLabel}</div>
                </div>
                <button class="btn btn-secondary" data-finder-match-index="${index}">Open</button>
            </div>
        `)
        .join('');

    finderResultsList.querySelectorAll('[data-finder-match-index]').forEach(button => {
        button.addEventListener('click', async event => {
            event.preventDefault();
            const index = Number(button.getAttribute('data-finder-match-index'));
            const match = finderRenderedMatches[index];
            if (!match) return;
            await openFinderMatchPdf(match);
        });
    });
}

async function initializeLabelFinder() {
    if (!finderHistoryList) return;

    try {
        renderFinderCourierFilters();
        await refreshFinderFromStorage();
        renderFinderResults([], '');
    } catch (error) {
        console.error('Failed to initialize label finder:', error);
        if (finderSearchHelp) {
            finderSearchHelp.textContent = '';
        }
    }
}

function extractTrackingCandidates(pageText) {
    const text = String(pageText || '');
    const regexes = [
        /\b\d{12,18}\b/g,
        /\b[A-Z]{2}\d{10,16}[A-Z]{0,6}\b/g,
        /\b[A-Z]{3,8}\d{7,14}[A-Z]{0,6}\b/g,
        /\b\d{8,14}[A-Z]{2,6}\b/g
    ];

    const candidates = new Set();
    const normalizedText = text.toUpperCase();

    regexes.forEach(regex => {
        const matches = normalizedText.match(regex) || [];
        matches.forEach(match => {
            const cleaned = normalizeFinderText(match);
            if (cleaned.length >= 10 && cleaned.length <= 24) {
                candidates.add(cleaned);
            }
        });
    });

    return Array.from(candidates);
}

async function extractTrackingsFromSortedPdf(pdfBytes, onProgress) {
    const pdfDoc = await pdfjsLib.getDocument({ data: pdfBytes.slice(0) }).promise;
    const pageCount = pdfDoc.numPages;
    const trackingRecords = [];
    const seen = new Set();

    for (let pageNumber = 1; pageNumber <= pageCount; pageNumber++) {
        const page = await pdfDoc.getPage(pageNumber);
        const textContent = await page.getTextContent();
        const pageText = textContent.items.map(item => item.str || '').join(' ');
        const courierKey = detectFinderCourierKey(pageText);
        const hasLabelSignal = hasBarcodeLikeTextForSorter(String(pageText || '').toLowerCase()) || /AWB|TRACKING|SHIP(?:PING)?|PICKUP|DELIVERY|RETURN\s+TO/i.test(pageText);
        if (!hasLabelSignal) {
            if (typeof onProgress === 'function') {
                onProgress({ pageNumber, pageCount });
            }
            continue;
        }

        const candidates = extractTrackingCandidates(pageText);
        const labelPageIndex = pageNumber - 1;
        let invoicePageIndex = null;

        if (pageNumber < pageCount) {
            const nextPage = await pdfDoc.getPage(pageNumber + 1);
            const nextTextContent = await nextPage.getTextContent();
            const nextPageText = nextTextContent.items.map(item => item.str || '').join(' ');
            const nextPageHasBarcode = hasBarcodeLikeTextForSorter(nextPageText);

            if (!nextPageHasBarcode) {
                invoicePageIndex = pageNumber;
            }
        }

        candidates.forEach(tracking => {
            const key = `${tracking}::${labelPageIndex}`;
            if (seen.has(key)) return;
            seen.add(key);
            trackingRecords.push({ tracking, labelPageIndex, invoicePageIndex, courierKey });
        });

        if (typeof onProgress === 'function') {
            onProgress({ pageNumber, pageCount });
        }
    }

    return { pageCount, trackingRecords };
}

async function syncFinderEntriesAfterSave() {
    const entries = await getAllFinderEntries();
    const sorted = entries.sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt));
    const keep = sorted.slice(0, LABEL_FINDER_LIMIT);
    const remove = sorted.slice(LABEL_FINDER_LIMIT);

    for (const oldEntry of remove) {
        await deleteFinderEntry(oldEntry.id);
        finderPdfCache.delete(oldEntry.id);
    }

    finderPdfCache.clear();
    finderEntries = keep.map(item => {
        if (item.pdfBlob) {
            finderPdfCache.set(item.id, item.pdfBlob);
        }
        return getFinderEntryMeta(item);
    });

    buildFinderIndex();
    renderFinderHistory();
}

function scheduleFinderCaptureRetry(error) {
    if (!pendingFinderCaptureJob) {
        return;
    }

    const errorMessage = error instanceof Error ? error.message : String(error || 'Unknown error');
    const attempts = pendingFinderCaptureJob.attempts || 1;
    const maxAttempts = pendingFinderCaptureJob.maxAttempts || LABEL_FINDER_UPLOAD_RETRY_DELAYS_MS.length;

    if (attempts >= maxAttempts) {
        setPendingFinderCaptureJob({
            status: 'failed',
            percent: 0,
            lastError: errorMessage,
            message: `Label Finder upload is still pending. Last error: ${errorMessage}. Keep this page open and click Update Stock to retry.`
        });
        return;
    }

    const delay = LABEL_FINDER_UPLOAD_RETRY_DELAYS_MS[Math.min(attempts, LABEL_FINDER_UPLOAD_RETRY_DELAYS_MS.length - 1)] || 1500;
    setPendingFinderCaptureJob({
        status: 'retrying',
        percent: Math.max(pendingFinderCaptureJob.percent || 0, 18),
        lastError: errorMessage,
        message: `Label Finder upload failed (${errorMessage}). Retrying in ${Math.ceil(delay / 1000)}s...`
    });

    clearFinderUploadRetryTimer();
    finderUploadRetryTimer = window.setTimeout(() => {
        finderUploadRetryTimer = null;
        void runPendingFinderCapture();
    }, delay);
}

async function runPendingFinderCapture() {
    if (!pendingFinderCaptureJob) {
        initializeFinderUploadForCurrentBatch();
    }

    if (!pendingFinderCaptureJob) {
        return false;
    }

    if (pendingFinderCaptureJob.status === 'running') {
        return false;
    }

    if (pendingFinderCaptureJob.status === 'success') {
        return true;
    }

    clearFinderUploadRetryTimer();

    const nextAttempt = (pendingFinderCaptureJob.attempts || 0) + 1;
    const maxAttempts = pendingFinderCaptureJob.maxAttempts || LABEL_FINDER_UPLOAD_RETRY_DELAYS_MS.length;
    setPendingFinderCaptureJob({
        attempts: nextAttempt,
        maxAttempts,
        status: 'running',
        percent: 5,
        lastError: '',
        message: `Attempt ${nextAttempt}/${maxAttempts}: starting Label Finder upload...`
    });

    try {
        const job = await ensureFinderCaptureSnapshot();
        const saved = await captureFinderEntryFromJob(job);
        finderCapturedForBatch = saved;
        if (saved) {
            lastFinderCapturedBatchToken = job.batchToken || currentProcessedBatchToken;
        }
        return saved;
    } catch (error) {
        console.error('Failed to capture finder entry:', error);
        finderCapturedForBatch = false;
        if (finderSearchHelp) {
            finderSearchHelp.textContent = '';
        }
        scheduleFinderCaptureRetry(error);
        return false;
    }
}

async function captureFinderEntryFromCurrentBatch() {
    if (!processedPDF) {
        return false;
    }

    if (!pendingFinderCaptureJob || pendingFinderCaptureJob.batchToken !== currentProcessedBatchToken) {
        initializeFinderUploadForCurrentBatch();
    } else if (pendingFinderCaptureJob.status === 'failed') {
        setPendingFinderCaptureJob({
            status: 'awaiting-stock',
            percent: 0,
            attempts: 0,
            lastError: '',
            message: 'Retrying Label Finder upload...'
        });
    }

    return await runPendingFinderCapture();
}

async function captureFinderEntryFromJob(job) {
    const attemptLabel = `Attempt ${job.attempts}/${job.maxAttempts}`;
    const pdfBytes = job.pdfBytes instanceof Uint8Array ? job.pdfBytes : new Uint8Array(job.pdfBytes || []);
    const pdfBlob = new Blob([pdfBytes], { type: 'application/pdf' });

    setPendingFinderCaptureJob({
        status: 'running',
        percent: 22,
        message: `${attemptLabel}: reading sorted PDF for Label Finder...`
    });

    const { pageCount, trackingRecords } = await extractTrackingsFromSortedPdf(pdfBytes, ({ pageNumber, pageCount: totalPages }) => {
        const percent = 22 + ((pageNumber / Math.max(totalPages, 1)) * 50);
        setPendingFinderCaptureJob({
            status: 'running',
            percent,
            message: `${attemptLabel}: scanning labels ${pageNumber}/${totalPages} for tracking numbers...`
        });
    });

    const createdAt = new Date().toISOString();
    const entry = {
        id: `finder_${Date.now()}_${Math.random().toString(36).slice(2, 9)}`,
        createdAt,
        createdAtDisplay: formatFinderTimestamp(createdAt),
        fileName: job.fileName || latestSortedPdfName || `sorted_labels_${Date.now()}.pdf`,
        pageCount,
        trackings: trackingRecords
    };

    setPendingFinderCaptureJob({
        status: 'running',
        percent: 82,
        message: `${attemptLabel}: saving sorted PDF to Label Finder...`
    });
    await saveFinderEntryAndPdfWithEviction(entry, pdfBlob);

    setPendingFinderCaptureJob({
        status: 'running',
        percent: 94,
        message: `${attemptLabel}: refreshing Label Finder index...`
    });
    await syncFinderEntriesAfterSave();

    if (finderSearchHelp) {
        finderSearchHelp.textContent = '';
    }

    setPendingFinderCaptureJob({
        status: 'success',
        percent: 100,
        message: trackingRecords.length > 0
            ? `Sorted PDF uploaded to Label Finder. ${trackingRecords.length} tracking number${trackingRecords.length === 1 ? '' : 's'} indexed.`
            : 'Sorted PDF uploaded to Label Finder. No tracking numbers were detected in this batch.'
    });

    return true;
}

function getFinderEntryById(entryId) {
    return finderEntries.find(entry => entry.id === entryId) || null;
}

async function getFinderEntryBlob(entryId) {
    if (finderPdfCache.has(entryId)) {
        return finderPdfCache.get(entryId);
    }

    const cachedBlob = await getFinderPdfFromCache(entryId);
    if (cachedBlob) {
        finderPdfCache.set(entryId, cachedBlob);
        return cachedBlob;
    }

    const db = await openFinderDb();
    try {
        const tx = db.transaction(LABEL_FINDER_STORE, 'readonly');
        const store = tx.objectStore(LABEL_FINDER_STORE);
        const entry = await idbRequestToPromise(store.get(entryId));
        if (entry && entry.pdfBlob) {
            finderPdfCache.set(entryId, entry.pdfBlob);
            return entry.pdfBlob;
        }
    } finally {
        db.close();
    }

    return null;
}

async function renderPdfPageToCanvas(pdfBlob, pageIndex, canvasEl) {
    if (!canvasEl || !pdfBlob || typeof pageIndex !== 'number') return;

    const bytes = await pdfBlob.arrayBuffer();
    const pdfDoc = await pdfjsLib.getDocument({ data: new Uint8Array(bytes) }).promise;
    const page = await pdfDoc.getPage(pageIndex + 1);
    const viewport = page.getViewport({ scale: 1.35 });
    const ctx = canvasEl.getContext('2d');

    canvasEl.width = viewport.width;
    canvasEl.height = viewport.height;

    await page.render({ canvasContext: ctx, viewport }).promise;
}

function clearFinderCanvas(canvasEl) {
    if (!canvasEl) return;
    const ctx = canvasEl.getContext('2d');
    ctx.clearRect(0, 0, canvasEl.width || 1, canvasEl.height || 1);
    canvasEl.width = 1;
    canvasEl.height = 1;
}

function resetFinderSearchStateAfterPrint() {
    if (finderSearchInput) {
        finderSearchInput.value = '';
    }
    finderLastMatches = [];
    finderCurrentSelection = null;
    if (finderPrintBtn) {
        finderPrintBtn.disabled = true;
    }
    if (finderSelectedMeta) {
        finderSelectedMeta.textContent = '';
    }
    if (finderResultsList) {
        finderResultsList.innerHTML = '';
    }
    clearFinderCanvas(finderLabelCanvas);
}

function isFinderTabActive() {
    const finderTab = document.getElementById('finder-tab-content');
    return Boolean(finderTab && finderTab.classList.contains('active'));
}

function handleFinderGlobalKeydown(event) {
    if (!isFinderTabActive() || !finderSearchInput) return;
    if (event.ctrlKey || event.metaKey || event.altKey) return;

    const target = event.target;
    const isTypingInField = target && (
        target.tagName === 'INPUT' ||
        target.tagName === 'TEXTAREA' ||
        target.isContentEditable
    );

    if (event.key === 'Enter') {
        if (finderPrintBtn && !finderPrintBtn.disabled) {
            event.preventDefault();
            printFinderSelection();
        }
        return;
    }

    if (isTypingInField) return;

    if (event.key === 'Backspace') {
        event.preventDefault();
        finderSearchInput.focus();
        finderSearchInput.value = finderSearchInput.value.slice(0, -1);
        finderSearchInput.dispatchEvent(new Event('input', { bubbles: true }));
        return;
    }

    if (event.key.length === 1 && /[0-9A-Za-z]/.test(event.key)) {
        event.preventDefault();
        finderSearchInput.focus();
        finderSearchInput.value += event.key;
        finderSearchInput.dispatchEvent(new Event('input', { bubbles: true }));
    }
}

function getOrCreateFinderPrintFrame() {
    if (finderPrintFrame && document.body.contains(finderPrintFrame)) {
        return finderPrintFrame;
    }

    finderPrintFrame = document.createElement('iframe');
    finderPrintFrame.id = 'finderPrintFrame';
    finderPrintFrame.style.position = 'fixed';
    finderPrintFrame.style.right = '0';
    finderPrintFrame.style.bottom = '0';
    finderPrintFrame.style.width = '0';
    finderPrintFrame.style.height = '0';
    finderPrintFrame.style.border = '0';
    finderPrintFrame.style.opacity = '0';
    finderPrintFrame.setAttribute('aria-hidden', 'true');
    document.body.appendChild(finderPrintFrame);
    return finderPrintFrame;
}

async function selectFinderMatch(match) {
    if (!match) return;

    finderCurrentSelection = match;

    const entry = getFinderEntryById(match.entryId);
    const blob = await getFinderEntryBlob(match.entryId);

    if (!entry || !blob) {
        alert('Unable to load selected PDF entry.');
        return;
    }

    await renderPdfPageToCanvas(blob, match.labelPageIndex, finderLabelCanvas);

    finderPrintBtn.disabled = false;

    finderSelectedMeta.textContent = `Tracking: ${match.tracking} · ${entry.fileName} · ${entry.createdAtDisplay}`;
}

async function createFinderSubsetPdfBlob(sourceBlob, pageIndexes) {
    const { PDFDocument } = PDFLib;
    const sourceBytes = await sourceBlob.arrayBuffer();
    const sourceDoc = await PDFDocument.load(sourceBytes);
    const outputDoc = await PDFDocument.create();
    const pages = await outputDoc.copyPages(sourceDoc, pageIndexes);
    pages.forEach(page => outputDoc.addPage(page));
    const outputBytes = await outputDoc.save();
    return new Blob([outputBytes], { type: 'application/pdf' });
}

function openBlobInBackgroundTab(blob) {
    const url = URL.createObjectURL(blob);
    const anchor = document.createElement('a');
    anchor.href = url;
    anchor.target = '_blank';
    anchor.rel = 'noopener noreferrer';
    document.body.appendChild(anchor);
    anchor.click();
    document.body.removeChild(anchor);

    try {
        window.focus();
    } catch (error) {
        console.warn('Unable to preserve current tab focus after opening PDF tab:', error);
    }

    setTimeout(() => {
        try {
            URL.revokeObjectURL(url);
        } catch (error) {
            console.warn('Failed to revoke finder PDF URL:', error);
        }
    }, 120000);
}

let finderLastOpenRequestKey = '';
let finderLastOpenRequestAt = 0;

function shouldSkipDuplicateFinderOpen(requestKey) {
    const now = Date.now();
    if (finderLastOpenRequestKey === requestKey && (now - finderLastOpenRequestAt) < 700) {
        return true;
    }

    finderLastOpenRequestKey = requestKey;
    finderLastOpenRequestAt = now;
    return false;
}

async function openFinderMatchPdf(match) {
    if (!match) return;

    const requestKey = `match:${match.entryId}:${match.labelPageIndex}:${match.tracking}`;
    if (shouldSkipDuplicateFinderOpen(requestKey)) return;

    const sourceBlob = await getFinderEntryBlob(match.entryId);
    if (!sourceBlob) {
        alert('Unable to load selected PDF entry.');
        return;
    }

    const labelBlob = await createFinderSubsetPdfBlob(sourceBlob, [match.labelPageIndex]);
    openBlobInBackgroundTab(labelBlob);
}

async function openFinderEntryPdf(entryId) {
    const requestKey = `entry:${entryId}`;
    if (shouldSkipDuplicateFinderOpen(requestKey)) return;

    const blob = await getFinderEntryBlob(entryId);
    if (!blob) {
        alert('Unable to load selected PDF entry.');
        return;
    }

    openBlobInBackgroundTab(blob);
}

function getFinderMatches(queryRaw) {
    const query = normalizeFinderText(queryRaw);
    if (!query || query.length < 3) return [];

    const unique = new Set();
    const matches = [];

    for (const row of finderIndex) {
        if (!row.trackingNormalized.includes(query)) continue;
        if (finderSelectedCourier && row.courierKey !== finderSelectedCourier) continue;

        const key = `${row.entryId}::${row.labelPageIndex}::${row.tracking}`;
        if (unique.has(key)) continue;
        unique.add(key);
        matches.push(row);
    }

    return matches;
}

let finderLastMatches = [];
let finderRenderedMatches = [];

function isSameFinderMatch(a, b) {
    if (!a || !b) return false;

    return a.entryId === b.entryId &&
        a.labelPageIndex === b.labelPageIndex &&
        a.tracking === b.tracking;
}

function handleFinderSearchInput() {
    clearTimeout(finderSearchDebounceTimer);

    finderSearchDebounceTimer = setTimeout(async () => {
        const query = finderSearchInput.value.trim();
        const matches = getFinderMatches(query);
        finderLastMatches = matches;

        renderFinderResults(matches, normalizeFinderText(query));

        if (matches.length === 1) {
            await selectFinderMatch(matches[0]);
        } else {
            const selectedStillVisible = finderCurrentSelection
                ? matches.some(match => isSameFinderMatch(match, finderCurrentSelection))
                : false;

            if (!selectedStillVisible) {
                finderCurrentSelection = null;
                finderPrintBtn.disabled = true;
                finderSelectedMeta.textContent = '';
                clearFinderCanvas(finderLabelCanvas);
            }
        }

        if (finderSearchHelp) {
            finderSearchHelp.textContent = '';
        }
    }, 60);
}

async function printFinderSelection() {
    if (!finderCurrentSelection) {
        alert('Please select a label result first.');
        return;
    }

    const blob = await getFinderEntryBlob(finderCurrentSelection.entryId);
    if (!blob) {
        alert('Unable to load selected PDF for printing.');
        return;
    }

    try {
        const { PDFDocument } = PDFLib;
        const sourceBytes = await blob.arrayBuffer();
        const sourceDoc = await PDFDocument.load(sourceBytes);
        const printDoc = await PDFDocument.create();
        const includeInvoice = !finderIncludeInvoiceToggle || finderIncludeInvoiceToggle.checked;
        const pagesToCopy = [finderCurrentSelection.labelPageIndex];

        if (includeInvoice && typeof finderCurrentSelection.invoicePageIndex === 'number') {
            pagesToCopy.push(finderCurrentSelection.invoicePageIndex);
        }

        const copiedPages = await printDoc.copyPages(sourceDoc, pagesToCopy);
        copiedPages.forEach(page => printDoc.addPage(page));

        const outputBytes = await printDoc.save();
        const outputBlob = new Blob([outputBytes], { type: 'application/pdf' });
        const outputUrl = URL.createObjectURL(outputBlob);

        const printFrame = getOrCreateFinderPrintFrame();

        if (finderPrintUrlToRevoke) {
            try {
                URL.revokeObjectURL(finderPrintUrlToRevoke);
            } catch (revokeError) {
                console.warn('Finder print URL revoke warning:', revokeError);
            }
            finderPrintUrlToRevoke = null;
        }

        finderPrintUrlToRevoke = outputUrl;
        printFrame.onload = () => {
            try {
                printFrame.contentWindow.focus();
                printFrame.contentWindow.print();
                resetFinderSearchStateAfterPrint();
            } catch (printError) {
                console.error('Finder print frame error:', printError);
                alert(`Print failed: ${printError.message}`);
            }
        };

        printFrame.src = outputUrl;
    } catch (error) {
        console.error('Finder print failed:', error);
        alert(`Print failed: ${error.message}`);
    }
}

window.openFinderEntry = async function(entryId) {
    await openFinderEntryPdf(entryId);
};

window.openFinderMatch = async function(matchIndex) {
    const match = finderRenderedMatches[matchIndex] || finderLastMatches[matchIndex];
    if (!match) return;
    await openFinderMatchPdf(match);
};

window.requestFinderHistoryDelete = function(entryId) {
    pendingFinderDeleteEntryId = entryId;
    showPasswordModal('finderDelete');
};

// ============================================
// CANCELLED ITEMS (separate from Label Finder)
// ============================================

function handleCancelledItemsFileSelect(event) {
    const files = Array.from(event?.target?.files || []).filter(isSupportedOrderFile);
    if (files.length > 0) {
        handleCancelledItemsFiles(files);
    }
}

function handleCancelledItemsFiles(files) {
    if (cancelledItemsInFlight) return;

    const file = Array.from(files || []).find(isSupportedOrderFile);
    if (!file) {
        alert('Please upload a Meesho Excel file (.xlsx, .xls) or CSV.');
        return;
    }

    cancelledItemsUploadedFile = file;
    cancelledItemsRenderedMatches = [];

    if (cancelledItemsFileInput) {
        cancelledItemsFileInput.value = '';
    }
    if (cancelledItemsFileInfo) {
        cancelledItemsFileInfo.textContent = `Selected: ${file.name}`;
        cancelledItemsFileInfo.className = 'finder-upload-status-text';
    }
    if (cancelledItemsProcessBtn) {
        cancelledItemsProcessBtn.disabled = false;
    }
    if (cancelledItemsClearBtn) {
        cancelledItemsClearBtn.style.display = 'inline-flex';
    }
    if (cancelledItemsResultsSection) {
        cancelledItemsResultsSection.style.display = 'none';
    }
    if (cancelledItemsStatusSection) {
        cancelledItemsStatusSection.style.display = 'none';
    }

    updateUploadAreaCopy(cancelledItemsUploadArea, 'Meesho file ready', file.name);
}

function clearCancelledItemsFile() {
    cancelledItemsUploadedFile = null;
    cancelledItemsRenderedMatches = [];

    if (cancelledItemsFileInput) {
        cancelledItemsFileInput.value = '';
    }
    if (cancelledItemsFileInfo) {
        cancelledItemsFileInfo.textContent = '';
        cancelledItemsFileInfo.className = 'finder-upload-status-text';
    }
    if (cancelledItemsProcessBtn) {
        cancelledItemsProcessBtn.disabled = true;
    }
    if (cancelledItemsClearBtn) {
        cancelledItemsClearBtn.style.display = 'none';
        cancelledItemsClearBtn.disabled = false;
    }
    if (cancelledItemsStatusSection) {
        cancelledItemsStatusSection.style.display = 'none';
    }
    if (cancelledItemsResultsSection) {
        cancelledItemsResultsSection.style.display = 'none';
    }
    if (cancelledItemsResultsList) {
        cancelledItemsResultsList.innerHTML = '';
    }
    if (cancelledItemsProgressFill) {
        cancelledItemsProgressFill.style.width = '0%';
        cancelledItemsProgressFill.style.backgroundColor = '';
    }

    updateUploadAreaCopy(
        cancelledItemsUploadArea,
        '',
        'Click to browse (.xlsx, .xls, .csv with "Sub Order No" and "Reason for Credit Entry"; AWB column optional)'
    );
}

function setCancelledItemsProgress(percent, message, isError = false) {
    if (cancelledItemsStatusSection) {
        cancelledItemsStatusSection.style.display = 'block';
    }
    if (cancelledItemsProgressFill) {
        const safePercent = Math.max(0, Math.min(100, Number(percent) || 0));
        cancelledItemsProgressFill.style.width = `${safePercent}%`;
        cancelledItemsProgressFill.style.backgroundColor = isError ? '#ef4444' : '';
    }
    if (cancelledItemsStatusText) {
        cancelledItemsStatusText.textContent = message;
    }
}

function escapeCancelledItemsHtml(value) {
    return String(value ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');
}

function normalizeCancelledItemsHeader(value) {
    return String(value || '').toLowerCase().replace(/[^a-z0-9]/g, '');
}

function normalizeCancelledOrderId(value) {
    if (value === null || value === undefined) return '';

    if (typeof value === 'number' && Number.isFinite(value)) {
        return Number.isInteger(value) ? value.toFixed(0) : String(value);
    }

    let text = String(value).trim().replace(/^'+/, '').trim();

    if (/^\d+\.0+$/.test(text)) {
        text = text.replace(/\.0+$/, '');
    }

    if (/^[+-]?\d+(?:\.\d+)?e[+-]?\d+$/i.test(text)) {
        const numericValue = Number(text);
        if (Number.isFinite(numericValue)) {
            text = numericValue.toFixed(0);
        }
    }

    return text;
}

function extractCancelledOrdersFromWorkbook(workbook) {
    const orders = [];
    const seen = new Set();
    const sheetsWithHeaders = [];
    const sheetNames = Array.isArray(workbook?.SheetNames) ? workbook.SheetNames : [];

    for (const sheetName of sheetNames) {
        const sheet = workbook.Sheets ? workbook.Sheets[sheetName] : null;
        if (!sheet) continue;

        let rows;
        try {
            rows = XLSX.utils.sheet_to_json(sheet, {
                header: 1,
                defval: '',
                raw: true,
                blankrows: false
            });
        } catch (error) {
            console.warn(`Cancelled items: unable to read sheet "${sheetName}"`, error);
            continue;
        }

        if (!Array.isArray(rows) || rows.length === 0) continue;

        let subOrderIndex = -1;
        let reasonIndex = -1;
        let awbIndex = -1;
        let headerRowIndex = -1;
        const scanLimit = Math.min(rows.length, 30);

        for (let rowIndex = 0; rowIndex < scanLimit; rowIndex++) {
            const row = rows[rowIndex] || [];
            let nextSubOrderIndex = -1;
            let nextReasonIndex = -1;
            let nextAwbIndex = -1;

            row.forEach((cell, cellIndex) => {
                const header = normalizeCancelledItemsHeader(cell);

                if (nextSubOrderIndex === -1 && CANCELLED_ITEMS_SUB_ORDER_HEADERS.includes(header)) {
                    nextSubOrderIndex = cellIndex;
                }
                if (nextReasonIndex === -1 && CANCELLED_ITEMS_REASON_HEADERS.includes(header)) {
                    nextReasonIndex = cellIndex;
                }
                if (nextAwbIndex === -1 && CANCELLED_ITEMS_AWB_HEADERS.includes(header)) {
                    nextAwbIndex = cellIndex;
                }
            });

            if (nextSubOrderIndex !== -1 && nextReasonIndex !== -1) {
                subOrderIndex = nextSubOrderIndex;
                reasonIndex = nextReasonIndex;
                awbIndex = nextAwbIndex;
                headerRowIndex = rowIndex;
                break;
            }
        }

        if (headerRowIndex === -1) continue;
        sheetsWithHeaders.push(sheetName);

        for (let rowIndex = headerRowIndex + 1; rowIndex < rows.length; rowIndex++) {
            const row = rows[rowIndex] || [];
            const reason = String(row[reasonIndex] ?? '').trim();

            if (!reason || !reason.toUpperCase().includes('CANCELLED')) continue;

            const orderId = normalizeCancelledOrderId(row[subOrderIndex]);
            const normalized = normalizeFinderText(orderId);
            const baseNormalized = normalizeFinderText(String(orderId).replace(/_\d+\s*$/, ''));
            const awb = awbIndex !== -1 ? normalizeCancelledOrderId(row[awbIndex]) : '';
            const awbNormalized = normalizeFinderText(awb);

            if (!normalized || seen.has(normalized)) continue;

            seen.add(normalized);
            orders.push({ orderId, normalized, baseNormalized, awb, awbNormalized });
        }
    }

    return {
        orders,
        sheetsWithHeaders,
        hasHeaders: sheetsWithHeaders.length > 0
    };
}

async function getCancelledEntryPageTexts(entry) {
    const cacheKey = `${entry.id}::${entry.createdAt || ''}`;
    if (cancelledItemsPageTextCache.has(cacheKey)) {
        return cancelledItemsPageTextCache.get(cacheKey);
    }

    const pageMap = new Map();
    const blob = await getFinderEntryBlob(entry.id);

    if (!blob) {
        cancelledItemsPageTextCache.set(cacheKey, pageMap);
        return pageMap;
    }

    const entryTrackings = Array.isArray(entry.trackings) ? entry.trackings : [];
    const labelPageIndexes = Array.from(new Set(
        entryTrackings
            .map(item => item && item.labelPageIndex)
            .filter(pageIndex => Number.isInteger(pageIndex) && pageIndex >= 0)
    ));
    const invoicePageByLabel = new Map();

    entryTrackings.forEach(item => {
        if (!item) return;
        if (!Number.isInteger(item.labelPageIndex) || item.labelPageIndex < 0) return;
        if (!Number.isInteger(item.invoicePageIndex) || item.invoicePageIndex < 0) return;
        invoicePageByLabel.set(item.labelPageIndex, item.invoicePageIndex);
    });

    const bytes = await blob.arrayBuffer();
    const pdfDoc = await pdfjsLib.getDocument({ data: new Uint8Array(bytes) }).promise;

    try {
        const textCache = new Map();
        const getPageText = async pageIndex => {
            if (textCache.has(pageIndex)) return textCache.get(pageIndex);
            if (pageIndex < 0 || pageIndex >= pdfDoc.numPages) return '';

            const page = await pdfDoc.getPage(pageIndex + 1);
            const textContent = await page.getTextContent();
            const text = textContent.items
                .map(item => (item && item.str) || '')
                .join(' ');

            textCache.set(pageIndex, text);
            return text;
        };

        const pageIndexes = labelPageIndexes.length
            ? labelPageIndexes
            : Array.from({ length: pdfDoc.numPages }, (_, index) => index);

        for (const pageIndex of pageIndexes) {
            if (pageIndex >= pdfDoc.numPages) continue;

            const labelText = await getPageText(pageIndex);
            const invoicePageIndex = invoicePageByLabel.get(pageIndex);
            const invoiceText = Number.isInteger(invoicePageIndex) && invoicePageIndex !== pageIndex
                ? await getPageText(invoicePageIndex)
                : '';
            const text = [labelText, invoiceText].filter(Boolean).join(' ');

            pageMap.set(pageIndex, {
                text,
                upperText: text.toUpperCase(),
                normalized: normalizeFinderText(text),
                tokens: new Set((text.toUpperCase().match(/[A-Z0-9]{4,}/g) || []))
            });
        }
    } finally {
        if (pdfDoc && typeof pdfDoc.destroy === 'function') {
            try {
                await pdfDoc.destroy();
            } catch (error) {
                console.warn('Cancelled items: PDF cleanup warning:', error);
            }
        }
    }

    cancelledItemsPageTextCache.set(cacheKey, pageMap);
    return pageMap;
}

function getCancelledOrderIdsOnPage(pageInfo, orderMap) {
    if (!pageInfo || !orderMap.size) return [];

    const found = [];
    const fullMatched = new Set();
    const fullMatchedBaseKeys = new Set();

    for (const order of orderMap.values()) {
        const tokenMatch = pageInfo.tokens.has(order.normalized);
        const regexMatch = order.boundaryRegex && order.boundaryRegex.test(pageInfo.upperText);

        if (tokenMatch || regexMatch) {
            found.push(order);
            fullMatched.add(order.normalized);
            if (order.baseNormalized) {
                fullMatchedBaseKeys.add(order.baseNormalized);
            }
        }
    }

    for (const order of orderMap.values()) {
        if (fullMatched.has(order.normalized)) continue;
        if (!order.baseRegex || !order.baseNormalized) continue;
        if (fullMatchedBaseKeys.has(order.baseNormalized)) continue;

        if (order.baseRegex.test(pageInfo.upperText)) {
            found.push(order);
        }
    }

    return found;
}

function extractCancelledItemAwb(pageText, pageTrackings, orderNormalized) {
    const candidates = [];

    const addCandidate = (value, score) => {
        const cleaned = String(value || '').trim().replace(/[),.;:]+$/, '');
        const normalized = normalizeFinderText(cleaned);

        if (!normalized || normalized.length < 6 || normalized.length > 30) return;
        if (normalized === orderNormalized) return;

        candidates.push({ value: cleaned, normalized, score });
    };

    const text = String(pageText || '');
    const explicitAwbRegexes = [
        /\bAWB\s*(?:NO|NUMBER|ID|CODE)?\.?\s*[:#\-]?\s*([A-Z0-9][A-Z0-9\-]{5,23})/gi,
        /\bTRACKING\s*(?:NO|NUMBER|ID|CODE)?\.?\s*[:#\-]?\s*([A-Z0-9][A-Z0-9\-]{5,23})/gi
    ];

    explicitAwbRegexes.forEach(regex => {
        for (const match of text.matchAll(regex)) {
            const explicitCandidate = match[1];
            const digitCount = (explicitCandidate.match(/\d/g) || []).length;

            if (digitCount < 4) continue;
            addCandidate(explicitCandidate, 100);
        }
    });

    (Array.isArray(pageTrackings) ? pageTrackings : []).forEach(record => {
        const value = record && record.tracking;
        const normalized = normalizeFinderText(value);
        if (!normalized) return;

        let score = 0;
        if (/[A-Z]/.test(normalized) && /\d/.test(normalized)) score += 25;
        if (normalized.length >= 10 && normalized.length <= 16) score += 10;
        if (/^\d{10}$/.test(normalized) && /^[6-9]/.test(normalized)) score -= 15;
        if (record && record.courierKey && record.courierKey !== 'unknown') score += 5;

        addCandidate(value, score);
    });

    const byNormalized = new Map();

    candidates.forEach(candidate => {
        const existing = byNormalized.get(candidate.normalized);
        if (!existing || candidate.score > existing.score) {
            byNormalized.set(candidate.normalized, candidate);
        }
    });

    const best = Array.from(byNormalized.values())
        .sort((a, b) => b.score - a.score)[0];

    return best ? best.value : '';
}

function getCancelledItemCourier(pageText, pageTrackings) {
    const pageCourierKey = detectFinderCourierKey(pageText);

    if (pageCourierKey !== 'unknown') {
        return {
            key: pageCourierKey,
            label: getFinderCourierLabel(pageCourierKey)
        };
    }

    const trackingCourierKey = (Array.isArray(pageTrackings) ? pageTrackings : [])
        .map(record => String(record?.courierKey || '').toLowerCase())
        .find(key => key && key !== 'unknown');

    if (trackingCourierKey) {
        return {
            key: trackingCourierKey,
            label: getFinderCourierLabel(trackingCourierKey)
        };
    }

    return {
        key: 'unknown',
        label: getFinderCourierLabel('unknown')
    };
}

async function findCancelledLabelMatches(orders, entries, onProgress) {
    const orderMap = new Map(orders.map(order => {
        const boundaryPattern = order.normalized
            .split('')
            .join('[^A-Z0-9]*');
        const baseBoundaryPattern = order.baseNormalized && order.baseNormalized !== order.normalized
            ? order.baseNormalized.split('').join('[^A-Z0-9]*')
            : '';

        return [order.normalized, {
            ...order,
            boundaryRegex: new RegExp(`(?:^|[^A-Z0-9])${boundaryPattern}(?=$|[^A-Z0-9])`),
            baseRegex: baseBoundaryPattern
                ? new RegExp(`(?:^|[^A-Z0-9])${baseBoundaryPattern}(?![^A-Z0-9]*\\d)(?=$|[^A-Z0-9])`)
                : null
        }];
    }));
    const ordersByAwb = new Map();

    orders.forEach(order => {
        if (!order.awbNormalized) return;
        if (!ordersByAwb.has(order.awbNormalized)) {
            ordersByAwb.set(order.awbNormalized, []);
        }
        ordersByAwb.get(order.awbNormalized).push(order);
    });

    const matches = [];
    const seen = new Set();
    const awbMatchedOrders = new Set();
    const totalEntries = Math.max(entries.length, 1);

    const addMatch = (order, entry, labelPageIndex, pageInfo, pageTrackings, awb) => {
        const dedupeKey = `${order.normalized}::${entry.id}::${labelPageIndex}`;
        if (seen.has(dedupeKey)) return;
        seen.add(dedupeKey);

        const timestampMs = new Date(entry.createdAt).getTime();
        const pageText = pageInfo?.text || '';
        const courier = getCancelledItemCourier(pageText, pageTrackings);
        const invoiceRecord = pageTrackings.find(record => typeof record.invoicePageIndex === 'number');
        const invoicePageIndex = invoiceRecord ? invoiceRecord.invoicePageIndex : null;

        matches.push({
            orderId: order.orderId,
            orderNormalized: order.normalized,
            entryId: entry.id,
            fileName: entry.fileName || '',
            createdAt: entry.createdAt,
            createdAtDisplay: entry.createdAtDisplay || formatFinderTimestamp(entry.createdAt),
            timestampMs: Number.isFinite(timestampMs) ? timestampMs : 0,
            labelPageIndex,
            invoicePageIndex,
            courierKey: courier.key,
            courierLabel: courier.label,
            awb: awb || extractCancelledItemAwb(pageText, pageTrackings, order.normalized)
        });
    };

    const getPageContext = (entry, pageMap, labelPageIndex) => {
        const pageInfo = pageMap.get(labelPageIndex);
        const pageTrackings = (Array.isArray(entry.trackings) ? entry.trackings : [])
            .filter(record => record && record.labelPageIndex === labelPageIndex);

        return { pageInfo, pageTrackings };
    };

    if (ordersByAwb.size) {
        for (let entryIndex = 0; entryIndex < entries.length; entryIndex++) {
            const entry = entries[entryIndex];
            const entryLabel = entry.fileName || `label batch ${entryIndex + 1}`;

            if (typeof onProgress === 'function') {
                onProgress(20 + ((entryIndex / totalEntries) * 30), `Matching AWB numbers in ${entryLabel}...`);
            }

            let pageMap;

            try {
                pageMap = await getCancelledEntryPageTexts(entry);
            } catch (error) {
                console.warn(`Cancelled items: unable to scan "${entryLabel}"`, error);
                continue;
            }

            const entryTrackings = Array.isArray(entry.trackings) ? entry.trackings : [];

            entryTrackings.forEach(record => {
                const trackingNormalized = normalizeFinderText(record?.tracking);
                if (!trackingNormalized) return;

                const awbOrders = ordersByAwb.get(trackingNormalized);
                if (!awbOrders || !awbOrders.length) return;

                const labelPageIndex = record.labelPageIndex;
                if (!Number.isInteger(labelPageIndex) || labelPageIndex < 0) return;

                const { pageInfo, pageTrackings } = getPageContext(entry, pageMap, labelPageIndex);

                awbOrders.forEach(order => {
                    awbMatchedOrders.add(order.normalized);
                    addMatch(order, entry, labelPageIndex, pageInfo, pageTrackings, record.tracking);
                });
            });
        }
    }

    for (let entryIndex = 0; entryIndex < entries.length; entryIndex++) {
        const entry = entries[entryIndex];
        const entryLabel = entry.fileName || `label batch ${entryIndex + 1}`;

        if (typeof onProgress === 'function') {
            onProgress(50 + ((entryIndex / totalEntries) * 40), `Scanning ${entryLabel}...`);
        }

        let pageMap;

        try {
            pageMap = await getCancelledEntryPageTexts(entry);
        } catch (error) {
            console.warn(`Cancelled items: unable to scan "${entryLabel}"`, error);
            continue;
        }

        for (const [labelPageIndex, pageInfo] of pageMap) {
            const matchedOrders = getCancelledOrderIdsOnPage(pageInfo, orderMap);
            if (!matchedOrders.length) continue;

            const { pageTrackings } = getPageContext(entry, pageMap, labelPageIndex);

            matchedOrders.forEach(order => {
                if (awbMatchedOrders.has(order.normalized)) return;
                addMatch(order, entry, labelPageIndex, pageInfo, pageTrackings);
            });
        }
    }

    matches.sort((a, b) => (b.timestampMs - a.timestampMs)
        || String(a.fileName).localeCompare(String(b.fileName))
        || (a.labelPageIndex - b.labelPageIndex));

    return matches;
}

function renderCancelledItemsResults(matches, cancelledOrderCount) {
    cancelledItemsRenderedMatches = matches.slice();

    if (cancelledItemsCancelledCount) {
        cancelledItemsCancelledCount.textContent = cancelledOrderCount;
    }
    if (cancelledItemsMatchCount) {
        cancelledItemsMatchCount.textContent = matches.length;
    }
    if (cancelledItemsCourierCount) {
        cancelledItemsCourierCount.textContent = new Set(
            matches.map(match => match.courierKey || 'unknown')
        ).size;
    }

    if (!cancelledItemsResultsList) {
        if (cancelledItemsResultsSection) {
            cancelledItemsResultsSection.style.display = 'block';
        }
        return;
    }

    if (!matches.length) {
        cancelledItemsResultsList.innerHTML = `
            <div class="cancelled-item-empty">
                No matching cancelled labels were found in the uploaded Label Finder batches.
            </div>
        `;
    } else {
        cancelledItemsResultsList.innerHTML = matches.map((match, index) => `
            <div class="cancelled-item">
                <div class="cancelled-item-main">
                    <div class="cancelled-item-title">
                        Order: ${escapeCancelledItemsHtml(match.orderId)}
                        <span class="cancelled-item-status">CANCELLED</span>
                    </div>
                    <div class="cancelled-item-details">
                        <span><strong>AWB:</strong> ${match.awb ? escapeCancelledItemsHtml(match.awb) : 'Not detected'}</span>
                        <span><strong>Courier:</strong> ${escapeCancelledItemsHtml(match.courierLabel)}</span>
                        <span><strong>Uploaded:</strong> ${escapeCancelledItemsHtml(match.createdAtDisplay)}</span>
                        <span><strong>File:</strong> ${escapeCancelledItemsHtml(match.fileName)}</span>
                    </div>
                </div>
                <div class="cancelled-item-actions">
                    <button class="btn btn-secondary" type="button" data-cancelled-item-open="${index}">Open</button>
                    <button class="btn btn-secondary" type="button" data-cancelled-item-print="${index}">Print</button>
                </div>
            </div>
        `).join('');

        cancelledItemsResultsList.querySelectorAll('[data-cancelled-item-open]').forEach(button => {
            button.addEventListener('click', async event => {
                event.preventDefault();
                const index = Number(button.getAttribute('data-cancelled-item-open'));
                const match = cancelledItemsRenderedMatches[index];
                if (!match) return;
                await openCancelledItemLabel(match);
            });
        });

        cancelledItemsResultsList.querySelectorAll('[data-cancelled-item-print]').forEach(button => {
            button.addEventListener('click', async event => {
                event.preventDefault();
                const index = Number(button.getAttribute('data-cancelled-item-print'));
                const match = cancelledItemsRenderedMatches[index];
                if (!match) return;
                await printCancelledItemLabel(match);
            });
        });
    }

    if (cancelledItemsResultsSection) {
        cancelledItemsResultsSection.style.display = 'block';
    }
}

async function openCancelledItemLabel(match) {
    if (!match) return;

    await openFinderMatchPdf({
        entryId: match.entryId,
        labelPageIndex: match.labelPageIndex,
        invoicePageIndex: match.invoicePageIndex,
        tracking: match.orderId
    });
}

async function printCancelledItemLabel(match) {
    if (!match) return;

    try {
        const sourceBlob = await getFinderEntryBlob(match.entryId);
        if (!sourceBlob) {
            throw new Error('Unable to load the selected label PDF.');
        }

        const { PDFDocument } = PDFLib;
        const sourceBytes = await sourceBlob.arrayBuffer();
        const sourceDoc = await PDFDocument.load(sourceBytes);
        const printDoc = await PDFDocument.create();
        const pagesToCopy = [match.labelPageIndex];

        if (typeof match.invoicePageIndex === 'number') {
            pagesToCopy.push(match.invoicePageIndex);
        }

        const copiedPages = await printDoc.copyPages(sourceDoc, pagesToCopy);
        copiedPages.forEach(page => printDoc.addPage(page));

        const outputBytes = await printDoc.save();
        const outputBlob = new Blob([outputBytes], { type: 'application/pdf' });
        const outputUrl = URL.createObjectURL(outputBlob);
        const printFrame = getOrCreateFinderPrintFrame();

        if (cancelledItemsPrintUrlToRevoke) {
            try {
                URL.revokeObjectURL(cancelledItemsPrintUrlToRevoke);
            } catch (error) {
                console.warn('Cancelled items print URL revoke warning:', error);
            }
            cancelledItemsPrintUrlToRevoke = null;
        }

        cancelledItemsPrintUrlToRevoke = outputUrl;
        printFrame.onload = () => {
            try {
                printFrame.contentWindow.focus();
                printFrame.contentWindow.print();
            } catch (printError) {
                console.error('Cancelled items print frame error:', printError);
                alert(`Print failed: ${printError.message}`);
            }
        };

        printFrame.src = outputUrl;
    } catch (error) {
        console.error('Cancelled items print failed:', error);
        alert(`Print failed: ${error.message}`);
    }
}

async function processCancelledItems() {
    if (cancelledItemsInFlight) return;

    if (!cancelledItemsUploadedFile) {
        alert('Please upload a Meesho Excel file first.');
        return;
    }

    if (typeof XLSX === 'undefined') {
        alert('Excel parser is not available. Please check your internet connection and reload the app.');
        return;
    }

    const selectedFile = cancelledItemsUploadedFile;
    cancelledItemsInFlight = true;

    if (cancelledItemsProcessBtn) {
        cancelledItemsProcessBtn.disabled = true;
    }
    if (cancelledItemsClearBtn) {
        cancelledItemsClearBtn.disabled = true;
    }
    if (cancelledItemsResultsSection) {
        cancelledItemsResultsSection.style.display = 'none';
    }
    if (cancelledItemsProgressFill) {
        cancelledItemsProgressFill.style.backgroundColor = '';
    }

    try {
        setCancelledItemsProgress(4, 'Reading Meesho Excel file...');

        const workbookData = await selectedFile.arrayBuffer();
        const workbook = XLSX.read(workbookData, { type: 'array', cellDates: false });
        const extracted = extractCancelledOrdersFromWorkbook(workbook);

        if (!extracted.hasHeaders) {
            throw new Error('Could not find both "Sub Order No" and "Reason for Credit Entry" headers in the Excel file.');
        }

        if (!extracted.orders.length) {
            throw new Error('No rows with "CANCELLED" in "Reason for Credit Entry" were found in the Excel file.');
        }

        setCancelledItemsProgress(
            15,
            `Found ${extracted.orders.length} cancelled order(s). Loading Label Finder batches...`
        );

        const entries = (await getAllFinderEntries())
            .sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt));

        if (!entries.length) {
            throw new Error('No labels are currently stored in Label Finder. Upload labels in the Label Finder tab first.');
        }

        const activeCacheKeys = new Set(entries.map(entry => `${entry.id}::${entry.createdAt || ''}`));
        for (const cacheKey of Array.from(cancelledItemsPageTextCache.keys())) {
            if (!activeCacheKeys.has(cacheKey)) {
                cancelledItemsPageTextCache.delete(cacheKey);
            }
        }

        const matches = await findCancelledLabelMatches(
            extracted.orders,
            entries,
            (percent, message) => setCancelledItemsProgress(percent, message)
        );

        setCancelledItemsProgress(95, `Found ${matches.length} matching label(s). Preparing results...`);
        renderCancelledItemsResults(matches, extracted.orders.length);

        setCancelledItemsProgress(
            100,
            matches.length
                ? `Done. Found ${matches.length} cancelled label(s) from ${extracted.orders.length} cancelled order(s).`
                : `No matching cancelled labels found in the ${entries.length} label batch(es) stored in Label Finder.`
        );
    } catch (error) {
        console.error('Cancelled items processing failed:', error);

        if (cancelledItemsResultsSection) {
            cancelledItemsResultsSection.style.display = 'none';
        }

        setCancelledItemsProgress(0, `Error: ${error.message}`, true);
    } finally {
        cancelledItemsInFlight = false;

        if (cancelledItemsProcessBtn) {
            cancelledItemsProcessBtn.disabled = !cancelledItemsUploadedFile;
        }
        if (cancelledItemsClearBtn) {
            cancelledItemsClearBtn.disabled = false;
        }
    }
}

// ============================================
// GOOGLE APPS SCRIPT CODE (for user to deploy)
// ============================================
/*
To make the Google Sheets integration work, you need to create a Google Apps Script:

1. Open your Google Sheet
2. Go to Extensions > Apps Script
3. Delete any existing code and paste the following:

function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    
    if (data.action === 'deductStock') {
      var sheetName = data.sheetName || 'Sheet1';
      var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
      
      if (!sheet) {
        return ContentService.createTextOutput(JSON.stringify({
          success: false,
          message: 'Sheet not found: ' + sheetName
        })).setMimeType(ContentService.MimeType.JSON);
      }
      
      var labelCounts = data.labelCounts;
      var dataRange = sheet.getDataRange();
      var values = dataRange.getValues();
      
      // Find and update each label
      var updates = [];
      for (var label in labelCounts) {
        var deductAmount = labelCounts[label];
        
        // Search for the label in column A (case-insensitive)
        for (var i = 1; i < values.length; i++) { // Start from 1 to skip header
          var cellLabel = String(values[i][0]).toLowerCase().trim();
          var searchLabel = label.toLowerCase().trim();
          
          if (cellLabel === searchLabel) {
            var currentStock = Number(values[i][1]) || 0;
            var newStock = Math.max(0, currentStock - deductAmount);
            sheet.getRange(i + 1, 2).setValue(newStock);
            updates.push({label: label, oldStock: currentStock, newStock: newStock, deducted: deductAmount});
            break;
          }
        }
      }
      
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        message: 'Stock updated',
        updates: updates
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: 'Unknown action'
    })).setMimeType(ContentService.MimeType.JSON);
    
  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: error.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  return ContentService.createTextOutput(JSON.stringify({
    status: 'ok',
    message: 'JB Creations Stock Update API is running'
  })).setMimeType(ContentService.MimeType.JSON);
}

4. Save the script
5. Click Deploy > New deployment
6. Select "Web app" as the type
7. Set "Execute as" to "Me"
8. Set "Who has access" to "Anyone"
9. Click Deploy and authorize
10. Copy the Web App URL and paste it in the website configuration
*/

// ============================================
// LABEL DETECTION CRITERIA SETTINGS
// ============================================

function showLabelCriteriaModal() {
    if (!labelCriteriaModal) return;
    
    // Load current criteria into form fields
    meeshoReturnAddressPattern.value = LABEL_CRITERIA.meesho.returnAddressPatternString || 
        DEFAULT_LABEL_CRITERIA.meesho.returnAddressPatternString;
    meeshoCouriers.value = (LABEL_CRITERIA.meesho.couriers || DEFAULT_LABEL_CRITERIA.meesho.couriers).join(', ');
    flipkartShippingAddressKeyword.value = LABEL_CRITERIA.flipkart.shippingAddressKeyword || 
        DEFAULT_LABEL_CRITERIA.flipkart.shippingAddressKeyword;
    flipkartSoldByPattern.value = LABEL_CRITERIA.flipkart.soldByPatternString || 
        DEFAULT_LABEL_CRITERIA.flipkart.soldByPatternString;
    
    labelCriteriaModal.style.display = 'flex';
}

function hideLabelCriteriaModal() {
    if (!labelCriteriaModal) return;
    labelCriteriaModal.style.display = 'none';
}

async function saveLabelCriteriaSettings() {
    try {
        // Validate regex patterns
        const meeshoPatternString = meeshoReturnAddressPattern.value.trim();
        const flipkartPatternString = flipkartSoldByPattern.value.trim();
        
        if (!meeshoPatternString || !flipkartPatternString) {
            alert('Please fill in all pattern fields!');
            return;
        }
        
        // Test regex patterns
        try {
            new RegExp(meeshoPatternString, 'i');
            new RegExp(flipkartPatternString, 'i');
        } catch (e) {
            alert('Invalid regex pattern! Please check your patterns.\n\nError: ' + e.message);
            return;
        }
        
        // Parse courier list
        const couriersList = meeshoCouriers.value.split(',')
            .map(c => c.trim().toUpperCase())
            .filter(c => c.length > 0);
        
        if (couriersList.length === 0) {
            alert('Please enter at least one courier name!');
            return;
        }
        
        // Show saving indicator
        saveCriteriaBtn.disabled = true;
        saveCriteriaBtn.textContent = '⏳ Saving...';
        
        // Create new criteria object
        const newCriteria = {
            meesho: {
                returnAddressPattern: new RegExp(meeshoPatternString, 'i'),
                returnAddressPatternString: meeshoPatternString,
                returnAddressFlags: 'i',
                couriers: couriersList,
                pickupKeyword: 'PICKUP'
            },
            flipkart: {
                shippingAddressKeyword: flipkartShippingAddressKeyword.value.trim(),
                soldByPattern: new RegExp(flipkartPatternString, 'i'),
                soldByPatternString: flipkartPatternString,
                soldByFlags: 'i'
            }
        };
        
        // Save the criteria
        saveLabelCriteria(newCriteria);
        
        // Reset button
        saveCriteriaBtn.disabled = false;
        saveCriteriaBtn.textContent = '💾 Save Settings';
        
        // Hide modal
        hideLabelCriteriaModal();
        
        alert('✅ Label detection criteria saved successfully!\n\nThe new criteria will be used for all future label processing.');
        
    } catch (error) {
        console.error('Error saving criteria:', error);
        alert('Error saving criteria: ' + error.message);
        saveCriteriaBtn.disabled = false;
        saveCriteriaBtn.textContent = '💾 Save Settings';
    }
}

function resetLabelCriteriaSettings() {
    if (!confirm('Are you sure you want to reset all criteria to default values?\n\nThis cannot be undone.')) {
        return;
    }
    
    const defaults = resetLabelCriteriaToDefaults();
    
    // Update form fields
    meeshoReturnAddressPattern.value = defaults.meesho.returnAddressPatternString;
    meeshoCouriers.value = defaults.meesho.couriers.join(', ');
    flipkartShippingAddressKeyword.value = defaults.flipkart.shippingAddressKeyword;
    flipkartSoldByPattern.value = defaults.flipkart.soldByPatternString;
    
    alert('✅ Criteria reset to default values!');
}


// ============================================================
// LABEL CROPPING & FORMATTING MODULE
// All code below is modular and does not alter existing logic.
// ============================================================

// --- Cropping State ---
let croppingUploadedFiles = [];
let croppingResults = []; // Array of { filename, platform, blob, pageCount, sellerId }

/**
 * Detect platform from PDF text content for cropping purposes.
 * Returns { platform: 'meesho'|'flipkart'|'amazon'|'unknown', sellerId: string }
 * This is a simplified, more robust detection than the sorting/counter logic.
 */
async function detectCroppingPlatform(pdfData) {
    const pdfjs = await pdfjsLib.getDocument({ data: pdfData.slice(0) }).promise;
    const numPages = pdfjs.numPages;

    // === AMAZON CHECK: page 2 must contain "Tax Invoice/Bill of Supply/Cash Memo" ===
    if (numPages >= 2) {
        const page2 = await pdfjs.getPage(2);
        const tc2 = await page2.getTextContent();
        const page2Text = tc2.items.map(i => i.str).join(' ');
        if (page2Text.includes('Tax Invoice/Bill of Supply/Cash Memo')) {
            return { platform: 'amazon', sellerId: 'AMAZON' };
        }
    }

    // === Read page 1 text ===
    const page1 = await pdfjs.getPage(1);
    const tc1 = await page1.getTextContent();
    const allText = tc1.items.map(i => i.str).join(' ');
    const allTextUpper = allText.toUpperCase();
    const itemStrings = tc1.items.map(i => i.str.trim()).filter(s => s);

    // === MEESHO CHECK: "return to" + (PICKUP or MEESHO or courier keywords) ===
    const hasReturnTo = /return\s+to/i.test(allText);
    const hasPickup = allTextUpper.includes('PICKUP');
    const hasMeesho = allTextUpper.includes('MEESHO');
    const hasCourier = ['DELHIVERY', 'SHADOWFAX', 'VALMO', 'XPRESS BEES', 'ECOM EXPRESS', 'EKART'].some(c => allTextUpper.includes(c));
    // Meesho labels have "return to" + a courier/PICKUP indicator
    // OR just contain "MEESHO" directly
    if (hasReturnTo && (hasPickup || hasCourier) || hasMeesho) {
        // Extract seller ID
        let sellerId = 'UNKNOWN';
        sellerId = extractMeeshoSellerId(tc1.items);
        return { platform: 'meesho', sellerId };
    }

    // === FLIPKART CHECK: "Shipping/Customer address:" or "Sold By" or "FLIPKART" ===
    const hasShippingAddr = allText.includes('Shipping/Customer address:') || allTextUpper.includes('SHIPPING/CUSTOMER ADDRESS');
    const hasSoldBy = /sold\s*by/i.test(allText);
    const hasFlipkart = allTextUpper.includes('FLIPKART') || allTextUpper.includes('EKART') || allTextUpper.includes('FK-');
    if (hasShippingAddr || (hasSoldBy && hasFlipkart)) {
        // Extract seller name
        let sellerId = 'UNKNOWN';
        const soldByMatch = allText.match(/Sold\s*[Bb]y\s*:?\s*([A-Za-z][A-Za-z0-9 _\-]+)/i);
        if (soldByMatch) {
            sellerId = soldByMatch[1].trim().replace(/\s*,.*$/, '').toUpperCase();
        }
        return { platform: 'flipkart', sellerId };
    }

    // === AMAZON fallback (single page with Amazon text) ===
    if (allTextUpper.includes('AMAZON') || allTextUpper.includes('AMAZON.IN')) {
        return { platform: 'amazon', sellerId: 'AMAZON' };
    }

    return { platform: 'unknown', sellerId: 'UNKNOWN' };
}

// --- Cropping DOM Elements (lazy-loaded) ---
function getCroppingElements() {
    return {
        uploadArea: document.getElementById('croppingUploadArea'),
        fileInput: document.getElementById('croppingFileInput'),
        clearBtn: document.getElementById('croppingClearBtn'),
        filesInfo: document.getElementById('croppingFilesInfo'),
        filesList: document.getElementById('croppingFilesList'),
        actions: document.getElementById('croppingActions'),
        autoBtn: document.getElementById('croppingAutoBtn'),
        meeshoBtn: document.getElementById('croppingMeeshoBtn'),
        flipkartBtn: document.getElementById('croppingFlipkartBtn'),
        amazonBtn: document.getElementById('croppingAmazonBtn'),
        statusSection: document.getElementById('croppingStatusSection'),
        progressFill: document.getElementById('croppingProgressFill'),
        statusText: document.getElementById('croppingStatusText'),
        resultsSection: document.getElementById('croppingResultsSection'),
        totalProcessed: document.getElementById('croppingTotalProcessed'),
        platformCount: document.getElementById('croppingPlatformCount'),
        outputList: document.getElementById('croppingOutputList'),
        downloadAllBtn: document.getElementById('croppingDownloadAllBtn'),
    };
}

// --- Init Cropping Tab ---
function initCroppingTab() {
    const el = getCroppingElements();
    if (!el.uploadArea) return;

    // Upload area click
    el.uploadArea.addEventListener('click', (e) => {
        if (e.target !== el.fileInput) el.fileInput.click();
    });

    // File input change
    el.fileInput.addEventListener('change', handleCroppingFileSelect);

    // Drag and drop
    el.uploadArea.addEventListener('dragover', (e) => {
        e.preventDefault();
        el.uploadArea.classList.add('dragover');
    });
    el.uploadArea.addEventListener('dragleave', () => {
        el.uploadArea.classList.remove('dragover');
    });
    el.uploadArea.addEventListener('drop', (e) => {
        e.preventDefault();
        el.uploadArea.classList.remove('dragover');
        const files = getDroppedFiles(e.dataTransfer, isPdfLikeFile);
        if (files.length > 0) handleCroppingFiles(files);
    });

    // Clear button
    el.clearBtn.addEventListener('click', clearCroppingFiles);

    // Platform buttons
    el.autoBtn.addEventListener('click', () => processCropping('automatic'));
    el.meeshoBtn.addEventListener('click', () => processCropping('meesho'));
    el.flipkartBtn.addEventListener('click', () => processCropping('flipkart'));
    el.amazonBtn.addEventListener('click', () => processCropping('amazon'));

    // Download all
    el.downloadAllBtn.addEventListener('click', downloadAllCropped);
}

function handleCroppingFileSelect(e) {
    const files = Array.from(e.target.files).filter(f => f.type === 'application/pdf');
    if (files.length > 0) handleCroppingFiles(files);
}

async function handleCroppingFiles(newFiles) {
    const el = getCroppingElements();
    // Merge with existing, deduplicate by name
    for (const file of newFiles) {
        const exists = croppingUploadedFiles.some(f => f.name === file.name && f.size === file.size);
        if (!exists) croppingUploadedFiles.push(file);
    }

    el.clearBtn.style.display = 'inline-flex';
    el.filesInfo.style.display = 'block';
    el.actions.style.display = 'block';
    el.resultsSection.style.display = 'none';

    // Show file list with page counts
    el.filesList.innerHTML = '';
    for (const file of croppingUploadedFiles) {
        const arrayBuffer = await file.arrayBuffer();
        const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
        const div = document.createElement('div');
        div.className = 'cropping-file-item';
        div.innerHTML = `<span class="file-name">📄 ${file.name}</span><span class="file-pages">${pdf.numPages} pages</span>`;
        el.filesList.appendChild(div);
    }
}

function clearCroppingFiles() {
    const el = getCroppingElements();
    croppingUploadedFiles = [];
    croppingResults = [];
    el.fileInput.value = '';
    el.clearBtn.style.display = 'none';
    el.filesInfo.style.display = 'none';
    el.actions.style.display = 'none';
    el.statusSection.style.display = 'none';
    el.resultsSection.style.display = 'none';
    el.filesList.innerHTML = '';
    el.outputList.innerHTML = '';
}

// --- Progress Helpers ---
function updateCroppingProgress(pct, text) {
    const el = getCroppingElements();
    el.statusSection.style.display = 'block';
    el.progressFill.style.width = `${pct}%`;
    el.statusText.textContent = text;
}

// --- Main Processing Entry Point ---
async function processCropping(mode) {
    if (croppingUploadedFiles.length === 0) {
        alert('Please upload at least one PDF file.');
        return;
    }
    const el = getCroppingElements();
    croppingResults = [];
    el.resultsSection.style.display = 'none';
    el.outputList.innerHTML = '';

    // Disable buttons during processing
    el.autoBtn.disabled = true;
    el.meeshoBtn.disabled = true;
    el.flipkartBtn.disabled = true;
    el.amazonBtn.disabled = true;

    try {
        updateCroppingProgress(5, 'Reading PDF files...');

        // Read all files into ArrayBuffers
        const fileDataArray = [];
        for (const file of croppingUploadedFiles) {
            const arrayBuffer = await file.arrayBuffer();
            fileDataArray.push({ name: file.name, data: arrayBuffer });
        }

        if (mode === 'automatic') {
            await processCroppingAutomatic(fileDataArray);
        } else {
            await processCroppingManual(fileDataArray, mode);
        }

        // Display results
        displayCroppingResults();
    } catch (err) {
        console.error('Cropping error:', err);
        updateCroppingProgress(100, `❌ Error: ${err.message}`);
    } finally {
        el.autoBtn.disabled = false;
        el.meeshoBtn.disabled = false;
        el.flipkartBtn.disabled = false;
        el.amazonBtn.disabled = false;
    }
}

// ------------------------------------------------------------------
// AUTOMATIC MODE: classify each PDF, then process per-platform
// ------------------------------------------------------------------
async function processCroppingAutomatic(fileDataArray) {
    updateCroppingProgress(10, 'Classifying labels by platform...');

    // Buckets: { meesho: [{data, pages, sellerId, name}], flipkart: [...], amazon: [...] }
    const buckets = { meesho: [], flipkart: [], amazon: [] };
    const unclassified = [];

    for (let fi = 0; fi < fileDataArray.length; fi++) {
        const { name, data } = fileDataArray[fi];
        const pdfjs = await pdfjsLib.getDocument({ data: data.slice(0) }).promise;
        const numPages = pdfjs.numPages;

        // Use the dedicated cropping platform detection
        const detected = await detectCroppingPlatform(data);
        console.log(`[Cropping Auto] ${name} -> platform: ${detected.platform}, seller: ${detected.sellerId}`);

        if (detected.platform === 'meesho') {
            buckets.meesho.push({ name, data, numPages, sellerId: detected.sellerId });
        } else if (detected.platform === 'flipkart') {
            buckets.flipkart.push({ name, data, numPages, sellerId: detected.sellerId });
        } else if (detected.platform === 'amazon') {
            buckets.amazon.push({ name, data, numPages });
        } else {
            unclassified.push(name);
            console.warn(`[Cropping] Could not classify ${name}`);
        }

        const pct = 10 + Math.round((fi + 1) / fileDataArray.length * 20);
        updateCroppingProgress(pct, `Classified ${fi + 1}/${fileDataArray.length} files...`);
    }

    // Alert user about unclassified files
    if (unclassified.length > 0) {
        const msg = unclassified.length === fileDataArray.length
            ? `Could not identify the platform for any of the uploaded files. Please use the specific platform button (Meesho, Flipkart, or Amazon) instead.`
            : `Could not identify platform for: ${unclassified.join(', ')}. These files were skipped.`;
        alert(msg);
    }

    // If all files were unclassified, stop
    if (buckets.meesho.length === 0 && buckets.flipkart.length === 0 && buckets.amazon.length === 0) {
        updateCroppingProgress(100, '❌ No labels could be classified. Try using platform-specific buttons.');
        return;
    }

    // Process each bucket
    let progress = 30;
    const totalBuckets = (buckets.meesho.length > 0 ? 1 : 0) + (buckets.flipkart.length > 0 ? 1 : 0) + (buckets.amazon.length > 0 ? 1 : 0);
    const pctPerBucket = totalBuckets > 0 ? 60 / totalBuckets : 60;

    if (buckets.meesho.length > 0) {
        updateCroppingProgress(progress, 'Processing Meesho labels...');
        await processMeeshoBucket(buckets.meesho);
        progress += pctPerBucket;
    }
    if (buckets.flipkart.length > 0) {
        updateCroppingProgress(progress, 'Processing Flipkart labels...');
        await processFlipkartBucket(buckets.flipkart);
        progress += pctPerBucket;
    }
    if (buckets.amazon.length > 0) {
        updateCroppingProgress(progress, 'Processing Amazon labels...');
        await processAmazonBucket(buckets.amazon);
        progress += pctPerBucket;
    }

    updateCroppingProgress(100, '✅ Processing complete!');
}

const SKU_AUTOMATION_DEFAULT_SETTINGS = {
    baseSourceFolder: '',
    processedFolder: '',
    sourcePdfFolder: '',
    folderToClear: '',
    skuCsvPath: '',
    googleSheetName: 'order wali sheet',
    ordersTabName: 'ORDERS',
    stockAnalysisTabName: 'STOCK ANALYSIS',
    waitTimeForPivotSeconds: 5,
    possibleSkuColumnNames: ['sku', 'product id', 'item code', 'seller sku', 'order item sku'],
    meeshoCreditEntryColumn: 'Reason for Credit Entry',
    meeshoFilterReasons: ['PENDING', 'HOLD'],
    serviceAccount: {
        isImported: false,
    },
};

function getSkuAutomationElements() {
    return {
        banner: document.getElementById('skuAutomationDesktopBanner'),
        lockedNotice: document.getElementById('skuAutomationLockedNotice'),
        settingsPanel: document.getElementById('skuAutomationSettingsPanel'),
        unlockBtn: document.getElementById('skuAutomationUnlockBtn'),
        saveSettingsBtn: document.getElementById('skuAutomationSaveSettingsBtn'),
        importSettingsBtn: document.getElementById('skuAutomationImportSettingsBtn'),
        exportSettingsBtn: document.getElementById('skuAutomationExportSettingsBtn'),
        importServiceAccountBtn: document.getElementById('skuAutomationImportServiceAccountBtn'),
        scanFolderBtn: document.getElementById('skuAutomationScanFolderBtn'),
        clearFilesBtn: document.getElementById('skuAutomationClearFilesBtn'),
        manualFilesList: document.getElementById('skuAutomationManualFilesList'),
        runBtn: document.getElementById('skuAutomationRunBtn'),
        statusText: document.getElementById('skuAutomationStatusText'),
        logOutput: document.getElementById('skuAutomationLog'),
        movedFiles: document.getElementById('skuAutomationMovedFiles'),
        skippedFiles: document.getElementById('skuAutomationSkippedFiles'),
        missingSkus: document.getElementById('skuAutomationMissingSkus'),
        meeshoCount: document.getElementById('skuAutomationMeeshoCount'),
        flipkartCount: document.getElementById('skuAutomationFlipkartCount'),
        amazonCount: document.getElementById('skuAutomationAmazonCount'),
        totalCount: document.getElementById('skuAutomationTotalCount'),
        baseSourceFolder: document.getElementById('skuAutomationBaseSourceFolder'),
        processedFolder: document.getElementById('skuAutomationProcessedFolder'),
        sourcePdfFolder: document.getElementById('skuAutomationSourcePdfFolder'),
        folderToClear: document.getElementById('skuAutomationFolderToClear'),
        skuCsvPath: document.getElementById('skuAutomationSkuCsvPath'),
        googleSheetName: document.getElementById('skuAutomationGoogleSheetName'),
        ordersTabName: document.getElementById('skuAutomationOrdersTabName'),
        stockAnalysisTabName: document.getElementById('skuAutomationStockAnalysisTabName'),
        waitTime: document.getElementById('skuAutomationWaitTime'),
        possibleSkuColumns: document.getElementById('skuAutomationPossibleSkuColumns'),
        meeshoCreditEntryColumn: document.getElementById('skuAutomationMeeshoCreditEntryColumn'),
        meeshoFilterReasons: document.getElementById('skuAutomationMeeshoFilterReasons'),
        serviceAccountStatus: document.getElementById('skuAutomationServiceAccountStatus'),
        browseButtons: Array.from(document.querySelectorAll('.sku-automation-browse-btn')),
    };
}

function isDesktopAutomationAvailable() {
    return isDesktopApp();
}

function getServiceAccountStatusText(serviceAccount, isUnlocked) {
    if (serviceAccount && serviceAccount.isImported) {
        return isUnlocked
            ? 'A desktop service account key is stored for this profile.'
            : 'A desktop service account key is already stored.';
    }

    return isUnlocked
        ? 'No desktop service account key imported yet.'
        : 'Service account status is hidden until settings are unlocked.';
}

function normalizeSkuAutomationList(value) {
    if (Array.isArray(value)) {
        return value.map(item => String(item).trim()).filter(Boolean);
    }

    return String(value || '')
        .split(',')
        .map(item => item.trim())
        .filter(Boolean);
}

function updateSkuAutomationStatus(message) {
    const el = getSkuAutomationElements();
    if (el.statusText) {
        el.statusText.textContent = message;
    }
}

function setSkuAutomationLog(lines) {
    const el = getSkuAutomationElements();
    if (el.logOutput) {
        el.logOutput.textContent = Array.isArray(lines) ? lines.join('\n') : String(lines || '');
    }
}

function renderSkuAutomationResultList(container, items, formatter) {
    if (!container) return;
    if (!items || items.length === 0) {
        container.innerHTML = '<div class="sku-automation-result-item muted">None</div>';
        return;
    }

    container.innerHTML = items.map(item => `<div class="sku-automation-result-item">${formatter(item)}</div>`).join('');
}

function renderSkuAutomationFileList() {
    const el = getSkuAutomationElements();
    if (!el.manualFilesList) return;

    if (skuAutomationSelectedFiles.length === 0) {
        el.manualFilesList.innerHTML = '<div class="sku-automation-result-item muted">No scanned source files yet.</div>';
        return;
    }

    el.manualFilesList.innerHTML = skuAutomationSelectedFiles.map(file => `
        <div class="sku-automation-file-item">
            <span>${file.name}</span>
            <span>${file.path}${file.type ? ` • ${file.type}` : ''}</span>
        </div>
    `).join('');
}

function updateSkuAutomationScanAvailability() {
    const el = getSkuAutomationElements();
    if (!el.scanFolderBtn) return;

    const hasConfiguredSource = Boolean(el.baseSourceFolder && el.baseSourceFolder.value.trim());
    el.scanFolderBtn.disabled = !isDesktopAutomationAvailable() || !hasConfiguredSource;
}

function fillSkuAutomationForm(settings) {
    const el = getSkuAutomationElements();
    skuAutomationSettings = {
        ...SKU_AUTOMATION_DEFAULT_SETTINGS,
        ...settings,
        serviceAccount: {
            ...SKU_AUTOMATION_DEFAULT_SETTINGS.serviceAccount,
            ...(settings && settings.serviceAccount ? settings.serviceAccount : {}),
        },
    };

    el.baseSourceFolder.value = skuAutomationSettings.baseSourceFolder || '';
    el.processedFolder.value = skuAutomationSettings.processedFolder || '';
    el.sourcePdfFolder.value = skuAutomationSettings.sourcePdfFolder || '';
    el.folderToClear.value = skuAutomationSettings.folderToClear || '';
    el.skuCsvPath.value = skuAutomationSettings.skuCsvPath || '';
    el.googleSheetName.value = skuAutomationSettings.googleSheetName || '';
    el.ordersTabName.value = skuAutomationSettings.ordersTabName || '';
    el.stockAnalysisTabName.value = skuAutomationSettings.stockAnalysisTabName || '';
    el.waitTime.value = skuAutomationSettings.waitTimeForPivotSeconds || 5;
    el.possibleSkuColumns.value = normalizeSkuAutomationList(skuAutomationSettings.possibleSkuColumnNames).join(', ');
    el.meeshoCreditEntryColumn.value = skuAutomationSettings.meeshoCreditEntryColumn || '';
    el.meeshoFilterReasons.value = normalizeSkuAutomationList(skuAutomationSettings.meeshoFilterReasons).join(', ');

    if (el.serviceAccountStatus) {
        el.serviceAccountStatus.textContent = getServiceAccountStatusText(
            skuAutomationSettings.serviceAccount,
            skuAutomationSettingsUnlocked
        );
    }

    updateSkuAutomationScanAvailability();
}

function collectSkuAutomationSettings() {
    const el = getSkuAutomationElements();
    return {
        baseSourceFolder: el.baseSourceFolder.value.trim(),
        processedFolder: el.processedFolder.value.trim(),
        sourcePdfFolder: el.sourcePdfFolder.value.trim(),
        folderToClear: el.folderToClear.value.trim(),
        skuCsvPath: el.skuCsvPath.value.trim(),
        googleSheetName: el.googleSheetName.value.trim(),
        ordersTabName: el.ordersTabName.value.trim(),
        stockAnalysisTabName: el.stockAnalysisTabName.value.trim(),
        waitTimeForPivotSeconds: Number.parseInt(el.waitTime.value, 10) || 5,
        possibleSkuColumnNames: normalizeSkuAutomationList(el.possibleSkuColumns.value),
        meeshoCreditEntryColumn: el.meeshoCreditEntryColumn.value.trim(),
        meeshoFilterReasons: normalizeSkuAutomationList(el.meeshoFilterReasons.value),
    };
}

function updateSkuAutomationSettingsLock() {
    const el = getSkuAutomationElements();
    const editableInputs = [
        el.baseSourceFolder,
        el.processedFolder,
        el.sourcePdfFolder,
        el.folderToClear,
        el.skuCsvPath,
        el.googleSheetName,
        el.ordersTabName,
        el.stockAnalysisTabName,
        el.waitTime,
        el.possibleSkuColumns,
        el.meeshoCreditEntryColumn,
        el.meeshoFilterReasons,
    ];

    editableInputs.forEach(input => {
        if (input) input.disabled = !skuAutomationSettingsUnlocked;
    });
    el.browseButtons.forEach(button => {
        button.disabled = !skuAutomationSettingsUnlocked || !isDesktopAutomationAvailable();
    });
    if (el.saveSettingsBtn) el.saveSettingsBtn.disabled = !skuAutomationSettingsUnlocked || !isDesktopAutomationAvailable();
    if (el.importSettingsBtn) el.importSettingsBtn.disabled = !skuAutomationSettingsUnlocked || !isDesktopAutomationAvailable();
    if (el.exportSettingsBtn) el.exportSettingsBtn.disabled = !skuAutomationSettingsUnlocked || !isDesktopAutomationAvailable();
    if (el.importServiceAccountBtn) el.importServiceAccountBtn.disabled = !skuAutomationSettingsUnlocked || !isDesktopAutomationAvailable();
    if (el.unlockBtn) {
        el.unlockBtn.textContent = skuAutomationSettingsUnlocked ? '🔓 Settings Unlocked' : '🔒 Unlock Settings';
    }
    if (el.lockedNotice) {
        el.lockedNotice.hidden = skuAutomationSettingsUnlocked;
    }
    if (el.settingsPanel) {
        el.settingsPanel.hidden = !skuAutomationSettingsUnlocked;
    }
    if (el.serviceAccountStatus) {
        el.serviceAccountStatus.textContent = getServiceAccountStatusText(
            skuAutomationSettings?.serviceAccount,
            skuAutomationSettingsUnlocked
        );
    }

    updateSkuAutomationScanAvailability();
}

async function loadSkuAutomationSettings() {
    const el = getSkuAutomationElements();
    if (!isDesktopAutomationAvailable()) {
        fillSkuAutomationForm(SKU_AUTOMATION_DEFAULT_SETTINGS);
        updateSkuAutomationSettingsLock();
        renderSkuAutomationFileList();
        return;
    }

    try {
        const settings = await window.desktopAPI.getSettings();
        fillSkuAutomationForm(settings || SKU_AUTOMATION_DEFAULT_SETTINGS);
        if (el.banner) {
            el.banner.className = 'sku-automation-banner sku-automation-banner-success';
            el.banner.textContent = 'Desktop app bridge detected. Local folder automation is available on this machine.';
        }
    } catch (error) {
        console.error('Failed to load SKU automation settings:', error);
        updateSkuAutomationStatus(`Could not load desktop settings: ${error.message}`);
        fillSkuAutomationForm(SKU_AUTOMATION_DEFAULT_SETTINGS);
    }

    updateSkuAutomationSettingsLock();
    renderSkuAutomationFileList();
}

async function saveSkuAutomationSettings() {
    if (!isDesktopAutomationAvailable()) {
        return;
    }

    const settings = collectSkuAutomationSettings();
    await window.desktopAPI.saveSettings(settings);
    await loadSkuAutomationSettings();
    updateSkuAutomationStatus('SKU automation settings saved locally in the desktop profile.');
}

async function handleSkuAutomationBrowse(button) {
    if (!isDesktopAutomationAvailable()) {
        return;
    }

    const targetId = button.getAttribute('data-target');
    const kind = button.getAttribute('data-kind');
    const target = document.getElementById(targetId);
    if (!target) return;

    if (kind === 'directory') {
        const folderPath = await window.desktopAPI.selectDirectory({ title: 'Select folder' });
        if (folderPath) target.value = folderPath;
        return;
    }

    if (kind === 'save-file') {
        const filePath = await window.desktopAPI.selectSaveFile({
            title: 'Choose SKU CSV output path',
            defaultPath: 'sku.csv',
            filters: [{ name: 'CSV', extensions: ['csv'] }],
        });
        if (filePath) {
            target.value = filePath;
        }
    }
}

function extractDesktopFileMetadata(file) {
    const filePath = file.path || file.webkitRelativePath || '';
    return {
        name: file.name,
        path: filePath,
    };
}

function handleSkuAutomationFiles(files) {
    const incoming = files
        .map(extractDesktopFileMetadata)
        .filter(file => file.path && isSupportedOrderFile(file));

    const seen = new Set(skuAutomationSelectedFiles.map(file => file.path));
    incoming.forEach(file => {
        if (!seen.has(file.path)) {
            skuAutomationSelectedFiles.push(file);
            seen.add(file.path);
        }
    });
    renderSkuAutomationFileList();
    updateSkuAutomationStatus(`${skuAutomationSelectedFiles.length} source file(s) ready for processing.`);
}

async function scanSkuAutomationSourceFolder() {
    if (!isDesktopAutomationAvailable()) {
        return;
    }

    const settings = collectSkuAutomationSettings();
    if (!settings.baseSourceFolder) {
        alert('Set the Base Source Folder first, then click Scan Folder.');
        return;
    }

    updateSkuAutomationStatus(`Scanning ${settings.baseSourceFolder}...`);

    try {
        const result = await window.desktopAPI.scanSourceFiles({ settings });
        skuAutomationSelectedFiles = (result.files || []).map(file => ({
            name: file.name,
            path: file.path,
            type: file.type,
            modifiedAt: file.modifiedAt,
            size: file.size,
        }));
        renderSkuAutomationFileList();

        if (skuAutomationSelectedFiles.length === 0) {
            updateSkuAutomationStatus(`No supported order files found in ${result.baseSourceFolder}. Subfolders are not scanned.`);
            return;
        }

        updateSkuAutomationStatus(`Scanned ${skuAutomationSelectedFiles.length} file(s) from ${result.baseSourceFolder}. Subfolders were ignored.`);
    } catch (error) {
        console.error('Source folder scan failed:', error);
        updateSkuAutomationStatus(`Folder scan failed: ${error.message}`);
    }
}

function clearSkuAutomationFiles() {
    skuAutomationSelectedFiles = [];
    renderSkuAutomationFileList();
    updateSkuAutomationStatus('Scanned file list cleared.');
}

function renderSkuAutomationResults(result) {
    const el = getSkuAutomationElements();
    el.meeshoCount.textContent = result.summary?.meesho || 0;
    el.flipkartCount.textContent = result.summary?.flipkart || 0;
    el.amazonCount.textContent = result.summary?.amazon || 0;
    el.totalCount.textContent = result.summary?.total || 0;

    renderSkuAutomationResultList(el.movedFiles, result.movedFiles, item => `${item.fileName} → ${item.destinationPath}`);
    renderSkuAutomationResultList(
        el.skippedFiles,
        [...(result.skippedFiles || []), ...(result.failures || []).map(item => ({ fileName: item.fileName, reason: item.error }))],
        item => `${item.fileName}: ${item.reason}`
    );
    renderSkuAutomationResultList(el.missingSkus, result.missingSkus || [], item => item);
    setSkuAutomationLog(result.logs || []);
}

async function runSkuAutomationFromUI() {
    if (!isDesktopAutomationAvailable()) {
        updateSkuAutomationStatus('Desktop bridge not available. Open the Windows desktop build to run this workflow.');
        return;
    }

    const el = getSkuAutomationElements();
    const settings = collectSkuAutomationSettings();

    if (skuAutomationSelectedFiles.length === 0) {
        alert('Scan the configured source folder first.');
        return;
    }

    el.runBtn.disabled = true;
    updateSkuAutomationStatus('Running SKU automation. This can take a few seconds while Google Sheets refreshes.');
    setSkuAutomationLog(['Starting run...']);

    try {
        await window.desktopAPI.saveSettings(settings);
        const result = await window.desktopAPI.runSkuAutomation({
            settings,
            manualFilePaths: skuAutomationSelectedFiles.map(file => file.path),
        });
        renderSkuAutomationResults(result);
        updateSkuAutomationStatus('SKU automation finished. Review the logs and result lists below.');
        fillSkuAutomationForm({ ...settings, serviceAccount: skuAutomationSettings?.serviceAccount || {} });
    } catch (error) {
        console.error('SKU automation failed:', error);
        updateSkuAutomationStatus(`Run failed: ${error.message}`);
        setSkuAutomationLog([`Run failed: ${error.message}`]);
    } finally {
        el.runBtn.disabled = false;
    }
}

async function initSkuAutomationTab() {
    const el = getSkuAutomationElements();
    if (!el.runBtn) return;

    if (el.unlockBtn) {
        el.unlockBtn.addEventListener('click', () => {
            if (!skuAutomationSettingsUnlocked) {
                showPasswordModal('skuAutomationSettings');
            }
        });
    }

    if (el.saveSettingsBtn) {
        el.saveSettingsBtn.addEventListener('click', saveSkuAutomationSettings);
    }
    if (el.importSettingsBtn) {
        el.importSettingsBtn.addEventListener('click', async () => {
            if (!isDesktopAutomationAvailable()) return;
            const imported = await window.desktopAPI.importSettings();
            if (imported) {
                await loadSkuAutomationSettings();
                updateSkuAutomationStatus('Configuration imported into the desktop profile.');
            }
        });
    }
    if (el.exportSettingsBtn) {
        el.exportSettingsBtn.addEventListener('click', async () => {
            if (!isDesktopAutomationAvailable()) return;
            const savedPath = await window.desktopAPI.exportSettings();
            if (savedPath) {
                updateSkuAutomationStatus(`Configuration exported to ${savedPath}.`);
            }
        });
    }
    if (el.importServiceAccountBtn) {
        el.importServiceAccountBtn.addEventListener('click', async () => {
            if (!isDesktopAutomationAvailable()) return;
            const status = await window.desktopAPI.importServiceAccount();
            if (status) {
                fillSkuAutomationForm({ ...collectSkuAutomationSettings(), serviceAccount: status });
                updateSkuAutomationStatus('Desktop service account key imported successfully.');
            }
        });
    }

    el.browseButtons.forEach(button => {
        button.addEventListener('click', () => handleSkuAutomationBrowse(button));
    });

    if (el.scanFolderBtn) {
        el.scanFolderBtn.addEventListener('click', scanSkuAutomationSourceFolder);
    }
    if (el.clearFilesBtn) {
        el.clearFilesBtn.addEventListener('click', clearSkuAutomationFiles);
    }
    if (el.runBtn) {
        el.runBtn.addEventListener('click', runSkuAutomationFromUI);
    }

    [el.baseSourceFolder, el.processedFolder, el.sourcePdfFolder, el.folderToClear, el.skuCsvPath].forEach(input => {
        if (!input) return;
        input.addEventListener('input', updateSkuAutomationScanAvailability);
    });

    await loadSkuAutomationSettings();
}

// ------------------------------------------------------------------
// MANUAL MODE: treat all files as the selected platform, with validation
// ------------------------------------------------------------------
async function processCroppingManual(fileDataArray, platform) {
    updateCroppingProgress(10, `Validating labels for ${platform}...`);

    // First validate that all uploaded files actually belong to the selected platform
    const validFiles = [];
    const invalidFiles = [];

    for (const { name, data } of fileDataArray) {
        const detected = await detectCroppingPlatform(data);
        console.log(`[Cropping Manual] ${name} -> detected: ${detected.platform}, expected: ${platform}`);

        if (detected.platform === platform) {
            const pdfjs = await pdfjsLib.getDocument({ data: data.slice(0) }).promise;
            validFiles.push({ name, data, numPages: pdfjs.numPages, sellerId: detected.sellerId });
        } else {
            invalidFiles.push({ name, detectedPlatform: detected.platform });
        }
    }

    // Show error popup for invalid files
    if (invalidFiles.length > 0) {
        const platformName = platform.charAt(0).toUpperCase() + platform.slice(1);
        const fileDetails = invalidFiles.map(f => {
            const detName = f.detectedPlatform === 'unknown' ? 'Unknown' : f.detectedPlatform.charAt(0).toUpperCase() + f.detectedPlatform.slice(1);
            return `• ${f.name} (detected as ${detName})`;
        }).join('\n');

        if (validFiles.length === 0) {
            alert(`❌ Invalid Labels!\n\nNone of the uploaded files are ${platformName} labels.\n\n${fileDetails}\n\nPlease upload valid ${platformName} labels or use the Automatic button.`);
            updateCroppingProgress(100, `❌ No valid ${platformName} labels found.`);
            return;
        } else {
            alert(`⚠️ Some files are not ${platformName} labels and will be skipped:\n\n${fileDetails}`);
        }
    }

    if (validFiles.length === 0) {
        updateCroppingProgress(100, `❌ No valid ${platform} labels to process.`);
        return;
    }

    updateCroppingProgress(20, `Processing ${validFiles.length} ${platform} label(s)...`);

    if (platform === 'meesho') {
        await processMeeshoBucket(validFiles);
    } else if (platform === 'flipkart') {
        await processFlipkartBucket(validFiles);
    } else if (platform === 'amazon') {
        await processAmazonBucket(validFiles);
    }

    updateCroppingProgress(100, '✅ Processing complete!');
}

// ==================================================================
// SELLER ID EXTRACTION HELPERS FOR CROPPING
// ==================================================================

/**
 * Extract Meesho seller ID (return address) from text content items.
 * Looks for "If undelivered, return to: SELLERNAME" pattern.
 */
function extractMeeshoSellerId(textContentItems) {
    const items = textContentItems;
    const fullText = items.map(i => i.str).join(' ');
    
    // Try multiple patterns
    const patterns = [
        /if\s+undelivered,?\s+return\s+to:?\s*([A-Za-z0-9_\-]+)/i,
        /return\s+to:?\s*([A-Za-z0-9_\-]+)/i,
        /return\s+address:?\s*([A-Za-z0-9_\-]+)/i
    ];
    
    for (const pattern of patterns) {
        const match = fullText.match(pattern);
        if (match && match[1]) {
            const sellerId = match[1].trim();
            console.log(`[Meesho ID] Extracted seller ID: "${sellerId}"`);
            return sellerId;
        }
    }
    
    // Positional approach: find "return to" text and read next items
    for (let i = 0; i < items.length; i++) {
        const s = items[i].str.toLowerCase();
        if (s.includes('return to') || s.includes('return address')) {
            // Look at next few items for the seller ID
            for (let j = i + 1; j < Math.min(i + 5, items.length); j++) {
                const candidate = items[j].str.trim();
                if (!candidate) continue;
                // Seller ID pattern: alphanumeric with hyphens/underscores, 3+ chars
                if (/^[A-Za-z][A-Za-z0-9_\-]{2,}$/i.test(candidate)) {
                    console.log(`[Meesho ID] Extracted seller ID (positional): "${candidate}"`);
                    return candidate;
                }
            }
        }
    }
    
    console.log('[Meesho ID] Could not extract seller ID');
    return 'UNKNOWN';
}

// ==================================================================
// SKU EXTRACTION FUNCTIONS
// ==================================================================

/**
 * Extract SKU and Qty from Meesho label text items.
 * Pattern: "SKU" label above the SKU value, "Qty" label above the quantity in a table.
 * Uses positional matching (X/Y coordinates) to find values below headers.
 */
function extractMeeshoSKU(textContentItems) {
    const items = textContentItems;
    const results = [];

    // Helper to extract X,Y from transform
    const getPosition = (item) => {
        if (item.transform && item.transform.length >= 6) {
            return { x: item.transform[4], y: item.transform[5] };
        }
        return { x: 0, y: 0 };
    };

    // Find SKU headers and their positions
    const skuHeaders = [];
    const qtyHeaders = [];

    for (let i = 0; i < items.length; i++) {
        const s = items[i].str.trim();
        if (/^SKU$/i.test(s)) {
            const pos = getPosition(items[i]);
            skuHeaders.push({ idx: i, pos });
            console.log(`[Meesho SKU] Found SKU header at index ${i}, position (${pos.x.toFixed(1)}, ${pos.y.toFixed(1)})`);
        }
        if (/^Qty$/i.test(s) || /^Quantity$/i.test(s)) {
            qtyHeaders.push({ idx: i, pos: getPosition(items[i]) });
        }
    }

    // For each SKU header, find ALL values directly below it (multiple rows)
    for (const skuHeader of skuHeaders) {
        const skuCandidates = []; // Array of { sku, yPos }

        // Find all text items in the same column (similar X) but below (lower Y)
        // In PDF coordinates, Y increases upward, so "below" means lower Y value
        for (let j = 0; j < items.length; j++) {
            if (j === skuHeader.idx) continue;
            const candidate = items[j].str.trim();
            if (!candidate || candidate.length < 3) continue; // Minimum 3 chars for SKU
            
            // Skip if it's another header or common label text
            if (/^(SKU|Size|Qty|Color|Order|Price|Amount|Tax|HSN|Description|Product|Details|Name|Address|Phone|Mobile|City|State|Pin|Pincode|ZIP|Customer|Delivery|Ship|To|From)$/i.test(candidate)) continue;

            const pos = getPosition(items[j]);
            const xDiff = Math.abs(pos.x - skuHeader.pos.x);
            const yDiff = skuHeader.pos.y - pos.y; // positive if below

            // Item is in same column (small X difference) and below (positive Y diff)
            // Reduced Y threshold from 300 to 120 to only capture product table, not address section
            if (xDiff < 50 && yDiff > 0 && yDiff < 120) {
                // SKU pattern: must contain BOTH letters AND numbers (mixed), with optional hyphens/underscores
                if (/^[a-z0-9][a-z0-9_\-]{2,}$/i.test(candidate) && /[a-z]/i.test(candidate) && /[0-9]/.test(candidate)) {
                    skuCandidates.push({ sku: candidate, yPos: pos.y });
                    console.log(`[Meesho SKU] Found SKU candidate: "${candidate}" at Y: ${pos.y.toFixed(1)}`);
                }
            }
        }

        // For each SKU candidate, find its quantity value
        // Quantity should be in the Qty column (different X) but same row (similar Y)
        for (const skuCandidate of skuCandidates) {
            let qtyValue = '1';
            
            for (const qtyHeader of qtyHeaders) {
                let bestQtyCandidate = null;
                let minYDiff = Infinity;

                for (let j = 0; j < items.length; j++) {
                    if (j === qtyHeader.idx) continue;
                    const candidate = items[j].str.trim();
                    if (!candidate || !/^\d+$/.test(candidate)) continue;

                    const pos = getPosition(items[j]);
                    const xDiff = Math.abs(pos.x - qtyHeader.pos.x);
                    const yDiff = Math.abs(pos.y - skuCandidate.yPos); // same row = similar Y

                    // Item is in Qty column (same X as header) and same row as SKU (similar Y)
                    if (xDiff < 50 && yDiff < 10) {
                        if (yDiff < minYDiff) {
                            minYDiff = yDiff;
                            bestQtyCandidate = candidate;
                        }
                    }
                }

                if (bestQtyCandidate) {
                    qtyValue = bestQtyCandidate;
                    break;
                }
            }

            results.push({ sku: skuCandidate.sku, qty: qtyValue });
        }
    }

    // Fallback: sequential search (original logic)
    if (results.length === 0) {
        for (let i = 0; i < items.length; i++) {
            const s = items[i].str.trim();
            if (/^SKU$/i.test(s)) {
                for (let j = i + 1; j < Math.min(i + 10, items.length); j++) {
                    const candidate = items[j].str.trim();
                    if (!candidate) continue;
                    if (/^(Qty|Quantity|HSN|Description|Size|Color|Price)$/i.test(candidate)) break;
                    // SKU must contain BOTH letters AND numbers
                    if (candidate.length >= 2 && /[a-z]/i.test(candidate) && /[0-9]/.test(candidate)) {
                        const qtyMatch = items.slice(i, Math.min(i + 15, items.length))
                            .map(it => it.str.trim())
                            .find(str => /^\d+$/.test(str));
                        results.push({
                            sku: candidate,
                            qty: qtyMatch || '1'
                        });
                        break;
                    }
                }
                break;
            }
        }
    }

    // Last fallback: regex on joined text — SKU must contain both letters and numbers
    if (results.length === 0) {
        const fullText = items.map(i => i.str).join('\n');
        const skuMatch = fullText.match(/SKU\s*\n\s*([a-z0-9_\-]+)/i);
        const qtyMatch = fullText.match(/Qty\s*\n\s*(\d+)/i);
        if (skuMatch && /[a-z]/i.test(skuMatch[1]) && /[0-9]/.test(skuMatch[1])) {
            results.push({
                sku: skuMatch[1].trim(),
                qty: qtyMatch ? qtyMatch[1] : '1'
            });
        }
    }

    console.log(`[Meesho SKU] Extraction complete. Found ${results.length} SKU(s):`, results);
    return results;
}

/**
 * Extract SKU and Qty from Flipkart label text items.
 * Header: "SKU ID | Description", Qty column: "QTY"
 */
function extractFlipkartSKU(textContentItems, pageHeight = 842) {
    const items = textContentItems;
    const results = [];
    const fullText = items.map(i => i.str).join('\n');

    // Define SKU extraction bounding box (user-provided coordinates from top)
    // Convert from top coordinates to PDF bottom coordinates
    const SKU_BOX = {
        left: 191,
        right: 402,
        top: pageHeight - 279,    // y-279 from top
        bottom: pageHeight - 331  // y-331 from top
    };
    
    console.log(`[Flipkart SKU] Page height: ${pageHeight}, SKU box (PDF coords): left=${SKU_BOX.left}, right=${SKU_BOX.right}, bottom=${SKU_BOX.bottom.toFixed(1)}, top=${SKU_BOX.top.toFixed(1)}`);

    // Helper to extract X,Y from transform
    const getPosition = (item) => {
        if (item.transform && item.transform.length >= 6) {
            return { x: item.transform[4], y: item.transform[5] };
        }
        return { x: 0, y: 0 };
    };
    
    // Helper to check if position is within SKU box
    const isInSkuBox = (pos) => {
        return pos.x >= SKU_BOX.left && pos.x <= SKU_BOX.right &&
               pos.y >= SKU_BOX.bottom && pos.y <= SKU_BOX.top;
    };

    // Collect all text items within the SKU bounding box and log them
    const boxItems = [];
    for (let i = 0; i < items.length; i++) {
        const s = items[i].str.trim();
        if (!s) continue;
        const pos = getPosition(items[i]);
        if (!isInSkuBox(pos)) continue;
        boxItems.push({ text: s, x: pos.x, y: pos.y, idx: i });
        console.log(`[Flipkart SKU] Box item: "${s}" at (${pos.x.toFixed(1)}, ${pos.y.toFixed(1)})`);
    }

    // Group items into rows by Y position (items within 8pt are same row)
    const rows = [];
    const usedIndices = new Set();
    for (const item of boxItems) {
        if (usedIndices.has(item.idx)) continue;
        const row = [item];
        usedIndices.add(item.idx);
        for (const other of boxItems) {
            if (usedIndices.has(other.idx)) continue;
            if (Math.abs(other.y - item.y) < 8) {
                row.push(other);
                usedIndices.add(other.idx);
            }
        }
        // Sort items in row by X position (left to right)
        row.sort((a, b) => a.x - b.x);
        rows.push({ items: row, y: row[0].y, text: row.map(r => r.text).join(' ') });
    }

    // Sort rows by Y descending (top rows first in PDF coordinates)
    rows.sort((a, b) => b.y - a.y);
    console.log(`[Flipkart SKU] Found ${rows.length} rows in SKU box:`);
    rows.forEach((r, i) => console.log(`  Row ${i}: "${r.text}" at Y=${r.y.toFixed(1)}`));

    // Find header row (contains "SKU" keyword)
    let headerRowIdx = -1;
    for (let i = 0; i < rows.length; i++) {
        if (/SKU/i.test(rows[i].text)) {
            headerRowIdx = i;
            console.log(`[Flipkart SKU] Header row found at index ${i}: "${rows[i].text}"`);
            break;
        }
    }

    // Process data rows below the header
    if (headerRowIdx >= 0) {
        for (let i = headerRowIdx + 1; i < rows.length; i++) {
            const rowText = rows[i].text;
            // Skip empty or header-like rows
            if (/^(Total|Shipping|Amount|Invoice|Tax|IGST|CGST|SGST)/i.test(rowText)) continue;

            let skuValue = null;
            let qtyValue = '1';

            // Method 1: Row text contains "|" — take text before it
            if (rowText.includes('|')) {
                const beforePipe = rowText.split('|')[0].trim();
                // Remove leading row number like "1 " or "1."
                const cleaned = beforePipe.replace(/^\d+[\s.]+/, '').trim();
                if (cleaned.length >= 2) {
                    skuValue = cleaned;
                }
            }

            // Method 2: Look for "|" in individual items
            if (!skuValue) {
                for (const item of rows[i].items) {
                    if (item.text.includes('|')) {
                        const before = item.text.split('|')[0].trim();
                        const cleaned = before.replace(/^\d+[\s.]+/, '').trim();
                        if (cleaned.length >= 2) {
                            skuValue = cleaned;
                            break;
                        }
                    }
                }
            }

            // Method 3: If no "|" found, take the first alphanumeric token that looks like a SKU
            if (!skuValue) {
                for (const item of rows[i].items) {
                    const t = item.text.replace(/^\d+[\s.]+/, '').trim();
                    if (t.length >= 3 && /^[A-Za-z0-9][A-Za-z0-9_\-]{1,}$/.test(t)) {
                        skuValue = t;
                        break;
                    }
                }
            }

            // Find QTY: look for a standalone number in the row items (rightmost numeric item)
            for (let k = rows[i].items.length - 1; k >= 0; k--) {
                if (/^\d+$/.test(rows[i].items[k].text)) {
                    qtyValue = rows[i].items[k].text;
                    break;
                }
            }

            if (skuValue) {
                results.push({ sku: skuValue, qty: qtyValue });
                console.log(`[Flipkart SKU] Extracted SKU: "${skuValue}", Qty: ${qtyValue}`);
            }
        }
    }

    // Fallback: search all box text for SKU pattern
    if (results.length === 0) {
        const allBoxText = boxItems.map(b => b.text).join(' ');
        console.log(`[Flipkart SKU] Fallback: searching all box text: "${allBoxText}"`);
        
        // Try to find "text | description" pattern
        const pipeMatch = allBoxText.match(/(?:^|\s)([A-Za-z0-9][A-Za-z0-9_\-]+)\s*\|/);
        if (pipeMatch) {
            const sku = pipeMatch[1].trim();
            // Find qty nearby
            const qtyMatch = allBoxText.match(/(\d+)\s*$/);
            results.push({ sku: sku, qty: qtyMatch ? qtyMatch[1] : '1' });
            console.log(`[Flipkart SKU] Fallback found SKU: "${sku}"`);
        }
    }
    
    // Last resort fallback: regex on entire page joined text
    if (results.length === 0) {
        const skuMatch = fullText.match(/SKU\s*ID\s*\|?\s*Description[^\n]*\n[^\n]*?([A-Za-z0-9][A-Za-z0-9_\-]+)\s*\|/i);
        const qtyMatch = fullText.match(/QTY\s*\n\s*(\d+)/i);
        if (skuMatch) {
            results.push({
                sku: skuMatch[1].trim(),
                qty: qtyMatch ? qtyMatch[1] : '1'
            });
        }
    }

    console.log(`[Flipkart SKU] Extraction complete. Found ${results.length} SKU(s):`, results);
    return results;
}

/**
 * Extract SKU and Qty from Amazon invoice page text items.
 * Pattern: "( sku_value )" followed by "HSN:" on next line.
 * Qty is found in the table under "Qty" header.
 */
function extractAmazonSKU(textContentItems) {
    const items = textContentItems;
    const results = [];
    const fullText = items.map(i => i.str).join('\n');

    console.log('[Amazon SKU] Starting extraction...');

    // Helper to extract position
    const getPosition = (item) => {
        if (item.transform && item.transform.length >= 6) {
            return { x: item.transform[4], y: item.transform[5] };
        }
        return { x: 0, y: 0 };
    };

    // Group text items into rows by Y position (within 5pt = same row)
    const rowMap = new Map();
    for (let i = 0; i < items.length; i++) {
        const s = items[i].str.trim();
        if (!s) continue;
        const pos = getPosition(items[i]);
        const yKey = Math.round(pos.y / 5) * 5; // bucket by 5pt
        if (!rowMap.has(yKey)) rowMap.set(yKey, []);
        rowMap.set(yKey, [...rowMap.get(yKey), { text: s, x: pos.x, y: pos.y, idx: i }]);
    }

    // Build rows sorted by Y descending (top first in PDF coords)
    const rows = [];
    for (const [yKey, rowItems] of rowMap.entries()) {
        rowItems.sort((a, b) => a.x - b.x);
        const rowText = rowItems.map(r => r.text).join(' ');
        rows.push({ items: rowItems, y: yKey, text: rowText });
    }
    rows.sort((a, b) => b.y - a.y);

    // Method 1: Find rows containing "( sku )" followed by "HSN" — SKU must have NO spaces
    for (const row of rows) {
        const rowText = row.text;
        // Match all bracket patterns where content has NO spaces
        const bracketMatches = [...rowText.matchAll(/\(\s*(\S+)\s*\)/g)];
        for (const match of bracketMatches) {
            const candidate = match[1].trim();
            // Verify HSN appears in same row or nearby text
            if (/HSN/i.test(rowText) && candidate.length >= 2) {
                const alreadyFound = results.some(r => r.sku === candidate);
                if (!alreadyFound) {
                    results.push({ sku: candidate, qty: '1' });
                    console.log(`[Amazon SKU] Found SKU: "${candidate}" in row: "${rowText.substring(0, 80)}..."`);
                }
            }
        }
    }

    // Method 2: If HSN is on next row, use previous row bracket content as SKU
    for (let i = 0; i < rows.length - 1; i++) {
        const rowText = rows[i].text;
        const nextRowText = rows[i + 1].text;
        if (!/HSN/i.test(nextRowText)) continue;

        const bracketMatches = [...rowText.matchAll(/\(\s*(\S+)\s*\)/g)];
        for (const match of bracketMatches) {
            const candidate = match[1].trim();
            if (candidate.length < 2) continue;
            const alreadyFound = results.some(r => r.sku === candidate);
            if (!alreadyFound) {
                results.push({ sku: candidate, qty: '1' });
                console.log(`[Amazon SKU] Found SKU from adjacent HSN row: "${candidate}"`);
            }
        }
    }

    // Always also harvest SKUs from stream order (handles items split across rows)
    const streamMatches = [...fullText.matchAll(/\(\s*([^\s()]+)\s*\)\s*HSN/gi)];
    for (const m of streamMatches) {
        const candidate = (m[1] || '').trim();
        if (candidate.length < 2) continue;
        if (!results.some(r => r.sku === candidate)) {
            results.push({ sku: candidate, qty: '1' });
            console.log(`[Amazon SKU] Stream-order fallback found SKU: "${candidate}"`);
        }
    }

    // Keep results in invoice (top-to-bottom / stream) order so qty assignment lines up
    results.sort((a, b) => {
        const ia = fullText.indexOf(a.sku);
        const ib = fullText.indexOf(b.sku);
        if (ia === -1 && ib === -1) return 0;
        if (ia === -1) return 1;
        if (ib === -1) return -1;
        return ia - ib;
    });

    // Prefer per-line-item quantities from the invoice table when available
    const lineItemQtys = extractAmazonLineItemQuantities(items);
    let qtyValues = [];
    if (results.length > 0 && lineItemQtys.length === results.length) {
        for (let k = 0; k < results.length; k++) {
            results[k].qty = String(lineItemQtys[k]);
        }
    } else {
        const addQtyValue = (val, y = Number.NEGATIVE_INFINITY) => {
        const normalized = String(val || '').trim();
        if (!/^\d{1,3}$/.test(normalized)) return;
        const numericVal = parseInt(normalized, 10);
        if (numericVal <= 0 || numericVal > 500) return;
        const exists = qtyValues.some(q => q.val === normalized && Math.abs((q.y || 0) - (y || 0)) < 2);
        if (!exists) qtyValues.push({ val: normalized, y });
    };

    // Strategy A: parse invoice table rows under header row containing Description + Qty
    const headerRow = rows.find(r => /Description/i.test(r.text) && /\bQty\b/i.test(r.text));
    if (headerRow) {
        const qtyHeaderItem = headerRow.items.find(it => /^Qty$/i.test(it.text) || /^Quantity$/i.test(it.text));
        if (qtyHeaderItem) {
            const qtyX = qtyHeaderItem.x;
            for (const row of rows) {
                if (row.y >= headerRow.y - 3) continue; // only rows below header
                if (/^(TOTAL|Amount\s+in\s+Words|Tax\s+Amount|For\s+)/i.test(row.text)) break;

                const numericItems = row.items.filter(it => /^\d{1,3}$/.test(it.text));
                if (numericItems.length === 0) continue;

                let best = null;
                for (const numItem of numericItems) {
                    const xDiff = Math.abs(numItem.x - qtyX);
                    if (xDiff <= 45 && (!best || xDiff < best.xDiff)) {
                        best = { value: numItem.text, xDiff };
                    }
                }

                if (best) addQtyValue(best.value, row.y);
            }
        }
    }

    // Strategy B: positional fallback from Qty header token
    const qtyHeaderItem = items.find(i => /^Qty$/i.test((i.str || '').trim()) || /^Quantity$/i.test((i.str || '').trim()));
    if (qtyHeaderItem) {
        const qtyHeaderPos = getPosition(qtyHeaderItem);
        for (let i = 0; i < items.length; i++) {
            const s = (items[i].str || '').trim();
            if (!/^\d{1,3}$/.test(s)) continue;
            const pos = getPosition(items[i]);
            const xDiff = Math.abs(pos.x - qtyHeaderPos.x);
            const yDiff = qtyHeaderPos.y - pos.y;
            if (xDiff < 45 && yDiff > 5 && yDiff < 450) {
                addQtyValue(s, pos.y);
            }
        }
    }

    // Strategy C: text fallback near Qty label
    const qtyAfterHeader = fullText.match(/Qty\s*[\n\r:\-]*\s*(\d{1,3})\b/i);
    if (qtyAfterHeader) {
        addQtyValue(qtyAfterHeader[1]);
    }

    // Strategy D: table-line fallback near HSN value (common Amazon invoice format)
    const qtyNearHsn = fullText.match(/HSN\s*:?\s*\d{4,}[\s\S]{0,80}?\b(\d{1,3})\b[\s\S]{0,30}?₹/i);
    if (qtyNearHsn) {
        addQtyValue(qtyNearHsn[1]);
    }

    qtyValues.sort((a, b) => b.y - a.y);

    // Assign quantities to results (match by order)
    for (let k = 0; k < results.length; k++) {
        if (k < qtyValues.length) {
            results[k].qty = qtyValues[k].val;
        }
    }
    }

    // Fallback: regex on full text — bracket content with NO spaces, followed by HSN
    if (results.length === 0) {
        const allMatches = [...fullText.matchAll(/\(\s*(\S+)\s*\)\s*[\n\s]*HSN/gi)];
        for (const m of allMatches) {
            const candidate = m[1].trim();
            if (candidate.length >= 2) {
                results.push({ sku: candidate, qty: '1' });
                console.log(`[Amazon SKU] Fallback found SKU: "${candidate}"`);
            }
        }
        // Try to get Qty
        const qtyFallback = fullText.match(/Qty\s*\n?\s*(\d{1,3})/i);
        if (qtyFallback && results.length > 0) {
            results[0].qty = qtyFallback[1];
        }
    }

    // If SKU was not extractable but quantity exists, keep quantity for multi-qty detection
    if (results.length === 0 && qtyValues.length > 0) {
        results.push({ sku: '', qty: qtyValues[0].val });
        console.log(`[Amazon SKU] Quantity-only fallback: Qty ${qtyValues[0].val}`);
    }

    console.log(`[Amazon SKU] Extraction complete. Found ${results.length} SKU(s):`, results);
    return results;
}

/**
 * Extract one quantity per invoice line item (top to bottom) from Amazon invoice text items.
 * Uses the Qty header column position, falling back to the "₹amount qty ₹amount" group.
 */
function extractAmazonLineItemQuantities(textContentItems) {
    if (!Array.isArray(textContentItems) || textContentItems.length === 0) {
        return [];
    }

    const items = textContentItems
        .map(item => {
            const text = item && item.str ? String(item.str).trim() : '';
            const transform = item && item.transform ? item.transform : null;
            return {
                text,
                x: transform && transform.length >= 6 ? transform[4] : 0,
                y: transform && transform.length >= 6 ? transform[5] : 0,
            };
        })
        .filter(item => item.text.length > 0);

    if (items.length === 0) return [];

    const sortedByY = [...items].sort((a, b) => b.y - a.y);
    const rows = [];
    for (const item of sortedByY) {
        let row = null;
        for (let i = rows.length - 1; i >= 0; i--) {
            if (Math.abs(rows[i].y - item.y) <= 3) {
                row = rows[i];
                break;
            }
        }
        if (!row) {
            row = { y: item.y, items: [] };
            rows.push(row);
        }
        row.items.push(item);
    }
    rows.sort((a, b) => b.y - a.y);
    for (const row of rows) row.items.sort((a, b) => a.x - b.x);

    const headerRow = rows.find(row =>
        row.items.some(it => /Description/i.test(it.text)) &&
        row.items.some(it => /^Qty$/i.test(it.text))
    );
    if (!headerRow) return [];

    const qtyHeaderItem = headerRow.items.find(it => /^Qty$/i.test(it.text));
    const qtyX = qtyHeaderItem ? qtyHeaderItem.x : null;
    const headerRowIndex = rows.indexOf(headerRow);
    const quantities = [];

    for (let i = headerRowIndex + 1; i < rows.length; i++) {
        const row = rows[i];
        const rowText = row.items.map(it => it.text).join(' ');
        if (/TOTAL/i.test(rowText) || /Amount\s+in\s+Words/i.test(rowText)) break;

        let qty = null;
        if (qtyX !== null) {
            let best = null;
            for (const item of row.items) {
                if (!/^\d{1,3}$/.test(item.text)) continue;
                const xDiff = Math.abs(item.x - qtyX);
                if (xDiff <= 45 && (!best || xDiff < best.xDiff)) {
                    best = { value: item.text, xDiff };
                }
            }
            if (best) qty = best.value;
        }

        if (qty === null) {
            const grouped = rowText.match(/₹\s*[\d,]+(?:\.\d+)?\s+(\d{1,3})\s+₹/);
            if (grouped) qty = grouped[1];
        }

        if (qty !== null) quantities.push(String(qty));
    }

    return quantities;
}

/**
 * Extract order quantity directly from Amazon invoice page text.
 * Returns a numeric quantity or null if not confidently detected.
 */
function extractAmazonInvoiceQuantity(textContentItems) {
    if (!Array.isArray(textContentItems) || textContentItems.length === 0) {
        return null;
    }

    const items = textContentItems
        .map(item => {
            const text = (item && item.str ? String(item.str).trim() : '');
            const transform = item && item.transform ? item.transform : null;
            return {
                text,
                x: transform && transform.length >= 6 ? transform[4] : 0,
                y: transform && transform.length >= 6 ? transform[5] : 0,
            };
        })
        .filter(item => item.text.length > 0);

    const fullText = items.map(item => item.text).join('\n');
    const compactText = fullText.replace(/\s+/g, ' ');
    const candidates = [];

    const addCandidate = (value, weight = 1) => {
        const qty = parseInt(String(value || '').trim(), 10);
        if (!Number.isFinite(qty) || qty < 1 || qty > 99) return;
        candidates.push({ qty, weight });
    };

    const isQtyHeaderText = (text) => {
        const normalized = String(text || '').replace(/[^a-z0-9]/gi, '').toLowerCase();
        return normalized === 'qty' || normalized === 'quantity';
    };

    // Strategy 1: Qty column positional extraction from header token
    const qtyHeaderItem = items.find(item => isQtyHeaderText(item.text));
    if (qtyHeaderItem) {
        for (const item of items) {
            if (!/^\d{1,2}$/.test(item.text)) continue;
            const xDiff = Math.abs(item.x - qtyHeaderItem.x);
            const yDiff = qtyHeaderItem.y - item.y;
            if (xDiff <= 70 && yDiff > 5 && yDiff < 500) {
                addCandidate(item.text, 4);
            }
        }
    }

    // Strategy 2: Table row extraction (Description + Qty header row, then rows below)
    const rowMap = new Map();
    for (const item of items) {
        const yKey = Math.round(item.y / 4) * 4;
        if (!rowMap.has(yKey)) rowMap.set(yKey, []);
        rowMap.get(yKey).push(item);
    }

    const rows = Array.from(rowMap.entries()).map(([yKey, rowItems]) => {
        const sorted = [...rowItems].sort((a, b) => a.x - b.x);
        return {
            y: yKey,
            items: sorted,
            text: sorted.map(i => i.text).join(' ')
        };
    }).sort((a, b) => b.y - a.y);

    const tableHeaderRow = rows.find(r => /description/i.test(r.text) && /(qty|quantity|q\s*ty)/i.test(r.text));
    if (tableHeaderRow) {
        const qtyHeaderInRow = tableHeaderRow.items.find(i => isQtyHeaderText(i.text));
        const qtyX = qtyHeaderInRow ? qtyHeaderInRow.x : null;

        for (const row of rows) {
            if (row.y >= tableHeaderRow.y - 2) continue;
            if (/^(TOTAL|Amount\s+in\s+Words|Tax\s+Amount|For\s+)/i.test(row.text)) break;

            const integerTokens = row.items.filter(i => /^\d{1,2}$/.test(i.text));
            if (integerTokens.length === 0) continue;

            const hasAmountLikeToken = row.items.some(i => /₹|^\d+[\d,]*\.\d+$/.test(i.text));
            if (!hasAmountLikeToken) continue;

            if (qtyX !== null) {
                let best = null;
                for (const token of integerTokens) {
                    const xDiff = Math.abs(token.x - qtyX);
                    if (xDiff <= 70 && (!best || xDiff < best.xDiff)) {
                        best = { qty: token.text, xDiff };
                    }
                }
                if (best) addCandidate(best.qty, 5);
            } else if (integerTokens.length === 1) {
                addCandidate(integerTokens[0].text, 3);
            }
        }
    }

    // Strategy 3: Regex fallback where Qty is between Unit Price and Net Amount values
    const betweenAmountsRegex = /(?:₹|rs\.?|inr)\s*\d[\d,]*(?:\.\d+)?\s+(\d{1,2})\s+(?:₹|rs\.?|inr)\s*\d[\d,]*(?:\.\d+)?/gi;
    for (const match of compactText.matchAll(betweenAmountsRegex)) {
        addCandidate(match[1], 6);
    }

    // Strategy 4: Direct Qty label regex fallback
    const qtyRegex = /\bq\s*ty\b\s*[:\-]?\s*(\d{1,2})\b/gi;
    for (const match of compactText.matchAll(qtyRegex)) {
        addCandidate(match[1], 2);
    }

    if (candidates.length === 0) {
        return null;
    }

    // Choose strongest candidate, preferring higher confidence and then larger qty when tied
    candidates.sort((a, b) => (b.weight - a.weight) || (b.qty - a.qty));
    const detectedQty = candidates[0].qty;
    console.log(`[Amazon Qty] Detected quantity: ${detectedQty}`, candidates);
    return detectedQty;
}

// Format SKU data as overlay string
function formatSKUOverlay(skuData) {
    if (!skuData || skuData.length === 0) return '';
    return skuData.map(s => `SKU: ${s.sku} | Qty: ${s.qty}`).join('\n');
}

function isLikelyStandaloneMeeshoLabelPage(textItems) {
    if (!Array.isArray(textItems) || textItems.length === 0) return false;

    const joinedText = textItems
        .map(item => (item && item.str ? String(item.str).trim() : ''))
        .filter(Boolean)
        .join(' ');
    const upperText = joinedText.toUpperCase();

    const hasReturnTo = /RETURN\s+TO|IF\s+UNDELIVERED/i.test(joinedText);
    const hasPickup = upperText.includes('PICKUP');
    const hasCourier = ['DELHIVERY', 'SHADOWFAX', 'VALMO', 'XPRESS BEES', 'ECOM EXPRESS', 'EKART']
        .some(courier => upperText.includes(courier));
    const hasShippingContext = /SHIP\s*TO|DELIVERY\s+ADDRESS|CUSTOMER\s+ADDRESS|AWB|TRACKING/i.test(joinedText);
    const hasBarcodeLikeContent = hasFlipkartBarcodeLikeContent(textItems);
    const hasInvoiceHeavyMarkers = /\bINVOICE\b|\bHSN\b|AMOUNT\s+IN\s+WORDS|TOTAL\s+AMOUNT|NET\s+AMOUNT/i.test(joinedText);

    if (hasReturnTo && (hasPickup || hasCourier || hasBarcodeLikeContent)) {
        return true;
    }

    if (upperText.includes('MEESHO') && (hasPickup || hasCourier || hasShippingContext || hasBarcodeLikeContent)) {
        return true;
    }

    if (hasBarcodeLikeContent && (hasPickup || hasCourier || hasShippingContext) && !hasInvoiceHeavyMarkers) {
        return true;
    }

    return false;
}

async function addFullPageScaledToThermal(outputPdf, srcPage) {
    const embeddedPage = await outputPdf.embedPage(srcPage);
    const { width: srcW, height: srcH } = srcPage.getSize();
    const outPage = outputPdf.addPage([288, 432]);
    const scale = Math.min(288 / srcW, 432 / srcH);
    const drawW = srcW * scale;
    const drawH = srcH * scale;

    outPage.drawPage(embeddedPage, {
        x: (288 - drawW) / 2,
        y: (432 - drawH) / 2,
        width: drawW,
        height: drawH,
    });

    return outPage;
}

// ==================================================================
// PDF LAYOUT TRANSFORMATION FUNCTIONS
// ==================================================================

/**
 * MEESHO: No layout change. Scale to 4x6, overlay SKU at bottom.
 */
async function processMeeshoBucket(bucket) {
    // Group by sellerId
    const groups = {};
    for (const item of bucket) {
        const key = item.sellerId || 'UNKNOWN';
        if (!groups[key]) groups[key] = [];
        groups[key].push(item);
    }

    for (const [sellerId, items] of Object.entries(groups)) {
        const outputPdf = await PDFLib.PDFDocument.create();
        const helveticaBold = await outputPdf.embedFont(PDFLib.StandardFonts.HelveticaBold);
        let labelNumber = 0;
        let totalPages = 0;

        for (const item of items) {
            const srcPdf = await PDFLib.PDFDocument.load(item.data.slice(0));
            const srcPdfjs = await pdfjsLib.getDocument({ data: item.data.slice(0) }).promise;

            for (let p = 0; p < srcPdf.getPageCount(); p++) {
                const srcPage = srcPdf.getPage(p);
                const { width: srcW, height: srcH } = srcPage.getSize();

                const page = await srcPdfjs.getPage(p + 1);
                const tc = await page.getTextContent();
                const textItems = (tc.items || []).filter(i => i && typeof i.str === 'string' && i.str.trim().length > 0);
                const joinedText = textItems.map(i => i.str).join(' ');

                // Case-sensitive anchor: process only pages containing exact "TAX INVOICE"
                if (!joinedText.includes('TAX INVOICE')) {
                    if (isLikelyStandaloneMeeshoLabelPage(textItems)) {
                        labelNumber++;
                        await addFullPageScaledToThermal(outputPdf, srcPage);
                        totalPages += 1;
                        console.log(`[Meesho] Included label-only page ${p + 1} of ${item.name} without invoice crop/rotation`);
                        continue;
                    }

                    console.log(`[Meesho] Skipping page ${p + 1} of ${item.name} - TAX INVOICE not found and page does not look like a standalone label`);
                    continue;
                }

                // Find TAX INVOICE y-range in PDF coordinates
                let taxTop = null;
                let taxBottom = null;

                // Direct item match first
                for (const itemText of textItems) {
                    const raw = String(itemText.str || '');
                    if (raw.includes('TAX INVOICE')) {
                        const y = itemText.transform ? itemText.transform[5] : 0;
                        const h = itemText.height || (itemText.transform ? Math.abs(itemText.transform[3]) : 10) || 10;
                        taxBottom = y;
                        taxTop = y + h;
                        break;
                    }
                }

                // Row fallback if TAX and INVOICE are separate tokens
                if (taxTop === null || taxBottom === null) {
                    const rows = [];
                    const rowTolerance = 2.5;
                    for (const t of textItems) {
                        const y = t.transform ? t.transform[5] : 0;
                        let row = rows.find(r => Math.abs(r.y - y) <= rowTolerance);
                        if (!row) {
                            row = { y, items: [] };
                            rows.push(row);
                        }
                        row.items.push(t);
                    }

                    for (const row of rows) {
                        row.items.sort((a, b) => {
                            const ax = a.transform ? a.transform[4] : 0;
                            const bx = b.transform ? b.transform[4] : 0;
                            return ax - bx;
                        });
                        const rowText = row.items.map(i => i.str).join(' ');
                        if (rowText.includes('TAX INVOICE')) {
                            let rowTop = -Infinity;
                            let rowBottom = Infinity;
                            for (const rt of row.items) {
                                const y = rt.transform ? rt.transform[5] : 0;
                                const h = rt.height || (rt.transform ? Math.abs(rt.transform[3]) : 10) || 10;
                                rowTop = Math.max(rowTop, y + h);
                                rowBottom = Math.min(rowBottom, y);
                            }
                            if (Number.isFinite(rowTop) && Number.isFinite(rowBottom)) {
                                taxTop = rowTop;
                                taxBottom = rowBottom;
                                break;
                            }
                        }
                    }
                }

                if (taxTop === null || taxBottom === null) {
                    console.log(`[Meesho] Skipping page ${p + 1} of ${item.name} - TAX INVOICE anchor position not resolved`);
                    continue;
                }

                // Determine invoice bottom by removing trailing white space to page bottom
                let minContentBottom = srcH;
                for (const t of textItems) {
                    const y = t.transform ? t.transform[5] : 0;
                    if (y < minContentBottom) minContentBottom = y;
                }

                // Crop bounds with small safety margins
                const margin = 6;
                const labelLeft = 0;
                const labelRight = srcW;
                const labelTop = srcH;
                const labelBottom = Math.max(0, Math.min(srcH - 1, taxBottom - margin));

                const invoiceLeft = 0;
                const invoiceRight = srcW;
                const invoiceTop = Math.min(srcH, Math.max(1, taxTop + margin));
                const invoiceBottom = Math.max(0, Math.min(invoiceTop - 1, minContentBottom - margin));

                const labelHeight = labelTop - labelBottom;
                const invoiceHeight = invoiceTop - invoiceBottom;

                if (labelHeight < 20 || invoiceHeight < 20) {
                    console.log(`[Meesho] Skipping page ${p + 1} of ${item.name} - invalid crop heights (label=${labelHeight.toFixed(1)}, invoice=${invoiceHeight.toFixed(1)})`);
                    continue;
                }

                labelNumber++;
                const numText = `#${labelNumber}`;
                const numFontSize = 14;

                const embeddedLabel = await outputPdf.embedPage(srcPage, {
                    left: labelLeft,
                    bottom: labelBottom,
                    right: labelRight,
                    top: labelTop,
                });

                const embeddedInvoice = await outputPdf.embedPage(srcPage, {
                    left: invoiceLeft,
                    bottom: invoiceBottom,
                    right: invoiceRight,
                    top: invoiceTop,
                });

                // PAGE 1: LABEL (rotated 90°, full page fit)
                const labelPage = outputPdf.addPage([288, 432]);
                const labelWidth = labelRight - labelLeft;
                const labelScaleW = 288 / labelHeight;
                const labelScaleH = 432 / labelWidth;
                const labelScale = Math.min(labelScaleW, labelScaleH);
                const rotatedLabelVisualW = labelHeight * labelScale;
                const rotatedLabelVisualH = labelWidth * labelScale;
                const labelX = (288 - rotatedLabelVisualW) / 2 + rotatedLabelVisualW;
                const labelY = (432 - rotatedLabelVisualH) / 2;

                labelPage.drawPage(embeddedLabel, {
                    x: labelX,
                    y: labelY,
                    width: labelWidth * labelScale,
                    height: labelHeight * labelScale,
                    rotate: PDFLib.degrees(90),
                });

                const labelNumWidth = helveticaBold.widthOfTextAtSize(numText, numFontSize);
                const labelNumX = 288 - labelNumWidth - 5;
                const labelNumY = 432 - numFontSize - 3;
                const numPadX = 3;
                const numPadY = 2;
                labelPage.drawRectangle({
                    x: Math.max(0, labelNumX - numPadX),
                    y: Math.max(0, labelNumY - numPadY),
                    width: Math.min(288, labelNumWidth + numPadX * 2),
                    height: Math.min(432, numFontSize + numPadY * 2),
                    color: PDFLib.rgb(1, 1, 1),
                });
                labelPage.drawText(numText, {
                    x: labelNumX,
                    y: labelNumY,
                    size: numFontSize,
                    font: helveticaBold,
                    color: PDFLib.rgb(0, 0, 0),
                });

                // PAGE 2: INVOICE (rotated 90°, full page fit)
                const invoicePage = outputPdf.addPage([288, 432]);
                const invoiceWidth = invoiceRight - invoiceLeft;
                const invScaleW = 288 / invoiceHeight;
                const invScaleH = 432 / invoiceWidth;
                const invScale = Math.min(invScaleW, invScaleH);
                const rotatedInvVisualW = invoiceHeight * invScale;
                const rotatedInvVisualH = invoiceWidth * invScale;
                const invX = (288 - rotatedInvVisualW) / 2 + rotatedInvVisualW;
                const invY = (432 - rotatedInvVisualH) / 2;

                invoicePage.drawPage(embeddedInvoice, {
                    x: invX,
                    y: invY,
                    width: invoiceWidth * invScale,
                    height: invoiceHeight * invScale,
                    rotate: PDFLib.degrees(90),
                });

                const invNumWidth = helveticaBold.widthOfTextAtSize(numText, numFontSize);
                const invNumX = 288 - invNumWidth - 5;
                const invNumY = 432 - numFontSize - 3;
                invoicePage.drawRectangle({
                    x: Math.max(0, invNumX - numPadX),
                    y: Math.max(0, invNumY - numPadY),
                    width: Math.min(288, invNumWidth + numPadX * 2),
                    height: Math.min(432, numFontSize + numPadY * 2),
                    color: PDFLib.rgb(1, 1, 1),
                });
                invoicePage.drawText(numText, {
                    x: invNumX,
                    y: invNumY,
                    size: numFontSize,
                    font: helveticaBold,
                    color: PDFLib.rgb(0, 0, 0),
                });

                totalPages += 2;
            }
        }

        if (labelNumber === 0 || outputPdf.getPageCount() === 0) {
            console.log(`[Meesho] No valid output pages generated for seller ${sellerId}`);
            continue;
        }

        const pdfBytes = await outputPdf.save();
        const blob = new Blob([pdfBytes], { type: 'application/pdf' });
        const filename = `Meesho_${sellerId}_${labelNumber}.pdf`;
        croppingResults.push({ filename, platform: 'meesho', blob, pageCount: labelNumber, sellerId });
    }
}

/**
 * FLIPKART: Separate label and invoice into different pages.
 * Label page (top portion above dashed line) is tightly cropped without white spaces.
 * Invoice page (bottom portion below dashed line) is scaled to fit.
 */
async function processFlipkartBucket(bucket) {
    const groups = {};
    for (const item of bucket) {
        const key = item.sellerId || 'UNKNOWN';
        if (!groups[key]) groups[key] = [];
        groups[key].push(item);
    }

    for (const [sellerId, items] of Object.entries(groups)) {
        const outputPdf = await PDFLib.PDFDocument.create();
        const helveticaBold = await outputPdf.embedFont(PDFLib.StandardFonts.HelveticaBold);
        let labelNumber = 0; // Sequential number for pairing label + invoice
        let totalPages = 0;

        for (const item of items) {
            const srcPdf = await PDFLib.PDFDocument.load(item.data.slice(0));
            const srcPdfjs = await pdfjsLib.getDocument({ data: item.data.slice(0) }).promise;

            for (let p = 0; p < srcPdf.getPageCount(); p++) {
                // Get page dimensions first
                const srcPage = srcPdf.getPage(p);
                const { width: srcW, height: srcH } = srcPage.getSize();
                
                // Extract text and SKU (with page height for coordinate conversion)
                const page = await srcPdfjs.getPage(p + 1);
                const tc = await page.getTextContent();
                const skuData = extractFlipkartSKU(tc.items, srcH);

                // Process only pages that look like actual label pages (must contain barcode-like content)
                const hasBarcodeLikeContent = hasFlipkartBarcodeLikeContent(tc.items);
                if (!hasBarcodeLikeContent) {
                    console.log(`[Flipkart] Skipping page ${p + 1} of ${item.name} - no barcode-like content`);
                    continue;
                }

                // Increment label number for this pair
                labelNumber++;

                // ============================================================
                // EXACT CROP COORDINATES
                // Label: x-187 to x-406, y-25 to y-383
                // Invoice: x-29 to x-566, y-382 to y-800
                // ============================================================
                
                const labelLeft = 187;
                const labelRight = 406;
                const labelBottom = srcH - 383;
                const labelTop = srcH - 25;
                
                const invoiceLeft = 29;
                const invoiceRight = 566;
                const invoiceBottom = srcH - 800;
                const invoiceTop = srcH - 382;
                
                const labelWidth = labelRight - labelLeft;   // 219 points
                const labelHeight = labelTop - labelBottom;   // 358 points
                const invoiceWidth = invoiceRight - invoiceLeft; // 537 points
                const invoiceHeight = invoiceTop - invoiceBottom; // 418 points

                // Embed cropped regions
                const embeddedLabel = await outputPdf.embedPage(srcPage, {
                    left: labelLeft, bottom: labelBottom, right: labelRight, top: labelTop,
                });
                const embeddedInvoice = await outputPdf.embedPage(srcPage, {
                    left: invoiceLeft, bottom: invoiceBottom, right: invoiceRight, top: invoiceTop,
                });

                // ============================================================
                // PAGE 1: LABEL (not rotated)
                // ============================================================
                const labelPage = outputPdf.addPage([288, 432]);

                const labelScaleW = 288 / labelWidth;
                const labelScaleH = 432 / labelHeight;
                const labelScale = Math.min(labelScaleW, labelScaleH);

                const labelDrawW = labelWidth * labelScale;
                const labelDrawH = labelHeight * labelScale;

                // Position: centered, using full page area
                const labelX = (288 - labelDrawW) / 2;
                const labelY = (432 - labelDrawH) / 2;

                labelPage.drawPage(embeddedLabel, {
                    x: labelX,
                    y: labelY,
                    width: labelDrawW,
                    height: labelDrawH,
                });

                // Draw number at top-right of label page
                const numText = `#${labelNumber}`;
                const numFontSize = 14;
                const numTextWidth = helveticaBold.widthOfTextAtSize(numText, numFontSize);
                labelPage.drawText(numText, {
                    x: 288 - numTextWidth - 5,
                    y: 432 - numFontSize - 3,
                    size: numFontSize,
                    font: helveticaBold,
                    color: PDFLib.rgb(0, 0, 0),
                });

                // ============================================================
                // PAGE 2: INVOICE (rotated 90°)
                // ============================================================
                const invoicePage = outputPdf.addPage([288, 432]);

                // After 90° rotation: visual width = invoiceHeight, visual height = invoiceWidth
                const invScaleW = 288 / invoiceHeight;
                const invScaleH = 432 / invoiceWidth;
                const invScale = Math.min(invScaleW, invScaleH);

                const rotatedInvVisualW = invoiceHeight * invScale;
                const rotatedInvVisualH = invoiceWidth * invScale;

                const invX = (288 - rotatedInvVisualW) / 2 + rotatedInvVisualW;
                const invY = (432 - rotatedInvVisualH) / 2;

                invoicePage.drawPage(embeddedInvoice, {
                    x: invX,
                    y: invY,
                    width: invoiceWidth * invScale,
                    height: invoiceHeight * invScale,
                    rotate: PDFLib.degrees(90),
                });

                // Draw same number at top-right of invoice page
                const invNumTextWidth = helveticaBold.widthOfTextAtSize(numText, numFontSize);
                invoicePage.drawText(numText, {
                    x: 288 - invNumTextWidth - 5,
                    y: 432 - numFontSize - 3,
                    size: numFontSize,
                    font: helveticaBold,
                    color: PDFLib.rgb(0, 0, 0),
                });

                totalPages += 2; // Label page + Invoice page
            }
        }

        const pdfBytes = await outputPdf.save();
        const blob = new Blob([pdfBytes], { type: 'application/pdf' });
        const filename = `Flipkart_${sellerId}_${labelNumber}.pdf`;
        croppingResults.push({ filename, platform: 'flipkart', blob, pageCount: labelNumber, sellerId });
    }
}

function hasFlipkartBarcodeLikeContent(textItems) {
    if (!textItems || !textItems.length) return false;

    const normalizedItems = textItems
        .map(item => (item && item.str ? String(item.str).trim() : ''))
        .filter(Boolean);

    if (normalizedItems.length === 0) return false;

    const joined = normalizedItems.join(' ').toUpperCase();
    if (joined.includes('BARCODE')) return true;

    // Common barcode text signatures found in PDF extracted text
    const starWrappedPattern = /\*[A-Z0-9\-]{6,}\*/;
    const compactCodePattern = /^[A-Z0-9\-]{10,}$/;
    const longNumericPattern = /^\d{10,}$/;

    for (const token of normalizedItems) {
        const compact = token.replace(/\s+/g, '');
        if (starWrappedPattern.test(compact)) return true;
        if (compactCodePattern.test(compact) && /\d/.test(compact)) return true;
        if (longNumericPattern.test(compact)) return true;
    }

    return false;
}

/**
 * Scan PDF page canvas for 1D barcode using ZXing.
 * Returns barcode text if found, null otherwise.
 */
/**
 * Extract a region from canvas
 */
function extractCanvasRegion(sourceCanvas, x, y, width, height) {
    const region = document.createElement('canvas');
    region.width = width;
    region.height = height;
    const ctx = region.getContext('2d');
    ctx.drawImage(sourceCanvas, x, y, width, height, 0, 0, width, height);
    return region;
}

/**
 * Enhance image contrast for better OCR
 */
function enhanceImageForBarcode(canvas) {
    const enhanced = document.createElement('canvas');
    enhanced.width = canvas.width;
    enhanced.height = canvas.height;
    const ctx = enhanced.getContext('2d');
    
    // Draw original
    ctx.drawImage(canvas, 0, 0);
    
    // Get image data and enhance contrast
    const imageData = ctx.getImageData(0, 0, enhanced.width, enhanced.height);
    const data = imageData.data;
    
    // Apply contrast enhancement
    const contrast = 1.5;
    const factor = (259 * (contrast + 255)) / (255 * (259 - contrast));
    
    for (let i = 0; i < data.length; i += 4) {
        data[i] = factor * (data[i] - 128) + 128;     // Red
        data[i + 1] = factor * (data[i + 1] - 128) + 128; // Green
        data[i + 2] = factor * (data[i + 2] - 128) + 128; // Blue
        // Alpha stays the same
    }
    
    ctx.putImageData(imageData, 0, 0);
    return enhanced;
}

const AMAZON_OCR_LANG_PATH = 'https://cdn.jsdelivr.net/npm/@tesseract.js-data/eng/4.0.0';
const AMAZON_OCR_TIMEOUT_MS = 45000;
let amazonOcrWorkerPromise = null;
let amazonOcrDisabledForRun = false;

async function getAmazonOcrWorker() {
    if (!amazonOcrWorkerPromise) {
        amazonOcrWorkerPromise = (async () => {
            const worker = await Tesseract.createWorker({ langPath: AMAZON_OCR_LANG_PATH });
            await worker.loadLanguage('eng');
            await worker.initialize('eng');
            return worker;
        })();
    }
    try {
        return await amazonOcrWorkerPromise;
    } catch (error) {
        amazonOcrWorkerPromise = null;
        throw error;
    }
}

function withAmazonOcrTimeout(promise, ms) {
    let timer;
    const timeout = new Promise((resolve, reject) => {
        timer = setTimeout(() => reject(new Error('OCR timed out after ' + ms + 'ms')), ms);
    });
    return Promise.race([promise, timeout]).finally(() => clearTimeout(timer));
}

/**
 * OCR scan of PDF page to extract AWB text (for image-based PDFs)
 */
async function ocrScanForAWB(pdfjsPage) {
    if (amazonOcrDisabledForRun) {
        console.log('[OCR Scanner] OCR disabled for this run after a previous timeout');
        return null;
    }
    try {
        console.log('[OCR Scanner] Starting OCR for AWB extraction...');
        
        // Render page at high resolution for better OCR
        const viewport = pdfjsPage.getViewport({ scale: 2.5 });
        const canvas = document.createElement('canvas');
        const context = canvas.getContext('2d');
        canvas.width = viewport.width;
        canvas.height = viewport.height;

        await pdfjsPage.render({
            canvasContext: context,
            viewport: viewport
        }).promise;

        console.log(`[OCR Scanner] Rendered canvas: ${canvas.width}x${canvas.height}`);

        // Apply preprocessing for better OCR
        const enhancedCanvas = enhanceImageForBarcode(canvas);
        
        // Perform OCR on top 25% of page (where AWB typically is)
        const topRegion = extractCanvasRegion(enhancedCanvas, 0, 0, enhancedCanvas.width, enhancedCanvas.height / 4);
        
        const worker = await withAmazonOcrTimeout(getAmazonOcrWorker(), AMAZON_OCR_TIMEOUT_MS);
        const { data: { text } } = await withAmazonOcrTimeout(
            worker.recognize(topRegion.toDataURL('image/png')),
            AMAZON_OCR_TIMEOUT_MS
        );

        console.log('[OCR Scanner] OCR complete, searching for AWB...');
        console.log('[OCR Scanner] Extracted text:', text.substring(0, 200));

        // Search for AWB pattern in OCR text
        const awbMatch = text.match(/AWB\s*[:\s]*([0-9]{6,})/i);
        if (awbMatch) {
            console.log(`[OCR Scanner] Found AWB: ${awbMatch[1]}`);
            return awbMatch[1];
        }

        // Try alternate patterns
        const altMatch = text.match(/\b([0-9]{10,15})\b/);
        if (altMatch) {
            console.log(`[OCR Scanner] Found potential AWB number: ${altMatch[1]}`);
            return altMatch[1];
        }

        console.log('[OCR Scanner] No AWB found in OCR text');
    } catch (error) {
        console.log('[OCR Scanner] OCR failed:', error.message);
        if (error && error.message && error.message.includes('timed out')) {
            amazonOcrDisabledForRun = true;
            (amazonOcrWorkerPromise || Promise.resolve(null))
                .then(w => w && w.terminate())
                .catch(() => {});
            amazonOcrWorkerPromise = null;
        }
    }
    
    return null;
}

/**
 * Extract AWB number from Amazon label page using OCR.
 */
async function extractAmazonAWB(pdfjsPage) {
    if (!pdfjsPage) {
        console.log('[Amazon AWB] No page provided');
        return null;
    }
    
    console.log('[Amazon AWB] Starting OCR scan for AWB...');
    const ocrAWB = await ocrScanForAWB(pdfjsPage);
    
    if (ocrAWB) {
        console.log(`[Amazon AWB] Found AWB from OCR: ${ocrAWB}`);
        return ocrAWB;
    }
    
    console.log('[Amazon AWB] No AWB found');
    return null;
}

/**
 * Parse Amazon invoice page markers (invoice title + page X of Y).
 */
function parseAmazonInvoicePageInfo(text) {
    const source = typeof text === 'string' ? text : '';
    const isInvoice = /tax\s+invoice\s*\/\s*bill\s+of\s+supply\s*\/\s*cash\s+memo/i.test(source)
        || /tax\s+invoice/i.test(source);
    const pageMatch = source.match(/Page\s+(\d+)\s+of\s+(\d+)/i);
    return {
        isInvoice,
        page: pageMatch ? parseInt(pageMatch[1], 10) : null,
        total: pageMatch ? parseInt(pageMatch[2], 10) : null,
    };
}

/**
 * Group Amazon pages into orders: each non-invoice page is a label, following invoice pages
 * belong to that order until the next non-invoice page. Falls back to pairs when no invoices.
 */
function groupAmazonOrderPages(pageInfos) {
    const infos = Array.isArray(pageInfos) ? pageInfos : [];
    const hasAnyInvoice = infos.some(info => info && info.isInvoice);
    const groups = [];

    if (!hasAnyInvoice) {
        for (let i = 0; i < infos.length; i += 2) {
            groups.push({
                labelPageIdx: i,
                invoicePageIdxs: (i + 1 < infos.length) ? [i + 1] : [],
            });
        }
        return groups;
    }

    let current = null;
    for (let i = 0; i < infos.length; i++) {
        const info = infos[i];
        if (info && info.isInvoice) {
            if (!current) {
                current = { labelPageIdx: null, invoicePageIdxs: [] };
                groups.push(current);
            }
            current.invoicePageIdxs.push(i);
        } else {
            current = { labelPageIdx: i, invoicePageIdxs: [] };
            groups.push(current);
        }
    }

    return groups;
}

/**
 * Build the reserved bottom info text for an Amazon label page.
 */
function buildAmazonLabelInfoText(skuData, invoiceDetectedQty, awbNumber) {
    const data = Array.isArray(skuData) ? skuData : [];
    const hasMultiSku = data.length >= 2;
    const hasMultiQty =
        data.some(s => parseInt(s && s.qty, 10) > 1) ||
        (Number.isFinite(invoiceDetectedQty) && invoiceDetectedQty > 1);
    const isMultiQtyOrder = hasMultiSku || hasMultiQty;

    const uniqueSkus = Array.from(new Set(data.map(s => s && s.sku).filter(Boolean)));
    const skuText = isMultiQtyOrder
        ? 'Multi Quantity Order'
        : (uniqueSkus.length > 0 ? `SKU: ${uniqueSkus.join(', ')}` : '');
    const awbText = awbNumber ? `AWB: ${awbNumber}` : '';
    return [skuText, awbText].filter(Boolean).join(' | ');
}

/**
 * AMAZON: Portrait 4x6 layout with label (top) and invoice (bottom), both rotated 90°.
 * SKU/AWB overlaid on invoice area.
 */
async function processAmazonBucket(bucket) {
    amazonOcrDisabledForRun = false;
    const outputPdf = await PDFLib.PDFDocument.create();
    const helveticaBold = await outputPdf.embedFont(PDFLib.StandardFonts.HelveticaBold);
    let labelCount = 0;

    for (const item of bucket) {
        const srcPdf = await PDFLib.PDFDocument.load(item.data.slice(0));
        const srcPdfjs = await pdfjsLib.getDocument({ data: item.data.slice(0) }).promise;
        const numPages = srcPdf.getPageCount();

        // Read text for every page first (one getTextContent call per page)
        const pageTextItems = [];
        const pageInfos = [];
        for (let p = 0; p < numPages; p++) {
            const page = await srcPdfjs.getPage(p + 1);
            const tc = await page.getTextContent();
            const items = tc.items || [];
            pageTextItems.push(items);
            pageInfos.push(parseAmazonInvoicePageInfo(items.map(i => (i && i.str) || '').join('\n')));
        }

        const groups = groupAmazonOrderPages(pageInfos);

        for (const group of groups) {
            const hasLabelPage = group.labelPageIdx !== null && group.labelPageIdx !== undefined;
            const hasInvoicePage = group.invoicePageIdxs.length > 0;
            if (!hasLabelPage && !hasInvoicePage) continue;

            let skuData = [];
            let invoiceDetectedQty = null;
            let awbNumber = null;

            // OCR the AWB only on the label page
            if (hasLabelPage) {
                const labelPage = await srcPdfjs.getPage(group.labelPageIdx + 1);
                awbNumber = await extractAmazonAWB(labelPage);
            }

            // Extract and merge SKU/qty from every invoice page of this order
            for (const invIdx of group.invoicePageIdxs) {
                const invItems = pageTextItems[invIdx] || [];
                const invSkus = extractAmazonSKU(invItems);
                for (const entry of invSkus) {
                    if (!entry) continue;
                    const existing = entry.sku ? skuData.find(s => s.sku === entry.sku) : null;
                    if (existing) {
                        const currentQty = parseInt(existing.qty, 10) || 0;
                        const addQty = parseInt(entry.qty, 10) || 0;
                        existing.qty = String(currentQty + addQty);
                    } else {
                        skuData.push({ sku: entry.sku, qty: entry.qty });
                    }
                }

                const detectedQty = extractAmazonInvoiceQuantity(invItems);
                if (Number.isFinite(detectedQty)) {
                    invoiceDetectedQty = invoiceDetectedQty === null
                        ? detectedQty
                        : Math.max(invoiceDetectedQty, detectedQty);
                }
            }

            // Ensure quantity is available even if SKU extraction is partial/empty
            if (invoiceDetectedQty && skuData.length === 0) {
                skuData = [{ sku: '', qty: String(invoiceDetectedQty) }];
            } else if (invoiceDetectedQty && skuData.length === 1) {
                const firstQty = parseInt(skuData[0].qty, 10);
                if (!Number.isFinite(firstQty) || firstQty < invoiceDetectedQty) {
                    skuData[0].qty = String(invoiceDetectedQty);
                }
            }

            labelCount++;
            const numText = `#${labelCount}`;
            const numFontSize = 14;

            // ============================================================
            // LABEL OUTPUT PAGE: no crop, scaled to fit with reserved bottom info area
            // ============================================================
            if (hasLabelPage) {
                const labelSrcPage = srcPdf.getPage(group.labelPageIdx);
                const { width: labelW, height: labelH } = labelSrcPage.getSize();
                const embeddedLabel = await outputPdf.embedPage(labelSrcPage);

                const labelOutPage = outputPdf.addPage([288, 432]);
                const infoSpace = 28; // reserved bottom space for SKU + AWB text
                const labelAvailH = 432 - infoSpace;
                const labelScale = Math.min(288 / labelW, labelAvailH / labelH);
                const labelDrawW = labelW * labelScale;
                const labelDrawH = labelH * labelScale;

                labelOutPage.drawPage(embeddedLabel, {
                    x: (288 - labelDrawW) / 2,
                    y: infoSpace + (labelAvailH - labelDrawH) / 2,
                    width: labelDrawW,
                    height: labelDrawH,
                });

                // Number overlay on label page
                const labelNumWidth = helveticaBold.widthOfTextAtSize(numText, numFontSize);
                labelOutPage.drawText(numText, {
                    x: 288 - labelNumWidth - 5,
                    y: 432 - numFontSize - 3,
                    size: numFontSize,
                    font: helveticaBold,
                    color: PDFLib.rgb(0, 0, 0),
                });

                // Reserved bottom text: SKU/AWB or Multi Quantity Order marker (no overlay)
                const infoText = buildAmazonLabelInfoText(skuData, invoiceDetectedQty, awbNumber);

                if (infoText) {
                    labelOutPage.drawText(infoText, {
                        x: 6,
                        y: 8,
                        size: 10,
                        font: helveticaBold,
                        color: PDFLib.rgb(0, 0, 0),
                    });
                }
            }

            // ============================================================
            // INVOICE OUTPUT PAGES: no crop, full-page fit, same number overlay
            // ============================================================
            for (const invIdx of group.invoicePageIdxs) {
                const invoiceSrcPage = srcPdf.getPage(invIdx);
                const { width: invW, height: invH } = invoiceSrcPage.getSize();
                const embeddedInvoice = await outputPdf.embedPage(invoiceSrcPage);
                const invoiceOutPage = outputPdf.addPage([288, 432]);
                const invScale = Math.min(288 / invW, 432 / invH);
                const invDrawW = invW * invScale;
                const invDrawH = invH * invScale;

                invoiceOutPage.drawPage(embeddedInvoice, {
                    x: (288 - invDrawW) / 2,
                    y: (432 - invDrawH) / 2,
                    width: invDrawW,
                    height: invDrawH,
                });

                const invNumWidth = helveticaBold.widthOfTextAtSize(numText, numFontSize);
                invoiceOutPage.drawText(numText, {
                    x: 288 - invNumWidth - 5,
                    y: 432 - numFontSize - 3,
                    size: numFontSize,
                    font: helveticaBold,
                    color: PDFLib.rgb(0, 0, 0),
                });
            }
        }
    }

    const pdfBytes = await outputPdf.save();
    const blob = new Blob([pdfBytes], { type: 'application/pdf' });
    const filename = `Amazon_${labelCount}_labels.pdf`;
    croppingResults.push({ filename, platform: 'amazon', blob, pageCount: labelCount, sellerId: 'Amazon' });
}

// ==================================================================
// DISPLAY RESULTS
// ==================================================================
function displayCroppingResults() {
    const el = getCroppingElements();

    let totalProcessedPages = 0;
    const platforms = new Set();
    el.outputList.innerHTML = '';

    for (const result of croppingResults) {
        totalProcessedPages += result.pageCount;
        platforms.add(result.platform);

        const card = document.createElement('div');
        card.className = `cropping-output-card platform-${result.platform}`;
        card.innerHTML = `
            <div class="output-info">
                <span class="output-filename">📄 ${result.filename}</span>
                <span class="output-details">${result.platform.charAt(0).toUpperCase() + result.platform.slice(1)} • ${result.pageCount} label(s) • Seller: ${result.sellerId}</span>
            </div>
            <button class="btn-download-single" data-idx="${croppingResults.indexOf(result)}">⬇️ Download</button>
        `;
        el.outputList.appendChild(card);
    }

    // Bind individual download buttons
    el.outputList.querySelectorAll('.btn-download-single').forEach(btn => {
        btn.addEventListener('click', (e) => {
            const idx = parseInt(e.target.dataset.idx);
            downloadSingleCropped(idx);
        });
    });

    el.totalProcessed.textContent = totalProcessedPages;
    el.platformCount.textContent = platforms.size;
    el.resultsSection.style.display = 'block';
}

// ==================================================================
// DOWNLOAD FUNCTIONS
// ==================================================================
function downloadSingleCropped(index) {
    const result = croppingResults[index];
    if (!result) return;
    const url = URL.createObjectURL(result.blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = result.filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 5000);
}

async function downloadAllCropped() {
    if (croppingResults.length === 0) {
        alert('No processed PDFs to download.');
        return;
    }

    for (let i = 0; i < croppingResults.length; i++) {
        downloadSingleCropped(i);
        // Small delay between downloads to avoid browser blocking
        if (i < croppingResults.length - 1) {
            await new Promise(resolve => setTimeout(resolve, 500));
        }
    }
}

// Cropping tab initialization runs through startApplicationOnce() after device verification.

// ==================================================================
// RETURN EXTRACTOR FUNCTIONS
// ==================================================================

function isCsvLikeFile(file) {
    const fileName = file?.name || file?.path || '';
    const fileType = String(file?.type || '').toLowerCase();
    return matchesFileExtension(fileName, /\.csv$/i)
        || fileType === 'text/csv'
        || fileType === 'application/vnd.ms-excel'
        || fileType === '';
}

function handleReturnExtractorFileSelect(e) {
    const files = Array.from(e.target.files);
    if (files.length > 0) {
        handleReturnExtractorFiles(files);
    }
}

function handleReturnExtractorFiles(files) {
    const existingFileNames = new Set(returnExtractorUploadedFiles.map(f => f.name));
    const newFiles = files.filter(f => !existingFileNames.has(f.name));
    returnExtractorUploadedFiles = [...returnExtractorUploadedFiles, ...newFiles];

    if (returnExtractorUploadedFiles.length > 0) {
        returnExtractorProcessBtn.disabled = false;
        returnExtractorClearBtn.style.display = 'inline-flex';
        updateUploadAreaCopy(returnExtractorUploadArea, `${returnExtractorUploadedFiles.length} file(s) ready`, 'Drop more files or click to add more');
        displayReturnExtractorFilesInfo();
    }
}

function displayReturnExtractorFilesInfo() {
    returnExtractorFilesInfo.style.display = 'block';
    returnExtractorFilesList.innerHTML = returnExtractorUploadedFiles.map(file =>
        `<div class="return-extractor-file-item">📄 ${file.name}</div>`
    ).join('');
}

function clearReturnExtractorFiles() {
    returnExtractorUploadedFiles = [];
    returnExtractorFileInput.value = '';
    returnExtractorFilesInfo.style.display = 'none';
    returnExtractorResultsSection.style.display = 'none';
    returnExtractorStatusSection.style.display = 'none';
    returnExtractorProcessBtn.disabled = true;
    returnExtractorClearBtn.style.display = 'none';
    updateUploadAreaCopy(returnExtractorUploadArea, 'Drop your CSV return files here', 'or click to browse (supports multiple CSV files)');
}

function parseReturnExtractorCSV(text) {
    const lines = text.split(/\r?\n/);
    if (lines.length < 8) return { header: [], data: [], headerRowIndex: -1 };

    let headerRowIndex = -1;
    for (let i = 0; i < Math.min(lines.length, 15); i++) {
        if (lines[i].includes('"S No"') || lines[i].includes('S No')) {
            headerRowIndex = i;
            break;
        }
    }

    if (headerRowIndex === -1) {
        for (let i = 0; i < Math.min(lines.length, 15); i++) {
            const trimmed = lines[i].trim();
            if (trimmed && trimmed.includes(',')) {
                headerRowIndex = i;
                break;
            }
        }
    }

    if (headerRowIndex === -1) return { header: [], data: [], headerRowIndex: -1 };

    const headerLine = lines[headerRowIndex];
    const header = parseCSVLine(headerLine);

    const data = [];
    for (let i = headerRowIndex + 1; i < lines.length; i++) {
        const line = lines[i].trim();
        if (!line) continue;
        const values = parseCSVLine(line);
        if (values.length >= header.length) {
            const row = {};
            header.forEach((col, idx) => {
                row[col.trim()] = (values[idx] || '').trim();
            });
            data.push(row);
        }
    }

    return { header, data, headerRowIndex };
}

function parseCSVLine(line) {
    const result = [];
    let current = '';
    let inQuotes = false;

    for (let i = 0; i < line.length; i++) {
        const char = line[i];

        if (inQuotes) {
            if (char === '"') {
                if (i + 1 < line.length && line[i + 1] === '"') {
                    current += '"';
                    i++;
                } else {
                    inQuotes = false;
                }
            } else {
                current += char;
            }
        } else {
            if (char === '"') {
                inQuotes = true;
            } else if (char === ',') {
                result.push(current);
                current = '';
            } else {
                current += char;
            }
        }
    }
    result.push(current);
    return result;
}

function normalizeDateForComparison(dateStr) {
    if (!dateStr) return '';
    const cleaned = dateStr.replace(/"/g, '').trim();

    const isoMatch = cleaned.match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (isoMatch) {
        return `${isoMatch[1]}-${isoMatch[2]}-${isoMatch[3]}`;
    }

    const usMatch = cleaned.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
    if (usMatch) {
        return `${usMatch[3]}-${usMatch[1].padStart(2, '0')}-${usMatch[2].padStart(2, '0')}`;
    }

    return cleaned;
}

async function processReturnExtractorData() {
    if (returnExtractorUploadedFiles.length === 0) return;

    const selectedDate = returnExtractorDateInput.value;
    if (!selectedDate) {
        alert('Please select a date first.');
        return;
    }

    returnExtractorStatusSection.style.display = 'block';
    returnExtractorResultsSection.style.display = 'none';
    returnExtractorProgressFill.style.width = '0%';
    returnExtractorStatusText.textContent = 'Starting processing...';

    try {
        const aggregatedCounts = {};
        const perFileResults = [];
        let totalRows = 0;

        for (let fileIdx = 0; fileIdx < returnExtractorUploadedFiles.length; fileIdx++) {
            const file = returnExtractorUploadedFiles[fileIdx];
            const percent = ((fileIdx + 1) / returnExtractorUploadedFiles.length) * 100;
            returnExtractorProgressFill.style.width = `${percent}%`;
            returnExtractorStatusText.textContent = `Processing file ${fileIdx + 1} of ${returnExtractorUploadedFiles.length}: ${file.name}`;

            const text = await file.text();
            const { header, data } = parseReturnExtractorCSV(text);

            const deliveredDateCol = header.find(h => h.toLowerCase().includes('delivered date'));
            const courierPartnerCol = header.find(h => h.toLowerCase().includes('courier partner'));

            if (!deliveredDateCol || !courierPartnerCol) {
                perFileResults.push({ fileName: file.name, counts: {}, error: 'Missing required columns' });
                continue;
            }

            const fileCounts = {};
            for (const row of data) {
                const rowDate = normalizeDateForComparison(row[deliveredDateCol]);
                if (rowDate === selectedDate) {
                    const courier = (row[courierPartnerCol] || '').replace(/"/g, '').trim();
                    if (courier) {
                        aggregatedCounts[courier] = (aggregatedCounts[courier] || 0) + 1;
                        fileCounts[courier] = (fileCounts[courier] || 0) + 1;
                        totalRows++;
                    }
                }
            }

            perFileResults.push({ fileName: file.name, counts: fileCounts });
        }

        returnExtractorStatusText.textContent = 'Processing complete!';
        returnExtractorProgressFill.style.width = '100%';

        displayReturnExtractorResults(aggregatedCounts, perFileResults, totalRows, selectedDate);

        returnExtractorStatusSection.style.display = 'none';
        returnExtractorResultsSection.style.display = 'block';
    } catch (error) {
        returnExtractorStatusText.textContent = `Error: ${error.message}`;
        returnExtractorProgressFill.style.backgroundColor = '#ef4444';
    }
}

function displayReturnExtractorResults(aggregatedCounts, perFileResults, totalRows, selectedDate) {
    const sortedCouriers = Object.entries(aggregatedCounts).sort((a, b) => b[1] - a[1]);
    const uniqueCouriers = sortedCouriers.length;

    const mergedCounts = { ...aggregatedCounts };
    const pocketshipCount = mergedCounts['PocketShip'] || mergedCounts['pocketship'] || 0;
    if (pocketshipCount > 0) {
        const valmoKey = Object.keys(mergedCounts).find(k => k.toLowerCase() === 'valmo');
        if (valmoKey) {
            mergedCounts[valmoKey] += pocketshipCount;
        } else {
            mergedCounts['Valmo'] = pocketshipCount;
        }
        delete mergedCounts['PocketShip'];
        delete mergedCounts['pocketship'];
    }
    const mergedSorted = Object.entries(mergedCounts).sort((a, b) => b[1] - a[1]);

    returnExtractorTotalReturns.textContent = totalRows;
    returnExtractorUniqueCouriers.textContent = pocketshipCount > 0 ? uniqueCouriers - 1 : uniqueCouriers;

    let textOutput = '';
    for (const [courier, count] of mergedSorted) {
        textOutput += `${courier} - ${count}\n`;
    }
    returnExtractorTextOutput.textContent = textOutput.trim();

    let perFileHTML = '';
    for (const fileResult of perFileResults) {
        const fileCouriers = Object.entries(fileResult.counts).sort((a, b) => b[1] - a[1]);
        const fileTotal = fileCouriers.reduce((sum, [, count]) => sum + count, 0);

        if (fileResult.error) {
            perFileHTML += `
                <div class="return-extractor-per-file-card">
                    <div class="return-extractor-per-file-header">📄 ${fileResult.fileName}</div>
                    <div class="return-extractor-per-file-items">
                        <div class="return-extractor-no-data">${fileResult.error}</div>
                    </div>
                </div>`;
            continue;
        }

        if (fileCouriers.length === 0) {
            perFileHTML += `
                <div class="return-extractor-per-file-card">
                    <div class="return-extractor-per-file-header">📄 ${fileResult.fileName}</div>
                    <div class="return-extractor-per-file-items">
                        <div class="return-extractor-no-data">No returns found for ${selectedDate}</div>
                    </div>
                </div>`;
            continue;
        }

        let itemsHTML = '';
        for (const [courier, count] of fileCouriers) {
            itemsHTML += `
                <div class="return-extractor-per-file-item">
                    <span class="return-extractor-per-file-courier">📦 ${courier}</span>
                    <span class="return-extractor-per-file-count">${count}</span>
                </div>`;
        }

        perFileHTML += `
            <div class="return-extractor-per-file-card">
                <div class="return-extractor-per-file-header">📄 ${fileResult.fileName}</div>
                <div class="return-extractor-per-file-items">
                    ${itemsHTML}
                    <div class="return-extractor-per-file-total">
                        <span>Total</span>
                        <span class="return-extractor-per-file-total-count">${fileTotal}</span>
                    </div>
                </div>
            </div>`;
    }

    returnExtractorPerFileBreakdown.innerHTML = perFileHTML;
}

function copyReturnExtractorResults() {
    const text = returnExtractorTextOutput.textContent;
    navigator.clipboard.writeText(text).then(() => {
        returnExtractorCopyFeedback.style.display = 'inline';
        setTimeout(() => {
            returnExtractorCopyFeedback.style.display = 'none';
        }, 2000);
    }).catch(err => {
        console.error('Failed to copy:', err);
        alert('Failed to copy results. Please select and copy manually.');
    });
}

// ===============================
// FBF ORDER TO SHEETS FUNCTIONS
// ===============================

function handleFbfOrdersFileSelect(e) {
    const files = Array.from(e.target.files);
    if (files.length > 0) {
        handleFbfOrdersFiles(files);
    }
}

function handleFbfOrdersFiles(files) {
    const existingFileNames = new Set(fbfOrdersUploadedFiles.map(f => f.name));
    const newFiles = files.filter(f => !existingFileNames.has(f.name));
    clearFbfFileTextCache();
    fbfOrdersUploadedFiles = [...fbfOrdersUploadedFiles, ...newFiles];

    if (fbfOrdersUploadedFiles.length > 0) {
        fbfOrdersProcessBtn.disabled = false;
        fbfOrdersClearBtn.style.display = 'inline-flex';
        if (fbfSendToParchiBtn) fbfSendToParchiBtn.style.display = 'inline-block';
        updateUploadAreaCopy(fbfOrdersUploadArea, `${fbfOrdersUploadedFiles.length} file(s) ready`, 'Drop more files or click to add more');
        displayFbfOrdersFilesInfo();
    }
}

function displayFbfOrdersFilesInfo() {
    fbfOrdersFilesInfo.style.display = 'block';
    fbfOrdersFilesList.innerHTML = fbfOrdersUploadedFiles.map(file =>
        `<div class="fbf-orders-file-item">📄 ${file.name}</div>`
    ).join('');
}

function clearFbfOrdersFiles() {
    fbfOrdersUploadedFiles = [];
    clearFbfFileTextCache();
    fbfOrdersFileInput.value = '';
    fbfOrdersFilesInfo.style.display = 'none';
    fbfOrdersResultsSection.style.display = 'none';
    fbfOrdersStatusSection.style.display = 'none';
    fbfOrdersProcessBtn.disabled = true;
    fbfOrdersClearBtn.style.display = 'none';
    if (fbfSendToParchiBtn) fbfSendToParchiBtn.style.display = 'none';
    if (fbfSendToParchiStatus) fbfSendToParchiStatus.style.display = 'none';
    updateUploadAreaCopy(fbfOrdersUploadArea, 'Drop your CSV file here', 'or click to browse (CSV with a SKU column)');
}

function parseFbfOrdersCSV(text) {
    const lines = text.split(/\r?\n/);
    let headerRowIndex = -1;

    // Look for a header row that contains a column named SKU
    for (let i = 0; i < Math.min(lines.length, 20); i++) {
        const header = parseCSVLine(lines[i]).map(h => String(h || '').trim());
        if (header.some(h => h.toLowerCase() === 'sku')) {
            headerRowIndex = i;
            break;
        }
    }

    // Fallback: treat the first comma-containing row as the header
    if (headerRowIndex === -1) {
        for (let i = 0; i < Math.min(lines.length, 20); i++) {
            const trimmed = lines[i].trim();
            if (trimmed && trimmed.includes(',')) {
                headerRowIndex = i;
                break;
            }
        }
    }

    if (headerRowIndex === -1) return { header: [], data: [] };

    const header = parseCSVLine(lines[headerRowIndex]).map(h => String(h || '').trim());
    const data = [];

    for (let i = headerRowIndex + 1; i < lines.length; i++) {
        const line = lines[i].trim();
        if (!line) continue;
        const values = parseCSVLine(line);
        if (values.length >= header.length) {
            data.push(values.map(value => String(value || '').trim()));
        }
    }

    return { header, data };
}

function extractSkusFromFbfCsv(text) {
    const { header, data } = parseFbfOrdersCSV(text);
    const skuIndex = header.findIndex(col => col.toLowerCase() === 'sku');
    if (skuIndex === -1) return { skus: [], skuColumn: null };

    const skus = [];
    for (const row of data) {
        const value = String(row[skuIndex] || '').trim();
        if (value) {
            skus.push(value);
        }
    }

    return { skus, skuColumn: header[skuIndex] };
}

function extractFbfSkuOrderIdPairs(text) {
    const { header, data } = parseFbfOrdersCSV(text);
    const skuIndex = header.findIndex(col => col.toLowerCase() === 'sku');
    const orderIdIndex = header.findIndex(col => col.toLowerCase().replace(/\s+/g, '') === 'orderid' || col.toLowerCase() === 'order id' || col.toLowerCase() === 'order_id');
    if (skuIndex === -1 || orderIdIndex === -1) return { pairs: [], missingColumns: skuIndex === -1 ? 'SKU' : 'Order Id' };

    const pairs = [];
    for (const row of data) {
        const sku = String(row[skuIndex] || '').trim();
        const orderId = String(row[orderIdIndex] || '').trim();
        if (sku && orderId) {
            pairs.push({ sku, orderId });
        }
    }

    return { pairs };
}

function setFbfOrdersProgress(percent, message) {
    if (fbfOrdersStatusSection) {
        fbfOrdersStatusSection.style.display = 'block';
    }
    if (fbfOrdersProgressFill) {
        fbfOrdersProgressFill.style.width = `${percent}%`;
        fbfOrdersProgressFill.textContent = percent > 0 ? `${Math.round(percent)}%` : '';
    }
    if (fbfOrdersStatusText) {
        fbfOrdersStatusText.textContent = message;
    }
}

async function sendFbfOrdersToSheets() {
    if (fbfOrdersUploadedFiles.length === 0) return;

    // Guard against double-clicks / repeat submissions writing duplicate rows.
    if (fbfOrdersInFlight) {
        alert('⚠️ Still processing the previous batch. Please wait for it to finish.');
        return;
    }

    if (!GOOGLE_SHEETS_CONFIG.webAppUrl) {
        alert('⚠️ Google Sheets is not configured. Please configure it first.');
        return;
    }

    fbfOrdersInFlight = true;

    if (fbfOrdersResultsSection) {
        fbfOrdersResultsSection.style.display = 'none';
    }
    if (fbfOrdersProgressFill) fbfOrdersProgressFill.style.backgroundColor = '';
    if (fbfSendToParchiStatus) fbfSendToParchiStatus.style.display = 'none';

    fbfProcessStartedAt = performance.now();
    setFbfOrdersProgress(5, 'Reading uploaded CSV file(s)...');

    try {
        // Read + parse every file once and derive both the SKU list and the
        // SKU+OrderID pairs from the same parse.
        const { skus, pairs, missingColumns } = await collectFbfCsvData();

        if (skus.length === 0) {
            throw new Error('No SKUs found. Make sure the CSV contains a column named "SKU" with values.');
        }

        if (missingColumns) {
            throw new Error(`Column "${missingColumns}" not found. Make sure the CSV has both "SKU" and "Order Id" columns.`);
        }

        if (fbfSendToParchiStatus) {
            fbfSendToParchiStatus.style.display = 'block';
            fbfSendToParchiStatus.innerHTML = `<p>Processing ${skus.length} SKU(s) and ${pairs.length} SKU + Order ID pair(s)...</p>`;
        }

        setFbfOrdersProgress(50, `Sending ${pairs.length} pair(s) to Google Sheets...`);

        // Single web-app round trip: the backend prunes expired rows, appends
        // the Daily Parchi pairs, appends the FBF SKUs and syncs consolidated
        // data — all in one Apps Script execution.
        const response = await fetch(GOOGLE_SHEETS_CONFIG.webAppUrl, {
            method: 'POST',
            headers: {
                'Content-Type': 'text/plain',
            },
            body: JSON.stringify({
                action: 'processFbfOrders',
                skus: skus,
                pairs: pairs.map(p => ({ sku: p.sku, tracking: p.orderId }))
            }),
            redirect: 'follow'
        });

        let result;
        try {
            const text = await response.text();
            result = JSON.parse(text);
        } catch (parseError) {
            if (response.ok) {
                result = { success: true, orders: { rowsAdded: skus.length }, sync: { rowsCopied: 0 } };
            } else {
                throw new Error('Failed to process FBF orders: ' + response.status);
            }
        }

        // Fall back to the legacy three-request path when the deployed Apps
        // Script has not been updated with the combined action yet.
        if (!result.success && /Unknown action/i.test(result.message || '')) {
            console.warn('Combined processFbfOrders action unavailable — falling back to legacy requests.');
            result = await processFbfOrdersLegacy(skus, pairs);
        }

        if (!result.success) {
            throw new Error(result.message || 'Unknown error');
        }

        const rowsAdded = (result.orders && result.orders.rowsAdded) || 0;
        const rowsCopied = (result.sync && result.sync.rowsCopied) || 0;

        if (result.parchi) {
            const parchiMsg = result.parchi.rowsAdded > 0
                ? `✅ ${result.parchi.rowsAdded} new row(s) appended to "Daily Parchi Sku Prints".${result.parchi.duplicatesSkipped > 0 ? ` (${result.parchi.duplicatesSkipped} duplicate Order ID(s) skipped)` : ''}`
                : (result.parchi.success ? `✅ No new rows for "Daily Parchi Sku Prints" — all Order IDs already present.` : `⚠️ Daily Parchi: ${result.parchi.message}`);
            if (fbfSendToParchiStatus) fbfSendToParchiStatus.innerHTML = `<p>${parchiMsg}</p>`;
        }

        setFbfOrdersProgress(100, `Done in ${((performance.now() - fbfProcessStartedAt) / 1000).toFixed(1)}s! ${rowsAdded} row(s) appended and ${rowsCopied} row(s) copied to Last 30 Days.`);

        if (fbfOrdersTotalSkus) fbfOrdersTotalSkus.textContent = skus.length;
        if (fbfOrdersRowsAdded) fbfOrdersRowsAdded.textContent = rowsAdded;
        if (fbfOrdersDestSheet) fbfOrdersDestSheet.textContent = 'Orders From Stock yesterday';
        if (fbfOrdersRowsCopied) fbfOrdersRowsCopied.textContent = rowsCopied;
        if (fbfOrdersResultsSection) fbfOrdersResultsSection.style.display = 'block';

        setTimeout(() => {
            if (fbfOrdersStatusSection) {
                fbfOrdersStatusSection.style.display = 'none';
            }
        }, 2500);
    } catch (error) {
        console.error('Error sending FBF orders to Google Sheets:', error);
        setFbfOrdersProgress(0, `Error: ${error.message}`);
        if (fbfOrdersProgressFill) {
            fbfOrdersProgressFill.style.backgroundColor = '#ef4444';
        }
        alert(`Error: ${error.message}`);
    } finally {
        fbfProcessStartedAt = 0;
        fbfOrdersInFlight = false;
    }
}

/**
 * Reads every uploaded CSV once and returns both the flat SKU list and the
 * deduplicated, SKU-sorted SKU+OrderID pairs.
 */
async function collectFbfCsvData() {
    const skus = [];
    const pairs = [];
    const seenPairs = new Set();
    let missingColumns = null;

    const texts = await Promise.all(fbfOrdersUploadedFiles.map(file => readFbfFileText(file)));

    for (const text of texts) {
        const { skus: fileSkus } = extractSkusFromFbfCsv(text);
        for (const sku of fileSkus) skus.push(sku);

        const extracted = extractFbfSkuOrderIdPairs(text);
        if (extracted.missingColumns) {
            missingColumns = missingColumns || extracted.missingColumns;
            continue;
        }
        for (const pair of extracted.pairs) {
            const key = `${pair.sku}::${pair.orderId}`;
            if (!seenPairs.has(key)) {
                seenPairs.add(key);
                pairs.push(pair);
            }
        }
    }

    // Sort alphabetically by SKU
    pairs.sort((a, b) => a.sku.localeCompare(b.sku, undefined, { sensitivity: 'base' }));

    return { skus, pairs, missingColumns };
}

/**
 * Per-run text cache so repeated flows (manual button + automatic run) never
 * re-read the same File object. Returns a Promise<string> which is safe to
 * await any number of times.
 */
function readFbfFileText(file) {
    if (!fbfFileTextCache) fbfFileTextCache = new Map();
    if (!fbfFileTextCache.has(file)) {
        fbfFileTextCache.set(file, file.text());
    }
    return fbfFileTextCache.get(file);
}

function clearFbfFileTextCache() {
    if (fbfFileTextCache) fbfFileTextCache.clear();
}

/**
 * Legacy three-request pipeline, used only when the deployed Apps Script does
 * not yet understand the combined "processFbfOrders" action.
 */
async function processFbfOrdersLegacy(skus, pairs) {
    const parchi = await sendFbfSkuToDailyParchi(true, { pairs });
    if (!parchi.success) return parchi;

    const orders = await postToSheets({ action: 'appendFbfOrders', skus: skus });
    if (!orders.success) return orders;

    const sync = await postToSheets({ action: 'syncConsolidatedToLast30Days' });
    if (!sync.success) return sync;

    return { success: true, parchi, orders, sync };
}

async function postToSheets(payload) {
    const response = await fetch(GOOGLE_SHEETS_CONFIG.webAppUrl, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain' },
        body: JSON.stringify(payload),
        redirect: 'follow'
    });

    try {
        const text = await response.text();
        return JSON.parse(text);
    } catch (parseError) {
        if (response.ok) return { success: true };
        return { success: false, message: 'Request failed: ' + response.status };
    }
}

async function sendFbfSkuToDailyParchi(automatic = false, precomputed = null) {
    if (fbfOrdersUploadedFiles.length === 0) {
        if (!automatic) alert('⚠️ No CSV files uploaded. Please upload FBF order CSV files first.');
        return false;
    }

    if (!GOOGLE_SHEETS_CONFIG.webAppUrl) {
        if (!automatic) alert('⚠️ Google Sheets is not configured. Please configure it first.');
        return false;
    }

    if (!automatic && fbfSendToParchiBtn) {
        fbfSendToParchiBtn.disabled = true;
        fbfSendToParchiBtn.textContent = '⏳ Extracting...';
    }
    if (fbfSendToParchiStatus) {
        fbfSendToParchiStatus.style.display = 'block';
        fbfSendToParchiStatus.innerHTML = '<p>Reading CSV files for SKU + Order ID pairs...</p>';
    }

    try {
        let allPairs;
        if (precomputed && Array.isArray(precomputed.pairs)) {
            allPairs = precomputed.pairs;
        } else {
            const collected = await collectFbfCsvData();
            if (collected.missingColumns) {
                throw new Error(`Column "${collected.missingColumns}" not found. Make sure the CSV has both "SKU" and "Order Id" columns.`);
            }
            allPairs = collected.pairs;
        }

        if (allPairs.length === 0) {
            throw new Error('No SKU + Order ID pairs found in the uploaded CSV files.');
        }

        if (fbfSendToParchiStatus) {
            fbfSendToParchiStatus.innerHTML = `<p>Found ${allPairs.length} SKU + Order ID pair(s). Confirm to send to Daily Parchi.</p>`;
        }

        // Show confirmation (skip in automatic mode)
        if (!automatic) {
            const pairLines = allPairs.slice(0, 30).map(p => `${p.sku}  →  ${p.orderId}`).join('\n');
            const moreText = allPairs.length > 30 ? `\n... and ${allPairs.length - 30} more` : '';
            const confirmed = confirm(
                `📤 Found ${allPairs.length} SKU+Order ID pair(s):\n\n` +
                `${pairLines}${moreText}\n\n` +
                `Send these to "Daily Parchi Sku Prints" tab?\n` +
                `Column A = SKU, Column B = Order ID, Date = Yesterday, Time = Now`
            );

            if (!confirmed) {
                if (fbfSendToParchiStatus) fbfSendToParchiStatus.innerHTML = '<p>Cancelled by user.</p>';
                if (fbfSendToParchiBtn) {
                    fbfSendToParchiBtn.disabled = false;
                    fbfSendToParchiBtn.textContent = '📤 Send SKU + Order ID to Daily Parchi';
                }
                return false;
            }
        }

        if (fbfSendToParchiStatus) fbfSendToParchiStatus.innerHTML = `<p>Sending ${allPairs.length} pair(s) to Google Sheets...</p>`;

        const result = await postToSheets({
            action: 'appendDailyParchiSkuPrints',
            pairs: allPairs.map(p => ({ sku: p.sku, tracking: p.orderId })),
            useYesterdayDate: true
        });

        if (!result.success) {
            throw new Error(result.message || 'Unknown error');
        }

        if (fbfSendToParchiStatus) {
            fbfSendToParchiStatus.innerHTML = `<p>✅ Done! ${result.rowsAdded} new row(s) appended to "Daily Parchi Sku Prints".${result.duplicatesSkipped > 0 ? ` (${result.duplicatesSkipped} duplicate Order ID(s) skipped)` : ''}</p>`;
        }
        if (!automatic) setTimeout(() => { if (fbfSendToParchiStatus) fbfSendToParchiStatus.style.display = 'none'; }, 4000);
        return result;

    } catch (error) {
        console.error('Error sending FBF SKU to Daily Parchi:', error);
        if (fbfSendToParchiStatus) fbfSendToParchiStatus.innerHTML = `<p>❌ Error: ${error.message}</p>`;
        return { success: false, message: error.message };
    } finally {
        if (!automatic && fbfSendToParchiBtn) {
            fbfSendToParchiBtn.disabled = false;
            fbfSendToParchiBtn.textContent = '📤 Send SKU + Order ID to Daily Parchi';
        }
    }
}

const SKU_DRIVE_TEST_FOLDER_ID = '1LcyWvc48OMt1AdNXNsNiQ_O9yjD1DdGU';
const SKU_DRIVE_UNCLASSIFIED_PREFIX = '__unclassified__';
const SKU_DRIVE_MOVE_MIME_TYPE = 'application/x-sku-drive-copies';
const SKU_DRIVE_MIN_SCALE = 0.4;
const SKU_DRIVE_MAX_GRID_SCALE = 1.6;
const SKU_DRIVE_MAX_NAME_SCALE = 3;
const SKU_DRIVE_UNDO_LIMIT = 30;
const SKU_DRIVE_FETCH_CONCURRENCY = 12;
const SKU_DRIVE_MIN_OVERLAY_SCALE = 1;
const SKU_DRIVE_MAX_OVERLAY_SCALE = 4;
const SKU_DRIVE_SCALE_STEP = 0.1;
const SKU_DRIVE_OVERLAY_STEP = 0.25;
const SKU_DRIVE_STORAGE_PREFIX = 'skuDrive:';
const SKU_DRIVE_DROP_WIDTH_MIN = 150;
const SKU_DRIVE_DROP_WIDTH_MAX = 500;
const SKU_DRIVE_DROP_WIDTH_DEFAULT = 210;
const SKU_DRIVE_DRIVE_PDFS_SAVE_LIMIT = 200000;
const skuDriveCollator = new Intl.Collator(undefined, {
    numeric: true,
    sensitivity: 'base'
});

function skuDriveClamp(value, min, max) {
    return Math.min(max, Math.max(min, value));
}

function skuDriveReadStoredNumber(key, fallback, min, max) {
    try {
        const rawValue = localStorage.getItem(SKU_DRIVE_STORAGE_PREFIX + key);
        if (rawValue === null || rawValue === '') return fallback;

        const parsedValue = Number(rawValue);
        return Number.isFinite(parsedValue) ? skuDriveClamp(parsedValue, min, max) : fallback;
    } catch (error) {
        return fallback;
    }
}

function skuDriveReadStoredBoolean(key) {
    try {
        return localStorage.getItem(SKU_DRIVE_STORAGE_PREFIX + key) === 'true';
    } catch (error) {
        return false;
    }
}

function skuDriveStore(key, value) {
    try {
        localStorage.setItem(SKU_DRIVE_STORAGE_PREFIX + key, String(value));
    } catch (error) {
        console.warn('Could not save SKU Drive setting:', key, error);
    }
}

function skuDriveParsePdfName(name) {
    function stripTrailingCopySuffix(baseName) {
        return baseName.replace(/\s-\sCopy(?:\s\(\d+\))?$/i, '').trim();
    }

    function findLastTightHyphenIndex(value) {
        let lastTightHyphenIndex = -1;

        for (let index = 1; index < value.length - 1; index += 1) {
            if (value[index] !== '-') continue;
            if (/\s/.test(value[index - 1]) || /\s/.test(value[index + 1])) continue;
            lastTightHyphenIndex = index;
        }

        return lastTightHyphenIndex;
    }

    const baseName = stripTrailingCopySuffix(String(name || '').replace(/\.pdf$/i, '').trim());
    const lastHyphenIndex = findLastTightHyphenIndex(baseName);

    if (lastHyphenIndex <= 0 || lastHyphenIndex >= baseName.length - 1) {
        return {
            prefix: null,
            subgroup: null,
            classification: 'unclassified',
            reason: 'Missing a usable suffix after the last hyphen without spaces.'
        };
    }

    const rawPrefix = baseName.slice(0, lastHyphenIndex).trim();
    const rawSuffix = baseName.slice(lastHyphenIndex + 1).trim();
    const subgroupMatch = rawSuffix.match(/^([a-zA-Z]{2})/);

    if (!rawPrefix || !subgroupMatch) {
        return {
            prefix: null,
            subgroup: null,
            classification: 'unclassified',
            reason: 'Expected two letters after the last hyphen without spaces.'
        };
    }

    return {
        prefix: rawPrefix.toLowerCase(),
        subgroup: subgroupMatch[1].toLowerCase(),
        classification: 'grouped'
    };
}

function skuDriveNormalizeDisplayStem(stem) {
    const cleanedStem = String(stem || '')
        .replace(/jb-/giu, '')
        .replace(/\bcopy\b/giu, ' ')
        .replace(/\(\s*\)/gu, '')
        .replace(/\s*-\s*/gu, '-')
        .replace(/-{2,}/gu, '-')
        .replace(/_{2,}/gu, '_')
        .replace(/\s{2,}/gu, ' ')
        .replace(/^[\s._-]+|[\s._-]+$/gu, '')
        .trim();

    return cleanedStem || String(stem || '').trim();
}

function skuDriveFormatDisplayBaseName(baseName) {
    return skuDriveNormalizeDisplayStem(baseName);
}

function skuDriveFormatDisplayFileName(fileName) {
    const trimmedFileName = String(fileName || '').trim();
    const extensionIndex = trimmedFileName.lastIndexOf('.');

    if (extensionIndex <= 0) return skuDriveNormalizeDisplayStem(trimmedFileName);

    const stem = trimmedFileName.slice(0, extensionIndex);
    const extension = trimmedFileName.slice(extensionIndex);
    return `${skuDriveNormalizeDisplayStem(stem)}${extension}`;
}

function skuDriveBaseName(fileName) {
    return String(fileName || '').replace(/\.pdf$/i, '');
}

const skuDriveState = {
    uploadedFiles: [],
    parsedSkus: {
        meesho: [],
        flipkart: [],
        amazon: [],
        all: []
    },
    nonStockSkus: [],
    drivePdfs: [],
    expandedPdfs: [],
    missingSkus: [],
    driveFolderId: SKU_DRIVE_TEST_FOLDER_ID,
    thumbCache: new Map(),
    thumbUrlCache: new Map(),
    thumbRequests: new Map(),
    pdfBytesCache: new Map(),
    pdfBytesInflight: new Map(),
    prefetchGeneration: 0,
    undoStack: [],
    lastDroppedKey: null,
    suppressDroppedClick: false,
    previewElement: null,
    parsedNameCache: new Map(),
    running: false,
    actionsBusy: false,
    copyCounter: 0,
    zoom: skuDriveReadStoredNumber('zoom', 1, SKU_DRIVE_MIN_SCALE, SKU_DRIVE_MAX_GRID_SCALE),
    nameScale: skuDriveReadStoredNumber('nameScale', 1, SKU_DRIVE_MIN_SCALE, SKU_DRIVE_MAX_NAME_SCALE),
    overlayCountScale: skuDriveReadStoredNumber('overlayCountScale', 2, SKU_DRIVE_MIN_OVERLAY_SCALE, SKU_DRIVE_MAX_OVERLAY_SCALE),
    singleSubgroupMode: skuDriveReadStoredBoolean('singleMode'),
    showAllFiles: skuDriveReadStoredBoolean('showAll'),
    groupMatchingFiles: skuDriveReadStoredBoolean('match'),
    selectedPrefix: null,
    selectedSubgroups: [],
    focusedSubgroup: null,
    selectedCardIds: new Set(),
    movedCopyKeys: new Set(),
    moveBatches: [],
    currentCards: [],
    cardElements: new Map(),
    lastSelectedCardId: null,
    clipboard: [],
    droppedViewOpen: false,
    selectedDroppedKeys: new Set(),
    platformCounts: null,
    groupingCollapsed: skuDriveReadStoredBoolean('groupingCollapsed'),
    dropPanelWidth: skuDriveReadStoredNumber(
        'dropPanelWidth',
        SKU_DRIVE_DROP_WIDTH_DEFAULT,
        SKU_DRIVE_DROP_WIDTH_MIN,
        SKU_DRIVE_DROP_WIDTH_MAX
    )
};

const skuDriveFileInput = document.getElementById('skuDriveFileInput');
const skuDriveUploadArea = document.getElementById('skuDriveUploadArea');
const skuDriveClearFilesBtn = document.getElementById('skuDriveClearFilesBtn');
const skuDriveFilesList = document.getElementById('skuDriveFilesList');
const skuDriveProcessBtn = document.getElementById('skuDriveProcessBtn');
const skuDriveLoadFromSheetBtn = document.getElementById('skuDriveLoadFromSheetBtn');
const skuDriveStatus = document.getElementById('skuDriveStatus');
const skuDriveCounts = document.getElementById('skuDriveCounts');
const skuDriveMissingSkus = document.getElementById('skuDriveMissingSkus');
const skuDriveResults = document.getElementById('skuDriveResults');
const skuDrivePdfGrid = document.getElementById('skuDrivePdfGrid');
const skuDriveDownloadMergedBtn = document.getElementById('skuDriveDownloadMergedBtn');
const skuDriveStockRefillBtn = document.getElementById('skuDriveStockRefillBtn');
const skuDriveManufacturingTab = document.getElementById('skuDriveManufacturingTab');
const skuDriveReplenishmentTab = document.getElementById('skuDriveReplenishmentTab');
const skuDriveWorkflowHint = document.getElementById('skuDriveWorkflowHint');
// Two independent workflows, approved 1 January.
const SKU_DRIVE_PRINT_REPLENISHMENT_ENABLED = true;
let skuDriveActiveWorkflow = 'manufacturing';
let skuDrivePodTargets = null;
let skuDrivePodTargetPolicy = 2;
let skuDrivePodHistoryNote = '';

function skuDriveHistoryNote(advice) {
    if (!advice || advice.complete !== true) return ' Four-day history unavailable/incomplete: no manufacturing buffers added.';
    const dates = Array.isArray(advice.fallbackDates) ? advice.fallbackDates.filter(d => typeof d === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(d)) : [];
    return dates.length ? ' Using verified daily POD order snapshots for ' + dates.join(', ') + '; FBF history is still pending.' : '';
}

// A JB-FR PDF represents the complete two-painting set, not a single painting.
function skuDriveIsFrSet(sku) {
    return /^jb-fr-/i.test(String(sku || '').replace(/\s+/g, ''));
}

// Plans are calculated from unmodified STOCK ANALYSIS POD order quantities.
// Backend may advise a maximum of two extras; incomplete history fails closed.
function skuDriveBuildPodTargets(items, advice) {
    const extras = new Map();
    if (advice && advice.version === 1 && advice.complete === true && Array.isArray(advice.extras)) {
        for (const item of advice.extras) {
            const extra = Number(item.extra);
            if (Number.isInteger(extra) && extra >= 0 && extra <= 2) extras.set(skuDriveNormalizeSkuKey(item.sku), extra);
        }
    }
    const targets = Object.create(null);
    for (const item of items || []) {
        const actual = Number(item.quantity);
        if (!Number.isInteger(actual) || actual <= 0) continue;
        const key = skuDriveNormalizeSkuKey(item.sku);
        if (!key) continue;
        // Preserve all units even if multiple rows normalize to the same SKU.
        const previous = targets[key];
        const combinedActual = actual + (previous ? previous.actual : 0);
        const advisedExtra = extras.get(key) || 0;
        // A one-per-day tier targets two total without reducing actual demand.
        // The existing two-extra tier stays unchanged.
        const sku = previous ? previous.sku : item.sku;
        const frSet = skuDriveIsFrSet(sku) || skuDriveIsFrSet(item.sku);
        const extra = frSet ? 0 : advisedExtra === 1 ? Math.min(combinedActual, Math.max(0, 2 - combinedActual)) : Math.min(combinedActual, advisedExtra);
        targets[key] = { sku, actual: combinedActual, extra, manufacturing: combinedActual + extra, replenishment: frSet ? combinedActual : Math.max(2, combinedActual + extra) };
    }
    return targets;
}

// Remove only the known automatic surplus from saved two-tab batches.
// Preserve prior staff deletions/moves; never rebuild or write orders.
function skuDriveCorrectSavedFrTargets(data) {
    if (!data || !data.podTargets || !data.workflows ||
        !data.workflows.manufacturing || !data.workflows.replenishment) return false;
    let changed = false;
    for (const [key, plan] of Object.entries(data.podTargets)) {
        if (!plan || !skuDriveIsFrSet(plan.sku) || !Number.isInteger(plan.actual) || plan.actual < 1) continue;
        for (const workflow of ['manufacturing', 'replenishment']) {
            const surplus = Number(plan[workflow]) - plan.actual;
            if (!Number.isInteger(surplus) || surplus <= 0) continue;
            const snapshot = data.workflows[workflow];
            if (!Array.isArray(snapshot.expandedPdfs)) continue;
            const matches = copy => skuDriveNormalizeSkuKey(copy.sku) === key;
            const copies = snapshot.expandedPdfs.filter(matches);
            const moved = new Set(snapshot.movedCopyKeys || []);
            const removable = [...copies.filter(c => !moved.has(c.key)).reverse(), ...copies.filter(c => moved.has(c.key)).reverse()];
            const removed = new Set(removable.slice(0, surplus).map(c => c.key));
            snapshot.expandedPdfs = snapshot.expandedPdfs.filter(c => !removed.has(c.key));
            snapshot.movedCopyKeys = [...moved].filter(k => !removed.has(k));
            snapshot.moveBatches = (snapshot.moveBatches || []).map(b => ({ ...b, keys: b.keys.filter(k => !removed.has(k)) })).filter(b => b.keys.length);
            if (Array.isArray(snapshot.missingSkus) && !copies.length) {
                snapshot.missingSkus = snapshot.missingSkus.flatMap(item => {
                    if (!matches(item)) return [item];
                    const quantity = Math.max(0, Number(item.quantity) - surplus);
                    return quantity > 0 ? [{ ...item, quantity }] : [];
                });
            }
            plan[workflow] = plan.actual;
            changed = true;
        }
        if (plan.manufacturing === plan.actual && plan.replenishment === plan.actual) plan.extra = 0;
    }
    if (changed) {
        const active = data.workflows[data.activeWorkflow === 'replenishment' ? 'replenishment' : 'manufacturing'];
        data.copies = active.expandedPdfs;
        data.droppedKeys = active.movedCopyKeys;
        data.missingSkus = active.missingSkus;
    }
    return changed;
}

function skuDrivePodItems(targets, workflow) {
    return Object.values(targets || {}).map(t => ({ sku: t.sku, quantity: t[workflow] }));
}
let skuDriveWorkflowSnapshots = { manufacturing: null, replenishment: null };

function skuDriveCaptureWorkflow() {
    return {
        ...skuDriveCloneWorkspaceState(skuDriveState),
        undoStack: skuDriveState.undoStack.slice(),
        clipboard: skuDriveState.clipboard.map(entry => ({ ...entry })),
        selectedPrefix: skuDriveState.selectedPrefix,
        selectedSubgroups: [...skuDriveState.selectedSubgroups],
        focusedSubgroup: skuDriveState.focusedSubgroup,
        showAllFiles: skuDriveState.showAllFiles,
        singleSubgroupMode: skuDriveState.singleSubgroupMode,
        groupMatchingFiles: skuDriveState.groupMatchingFiles,
        droppedViewOpen: skuDriveState.droppedViewOpen,
        missingSkus: skuDriveState.missingSkus.map(item => ({ ...item }))
    };
}

function skuDriveApplyWorkflow(data) {
    const snapshot = skuDriveCloneWorkspaceState(data);
    skuDriveState.expandedPdfs = snapshot.expandedPdfs;
    skuDriveState.movedCopyKeys = new Set(snapshot.movedCopyKeys);
    skuDriveState.moveBatches = snapshot.moveBatches;
    skuDriveState.copyCounter = snapshot.copyCounter;
    skuDriveState.undoStack = Array.isArray(data.undoStack) ? data.undoStack.slice() : [];
    skuDriveState.clipboard = Array.isArray(data.clipboard) ? data.clipboard.map(entry => ({ ...entry })) : [];
    skuDriveState.selectedPrefix = data.selectedPrefix || null;
    skuDriveState.selectedSubgroups = Array.isArray(data.selectedSubgroups) ? data.selectedSubgroups.slice() : [];
    skuDriveState.focusedSubgroup = data.focusedSubgroup || null;
    skuDriveState.showAllFiles = !!data.showAllFiles;
    skuDriveState.singleSubgroupMode = !!data.singleSubgroupMode;
    skuDriveState.groupMatchingFiles = !!data.groupMatchingFiles;
    skuDriveState.droppedViewOpen = !!data.droppedViewOpen;
    if (Array.isArray(data.missingSkus)) skuDriveState.missingSkus = data.missingSkus.map(item => ({ ...item }));
    skuDriveState.selectedCardIds.clear();
    skuDriveState.selectedDroppedKeys.clear();
    skuDriveState.lastSelectedCardId = null;
    skuDriveState.lastDroppedKey = null;
    skuDriveEnsureSelectionValid();
}

function skuDriveUpdateWorkflowTabs() {
    const replenish = skuDriveActiveWorkflow === 'replenishment';
    const ready = !!skuDriveWorkflowSnapshots.replenishment;
    const busy = skuDriveState.actionsBusy || skuDriveState.running;
    for (const [button, active] of [[skuDriveManufacturingTab, !replenish], [skuDriveReplenishmentTab, replenish]]) {
        if (!button) continue;
        button.setAttribute('aria-pressed', String(active));
        button.classList.toggle('sku-drive-btn-primary', active);
        button.classList.toggle('sku-drive-btn-quiet', !active);
        button.disabled = busy || (button === skuDriveReplenishmentTab && (!SKU_DRIVE_PRINT_REPLENISHMENT_ENABLED || !ready));
    }
    if (skuDriveStockRefillBtn) skuDriveStockRefillBtn.hidden = SKU_DRIVE_PRINT_REPLENISHMENT_ENABLED ? !replenish : replenish;
    for (const button of [skuDriveCopyBtn, skuDrivePasteBtn]) {
        if (button) button.hidden = SKU_DRIVE_PRINT_REPLENISHMENT_ENABLED && !!skuDrivePodTargets;
    }
    if (skuDriveWorkflowHint) skuDriveWorkflowHint.textContent = !SKU_DRIVE_PRINT_REPLENISHMENT_ENABLED
        ? 'Print Replenishment paused. Use Manufacturing and Stock Refill as usual.'
        : !ready
        ? 'Process a fresh order batch to initialise both tabs.'
        : (replenish ? 'Check remaining prints; Stock Refill uses only this tab.' : 'Check finished paintings; prepare manufacturing quantities.')
            + (skuDrivePodTargets ? ' Fixed quantities — no doubling needed. JB-FR: actual sets only.' : '')
            + (skuDrivePodTargetPolicy !== 2 ? ' Saved batch retains its original quantities; revised rule applies to the next batch.' : '') + skuDrivePodHistoryNote;
}

function skuDriveSwitchWorkflow(workflow) {
    if (workflow === 'replenishment' && !SKU_DRIVE_PRINT_REPLENISHMENT_ENABLED) return;
    if (workflow === skuDriveActiveWorkflow || skuDriveState.actionsBusy || skuDriveState.running || !skuDriveWorkflowSnapshots[workflow]) return;
    skuDriveClosePreview();
    skuDriveWorkflowSnapshots[skuDriveActiveWorkflow] = skuDriveCaptureWorkflow();
    skuDriveActiveWorkflow = workflow;
    skuDriveApplyWorkflow(skuDriveWorkflowSnapshots[workflow]);
    renderSkuDriveMissingSkus();
    skuDriveSetActionStatus('');
    skuDrivePersistViewSettings();
    renderSkuDriveWorkspace();
    skuDriveSaveWorkspace();
    skuDriveStartPrefetch();
}

function skuDriveInitialiseWorkflows(printItems) {
    skuDriveActiveWorkflow = 'manufacturing';
    skuDriveWorkflowSnapshots.manufacturing = skuDriveCaptureWorkflow();
    if (Array.isArray(printItems)) {
        matchSkuDrivePdfs(printItems);
        skuDriveState.movedCopyKeys.clear();
        skuDriveState.moveBatches = [];
        skuDriveState.undoStack = [];
        skuDriveState.clipboard = [];
        skuDriveApplyDefaultSelection();
    }
    skuDriveWorkflowSnapshots.replenishment = skuDriveCaptureWorkflow();
    skuDriveApplyWorkflow(skuDriveWorkflowSnapshots.manufacturing);
}

function skuDrivePersistedWorkflow(snapshot) {
    if (!snapshot) return null;
    const { undoStack, clipboard, ...rest } = snapshot;
    return rest;
}

if (skuDriveManufacturingTab) skuDriveManufacturingTab.addEventListener('click', () => skuDriveSwitchWorkflow('manufacturing'));
if (skuDriveReplenishmentTab) skuDriveReplenishmentTab.addEventListener('click', () => skuDriveSwitchWorkflow('replenishment'));
const skuDriveActionStatus = document.getElementById('skuDriveActionStatus');
const skuDriveGroupBrowser = document.getElementById('skuDriveGroupBrowser');
const skuDrivePrefixRow = document.getElementById('skuDrivePrefixRow');
const skuDriveSubgroupWrap = document.getElementById('skuDriveSubgroupWrap');
const skuDriveShowAllBtn = document.getElementById('skuDriveShowAllBtn');
const skuDriveSingleModeBtn = document.getElementById('skuDriveSingleModeBtn');
const skuDriveFileHeading = document.getElementById('skuDriveFileHeading');
const skuDriveFileSecondary = document.getElementById('skuDriveFileSecondary');
const skuDriveMatchBtn = document.getElementById('skuDriveMatchBtn');
const skuDriveSelectionCount = document.getElementById('skuDriveSelectionCount');
const skuDriveMovePanel = document.getElementById('skuDriveMovePanel');
const skuDriveMoveZoneInner = document.getElementById('skuDriveMoveZoneInner');
const skuDriveMovePrompt = document.getElementById('skuDriveMovePrompt');
const skuDriveDroppedTitle = document.getElementById('skuDriveDroppedTitle');
const skuDriveDroppedOpenBtn = document.getElementById('skuDriveDroppedOpenBtn');
const skuDriveDroppedView = document.getElementById('skuDriveDroppedView');
const skuDriveUndoBtn = document.getElementById('skuDriveUndoBtn');
const skuDriveDeleteBtn = document.getElementById('skuDriveDeleteBtn');
const skuDriveCacheBadge = document.getElementById('skuDriveCacheBadge');
const skuDriveDropResize = document.getElementById('skuDriveDropResize');
const skuDriveCopyBtn = document.getElementById('skuDriveCopyBtn');
const skuDrivePasteBtn = document.getElementById('skuDrivePasteBtn');
const skuDriveFullscreenBtn = document.getElementById('skuDriveFullscreenBtn');
const skuDriveCollapseGroupingBtn = document.getElementById('skuDriveCollapseGroupingBtn');
const skuDriveExpandGroupingBtn = document.getElementById('skuDriveExpandGroupingBtn');
const skuDriveWorkspaceColumns = document.querySelector('.sku-drive-workspace-columns');
const skuDriveZoomOutBtn = document.getElementById('skuDriveZoomOutBtn');
const skuDriveZoomInBtn = document.getElementById('skuDriveZoomInBtn');
const skuDriveZoomValue = document.getElementById('skuDriveZoomValue');
const skuDriveNameOutBtn = document.getElementById('skuDriveNameOutBtn');
const skuDriveNameInBtn = document.getElementById('skuDriveNameInBtn');
const skuDriveNameValue = document.getElementById('skuDriveNameValue');
const skuDriveOverlaySlider = document.getElementById('skuDriveOverlaySlider');
const skuDriveOverlayValue = document.getElementById('skuDriveOverlayValue');
const skuDriveMeta = document.getElementById('skuDriveMeta');

function skuDriveSetStatus(text, isError = false) {
    if (!skuDriveStatus) return;
    skuDriveStatus.hidden = false;
    skuDriveStatus.textContent = text;
    skuDriveStatus.classList.toggle('is-error', !!isError);
}

function skuDriveSetActionStatus(text, isError = false) {
    if (!skuDriveActionStatus) return;
    skuDriveActionStatus.textContent = text || '';
    skuDriveActionStatus.classList.toggle('is-error', !!isError);
}

function skuDriveSetRunning(running) {
    skuDriveState.running = !!running;
    if (skuDriveProcessBtn) {
        skuDriveProcessBtn.disabled = !!running || skuDriveState.uploadedFiles.length === 0;
    }
    if (skuDriveLoadFromSheetBtn) skuDriveLoadFromSheetBtn.disabled = !!running;
    updateSkuDriveTopbar();
}

function skuDriveSetActionsBusy(busy) {
    skuDriveState.actionsBusy = !!busy;
    updateSkuDriveTopbar();
}

function skuDriveDateStamp() {
    const now = new Date();
    const pad = value => String(value).padStart(2, '0');
    return `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())}`;
}

function skuDriveDownloadBlob(blob, fileName) {
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = fileName;
    document.body.appendChild(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 60000);
}

function skuDriveNormalizeSku(sku) {
    return String(sku || '').toLowerCase().replace(/\s+/g, '').replace(/^jb-/, '');
}

function skuDriveNormalizeSkuKey(sku) {
    return String(sku || '').toLowerCase().replace(/\s+/g, '').replace(/^jb-/, '');
}

function skuDrivePickCopiesToMove(cards, matchOn) {
    const pickedKeys = [];

    (cards || []).forEach(card => {
        if (!card) return;

        const copies = Array.isArray(card.copies) ? card.copies : [];
        if (copies.length === 0) return;

        if (matchOn) {
            const pickedCopy = copies[copies.length - 1];
            if (pickedCopy && pickedCopy.key) pickedKeys.push(pickedCopy.key);
            return;
        }

        copies.forEach(copy => {
            if (copy && copy.key) pickedKeys.push(copy.key);
        });
    });

    return Array.from(new Set(pickedKeys));
}

function skuDriveGetNextCopyIndexBySku(copies) {
    const nextIndexBySku = {};

    (copies || []).forEach(copy => {
        if (!copy) return;

        const skuKey = skuDriveNormalizeSkuKey(copy.sku);
        const copyIndex = Number(copy.copyIndex) || 0;
        const currentIndex = Number(nextIndexBySku[skuKey]) || 0;

        if (copyIndex > currentIndex) nextIndexBySku[skuKey] = copyIndex;
    });

    return nextIndexBySku;
}

function skuDriveComputePasteCopies(clipboardEntries, nextIndexBySku) {
    const pastedCopies = [];
    const indexMap = nextIndexBySku || {};

    (clipboardEntries || []).forEach(entry => {
        if (!entry) return;

        const entryCount = Math.max(0, Math.floor(Number(entry.count) || 0));
        if (entryCount === 0) return;

        const skuKey = skuDriveNormalizeSkuKey(entry.sku);
        let nextIndex = Number(indexMap[skuKey]) || 0;

        for (let index = 0; index < entryCount; index += 1) {
            nextIndex += 1;
            pastedCopies.push({
                sku: entry.sku,
                fileId: entry.fileId,
                fileName: entry.fileName,
                copyIndex: nextIndex
            });
        }

        indexMap[skuKey] = nextIndex;
    });

    return pastedCopies;
}

function skuDriveGetParsedName(fileName) {
    const cacheKey = String(fileName || '');
    if (skuDriveState.parsedNameCache.has(cacheKey)) {
        return skuDriveState.parsedNameCache.get(cacheKey);
    }

    const parsed = skuDriveParsePdfName(cacheKey);
    skuDriveState.parsedNameCache.set(cacheKey, parsed);
    return parsed;
}

function skuDriveGetQueueCopies() {
    return skuDriveState.expandedPdfs.filter(copy => !skuDriveState.movedCopyKeys.has(copy.key));
}

function skuDriveSortCopies(copies) {
    return copies.slice().sort((left, right) => {
        const nameCompare = skuDriveCollator.compare(skuDriveBaseName(left.fileName), skuDriveBaseName(right.fileName));
        if (nameCompare !== 0) return nameCompare;

        const skuCompare = skuDriveCollator.compare(String(left.sku || ''), String(right.sku || ''));
        if (skuCompare !== 0) return skuCompare;

        return Number(left.copyIndex || 0) - Number(right.copyIndex || 0);
    });
}

function skuDriveBuildGroups(copies) {
    const prefixMap = new Map();
    const unclassified = [];

    for (const copy of copies) {
        const parsed = skuDriveGetParsedName(copy.fileName);

        if (parsed.classification !== 'grouped' || !parsed.prefix || !parsed.subgroup) {
            unclassified.push(copy);
            continue;
        }

        let subgroupMap = prefixMap.get(parsed.prefix);
        if (!subgroupMap) {
            subgroupMap = new Map();
            prefixMap.set(parsed.prefix, subgroupMap);
        }

        const bucket = subgroupMap.get(parsed.subgroup) || [];
        bucket.push(copy);
        subgroupMap.set(parsed.subgroup, bucket);
    }

    const prefixes = [...prefixMap.entries()]
        .sort(([leftPrefix], [rightPrefix]) => skuDriveCollator.compare(leftPrefix, rightPrefix))
        .map(([prefix, subgroupMap]) => {
            const subgroups = [...subgroupMap.entries()]
                .sort(([leftSubgroup], [rightSubgroup]) => skuDriveCollator.compare(leftSubgroup, rightSubgroup))
                .map(([subgroup, files]) => ({
                    subgroup,
                    files: skuDriveSortCopies(files)
                }));

            return {
                prefix,
                fileCount: subgroups.reduce((total, subgroup) => total + subgroup.files.length, 0),
                subgroups
            };
        });

    return {
        prefixes,
        unclassified: skuDriveSortCopies(unclassified)
    };
}

function skuDriveGetActivePrefixGroup(groups) {
    if (!groups || !skuDriveState.selectedPrefix || skuDriveState.selectedPrefix === SKU_DRIVE_UNCLASSIFIED_PREFIX) {
        return null;
    }

    return groups.prefixes.find(group => group.prefix === skuDriveState.selectedPrefix) || null;
}

function skuDriveGetSortedSubgroupNames(prefixGroup) {
    if (!prefixGroup) return [];

    return prefixGroup.subgroups
        .map(group => group.subgroup)
        .sort((left, right) => skuDriveCollator.compare(left, right));
}

function skuDriveGetVisibleCopies(groups) {
    const allCopies = skuDriveGetQueueCopies();

    if (skuDriveState.showAllFiles) {
        return skuDriveSortCopies(allCopies);
    }

    if (skuDriveState.selectedPrefix === SKU_DRIVE_UNCLASSIFIED_PREFIX) {
        return groups.unclassified.slice();
    }

    const activePrefix = skuDriveGetActivePrefixGroup(groups);
    if (!activePrefix) return [];

    const subgroupNames = activePrefix.subgroups.map(group => group.subgroup);
    const allSelected = subgroupNames.length > 0
        && subgroupNames.every(subgroup => skuDriveState.selectedSubgroups.includes(subgroup));

    if (allSelected && skuDriveState.focusedSubgroup) {
        const focusedGroup = activePrefix.subgroups.find(group => group.subgroup === skuDriveState.focusedSubgroup);
        if (focusedGroup) return focusedGroup.files.slice();
    }

    return skuDriveSortCopies(
        activePrefix.subgroups
            .filter(group => skuDriveState.selectedSubgroups.includes(group.subgroup))
            .flatMap(group => group.files)
    );
}

function skuDriveApplyDefaultSelection() {
    const groups = skuDriveBuildGroups(skuDriveGetQueueCopies());
    const firstPrefix = groups.prefixes[0] || null;

    if (firstPrefix) {
        const subgroupNames = skuDriveGetSortedSubgroupNames(firstPrefix);
        skuDriveState.selectedPrefix = firstPrefix.prefix;
        skuDriveState.selectedSubgroups = skuDriveState.singleSubgroupMode
            ? subgroupNames.slice(0, 1)
            : subgroupNames;
    } else if (groups.unclassified.length > 0) {
        skuDriveState.selectedPrefix = SKU_DRIVE_UNCLASSIFIED_PREFIX;
        skuDriveState.selectedSubgroups = [];
    } else {
        skuDriveState.selectedPrefix = null;
        skuDriveState.selectedSubgroups = [];
    }

    skuDriveState.focusedSubgroup = null;
    skuDriveState.selectedCardIds.clear();
}

function skuDriveEnsureSelectionValid() {
    const groups = skuDriveBuildGroups(skuDriveGetQueueCopies());
    const activePrefix = skuDriveGetActivePrefixGroup(groups);
    const prefixExists = skuDriveState.selectedPrefix === SKU_DRIVE_UNCLASSIFIED_PREFIX
        ? groups.unclassified.length > 0
        : !!activePrefix;

    if (!prefixExists) {
        const firstPrefix = groups.prefixes[0] || null;

        if (firstPrefix) {
            const subgroupNames = skuDriveGetSortedSubgroupNames(firstPrefix);
            skuDriveState.selectedPrefix = firstPrefix.prefix;
            skuDriveState.selectedSubgroups = skuDriveState.singleSubgroupMode
                ? subgroupNames.slice(0, 1)
                : subgroupNames;
        } else if (groups.unclassified.length > 0) {
            skuDriveState.selectedPrefix = SKU_DRIVE_UNCLASSIFIED_PREFIX;
            skuDriveState.selectedSubgroups = [];
        } else {
            skuDriveState.selectedPrefix = null;
            skuDriveState.selectedSubgroups = [];
        }

        skuDriveState.focusedSubgroup = null;
        return;
    }

    if (!activePrefix) {
        skuDriveState.focusedSubgroup = null;
        return;
    }

    const subgroupNames = skuDriveGetSortedSubgroupNames(activePrefix);
    skuDriveState.selectedSubgroups = skuDriveState.selectedSubgroups
        .filter(subgroup => subgroupNames.includes(subgroup));

    if (skuDriveState.focusedSubgroup && !subgroupNames.includes(skuDriveState.focusedSubgroup)) {
        skuDriveState.focusedSubgroup = null;
    }
}

function skuDrivePersistViewSettings() {
    skuDriveStore('zoom', skuDriveState.zoom);
    skuDriveStore('nameScale', skuDriveState.nameScale);
    skuDriveStore('overlayCountScale', skuDriveState.overlayCountScale);
    skuDriveStore('singleMode', skuDriveState.singleSubgroupMode);
    skuDriveStore('showAll', skuDriveState.showAllFiles);
    skuDriveStore('match', skuDriveState.groupMatchingFiles);
}

function skuDriveSetShowAllFiles(value) {
    skuDriveState.showAllFiles = !!value;
    skuDrivePersistViewSettings();
}

function skuDriveSetSingleSubgroupMode(value) {
    skuDriveState.singleSubgroupMode = !!value;

    if (skuDriveState.singleSubgroupMode && skuDriveState.selectedSubgroups.length > 1) {
        skuDriveState.selectedSubgroups = skuDriveState.selectedSubgroups.slice(0, 1);
    }

    skuDrivePersistViewSettings();
}

function skuDriveChangeZoom(delta) {
    skuDriveState.zoom = skuDriveClamp(
        Number((skuDriveState.zoom + delta).toFixed(2)),
        SKU_DRIVE_MIN_SCALE,
        SKU_DRIVE_MAX_GRID_SCALE
    );
    skuDrivePersistViewSettings();
    applySkuDriveGridStyle();
    updateSkuDriveTopbar();
}

function skuDriveChangeNameScale(delta) {
    skuDriveState.nameScale = skuDriveClamp(
        Number((skuDriveState.nameScale + delta).toFixed(2)),
        SKU_DRIVE_MIN_SCALE,
        SKU_DRIVE_MAX_NAME_SCALE
    );
    skuDrivePersistViewSettings();
    applySkuDriveGridStyle();
    updateSkuDriveTopbar();
}

function skuDriveChangeOverlayScale(value) {
    skuDriveState.overlayCountScale = skuDriveClamp(
        Number(Number(value).toFixed(2)),
        SKU_DRIVE_MIN_OVERLAY_SCALE,
        SKU_DRIVE_MAX_OVERLAY_SCALE
    );
    skuDrivePersistViewSettings();
    applySkuDriveGridStyle();
    updateSkuDriveTopbar();
}

function applySkuDriveGridStyle() {
    if (!skuDrivePdfGrid) return;

    const combinedNameScale = Number((skuDriveState.zoom * skuDriveState.nameScale).toFixed(2));
    skuDrivePdfGrid.style.setProperty('--card-scale', String(skuDriveState.zoom));
    skuDrivePdfGrid.style.setProperty('--name-scale', String(skuDriveState.nameScale));
    skuDrivePdfGrid.style.setProperty('--combined-name-scale', String(combinedNameScale));
    skuDrivePdfGrid.style.setProperty('--overlay-count-scale', String(skuDriveState.overlayCountScale));
}

function updateSkuDriveTopbar() {
    const queueCount = skuDriveGetQueueCopies().length;
    const zoomPercent = Math.round(skuDriveState.zoom * 100);
    const namePercent = Math.round(skuDriveState.nameScale * 100);
    const overlayPercent = Math.round(skuDriveState.overlayCountScale * 100);

    if (skuDriveZoomValue) skuDriveZoomValue.textContent = `${zoomPercent}%`;
    if (skuDriveNameValue) skuDriveNameValue.textContent = `${namePercent}%`;
    if (skuDriveOverlayValue) skuDriveOverlayValue.textContent = `${overlayPercent}%`;

    if (skuDriveZoomOutBtn) skuDriveZoomOutBtn.disabled = skuDriveState.zoom <= SKU_DRIVE_MIN_SCALE;
    if (skuDriveZoomInBtn) skuDriveZoomInBtn.disabled = skuDriveState.zoom >= SKU_DRIVE_MAX_GRID_SCALE;
    if (skuDriveNameOutBtn) skuDriveNameOutBtn.disabled = skuDriveState.nameScale <= SKU_DRIVE_MIN_SCALE;
    if (skuDriveNameInBtn) skuDriveNameInBtn.disabled = skuDriveState.nameScale >= SKU_DRIVE_MAX_NAME_SCALE;
    if (skuDriveOverlaySlider) skuDriveOverlaySlider.value = String(skuDriveState.overlayCountScale);
    if (skuDriveDownloadMergedBtn) skuDriveDownloadMergedBtn.disabled = skuDriveState.actionsBusy || queueCount === 0;
    if (skuDriveStockRefillBtn) skuDriveStockRefillBtn.disabled = skuDriveState.actionsBusy || skuDriveState.running || skuDriveActiveWorkflow !== (SKU_DRIVE_PRINT_REPLENISHMENT_ENABLED ? 'replenishment' : 'manufacturing');
    skuDriveUpdateWorkflowTabs();
    if (skuDriveCopyBtn) skuDriveCopyBtn.disabled = skuDriveState.selectedCardIds.size === 0;
    if (skuDrivePasteBtn) skuDrivePasteBtn.disabled = skuDriveState.clipboard.length === 0;
    if (skuDriveFullscreenBtn) skuDriveFullscreenBtn.hidden = !(skuDriveResults && !skuDriveResults.hidden);
    if (skuDriveUndoBtn) skuDriveUndoBtn.disabled = skuDriveState.undoStack.length === 0;
    if (skuDriveDeleteBtn) {
        skuDriveDeleteBtn.disabled = skuDriveState.selectedCardIds.size === 0
            && skuDriveState.selectedDroppedKeys.size === 0;
    }
    skuDriveUpdateCacheBadge();

    if (!skuDriveMeta) return;

    skuDriveMeta.innerHTML = '';
    const pills = [
        `${queueCount} cop${queueCount === 1 ? 'y' : 'ies'}`,
        skuDriveState.showAllFiles
            ? 'All files'
            : skuDriveState.selectedPrefix === SKU_DRIVE_UNCLASSIFIED_PREFIX
                ? 'unclassified'
                : skuDriveState.selectedPrefix || 'No group'
    ];

    if (skuDriveState.groupMatchingFiles) pills.push('Matched thumbnails');

    pills.forEach((text, index) => {
        const pill = document.createElement('span');
        pill.className = index === 0 ? 'sku-drive-meta-pill' : 'sku-drive-meta-pill muted';
        pill.textContent = text;
        skuDriveMeta.appendChild(pill);
    });
}

function skuDriveCreateChip(label, count, className, onClick) {
    const button = document.createElement('button');
    button.type = 'button';
    button.className = className;
    const text = document.createElement('span');
    text.textContent = label;
    const value = document.createElement('strong');
    value.textContent = String(count);
    button.append(text, value);
    button.addEventListener('click', onClick);
    return button;
}

function renderSkuDriveGroupBrowser() {
    if (!skuDrivePrefixRow || !skuDriveSubgroupWrap) return;

    const groups = skuDriveBuildGroups(skuDriveGetQueueCopies());
    const activePrefix = skuDriveGetActivePrefixGroup(groups);

    skuDrivePrefixRow.innerHTML = '';

    groups.prefixes.forEach(group => {
        const isActive = group.prefix === skuDriveState.selectedPrefix;
        const className = isActive ? 'sku-drive-prefix-chip is-active' : 'sku-drive-prefix-chip';
        skuDrivePrefixRow.appendChild(skuDriveCreateChip(
            group.prefix,
            group.fileCount,
            className,
            () => {
                skuDriveSetShowAllFiles(false);
                skuDriveState.selectedPrefix = group.prefix;
                skuDriveState.focusedSubgroup = null;
                const subgroupNames = skuDriveGetSortedSubgroupNames(group);
                skuDriveState.selectedSubgroups = skuDriveState.singleSubgroupMode
                    ? subgroupNames.slice(0, 1)
                    : subgroupNames;
                renderSkuDriveWorkspace();
            }
        ));
    });

    if (groups.unclassified.length > 0) {
        const isActive = skuDriveState.selectedPrefix === SKU_DRIVE_UNCLASSIFIED_PREFIX;
        const className = isActive ? 'sku-drive-prefix-chip is-active' : 'sku-drive-prefix-chip';
        skuDrivePrefixRow.appendChild(skuDriveCreateChip(
            'unclassified',
            groups.unclassified.length,
            className,
            () => {
                skuDriveSetShowAllFiles(false);
                skuDriveState.selectedPrefix = SKU_DRIVE_UNCLASSIFIED_PREFIX;
                skuDriveState.selectedSubgroups = [];
                skuDriveState.focusedSubgroup = null;
                renderSkuDriveWorkspace();
            }
        ));
    }

    skuDriveSubgroupWrap.innerHTML = '';
    skuDriveSubgroupWrap.classList.toggle('is-empty', !activePrefix);

    if (activePrefix) {
        const subgroupHeader = document.createElement('div');
        subgroupHeader.className = 'sku-drive-subgroup-header';

        const heading = document.createElement('h3');
        heading.textContent = activePrefix.prefix;

        const selectAllLabel = document.createElement('label');
        selectAllLabel.className = 'sku-drive-subgroup-select-all';

        const checkbox = document.createElement('input');
        checkbox.type = 'checkbox';
        const subgroupNames = skuDriveGetSortedSubgroupNames(activePrefix);
        const selectedCount = subgroupNames.filter(subgroup => skuDriveState.selectedSubgroups.includes(subgroup)).length;
        const allSelected = subgroupNames.length > 0 && selectedCount === subgroupNames.length;
        checkbox.checked = allSelected;
        checkbox.indeterminate = selectedCount > 0 && !allSelected;
        checkbox.disabled = subgroupNames.length === 0;
        checkbox.setAttribute('aria-label', `Select all subgroups in ${activePrefix.prefix}`);
        checkbox.addEventListener('change', () => skuDriveToggleAllSubgroups(subgroupNames));

        const selectAllText = document.createElement('span');
        selectAllText.textContent = 'Select all';
        selectAllLabel.append(checkbox, selectAllText);

        subgroupHeader.append(heading, selectAllLabel);
        skuDriveSubgroupWrap.appendChild(subgroupHeader);

        const subgroupRow = document.createElement('div');
        subgroupRow.className = 'sku-drive-subgroup-row';

        activePrefix.subgroups.forEach(group => {
            const isSelected = skuDriveState.selectedSubgroups.includes(group.subgroup);
            const isFocused = skuDriveState.focusedSubgroup === group.subgroup;
            const className = isSelected
                ? (isFocused ? 'sku-drive-subgroup-chip is-selected is-focused' : 'sku-drive-subgroup-chip is-selected')
                : (isFocused ? 'sku-drive-subgroup-chip is-focused' : 'sku-drive-subgroup-chip');

            subgroupRow.appendChild(skuDriveCreateChip(
                group.subgroup,
                group.files.length,
                className,
                () => skuDriveToggleSubgroup(group.subgroup)
            ));
        });

        skuDriveSubgroupWrap.appendChild(subgroupRow);
    } else if (skuDriveState.selectedPrefix === SKU_DRIVE_UNCLASSIFIED_PREFIX) {
        const empty = document.createElement('p');
        empty.textContent = 'Unclassified';
        skuDriveSubgroupWrap.appendChild(empty);
    } else {
        const empty = document.createElement('p');
        empty.textContent = 'No PDF copies loaded.';
        skuDriveSubgroupWrap.appendChild(empty);
    }

    if (skuDriveShowAllBtn) {
        skuDriveShowAllBtn.classList.toggle('is-active', skuDriveState.showAllFiles);
        skuDriveShowAllBtn.setAttribute('aria-pressed', String(skuDriveState.showAllFiles));
        skuDriveShowAllBtn.disabled = skuDriveGetQueueCopies().length === 0;
    }

    if (skuDriveSingleModeBtn) {
        skuDriveSingleModeBtn.classList.toggle('is-active', skuDriveState.singleSubgroupMode);
        skuDriveSingleModeBtn.setAttribute('aria-pressed', String(skuDriveState.singleSubgroupMode));
    }
}

function skuDriveToggleSubgroup(subgroup) {
    const groups = skuDriveBuildGroups(skuDriveGetQueueCopies());
    const activePrefix = skuDriveGetActivePrefixGroup(groups);
    if (!activePrefix) return;

    const subgroupNames = skuDriveGetSortedSubgroupNames(activePrefix);
    const allSelected = subgroupNames.length > 0
        && subgroupNames.every(name => skuDriveState.selectedSubgroups.includes(name));

    skuDriveSetShowAllFiles(false);

    if (!skuDriveState.singleSubgroupMode && allSelected) {
        skuDriveState.focusedSubgroup = skuDriveState.focusedSubgroup === subgroup ? null : subgroup;
        renderSkuDriveWorkspace();
        return;
    }

    skuDriveState.focusedSubgroup = null;

    if (skuDriveState.singleSubgroupMode) {
        skuDriveState.selectedSubgroups = skuDriveState.selectedSubgroups.includes(subgroup) ? [] : [subgroup];
    } else if (skuDriveState.selectedSubgroups.includes(subgroup)) {
        skuDriveState.selectedSubgroups = skuDriveState.selectedSubgroups
            .filter(name => name !== subgroup);
    } else {
        skuDriveState.selectedSubgroups = [...skuDriveState.selectedSubgroups, subgroup]
            .sort((left, right) => skuDriveCollator.compare(left, right));
    }

    renderSkuDriveWorkspace();
}

function skuDriveToggleAllSubgroups(subgroups) {
    if (!subgroups || subgroups.length === 0) return;

    skuDriveSetShowAllFiles(false);
    skuDriveState.focusedSubgroup = null;

    if (skuDriveState.singleSubgroupMode && subgroups.length > 1) {
        skuDriveSetSingleSubgroupMode(false);
    }

    const sortedSubgroups = [...subgroups].sort((left, right) => skuDriveCollator.compare(left, right));
    const allSelected = sortedSubgroups.every(subgroup => skuDriveState.selectedSubgroups.includes(subgroup));
    skuDriveState.selectedSubgroups = allSelected ? [] : sortedSubgroups;
    renderSkuDriveWorkspace();
}

function skuDriveBuildVisibleCards(visibleCopies) {
    if (!skuDriveState.groupMatchingFiles) {
        return visibleCopies.map(copy => ({
            id: `copy:${copy.key}`,
            copies: [copy],
            primary: copy
        }));
    }

    const cardMap = new Map();
    const cards = [];

    for (const copy of visibleCopies) {
        const cardId = `match:${copy.fileId || copy.sku}`;
        let card = cardMap.get(cardId);

        if (!card) {
            card = {
                id: cardId,
                copies: [],
                primary: copy
            };
            cardMap.set(cardId, card);
            cards.push(card);
        }

        card.copies.push(copy);
    }

    return cards;
}

function skuDriveCreateFileCard(card) {
    const primaryCopy = card.primary;
    const parsed = skuDriveGetParsedName(primaryCopy.fileName);
    const label = skuDriveFormatDisplayBaseName(skuDriveBaseName(primaryCopy.fileName))
        || skuDriveBaseName(primaryCopy.fileName);
    const prefix = parsed.classification === 'grouped' ? parsed.prefix : null;

    const cardElement = document.createElement('article');
    cardElement.className = skuDriveState.selectedCardIds.has(card.id)
        ? 'sku-drive-file-card is-selected'
        : 'sku-drive-file-card';
    cardElement.dataset.cardId = card.id;
    cardElement.draggable = true;

    const tone = skuDriveGetPrefixTone(prefix);
    cardElement.style.setProperty('--prefix-card-background', tone.background);
    cardElement.style.setProperty('--prefix-card-border', tone.border);
    cardElement.style.setProperty('--prefix-card-meta', tone.meta);
    cardElement.style.setProperty('--prefix-card-thumbnail', tone.thumbnail);

    const title = card.copies.length > 1
        ? `${label} (${card.copies.length} copies)`
        : skuDriveFormatDisplayFileName(primaryCopy.fileName);

    const thumbnailWrap = document.createElement('div');
    thumbnailWrap.className = 'sku-drive-file-thumbnail-wrap';

    const img = document.createElement('img');
    img.className = 'sku-drive-thumb sku-drive-thumb-loading';
    img.loading = 'lazy';
    img.decoding = 'async';
    img.alt = label;
    img.addEventListener('load', () => {
        img.classList.remove('sku-drive-thumb-loading');
        if (!skuDriveState.thumbCache.has(primaryCopy.fileId)) {
            skuDriveState.thumbUrlCache.set(primaryCopy.fileId, img.currentSrc || img.src);
        }
    });
    img.addEventListener('error', () => skuDriveHandleThumbnailError(img, primaryCopy.fileId, primaryCopy.sku));

    const cachedUrl = skuDriveState.thumbCache.get(primaryCopy.fileId)
        || skuDriveState.thumbUrlCache.get(primaryCopy.fileId);

    if (cachedUrl) {
        img.src = cachedUrl;
    } else {
        img.src = `https://drive.google.com/thumbnail?id=${encodeURIComponent(primaryCopy.fileId)}&sz=w300`;
    }

    thumbnailWrap.appendChild(img);

    const placeholder = document.createElement('div');
    placeholder.className = 'sku-drive-no-preview';
    placeholder.textContent = `No preview\n${primaryCopy.sku}`;
    placeholder.hidden = true;
    thumbnailWrap.appendChild(placeholder);

    if (skuDriveState.groupMatchingFiles && card.copies.length > 1) {
        const stackCount = document.createElement('span');
        stackCount.className = 'sku-drive-file-stack-count';
        stackCount.textContent = String(card.copies.length);
        thumbnailWrap.appendChild(stackCount);
    }

    const meta = document.createElement('div');
    meta.className = 'sku-drive-file-meta';
    const heading = document.createElement('h3');
    heading.textContent = label;
    heading.title = title;
    meta.appendChild(heading);
    const plan = skuDrivePodTargets && skuDrivePodTargets[skuDriveNormalizeSkuKey(primaryCopy.sku)];
    if (plan) {
        const detail = document.createElement('span');
        detail.className = 'sku-drive-pod-detail';
        detail.textContent = skuDriveActiveWorkflow === 'manufacturing'
            ? (plan.extra ? plan.actual + ' orders + ' + plan.extra + ' buffer' : plan.actual + ' orders')
            : plan.actual + ' orders · ' + plan.replenishment + ' print target';
        meta.appendChild(detail);
    }

    cardElement.append(thumbnailWrap, meta);

    cardElement.addEventListener('click', event => {
        if (event.detail > 1) return;

        const visibleCards = skuDriveState.currentCards || [];
        const cardIndex = visibleCards.findIndex(currentCard => currentCard.id === card.id);
        const isAdditive = event.ctrlKey || event.metaKey;

        if (event.shiftKey && skuDriveState.lastSelectedCardId) {
            const anchorIndex = visibleCards.findIndex(currentCard => currentCard.id === skuDriveState.lastSelectedCardId);

            if (anchorIndex !== -1 && cardIndex !== -1) {
                if (!isAdditive) skuDriveState.selectedCardIds.clear();
                const rangeStart = Math.min(anchorIndex, cardIndex);
                const rangeEnd = Math.max(anchorIndex, cardIndex);

                for (let index = rangeStart; index <= rangeEnd; index += 1) {
                    skuDriveState.selectedCardIds.add(visibleCards[index].id);
                }
            } else {
                skuDriveState.selectedCardIds.clear();
                skuDriveState.selectedCardIds.add(card.id);
            }
        } else if (isAdditive) {
            if (skuDriveState.selectedCardIds.has(card.id)) {
                skuDriveState.selectedCardIds.delete(card.id);
            } else {
                skuDriveState.selectedCardIds.add(card.id);
            }
            skuDriveState.lastSelectedCardId = card.id;
        } else {
            skuDriveState.selectedCardIds.clear();
            skuDriveState.selectedCardIds.add(card.id);
            skuDriveState.lastSelectedCardId = card.id;
        }

        skuDriveUpdateSelectionUi();
        updateSkuDriveTopbar();
    });

    cardElement.addEventListener('dblclick', () => {
        openSkuDriveFullPreview(primaryCopy.fileId, skuDriveFormatDisplayFileName(primaryCopy.fileName));
    });

    cardElement.addEventListener('dragstart', event => {
        const selectedCards = skuDriveState.selectedCardIds.has(card.id)
            ? skuDriveState.currentCards.filter(currentCard => skuDriveState.selectedCardIds.has(currentCard.id))
            : [card];
        const copyKeys = skuDrivePickCopiesToMove(selectedCards, skuDriveState.groupMatchingFiles);

        if (copyKeys.length === 0) return;

        event.dataTransfer.effectAllowed = 'move';
        event.dataTransfer.setData(SKU_DRIVE_MOVE_MIME_TYPE, JSON.stringify(copyKeys));
        event.dataTransfer.setData('text/plain', copyKeys[0]);
        cardElement.classList.add('is-dragging');
    });

    cardElement.addEventListener('dragend', () => {
        cardElement.classList.remove('is-dragging');
    });

    return cardElement;
}

const SKU_DRIVE_DEFAULT_PREFIX_TONE = {
    background: 'rgba(247, 238, 225, 0.94)',
    border: 'rgba(160, 122, 80, 0.16)',
    meta: 'rgba(255, 255, 255, 0.5)',
    thumbnail: 'linear-gradient(180deg, #f7e5d2 0%, #ecd6ba 100%)'
};

const SKU_DRIVE_PREFIX_TONE_OVERRIDES = {
    jb: {
        background: 'rgba(252, 226, 226, 0.96)',
        border: 'rgba(208, 112, 112, 0.26)',
        meta: 'rgba(255, 244, 244, 0.72)',
        thumbnail: 'linear-gradient(180deg, #fde7e7 0%, #f4d0d0 100%)'
    },
    'jb-ch': {
        background: 'rgba(228, 245, 226, 0.96)',
        border: 'rgba(114, 168, 112, 0.24)',
        meta: 'rgba(244, 252, 244, 0.74)',
        thumbnail: 'linear-gradient(180deg, #ebf8e8 0%, #d4ebcf 100%)'
    }
};

const SKU_DRIVE_PREFIX_TONES = [
    {
        background: 'rgba(240, 233, 253, 0.95)',
        border: 'rgba(132, 118, 188, 0.22)',
        meta: 'rgba(248, 245, 255, 0.72)',
        thumbnail: 'linear-gradient(180deg, #f0ecfb 0%, #e1d9f3 100%)'
    },
    {
        background: 'rgba(225, 241, 251, 0.95)',
        border: 'rgba(104, 149, 186, 0.22)',
        meta: 'rgba(242, 249, 255, 0.74)',
        thumbnail: 'linear-gradient(180deg, #e8f4fb 0%, #d4e7f2 100%)'
    },
    {
        background: 'rgba(253, 239, 219, 0.95)',
        border: 'rgba(201, 150, 81, 0.22)',
        meta: 'rgba(255, 247, 235, 0.74)',
        thumbnail: 'linear-gradient(180deg, #faefd9 0%, #f0ddbb 100%)'
    },
    {
        background: 'rgba(252, 231, 244, 0.95)',
        border: 'rgba(189, 112, 157, 0.22)',
        meta: 'rgba(255, 244, 250, 0.74)',
        thumbnail: 'linear-gradient(180deg, #fce7f3 0%, #f4d5e7 100%)'
    },
    {
        background: 'rgba(234, 246, 236, 0.95)',
        border: 'rgba(116, 170, 124, 0.22)',
        meta: 'rgba(245, 252, 246, 0.74)',
        thumbnail: 'linear-gradient(180deg, #eaf7ea 0%, #d8ecd8 100%)'
    },
    {
        background: 'rgba(247, 238, 225, 0.95)',
        border: 'rgba(169, 129, 89, 0.22)',
        meta: 'rgba(255, 249, 241, 0.74)',
        thumbnail: 'linear-gradient(180deg, #f8efdf 0%, #ecdbc1 100%)'
    }
];

function skuDriveNormalizePrefixKey(prefix) {
    return (prefix || 'unclassified').toLowerCase().replace(/-+$/u, '');
}

function skuDriveHashPrefix(prefixKey) {
    let hash = 0;

    for (const character of prefixKey) {
        hash = (hash * 31 + character.charCodeAt(0)) >>> 0;
    }

    return hash;
}

function skuDriveGetPrefixTone(prefix) {
    const normalizedPrefix = skuDriveNormalizePrefixKey(prefix);
    const overriddenTone = SKU_DRIVE_PREFIX_TONE_OVERRIDES[normalizedPrefix];

    if (overriddenTone) return overriddenTone;

    return SKU_DRIVE_PREFIX_TONES[skuDriveHashPrefix(normalizedPrefix) % SKU_DRIVE_PREFIX_TONES.length]
        || SKU_DRIVE_DEFAULT_PREFIX_TONE;
}

function skuDriveUpdateSelectionUi() {
    if (skuDriveSelectionCount) {
        const selectedCount = skuDriveState.selectedCardIds.size;
        skuDriveSelectionCount.textContent = selectedCount > 0 ? `${selectedCount} selected` : '';
    }

    if (skuDriveCopyBtn) {
        skuDriveCopyBtn.disabled = skuDriveState.selectedCardIds.size === 0;
    }

    if (skuDriveDeleteBtn) {
        skuDriveDeleteBtn.disabled = skuDriveState.selectedCardIds.size === 0
            && skuDriveState.selectedDroppedKeys.size === 0;
    }

    skuDriveState.cardElements.forEach((element, cardId) => {
        element.classList.toggle('is-selected', skuDriveState.selectedCardIds.has(cardId));
    });
}

function skuDriveUpdateFileHeader(cards, visibleCopies) {
    if (skuDriveFileHeading) {
        skuDriveFileHeading.textContent = skuDriveState.groupMatchingFiles
            ? `${cards.length} visible thumbnail${cards.length === 1 ? '' : 's'}`
            : `${cards.length} visible PDF${cards.length === 1 ? '' : 's'}`;
    }

    if (skuDriveFileSecondary) {
        const showSecondary = skuDriveState.groupMatchingFiles && cards.length !== visibleCopies.length;
        skuDriveFileSecondary.hidden = !showSecondary;
        skuDriveFileSecondary.textContent = showSecondary
            ? `${visibleCopies.length} PDFs represented`
            : '';
    }

    if (skuDriveMatchBtn) {
        skuDriveMatchBtn.classList.toggle('is-active', skuDriveState.groupMatchingFiles);
        skuDriveMatchBtn.setAttribute('aria-pressed', String(skuDriveState.groupMatchingFiles));
        skuDriveMatchBtn.disabled = visibleCopies.length === 0;
    }

    if (skuDriveSelectionCount) {
        const selectedCount = skuDriveState.selectedCardIds.size;
        skuDriveSelectionCount.textContent = selectedCount > 0 ? `${selectedCount} selected` : '';
    }
}

function renderPdfGrid() {
    if (!skuDrivePdfGrid) return;

    applySkuDriveGridStyle();

    const groups = skuDriveBuildGroups(skuDriveGetQueueCopies());
    const visibleCopies = skuDriveGetVisibleCopies(groups);
    const cards = skuDriveBuildVisibleCards(visibleCopies);
    const cardIds = new Set(cards.map(card => card.id));

    skuDriveState.selectedCardIds.forEach(cardId => {
        if (!cardIds.has(cardId)) skuDriveState.selectedCardIds.delete(cardId);
    });

    skuDriveState.currentCards = cards;
    skuDriveState.cardElements = new Map();
    skuDrivePdfGrid.innerHTML = '';

    skuDriveUpdateFileHeader(cards, visibleCopies);

    if (cards.length === 0) {
        const empty = document.createElement('div');
        empty.className = 'sku-drive-empty';

        if (skuDriveState.showAllFiles) {
            empty.textContent = 'No PDF copies in the print queue.';
        } else if (skuDriveState.selectedPrefix === SKU_DRIVE_UNCLASSIFIED_PREFIX) {
            empty.textContent = 'No unclassified PDF copies.';
        } else if (skuDriveState.selectedPrefix && skuDriveState.selectedSubgroups.length === 0) {
            empty.textContent = 'Select one or more subgroups to see PDFs.';
        } else {
            empty.textContent = 'No PDFs match the current section selection.';
        }

        skuDrivePdfGrid.appendChild(empty);
        return;
    }

    cards.forEach(card => {
        const cardElement = skuDriveCreateFileCard(card);
        skuDriveState.cardElements.set(card.id, cardElement);
        skuDrivePdfGrid.appendChild(cardElement);
    });
}

function getLocalSkuDrivePointerPosition(clientX, clientY) {
    if (!skuDrivePdfGrid) return null;

    const gridRect = skuDrivePdfGrid.getBoundingClientRect();
    return {
        x: clientX - gridRect.left + skuDrivePdfGrid.scrollLeft,
        y: clientY - gridRect.top + skuDrivePdfGrid.scrollTop
    };
}

function skuDriveHandleGridMouseDown(event) {
    if (!skuDrivePdfGrid || event.button !== 0) return;
    const eventTarget = event.target instanceof Element ? event.target : null;
    if (eventTarget && eventTarget.closest('.sku-drive-file-card')) return;

    const pointer = getLocalSkuDrivePointerPosition(event.clientX, event.clientY);
    if (!pointer) return;

    const additive = event.ctrlKey || event.metaKey;

    if (!additive) {
        skuDriveState.selectedCardIds.clear();
        skuDriveState.lastSelectedCardId = null;
        skuDriveUpdateSelectionUi();
    }

    const selectionBox = {
        additive,
        baseSelection: new Set(additive ? skuDriveState.selectedCardIds : []),
        startX: pointer.x,
        startY: pointer.y,
        currentX: pointer.x,
        currentY: pointer.y
    };

    const boxElement = document.createElement('div');
    boxElement.className = 'sku-drive-selection-box';
    skuDrivePdfGrid.appendChild(boxElement);

    function updateSelectionBox() {
        const left = Math.min(selectionBox.startX, selectionBox.currentX);
        const top = Math.min(selectionBox.startY, selectionBox.currentY);
        const width = Math.abs(selectionBox.currentX - selectionBox.startX);
        const height = Math.abs(selectionBox.currentY - selectionBox.startY);
        boxElement.style.left = `${left}px`;
        boxElement.style.top = `${top}px`;
        boxElement.style.width = `${width}px`;
        boxElement.style.height = `${height}px`;
    }

    function updateSelectionFromBox() {
        if (!skuDrivePdfGrid) return;

        const gridRect = skuDrivePdfGrid.getBoundingClientRect();
        const left = Math.min(selectionBox.startX, selectionBox.currentX);
        const top = Math.min(selectionBox.startY, selectionBox.currentY);
        const right = Math.max(selectionBox.startX, selectionBox.currentX);
        const bottom = Math.max(selectionBox.startY, selectionBox.currentY);
        const nextSelection = new Set(selectionBox.additive ? selectionBox.baseSelection : []);

        skuDriveState.currentCards.forEach(card => {
            const cardElement = skuDriveState.cardElements.get(card.id);
            if (!cardElement) return;

            const cardRect = cardElement.getBoundingClientRect();
            const cardLeft = cardRect.left - gridRect.left + skuDrivePdfGrid.scrollLeft;
            const cardTop = cardRect.top - gridRect.top + skuDrivePdfGrid.scrollTop;
            const cardRight = cardLeft + cardRect.width;
            const cardBottom = cardTop + cardRect.height;
            const intersects = !(
                right < cardLeft
                || left > cardRight
                || bottom < cardTop
                || top > cardBottom
            );

            if (intersects) nextSelection.add(card.id);
        });

        skuDriveState.selectedCardIds = nextSelection;
        skuDriveUpdateSelectionUi();
    }

    function handleMouseMove(moveEvent) {
        const nextPointer = getLocalSkuDrivePointerPosition(moveEvent.clientX, moveEvent.clientY);
        if (!nextPointer) return;

        selectionBox.currentX = nextPointer.x;
        selectionBox.currentY = nextPointer.y;
        updateSelectionBox();
        updateSelectionFromBox();
    }

    function handleMouseUp() {
        window.removeEventListener('mousemove', handleMouseMove);
        window.removeEventListener('mouseup', handleMouseUp);
        boxElement.remove();
    }

    updateSelectionBox();
    window.addEventListener('mousemove', handleMouseMove);
    window.addEventListener('mouseup', handleMouseUp);
    event.preventDefault();
}

function skuDriveCloneWorkspaceState(state) {
    return {
        expandedPdfs: (state.expandedPdfs || []).map(copy => ({ ...copy })),
        movedCopyKeys: [...(state.movedCopyKeys || [])],
        moveBatches: (state.moveBatches || []).map(batch => ({
            keys: [...(batch.keys || [])],
            labels: [...(batch.labels || [])]
        })),
        copyCounter: Number(state.copyCounter) || 0
    };
}

function skuDrivePushUndoSnapshot(stack, snapshot, max) {
    const limit = Math.max(1, Number(max) || 30);
    const nextStack = Array.isArray(stack) ? stack.slice() : [];
    nextStack.push(snapshot);
    while (nextStack.length > limit) nextStack.shift();
    return nextStack;
}

function skuDriveFormatPrefetchStatus(done, total) {
    if (!total) return '';
    return done >= total ? 'Ready' : `Cached ${done}/${total}`;
}

function skuDriveRecordUndo() {
    skuDriveState.undoStack = skuDrivePushUndoSnapshot(
        skuDriveState.undoStack,
        skuDriveCloneWorkspaceState(skuDriveState),
        SKU_DRIVE_UNDO_LIMIT
    );
}

function skuDriveUndo() {
    if (skuDriveState.running || skuDriveState.actionsBusy) return;
    const snapshot = skuDriveState.undoStack.pop();

    if (!snapshot) {
        skuDriveSetActionStatus('Nothing to undo.');
        updateSkuDriveTopbar();
        return;
    }

    skuDriveState.expandedPdfs = snapshot.expandedPdfs.map(copy => ({ ...copy }));
    skuDriveState.movedCopyKeys = new Set(snapshot.movedCopyKeys);
    skuDriveState.moveBatches = snapshot.moveBatches;
    skuDriveState.copyCounter = snapshot.copyCounter;
    skuDriveState.selectedCardIds.clear();
    skuDriveState.selectedDroppedKeys.clear();
    skuDriveState.lastSelectedCardId = null;
    skuDriveState.lastDroppedKey = null;
    skuDriveEnsureSelectionValid();
    renderSkuDriveWorkspace();
    skuDriveSaveWorkspace();
    skuDriveSetActionStatus('Undone.');
}

function skuDriveDeleteSelectedCards() {
    const selectedCards = skuDriveGetSelectedCards();

    if (selectedCards.length === 0) {
        skuDriveSetActionStatus('Select cards to delete.', true);
        return;
    }

    const deleteKeys = new Set();
    selectedCards.forEach(card => (card.copies || []).forEach(copy => deleteKeys.add(copy.key)));
    if (deleteKeys.size === 0) return;

    skuDriveRecordUndo();
    skuDriveState.expandedPdfs = skuDriveState.expandedPdfs.filter(copy => !deleteKeys.has(copy.key));
    deleteKeys.forEach(key => skuDriveState.movedCopyKeys.delete(key));
    skuDriveState.moveBatches = skuDriveState.moveBatches
        .map(batch => ({ ...batch, keys: batch.keys.filter(key => !deleteKeys.has(key)) }))
        .filter(batch => batch.keys.length > 0);
    skuDriveState.selectedCardIds.clear();
    skuDriveState.lastSelectedCardId = null;
    skuDriveEnsureSelectionValid();
    renderSkuDriveWorkspace();
    skuDriveSaveWorkspace();
    skuDriveSetActionStatus(`Deleted ${deleteKeys.size} file${deleteKeys.size === 1 ? '' : 's'} (Ctrl+Z to undo)`);
}

function skuDriveDeleteSelection() {
    if (skuDriveState.running || skuDriveState.actionsBusy) return;
    if (skuDriveState.selectedCardIds.size > 0) {
        skuDriveDeleteSelectedCards();
        return;
    }

    if (skuDriveState.selectedDroppedKeys.size > 0) {
        skuDriveDeleteDroppedKeys([...skuDriveState.selectedDroppedKeys]);
    }
}

function skuDriveGetDroppedCopies() {
    return skuDriveState.expandedPdfs.filter(copy => skuDriveState.movedCopyKeys.has(copy.key));
}

function skuDrivePruneDroppedSelection() {
    const droppedKeys = new Set(skuDriveGetDroppedCopies().map(copy => copy.key));
    [...skuDriveState.selectedDroppedKeys].forEach(key => {
        if (!droppedKeys.has(key)) skuDriveState.selectedDroppedKeys.delete(key);
    });
}

function skuDriveMoveCopiesByKeys(copyKeys) {
    if (skuDriveState.running || skuDriveState.actionsBusy) return;
    const queueCopies = skuDriveGetQueueCopies();
    const queueKeys = new Set(queueCopies.map(copy => copy.key));
    const uniqueKeys = [...new Set((copyKeys || []).filter(key => queueKeys.has(key)))];

    if (uniqueKeys.length === 0) return;

    skuDriveRecordUndo();

    const labels = [];
    const movedKeys = [];

    uniqueKeys.forEach(key => {
        const copy = queueCopies.find(item => item.key === key);
        if (!copy) return;

        skuDriveState.movedCopyKeys.add(key);
        movedKeys.push(key);

        const label = skuDriveFormatDisplayFileName(copy.fileName);
        if (!labels.includes(label)) labels.push(label);
    });

    if (movedKeys.length === 0) return;

    skuDriveState.moveBatches.push({ keys: movedKeys, labels });
    skuDriveState.selectedCardIds.clear();
    skuDriveState.lastSelectedCardId = null;
    skuDriveEnsureSelectionValid();
    renderSkuDriveWorkspace();
    skuDriveSaveWorkspace();
}

function skuDriveUndoLastMove() {
    const lastBatch = skuDriveState.moveBatches.pop();
    if (!lastBatch) return;

    lastBatch.keys.forEach(key => skuDriveState.movedCopyKeys.delete(key));
    skuDriveState.selectedDroppedKeys.clear();
    skuDriveEnsureSelectionValid();
    renderSkuDriveWorkspace();
    skuDriveSaveWorkspace();
}

function skuDriveRestoreDroppedKeys(keys) {
    if (skuDriveState.running || skuDriveState.actionsBusy) return;
    const restoreKeys = new Set(keys || []);
    if (restoreKeys.size === 0) return;

    skuDriveRecordUndo();

    restoreKeys.forEach(key => {
        skuDriveState.movedCopyKeys.delete(key);
        skuDriveState.selectedDroppedKeys.delete(key);
    });
    skuDriveEnsureSelectionValid();
    renderSkuDriveWorkspace();
    skuDriveSaveWorkspace();
}

function skuDriveDeleteDroppedKeys(keys) {
    if (skuDriveState.running || skuDriveState.actionsBusy) return;
    const deleteKeys = new Set(keys || []);
    if (deleteKeys.size === 0) return;

    skuDriveRecordUndo();

    skuDriveState.expandedPdfs = skuDriveState.expandedPdfs.filter(copy => !deleteKeys.has(copy.key));
    deleteKeys.forEach(key => {
        skuDriveState.movedCopyKeys.delete(key);
        skuDriveState.selectedDroppedKeys.delete(key);
    });
    skuDriveState.moveBatches = skuDriveState.moveBatches
        .map(batch => ({ ...batch, keys: batch.keys.filter(key => !deleteKeys.has(key)) }))
        .filter(batch => batch.keys.length > 0);
    skuDriveEnsureSelectionValid();
    renderSkuDriveWorkspace();
    skuDriveSaveWorkspace();
    skuDriveSetActionStatus(`Deleted ${deleteKeys.size} dropped file${deleteKeys.size === 1 ? '' : 's'} (Ctrl+Z to undo)`);
    if (skuDriveDroppedView && !skuDriveDroppedView.hidden) skuDriveDroppedView.focus();
}

function skuDriveHandleDroppedRowClick(event, key, droppedCopies) {
    if (skuDriveState.suppressDroppedClick) return;

    const keys = droppedCopies.map(copy => copy.key);
    const anchorKey = skuDriveState.lastDroppedKey;

    if (event.shiftKey && anchorKey && keys.includes(anchorKey)) {
        const startIndex = keys.indexOf(anchorKey);
        const endIndex = keys.indexOf(key);
        const from = Math.min(startIndex, endIndex);
        const to = Math.max(startIndex, endIndex);

        if (!(event.ctrlKey || event.metaKey)) skuDriveState.selectedDroppedKeys.clear();
        keys.slice(from, to + 1).forEach(rangeKey => skuDriveState.selectedDroppedKeys.add(rangeKey));
    } else {
        if (skuDriveState.selectedDroppedKeys.has(key)) {
            skuDriveState.selectedDroppedKeys.delete(key);
        } else {
            skuDriveState.selectedDroppedKeys.add(key);
        }
        skuDriveState.lastDroppedKey = key;
    }

    renderSkuDriveMoveZone();
    if (skuDriveDroppedView) skuDriveDroppedView.focus();
}

function skuDriveHandleDroppedMouseDown(event) {
    if (!skuDriveDroppedView || event.button !== 0) return;

    const target = event.target instanceof Element ? event.target : null;
    if (!target) return;

    const list = skuDriveDroppedView.querySelector('.sku-drive-dropped-list');
    if (!list) return;

    if (target.closest('input, button, a, select, label')) return;
    if (target.closest('[class*="toolbar"]')) return;
    if (target.closest('.sku-drive-dropped-item[draggable="true"]')) return;

    const additive = event.ctrlKey || event.metaKey || event.shiftKey;
    const baseSelection = new Set(additive ? skuDriveState.selectedDroppedKeys : []);
    const startX = event.clientX;
    const startY = event.clientY;
    let dragging = false;
    let boxElement = null;

    function handleMouseMove(moveEvent) {
        const deltaX = moveEvent.clientX - startX;
        const deltaY = moveEvent.clientY - startY;

        if (!dragging && Math.abs(deltaX) < 4 && Math.abs(deltaY) < 4) return;

        if (!dragging) {
            dragging = true;
            boxElement = document.createElement('div');
            boxElement.className = 'sku-drive-selection-box sku-drive-dropped-selection-box';
            skuDriveDroppedView.appendChild(boxElement);
        }

        moveEvent.preventDefault();

        const viewRect = skuDriveDroppedView.getBoundingClientRect();
        if (moveEvent.clientY < viewRect.top + 30) {
            skuDriveDroppedView.scrollTop -= 18;
        } else if (moveEvent.clientY > viewRect.bottom - 30) {
            skuDriveDroppedView.scrollTop += 18;
        }

        const left = Math.min(startX, moveEvent.clientX);
        const top = Math.min(startY, moveEvent.clientY);
        const right = Math.max(startX, moveEvent.clientX);
        const bottom = Math.max(startY, moveEvent.clientY);

        boxElement.style.left = `${left}px`;
        boxElement.style.top = `${top}px`;
        boxElement.style.width = `${right - left}px`;
        boxElement.style.height = `${bottom - top}px`;

        const nextSelection = new Set(baseSelection);

        list.querySelectorAll('.sku-drive-dropped-item').forEach(row => {
            const rect = row.getBoundingClientRect();
            const hit = !(right < rect.left || left > rect.right || bottom < rect.top || top > rect.bottom);
            const rowKey = row.dataset.key;

            if (hit && rowKey) nextSelection.add(rowKey);

            const isSelected = !!rowKey && nextSelection.has(rowKey);
            row.classList.toggle('is-selected', isSelected);
            const checkbox = row.querySelector('input[type="checkbox"]');
            if (checkbox) checkbox.checked = isSelected;
        });

        skuDriveState.selectedDroppedKeys = nextSelection;
    }

    function handleMouseUp() {
        window.removeEventListener('mousemove', handleMouseMove);
        window.removeEventListener('mouseup', handleMouseUp);
        if (boxElement) boxElement.remove();

        if (dragging) {
            skuDriveState.suppressDroppedClick = true;
            setTimeout(() => {
                skuDriveState.suppressDroppedClick = false;
            }, 0);
            renderSkuDriveMoveZone();
            skuDriveDroppedView.focus();
        }
    }

    event.preventDefault();
    skuDriveDroppedView.focus();
    window.addEventListener('mousemove', handleMouseMove);
    window.addEventListener('mouseup', handleMouseUp);
}

function skuDriveCreateDroppedThumbnail(copy) {
    const thumb = document.createElement('img');
    thumb.className = 'sku-drive-dropped-thumb';
    thumb.alt = skuDriveFormatDisplayBaseName(skuDriveBaseName(copy.fileName)) || skuDriveBaseName(copy.fileName);
    thumb.loading = 'lazy';

    const cachedUrl = skuDriveState.thumbCache.get(copy.fileId)
        || skuDriveState.thumbUrlCache.get(copy.fileId);

    thumb.src = cachedUrl || `https://drive.google.com/thumbnail?id=${encodeURIComponent(copy.fileId)}&sz=w120`;
    thumb.addEventListener('error', () => {
        thumb.classList.add('is-missing');
        thumb.removeAttribute('src');
    });

    return thumb;
}

function renderSkuDriveDroppedView(droppedCopies) {
    if (!skuDriveDroppedView) return;

    skuDriveDroppedView.innerHTML = '';

    const toolbar = document.createElement('div');
    toolbar.className = 'sku-drive-dropped-toolbar';

    const allSelected = droppedCopies.length > 0
        && droppedCopies.every(copy => skuDriveState.selectedDroppedKeys.has(copy.key));

    const selectAllBtn = document.createElement('button');
    selectAllBtn.type = 'button';
    selectAllBtn.className = 'sku-drive-mode-toggle';
    selectAllBtn.textContent = allSelected ? 'Deselect all' : 'Select all';
    selectAllBtn.disabled = droppedCopies.length === 0;
    selectAllBtn.addEventListener('click', () => {
        droppedCopies.forEach(copy => {
            if (allSelected) {
                skuDriveState.selectedDroppedKeys.delete(copy.key);
            } else {
                skuDriveState.selectedDroppedKeys.add(copy.key);
            }
        });
        renderSkuDriveMoveZone();
        if (skuDriveDroppedView) skuDriveDroppedView.focus();
    });

    const selectedKeys = [...skuDriveState.selectedDroppedKeys];

    const restoreBtn = document.createElement('button');
    restoreBtn.type = 'button';
    restoreBtn.className = 'sku-drive-mode-toggle';
    restoreBtn.textContent = 'Restore';
    restoreBtn.disabled = selectedKeys.length === 0;
    restoreBtn.addEventListener('click', () => skuDriveRestoreDroppedKeys([...skuDriveState.selectedDroppedKeys]));

    const deleteBtn = document.createElement('button');
    deleteBtn.type = 'button';
    deleteBtn.className = 'sku-drive-mode-toggle sku-drive-danger-toggle';
    deleteBtn.textContent = 'Delete';
    deleteBtn.disabled = selectedKeys.length === 0;
    deleteBtn.addEventListener('click', () => skuDriveDeleteDroppedKeys([...skuDriveState.selectedDroppedKeys]));

    toolbar.append(selectAllBtn, restoreBtn, deleteBtn);
    skuDriveDroppedView.appendChild(toolbar);

    if (droppedCopies.length === 0) {
        const empty = document.createElement('p');
        empty.className = 'sku-drive-dropped-empty';
        empty.textContent = 'No dropped files.';
        skuDriveDroppedView.appendChild(empty);
        return;
    }

    const list = document.createElement('div');
    list.className = 'sku-drive-dropped-list';

    droppedCopies.forEach(copy => {
        const isSelected = skuDriveState.selectedDroppedKeys.has(copy.key);
        const row = document.createElement('div');
        row.className = isSelected ? 'sku-drive-dropped-item is-selected' : 'sku-drive-dropped-item';
        row.tabIndex = 0;
        row.dataset.key = copy.key;

        const checkbox = document.createElement('input');
        checkbox.type = 'checkbox';
        checkbox.checked = isSelected;
        checkbox.setAttribute('aria-label', `Select ${copy.fileName}`);
        checkbox.addEventListener('click', event => event.stopPropagation());
        checkbox.addEventListener('change', () => {
            if (checkbox.checked) {
                skuDriveState.selectedDroppedKeys.add(copy.key);
            } else {
                skuDriveState.selectedDroppedKeys.delete(copy.key);
            }
            skuDriveState.lastDroppedKey = copy.key;
            renderSkuDriveMoveZone();
            if (skuDriveDroppedView) skuDriveDroppedView.focus();
        });

        const thumbWrap = document.createElement('div');
        thumbWrap.className = 'sku-drive-dropped-thumb-wrap';
        thumbWrap.appendChild(skuDriveCreateDroppedThumbnail(copy));

        const label = document.createElement('span');
        label.className = 'sku-drive-dropped-name';
        label.textContent = skuDriveFormatDisplayFileName(copy.fileName);
        label.title = skuDriveFormatDisplayFileName(copy.fileName);

        row.append(checkbox, thumbWrap, label);
        row.addEventListener('click', event => skuDriveHandleDroppedRowClick(event, copy.key, droppedCopies));
        row.addEventListener('keydown', event => {
            if (event.key !== 'Enter' && event.key !== ' ') return;
            event.preventDefault();
            row.click();
        });

        list.appendChild(row);
    });

    skuDriveDroppedView.appendChild(list);
}

function renderSkuDriveMoveZone() {
    if (!skuDriveMovePrompt || !skuDriveDroppedTitle) return;

    const droppedCopies = skuDriveGetDroppedCopies();
    const droppedCount = droppedCopies.length;

    skuDriveDroppedTitle.textContent = `Dropped folder (${droppedCount})`;
    skuDriveApplyDroppedOpenLayout();
    skuDrivePruneDroppedSelection();

    if (skuDriveDeleteBtn) {
        skuDriveDeleteBtn.disabled = skuDriveState.selectedCardIds.size === 0
            && skuDriveState.selectedDroppedKeys.size === 0;
    }

    if (skuDriveDroppedOpenBtn) {
        skuDriveDroppedOpenBtn.textContent = skuDriveState.droppedViewOpen ? 'Close' : 'Open';
        skuDriveDroppedOpenBtn.setAttribute('aria-pressed', String(skuDriveState.droppedViewOpen));
        skuDriveDroppedOpenBtn.disabled = droppedCount === 0 && !skuDriveState.droppedViewOpen;
    }

    if (!skuDriveDroppedView) return;

    if (!skuDriveState.droppedViewOpen) {
        skuDriveDroppedView.hidden = true;
        skuDriveDroppedView.innerHTML = '';
        skuDriveMovePrompt.hidden = false;
        skuDriveMovePrompt.textContent = droppedCount > 0
            ? `${droppedCount} file${droppedCount === 1 ? '' : 's'} in the dropped folder.`
            : 'Drag a PDF card here.';
        return;
    }

    skuDriveMovePrompt.hidden = true;
    skuDriveDroppedView.hidden = false;
    renderSkuDriveDroppedView(droppedCopies);
}

function skuDriveToggleDroppedView() {
    skuDriveState.droppedViewOpen = !skuDriveState.droppedViewOpen;
    renderSkuDriveMoveZone();

    if (skuDriveState.droppedViewOpen && skuDriveDroppedView) {
        skuDriveDroppedView.focus();
    }
}

function skuDriveGetSelectedCards() {
    return (skuDriveState.currentCards || [])
        .filter(card => skuDriveState.selectedCardIds.has(card.id));
}

function skuDriveCopySelectedCards() {
    if (SKU_DRIVE_PRINT_REPLENISHMENT_ENABLED && skuDrivePodTargets) { skuDriveSetActionStatus('Automatic quantities: use Undo to restore removed items.'); return; }
    const selectedCards = skuDriveGetSelectedCards();

    if (selectedCards.length === 0) {
        skuDriveSetActionStatus('Select cards to copy.', true);
        return;
    }

    const entries = selectedCards.map(card => ({
        sku: card.primary.sku,
        fileId: card.primary.fileId,
        fileName: card.primary.fileName,
        count: card.copies.length
    }));

    skuDriveState.clipboard = entries;
    const totalCopies = entries.reduce((total, entry) => total + entry.count, 0);

    if (skuDrivePasteBtn) skuDrivePasteBtn.disabled = false;
    skuDriveSetActionStatus(`Copied ${totalCopies} file${totalCopies === 1 ? '' : 's'}`);
}

function skuDrivePasteClipboard() {
    if (skuDriveState.actionsBusy || skuDriveState.running) return;
    if (SKU_DRIVE_PRINT_REPLENISHMENT_ENABLED && skuDrivePodTargets) { skuDriveSetActionStatus('Automatic quantities: doubling is not needed.'); return; }
    const entries = skuDriveState.clipboard;

    if (!entries || entries.length === 0) {
        skuDriveSetActionStatus('Nothing to paste.', true);
        return;
    }

    const nextIndexBySku = skuDriveGetNextCopyIndexBySku(skuDriveState.expandedPdfs);
    const pastedCopies = skuDriveComputePasteCopies(entries, nextIndexBySku);
    if (pastedCopies.length === 0) return;

    skuDriveRecordUndo();

    pastedCopies.forEach(copy => {
        skuDriveState.copyCounter += 1;
        skuDriveState.expandedPdfs.push({
            sku: copy.sku,
            copyIndex: copy.copyIndex,
            fileId: copy.fileId,
            fileName: copy.fileName,
            thumbnailUrl: null,
            key: `copy-${skuDriveState.copyCounter}-${copy.fileId}-${copy.copyIndex}`
        });
    });

    skuDriveEnsureSelectionValid();
    renderSkuDriveWorkspace();
    skuDriveSaveWorkspace();
    skuDriveSetActionStatus(`Pasted ${pastedCopies.length} file${pastedCopies.length === 1 ? '' : 's'}`);
}

function skuDriveIsTabActive() {
    const content = document.getElementById('sku-drive-automation-tab-content');
    return !!(content && content.classList.contains('active'));
}

function skuDriveIsEditableTarget(target) {
    if (!target || !(target instanceof Element)) return false;

    const tagName = target.tagName;
    if (tagName === 'INPUT' || tagName === 'TEXTAREA' || tagName === 'SELECT') return true;

    return target.isContentEditable || !!target.closest('[contenteditable="true"]');
}

function skuDriveHandleKeydown(event) {
    if (!skuDriveIsTabActive()) return;

    if (event.key === 'Escape' && skuDriveState.previewElement) {
        event.preventDefault();
        event.stopPropagation();
        skuDriveClosePreview();
        return;
    }

    if (event.key === 'Escape' && skuDriveIsFallbackFullscreen()) {
        event.preventDefault();
        skuDriveExitFullscreen();
        return;
    }

    if (skuDriveIsEditableTarget(event.target)) return;

    const hasModifier = event.ctrlKey || event.metaKey;
    const key = String(event.key || '').toLowerCase();

    if (hasModifier && key === 'c') {
        if (skuDriveState.selectedCardIds.size === 0) return;
        event.preventDefault();
        skuDriveCopySelectedCards();
        return;
    }

    if (hasModifier && key === 'v') {
        if (skuDriveState.clipboard.length === 0) return;
        event.preventDefault();
        skuDrivePasteClipboard();
        return;
    }

    if (hasModifier && key === 'z' && !event.shiftKey) {
        if (!skuDriveResults || skuDriveResults.hidden) return;
        event.preventDefault();
        skuDriveUndo();
        return;
    }

    if (!hasModifier && (event.key === 'Delete' || event.key === 'Backspace')) {
        const isInDroppedView = skuDriveDroppedView && skuDriveDroppedView.contains(document.activeElement);

        if (isInDroppedView && skuDriveState.selectedDroppedKeys.size > 0) {
            event.preventDefault();
            skuDriveDeleteDroppedKeys([...skuDriveState.selectedDroppedKeys]);
            return;
        }

        if (event.key !== 'Delete') return;

        if (skuDriveState.selectedCardIds.size > 0) {
            event.preventDefault();
            skuDriveDeleteSelectedCards();
            return;
        }

        if (skuDriveState.selectedDroppedKeys.size > 0) {
            event.preventDefault();
            skuDriveDeleteDroppedKeys([...skuDriveState.selectedDroppedKeys]);
        }
    }
}

function skuDriveIsFallbackFullscreen() {
    return !!(skuDriveResults && skuDriveResults.classList.contains('is-fallback-fullscreen'));
}

function skuDriveIsFullscreenActive() {
    const fullscreenElement = document.fullscreenElement
        || document.webkitFullscreenElement
        || document.msFullscreenElement;

    return !!(skuDriveResults && (fullscreenElement === skuDriveResults || skuDriveIsFallbackFullscreen()));
}

function skuDriveUpdateFullscreenUi() {
    const active = skuDriveIsFullscreenActive();

    if (skuDriveFullscreenBtn) {
        skuDriveFullscreenBtn.textContent = active ? 'Exit Full Screen' : 'Full Screen';
        skuDriveFullscreenBtn.setAttribute('aria-pressed', String(active));
    }

    if (document.body) {
        document.body.classList.toggle('sku-drive-fullscreen-active', active);
    }
}

function skuDriveEnterFullscreen() {
    if (!skuDriveResults || skuDriveIsFullscreenActive()) return;

    const request = skuDriveResults.requestFullscreen
        || skuDriveResults.webkitRequestFullscreen
        || skuDriveResults.msRequestFullscreen;

    const useFallback = () => {
        if (!skuDriveResults) return;
        skuDriveResults.classList.add('is-fallback-fullscreen');
        skuDriveUpdateFullscreenUi();
    };

    if (typeof request !== 'function') {
        useFallback();
        return;
    }

    try {
        const result = request.call(skuDriveResults);
        if (result && typeof result.catch === 'function') {
            result.catch(useFallback);
        }
    } catch (error) {
        useFallback();
    }
}

function skuDriveExitFullscreen() {
    if (skuDriveIsFallbackFullscreen()) {
        if (skuDriveResults) skuDriveResults.classList.remove('is-fallback-fullscreen');
        skuDriveUpdateFullscreenUi();
        return;
    }

    const fullscreenElement = document.fullscreenElement
        || document.webkitFullscreenElement
        || document.msFullscreenElement;

    if (fullscreenElement) {
        const exit = document.exitFullscreen
            || document.webkitExitFullscreen
            || document.msExitFullscreen;

        if (typeof exit === 'function') {
            try {
                const result = exit.call(document);
                if (result && typeof result.catch === 'function') result.catch(() => {});
            } catch (error) {
                // Ignore exit errors.
            }
            return;
        }
    }

    skuDriveUpdateFullscreenUi();
}

function skuDriveToggleFullscreen() {
    if (skuDriveIsFullscreenActive()) {
        skuDriveExitFullscreen();
    } else {
        skuDriveEnterFullscreen();
    }
}

function skuDriveApplyGroupingCollapsed() {
    const collapsed = !!skuDriveState.groupingCollapsed;

    if (skuDriveWorkspaceColumns) {
        skuDriveWorkspaceColumns.classList.toggle('is-grouping-collapsed', collapsed);
    }
    if (skuDriveCollapseGroupingBtn) skuDriveCollapseGroupingBtn.hidden = collapsed;
    if (skuDriveExpandGroupingBtn) skuDriveExpandGroupingBtn.hidden = !collapsed;
}

function skuDriveSetGroupingCollapsed(value) {
    skuDriveState.groupingCollapsed = !!value;
    skuDriveStore('groupingCollapsed', skuDriveState.groupingCollapsed);
    skuDriveApplyGroupingCollapsed();
}

function skuDriveApplyDropPanelWidth() {
    if (!skuDriveWorkspaceColumns) return;
    skuDriveWorkspaceColumns.style.setProperty('--drop-panel-width', `${skuDriveState.dropPanelWidth}px`);
}

function skuDriveApplyDroppedOpenLayout() {
    if (!skuDriveWorkspaceColumns) return;
    const open = !!skuDriveState.droppedViewOpen;
    skuDriveWorkspaceColumns.classList.toggle('is-dropped-open', open);
    if (open) {
        const openWidth = Math.round(Math.max(
            skuDriveState.dropPanelWidth,
            skuDriveWorkspaceColumns.clientWidth * 0.6
        ));
        skuDriveWorkspaceColumns.style.setProperty('--drop-panel-open-width', `${openWidth}px`);
    }
}

function skuDriveSetDropPanelWidth(value) {
    skuDriveState.dropPanelWidth = skuDriveClamp(
        Number(value) || SKU_DRIVE_DROP_WIDTH_DEFAULT,
        SKU_DRIVE_DROP_WIDTH_MIN,
        SKU_DRIVE_DROP_WIDTH_MAX
    );
    skuDriveApplyDropPanelWidth();
    skuDriveStore('dropPanelWidth', Math.round(skuDriveState.dropPanelWidth));
}

function skuDriveWireDropResize() {
    if (!skuDriveDropResize) return;

    let startX = 0;
    let startWidth = 0;

    const handleMove = event => {
        skuDriveState.dropPanelWidth = skuDriveClamp(
            startWidth + (startX - event.clientX),
            SKU_DRIVE_DROP_WIDTH_MIN,
            SKU_DRIVE_DROP_WIDTH_MAX
        );
        skuDriveApplyDropPanelWidth();
    };

    const handleUp = event => {
        skuDriveDropResize.removeEventListener('pointermove', handleMove);
        skuDriveDropResize.removeEventListener('pointerup', handleUp);
        skuDriveDropResize.removeEventListener('pointercancel', handleUp);
        skuDriveStore('dropPanelWidth', Math.round(skuDriveState.dropPanelWidth));
        if (skuDriveDropResize.releasePointerCapture && event && event.pointerId !== undefined) {
            try {
                skuDriveDropResize.releasePointerCapture(event.pointerId);
            } catch (error) {
                // Ignore capture release errors.
            }
        }
        if (document.body) document.body.classList.remove('sku-drive-resizing');
    };

    skuDriveDropResize.addEventListener('pointerdown', event => {
        if (event.button !== undefined && event.button !== 0) return;
        event.preventDefault();
        startX = event.clientX;
        startWidth = skuDriveState.dropPanelWidth;

        if (skuDriveDropResize.setPointerCapture && event.pointerId !== undefined) {
            try {
                skuDriveDropResize.setPointerCapture(event.pointerId);
            } catch (error) {
                // Ignore capture errors.
            }
        }

        if (document.body) document.body.classList.add('sku-drive-resizing');
        skuDriveDropResize.addEventListener('pointermove', handleMove);
        skuDriveDropResize.addEventListener('pointerup', handleUp);
        skuDriveDropResize.addEventListener('pointercancel', handleUp);
    });
}

function skuDriveSetMoveZoneOver(isOver) {
    if (skuDriveMovePanel) skuDriveMovePanel.classList.toggle('is-over', !!isOver);
    if (skuDriveMoveZoneInner) skuDriveMoveZoneInner.classList.toggle('is-over', !!isOver);
}

function skuDriveWireMoveZone() {
    if (!skuDriveMovePanel) return;

    skuDriveMovePanel.addEventListener('dragenter', event => {
        event.preventDefault();
        skuDriveSetMoveZoneOver(true);
    });

    skuDriveMovePanel.addEventListener('dragover', event => {
        event.preventDefault();
        if (event.dataTransfer) event.dataTransfer.dropEffect = 'move';
        skuDriveSetMoveZoneOver(true);
    });

    skuDriveMovePanel.addEventListener('dragleave', event => {
        if (skuDriveMovePanel.contains(event.relatedTarget)) return;
        skuDriveSetMoveZoneOver(false);
    });

    skuDriveMovePanel.addEventListener('drop', event => {
        event.preventDefault();
        skuDriveSetMoveZoneOver(false);

        let copyKeys = [];
        try {
            const payload = event.dataTransfer.getData(SKU_DRIVE_MOVE_MIME_TYPE);
            copyKeys = payload ? JSON.parse(payload) : [];
        } catch (error) {
            copyKeys = [];
        }

        if (!Array.isArray(copyKeys) || copyKeys.length === 0) {
            const fallbackKey = event.dataTransfer.getData('text/plain');
            copyKeys = fallbackKey ? [fallbackKey] : [];
        }

        if (copyKeys.length > 0) skuDriveMoveCopiesByKeys(copyKeys);
    });
}

function renderSkuDriveWorkspace() {
    applySkuDriveGridStyle();
    updateSkuDriveTopbar();
    renderSkuDriveGroupBrowser();
    renderPdfGrid();
    renderSkuDriveMoveZone();
}

function skuDriveBuildWorkspaceSnapshot() {
    if (skuDriveState.expandedPdfs.length === 0 && skuDriveState.missingSkus.length === 0 && !skuDriveWorkflowSnapshots.replenishment) return null;
    skuDriveWorkflowSnapshots[skuDriveActiveWorkflow] = skuDriveCaptureWorkflow();

    const snapshot = {
        version: 3,
        podTargets: skuDrivePodTargets,
        podTargetPolicy: skuDrivePodTargetPolicy,
        podHistoryNote: skuDrivePodHistoryNote,
        activeWorkflow: skuDriveActiveWorkflow,
        workflows: {
            manufacturing: skuDrivePersistedWorkflow(skuDriveWorkflowSnapshots.manufacturing),
            replenishment: skuDrivePersistedWorkflow(skuDriveWorkflowSnapshots.replenishment)
        },
        timestamp: Date.now(),
        copies: skuDriveState.expandedPdfs.map(copy => ({
            sku: copy.sku,
            copyIndex: copy.copyIndex,
            fileId: copy.fileId,
            fileName: copy.fileName,
            key: copy.key
        })),
        droppedKeys: [...skuDriveState.movedCopyKeys],
        missingSkus: skuDriveState.missingSkus.map(item => ({
            sku: item.sku,
            quantity: item.quantity
        })),
        platformCounts: skuDriveState.platformCounts
            ? { ...skuDriveState.platformCounts }
            : {
                meesho: skuDriveState.parsedSkus.meesho.length,
                flipkart: skuDriveState.parsedSkus.flipkart.length,
                amazon: skuDriveState.parsedSkus.amazon.length
            },
        copyCounter: skuDriveState.copyCounter,
        selectedPrefix: skuDriveState.selectedPrefix,
        selectedSubgroups: [...skuDriveState.selectedSubgroups],
        focusedSubgroup: skuDriveState.focusedSubgroup,
        showAllFiles: skuDriveState.showAllFiles,
        singleSubgroupMode: skuDriveState.singleSubgroupMode,
        groupMatchingFiles: skuDriveState.groupMatchingFiles
    };

    const drivePdfsJson = JSON.stringify(skuDriveState.drivePdfs || []);
    if (drivePdfsJson.length <= SKU_DRIVE_DRIVE_PDFS_SAVE_LIMIT) {
        snapshot.drivePdfs = skuDriveState.drivePdfs || [];
    }

    return snapshot;
}

function skuDriveSaveWorkspace() {
    const storageKey = SKU_DRIVE_STORAGE_PREFIX + 'workspace';

    try {
        const snapshot = skuDriveBuildWorkspaceSnapshot();

        if (!snapshot) {
            localStorage.removeItem(storageKey);
            return;
        }

        try {
            localStorage.setItem(storageKey, JSON.stringify(snapshot));
        } catch (error) {
            delete snapshot.drivePdfs;
            try {
                localStorage.setItem(storageKey, JSON.stringify(snapshot));
            } catch (secondError) {
                console.warn('Could not save SKU Drive workspace:', secondError);
            }
        }
    } catch (error) {
        console.warn('Could not save SKU Drive workspace:', error);
    }
}

function skuDriveRestoreWorkspace() {
    const storageKey = SKU_DRIVE_STORAGE_PREFIX + 'workspace';

    try {
        const rawWorkspace = localStorage.getItem(storageKey);
        if (!rawWorkspace) return;

        const data = JSON.parse(rawWorkspace);
        if (!data || !Array.isArray(data.copies)) return;
        const correctedFrTargets = skuDriveCorrectSavedFrTargets(data);
        skuDrivePodTargets = data.podTargets && typeof data.podTargets === 'object' ? data.podTargets : null;
        skuDrivePodTargetPolicy = Number(data.podTargetPolicy) || 1;
        skuDrivePodHistoryNote = typeof data.podHistoryNote === 'string' ? data.podHistoryNote : '';
        if (data.copies.length === 0 && (!Array.isArray(data.missingSkus) || data.missingSkus.length === 0) && !(data.workflows && data.workflows.replenishment)) return;

        skuDriveState.expandedPdfs = data.copies.map(copy => ({
            sku: copy.sku,
            copyIndex: Number(copy.copyIndex) || 0,
            fileId: copy.fileId,
            fileName: copy.fileName,
            thumbnailUrl: null,
            key: copy.key
        }));
        skuDriveState.movedCopyKeys = new Set(Array.isArray(data.droppedKeys) ? data.droppedKeys : []);
        skuDriveState.moveBatches = [];
        skuDriveState.selectedCardIds.clear();
        skuDriveState.selectedDroppedKeys.clear();
        skuDriveState.lastSelectedCardId = null;
        skuDriveState.droppedViewOpen = false;
        skuDriveState.clipboard = [];
        skuDriveState.missingSkus = Array.isArray(data.missingSkus)
            ? data.missingSkus.map(item => ({
                sku: item && item.sku,
                quantity: Number(item && item.quantity) || 0
            }))
            : [];
        skuDriveState.drivePdfs = Array.isArray(data.drivePdfs) ? data.drivePdfs : [];
        skuDriveRememberFileSizes(skuDriveState.drivePdfs);
        skuDriveState.parsedSkus = { meesho: [], flipkart: [], amazon: [], all: [] };
        skuDriveState.platformCounts = data.platformCounts && typeof data.platformCounts === 'object'
            ? {
                meesho: Number(data.platformCounts.meesho) || 0,
                flipkart: Number(data.platformCounts.flipkart) || 0,
                amazon: Number(data.platformCounts.amazon) || 0
            }
            : null;
        skuDriveState.copyCounter = Number(data.copyCounter) || skuDriveState.expandedPdfs.length;

        skuDriveState.showAllFiles = !!data.showAllFiles;
        skuDriveState.singleSubgroupMode = !!data.singleSubgroupMode;
        skuDriveState.groupMatchingFiles = !!data.groupMatchingFiles;
        skuDriveState.selectedPrefix = data.selectedPrefix || null;
        skuDriveState.selectedSubgroups = Array.isArray(data.selectedSubgroups)
            ? data.selectedSubgroups.slice()
            : [];
        skuDriveState.focusedSubgroup = data.focusedSubgroup || null;

        skuDrivePersistViewSettings();

        if (!skuDriveState.selectedPrefix) {
            skuDriveApplyDefaultSelection();
        } else {
            skuDriveEnsureSelectionValid();
        }

        if (skuDriveCounts) skuDriveCounts.hidden = false;
        renderSkuDriveCounts();
        renderSkuDriveMissingSkus();
        if (skuDriveResults) skuDriveResults.hidden = false;
        skuDriveState.undoStack = [];
        if (data.workflows && data.workflows.manufacturing && data.workflows.replenishment) {
            skuDriveWorkflowSnapshots = data.workflows;
            skuDriveActiveWorkflow = SKU_DRIVE_PRINT_REPLENISHMENT_ENABLED && data.activeWorkflow === 'replenishment' ? 'replenishment' : 'manufacturing';
            skuDriveApplyWorkflow(skuDriveWorkflowSnapshots[skuDriveActiveWorkflow]);
            renderSkuDriveMissingSkus();
        } else {
            skuDriveActiveWorkflow = 'manufacturing';
            skuDriveWorkflowSnapshots = { manufacturing: skuDriveCaptureWorkflow(), replenishment: null };
        }
        renderSkuDriveWorkspace();
        skuDriveSetStatus(`Restored from ${new Date(Number(data.timestamp) || Date.now()).toLocaleString()}` + (correctedFrTargets ? ' - JB-FR automatic extras removed.' : ''));
        if (correctedFrTargets) skuDriveSaveWorkspace();
        skuDriveStartPrefetch();
    } catch (error) {
        console.warn('Could not restore SKU Drive workspace:', error);
    }
}

function skuDriveApplyWideMode(tabName) {
    if (!document.body) return;
    document.body.classList.toggle('sku-drive-wide', tabName === 'sku-drive-automation');
}

function skuDriveInstallWideModeHook() {
    if (typeof switchTab !== 'function') return;

    const baseSwitchTab = switchTab;
    window.switchTab = function (tabName) {
        baseSwitchTab.apply(this, arguments);
        skuDriveApplyWideMode(tabName);
    };
}

function skuDriveHandleThumbnailError(img, fileId, sku) {
    if (img.dataset.skuDriveStep === 'googleusercontent') {
        img.dataset.skuDriveStep = 'rendered';
        skuDriveLoadFallbackThumbnail(fileId, sku).then(url => {
            if (img.isConnected) img.src = url;
        }).catch(error => {
            console.error('No preview available for SKU:', sku, error);
            img.hidden = true;
            const card = img.closest('.sku-drive-file-card');
            if (card) {
                card.classList.add('sku-drive-card-no-preview');
                const placeholder = card.querySelector('.sku-drive-no-preview');
                if (placeholder) placeholder.hidden = false;
            }
        });
        return;
    }

    if (img.dataset.skuDriveStep === 'rendered') return;

    img.dataset.skuDriveStep = 'googleusercontent';
    img.src = `https://lh3.googleusercontent.com/d/${fileId}=w300`;
}

async function skuDriveLoadFallbackThumbnail(fileId, sku) {
    if (skuDriveState.thumbCache.has(fileId)) return skuDriveState.thumbCache.get(fileId);
    if (skuDriveState.thumbRequests.has(fileId)) return skuDriveState.thumbRequests.get(fileId);

    const request = (async () => {
        await ensureSkuDrivePdfBytes([fileId]);
        const bytes = skuDriveState.pdfBytesCache.get(fileId);
        if (!bytes) throw new Error(`No PDF bytes for ${sku}`);

        const pdfDoc = await pdfjsLib.getDocument({ data: bytes.slice() }).promise;
        const page = await pdfDoc.getPage(1);
        const viewport = page.getViewport({ scale: 0.5 });
        const canvas = document.createElement('canvas');
        canvas.width = Math.floor(viewport.width);
        canvas.height = Math.floor(viewport.height);
        const context = canvas.getContext('2d');
        if (!context) throw new Error('Canvas is unavailable');
        await page.render({ canvasContext: context, viewport }).promise;

        const url = canvas.toDataURL('image/jpeg', 0.75);
        skuDriveState.thumbCache.set(fileId, url);
        return url;
    })().finally(() => skuDriveState.thumbRequests.delete(fileId));

    skuDriveState.thumbRequests.set(fileId, request);
    return request;
}

if (skuDriveUploadArea) {
    skuDriveUploadArea.addEventListener('click', event => {
        if (event.target.closest('button') || event.target.closest('.sku-drive-file-names')) return;
        if (skuDriveFileInput) skuDriveFileInput.click();
    });
    skuDriveUploadArea.addEventListener('dragover', event => {
        event.preventDefault();
        skuDriveUploadArea.classList.add('is-dragging');
    });
    skuDriveUploadArea.addEventListener('dragleave', () => {
        skuDriveUploadArea.classList.remove('is-dragging');
    });
    skuDriveUploadArea.addEventListener('drop', event => {
        event.preventDefault();
        skuDriveUploadArea.classList.remove('is-dragging');
        handleSkuDriveFiles(event.dataTransfer.files);
    });
}

if (skuDriveFileInput) {
    skuDriveFileInput.addEventListener('change', event => {
        handleSkuDriveFiles(event.target.files);
        event.target.value = '';
    });
}

if (skuDriveClearFilesBtn) {
    skuDriveClearFilesBtn.addEventListener('click', event => {
        event.stopPropagation();
        skuDriveState.uploadedFiles = [];
        if (skuDriveFileInput) skuDriveFileInput.value = '';
        renderSkuDriveFilesList();
        skuDriveSetStatus('Files cleared.');
    });
}

if (skuDriveProcessBtn) {
    skuDriveProcessBtn.addEventListener('click', () => runSkuDriveProcess(false));
}
if (skuDriveLoadFromSheetBtn) {
    skuDriveLoadFromSheetBtn.addEventListener('click', () => runSkuDriveProcess(true));
}
if (skuDriveDownloadMergedBtn) skuDriveDownloadMergedBtn.addEventListener('click', downloadSkuDriveMergedPdf);
if (skuDriveCopyBtn) skuDriveCopyBtn.addEventListener('click', skuDriveCopySelectedCards);
if (skuDrivePasteBtn) skuDrivePasteBtn.addEventListener('click', skuDrivePasteClipboard);
if (skuDriveFullscreenBtn) skuDriveFullscreenBtn.addEventListener('click', skuDriveToggleFullscreen);
if (skuDriveDroppedOpenBtn) skuDriveDroppedOpenBtn.addEventListener('click', skuDriveToggleDroppedView);
if (skuDriveUndoBtn) skuDriveUndoBtn.addEventListener('click', skuDriveUndo);
if (skuDriveDeleteBtn) skuDriveDeleteBtn.addEventListener('click', skuDriveDeleteSelection);
if (skuDriveDroppedView) skuDriveDroppedView.addEventListener('mousedown', skuDriveHandleDroppedMouseDown);
if (skuDriveCollapseGroupingBtn) {
    skuDriveCollapseGroupingBtn.addEventListener('click', () => skuDriveSetGroupingCollapsed(true));
}
if (skuDriveExpandGroupingBtn) {
    skuDriveExpandGroupingBtn.addEventListener('click', () => skuDriveSetGroupingCollapsed(false));
}
document.addEventListener('fullscreenchange', skuDriveUpdateFullscreenUi);
document.addEventListener('webkitfullscreenchange', skuDriveUpdateFullscreenUi);
document.addEventListener('MSFullscreenChange', skuDriveUpdateFullscreenUi);
document.addEventListener('keydown', skuDriveHandleKeydown);

// Persistence hardening: flush the latest workspace when the page is hidden or
// unloaded (reload / hard reload), never wiping saved data with an empty state,
// and never letting a stale second browser tab overwrite newer data.
let skuDriveWorkspaceStale = false;

function skuDriveFlushWorkspace() {
    if (skuDriveWorkspaceStale || skuDriveState.running || (skuDriveResults && skuDriveResults.hidden)) return;
    if (skuDriveState.expandedPdfs.length === 0 && skuDriveState.missingSkus.length === 0 && !skuDriveWorkflowSnapshots.replenishment) return;
    skuDriveSaveWorkspace();
}

window.addEventListener('pagehide', skuDriveFlushWorkspace);
document.addEventListener('visibilitychange', () => {
    if (document.visibilityState === 'hidden') skuDriveFlushWorkspace();
});
window.addEventListener('storage', event => {
    if (event.key === SKU_DRIVE_STORAGE_PREFIX + 'workspace') skuDriveWorkspaceStale = true;
});

if (skuDriveZoomOutBtn) {
    skuDriveZoomOutBtn.addEventListener('click', () => skuDriveChangeZoom(-SKU_DRIVE_SCALE_STEP));
}
if (skuDriveZoomInBtn) {
    skuDriveZoomInBtn.addEventListener('click', () => skuDriveChangeZoom(SKU_DRIVE_SCALE_STEP));
}
if (skuDriveNameOutBtn) {
    skuDriveNameOutBtn.addEventListener('click', () => skuDriveChangeNameScale(-SKU_DRIVE_SCALE_STEP));
}
if (skuDriveNameInBtn) {
    skuDriveNameInBtn.addEventListener('click', () => skuDriveChangeNameScale(SKU_DRIVE_SCALE_STEP));
}
if (skuDriveOverlaySlider) {
    skuDriveOverlaySlider.addEventListener('input', event => {
        skuDriveChangeOverlayScale(Number(event.target.value));
    });
}
if (skuDriveShowAllBtn) {
    skuDriveShowAllBtn.addEventListener('click', () => {
        skuDriveSetShowAllFiles(!skuDriveState.showAllFiles);
        renderSkuDriveWorkspace();
    });
}
if (skuDriveSingleModeBtn) {
    skuDriveSingleModeBtn.addEventListener('click', () => {
        skuDriveSetSingleSubgroupMode(!skuDriveState.singleSubgroupMode);
        renderSkuDriveWorkspace();
    });
}
if (skuDriveMatchBtn) {
    skuDriveMatchBtn.addEventListener('click', () => {
        skuDriveState.groupMatchingFiles = !skuDriveState.groupMatchingFiles;
        skuDriveState.selectedCardIds.clear();
        skuDriveState.lastSelectedCardId = null;
        skuDrivePersistViewSettings();
        renderSkuDriveWorkspace();
    });
}
if (skuDrivePdfGrid) {
    skuDrivePdfGrid.addEventListener('mousedown', skuDriveHandleGridMouseDown);
}

skuDriveInstallWideModeHook();
skuDriveWireDropResize();
skuDriveApplyGroupingCollapsed();
skuDriveApplyDropPanelWidth();
skuDriveWireMoveZone();
applySkuDriveGridStyle();
updateSkuDriveTopbar();

document.addEventListener('DOMContentLoaded', () => {
    let savedTab = null;

    try {
        savedTab = localStorage.getItem('activeTab');
    } catch (error) {
        savedTab = null;
    }

    if (savedTab === 'sku-drive-automation' && !isDesktopApp() && typeof window.switchTab === 'function') {
        window.switchTab('sku-drive-automation');
    }

    const activeTabButton = document.querySelector('.tab-btn.active');
    const activeTabName = activeTabButton && activeTabButton.dataset ? activeTabButton.dataset.tab : null;
    skuDriveApplyWideMode(activeTabName);
    skuDriveRestoreWorkspace();
    skuDriveUpdateFullscreenUi();
});

function handleSkuDriveFiles(files) {
    const validExtensions = ['.xlsx', '.xls', '.csv', '.txt'];
    const newFiles = Array.from(files || []).filter(file => {
        const ext = file.name.substring(file.name.lastIndexOf('.')).toLowerCase();
        return validExtensions.includes(ext);
    });

    if (newFiles.length === 0) {
        skuDriveSetStatus('Choose .xlsx, .xls, .csv or .txt files.', true);
        return;
    }

    skuDriveState.uploadedFiles = [...skuDriveState.uploadedFiles, ...newFiles];
    renderSkuDriveFilesList();
    skuDriveSetStatus(`${newFiles.length} file(s) added.`);
}

function renderSkuDriveFilesList() {
    if (!skuDriveFilesList) return;
    skuDriveFilesList.innerHTML = '';

    skuDriveState.uploadedFiles.forEach(file => {
        const item = document.createElement('span');
        item.className = 'sku-drive-file-name';
        item.textContent = file.name;
        item.title = file.name;
        skuDriveFilesList.appendChild(item);
    });

    skuDriveFilesList.hidden = skuDriveState.uploadedFiles.length === 0;
    if (skuDriveClearFilesBtn) skuDriveClearFilesBtn.hidden = skuDriveState.uploadedFiles.length === 0;
    if (skuDriveProcessBtn) {
        skuDriveProcessBtn.disabled = skuDriveState.running || skuDriveState.uploadedFiles.length === 0;
    }
}

function identifySkuDriveFileType(filename) {
    const lowerName = filename.toLowerCase();

    if (lowerName.includes('orders_') && /\d{4}-\d{2}-\d{2}/.test(lowerName)) {
        return 'Meesho';
    }

    if (lowerName.includes('order-csv')) {
        return 'Flipkart';
    }

    if (/^\d{10,}\.txt$/i.test(filename)) {
        return 'Amazon';
    }

    return 'Unknown';
}

async function parseSkuDriveFiles() {
    const meeshoSkus = [];
    const flipkartSkus = [];
    const amazonSkus = [];

    const possibleSkuColumns = ['sku', 'product id', 'item code', 'seller sku', 'order item sku'];
    const meeshoCreditColumn = 'reason for credit entry';
    const meeshoFilterReasons = ['pending', 'hold'];

    for (const file of skuDriveState.uploadedFiles) {
        const fileType = identifySkuDriveFileType(file.name);

        try {
            let data = null;
            const extension = file.name.substring(file.name.lastIndexOf('.')).toLowerCase();

            if (extension === '.xlsx' || extension === '.xls') {
                const buffer = await file.arrayBuffer();
                const workbook = XLSX.read(buffer, { type: 'array' });
                const sheetName = workbook.SheetNames[0];
                data = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName]);
            } else if (extension === '.csv') {
                const text = await file.text();
                const workbook = XLSX.read(text, { type: 'string' });
                const sheetName = workbook.SheetNames[0];
                data = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName]);
            } else if (extension === '.txt') {
                const text = await file.text();
                const workbook = XLSX.read(text, { type: 'string', raw: true });
                const sheetName = workbook.SheetNames[0];
                data = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName]);
            }

            if (!data || data.length === 0) {
                console.warn('Skipping empty SKU Drive file:', file.name);
                continue;
            }

            const columns = Object.keys(data[0]);
            const columnsLower = columns.map(c => c.toLowerCase());
            let skuColumn = null;

            for (const possibleCol of possibleSkuColumns) {
                const index = columnsLower.indexOf(possibleCol);
                if (index !== -1) {
                    skuColumn = columns[index];
                    break;
                }
            }

            if (!skuColumn) {
                console.warn('No SKU column found in SKU Drive file:', file.name);
                continue;
            }

            let fileSkus = [];

            if (fileType === 'Meesho') {
                const creditIndex = columnsLower.indexOf(meeshoCreditColumn);
                if (creditIndex === -1) {
                    console.warn('Meesho credit entry column not found in:', file.name);
                    continue;
                }

                const creditColumn = columns[creditIndex];
                const filtered = data.filter(row => {
                    const creditValue = String(row[creditColumn] || '').trim().toLowerCase();
                    return meeshoFilterReasons.includes(creditValue);
                });

                fileSkus = filtered.map(row => String(row[skuColumn] || '').trim()).filter(s => s);
                meeshoSkus.push(...fileSkus);
            } else {
                fileSkus = data.map(row => String(row[skuColumn] || '').trim()).filter(s => s);

                if (fileType === 'Flipkart') {
                    flipkartSkus.push(...fileSkus);
                } else {
                    amazonSkus.push(...fileSkus);
                }
            }
        } catch (error) {
            console.error('Error parsing SKU Drive file:', file.name, error);
        }
    }

    const allSkus = [...meeshoSkus, ...flipkartSkus, ...amazonSkus];
    skuDriveState.parsedSkus = {
        meesho: meeshoSkus,
        flipkart: flipkartSkus,
        amazon: amazonSkus,
        all: allSkus
    };
    return allSkus;
}

async function runSkuDriveProcess(fromSheet) {
    if (skuDriveState.running || skuDriveState.actionsBusy) return;

    if (!GOOGLE_SHEETS_CONFIG.webAppUrl) {
        skuDriveSetStatus('Google Sheets is not configured.', true);
        return;
    }
    if (!fromSheet && skuDriveState.uploadedFiles.length === 0) {
        skuDriveSetStatus('Choose order files first.', true);
        return;
    }

    skuDriveSetRunning(true);
    skuDriveState.prefetchGeneration += 1;
    skuDriveState.undoStack = [];
    skuDriveClosePreview();
    skuDriveState.platformCounts = null;
    skuDriveState.clipboard = [];
    skuDriveState.droppedViewOpen = false;
    skuDriveState.selectedDroppedKeys.clear();
    skuDriveState.lastSelectedCardId = null;
    if (skuDriveCounts) skuDriveCounts.hidden = true;
    if (skuDriveMissingSkus) skuDriveMissingSkus.hidden = true;
    if (skuDriveResults) skuDriveResults.hidden = true;
    skuDriveSetActionStatus('');

    try {
        let skus = [];

        if (fromSheet) {
            skuDriveState.parsedSkus = { meesho: [], flipkart: [], amazon: [], all: [] };
        } else {
            skuDriveSetStatus('Reading files...');
            skus = await parseSkuDriveFiles();
            if (skus.length === 0) {
                skuDriveSetStatus('No SKUs found in the uploaded files.', true);
                return;
            }
            renderSkuDriveCounts();
        }

        const listingPromise = skuDriveRefreshListing();
        listingPromise.catch(() => {});
        skuDriveSetStatus('Updating sheet...');
        const sheetResult = await postToSheets({
            action: 'writeOrdersAndGetStockAnalysis',
            skus,
            waitTimeSeconds: fromSheet ? 0 : 3,
            includePodBuffer: true
        });
        if (!sheetResult || !sheetResult.success) {
            throw new Error((sheetResult && sheetResult.message) || 'Sheet update failed');
        }
        if (!Array.isArray(sheetResult.nonStockSkus) || sheetResult.nonStockSkus.some(item => !item || !String(item.sku || '').trim() || !Number.isInteger(Number(item.quantity)) || Number(item.quantity) <= 0)) {
            throw new Error('The sheet returned an invalid POD list. Retry the same order batch; no manufacturing list was generated.');
        }
        skuDriveState.nonStockSkus = sheetResult.nonStockSkus;
        const nextPodTargets = skuDriveBuildPodTargets(skuDriveState.nonStockSkus, sheetResult.podBuffer);

        skuDriveSetStatus('Listing Drive PDFs...');
        const listResult = skuDriveState.driveFolderId === SKU_DRIVE_TEST_FOLDER_ID ? await listingPromise : await postToSheets({
            action: 'listDriveTestPdfs',
            folderId: skuDriveState.driveFolderId
        });
        if (!listResult || !listResult.success) {
            throw new Error((listResult && listResult.message) || 'Could not list Drive PDFs');
        }
        skuDriveState.drivePdfs = listResult.files || [];
        skuDriveRememberFileSizes(skuDriveState.drivePdfs);

        skuDrivePodTargets = nextPodTargets;
        skuDrivePodTargetPolicy = 2;
        skuDrivePodHistoryNote = skuDriveHistoryNote(sheetResult.podBuffer);
        matchSkuDrivePdfs(skuDrivePodItems(skuDrivePodTargets, 'manufacturing'));

        skuDriveState.movedCopyKeys.clear();
        skuDriveState.moveBatches = [];
        skuDriveState.selectedCardIds.clear();
        skuDriveApplyDefaultSelection();
        skuDriveInitialiseWorkflows(skuDrivePodItems(skuDrivePodTargets, 'replenishment'));
        renderSkuDriveMissingSkus();
        const mCount = skuDriveWorkflowSnapshots.manufacturing.expandedPdfs.length;
        const pCount = skuDriveWorkflowSnapshots.replenishment.expandedPdfs.length;
        const historyNote = skuDrivePodHistoryNote;
        skuDriveSetStatus((SKU_DRIVE_PRINT_REPLENISHMENT_ENABLED ? `Done - Manufacturing: ${mCount} PDFs; Print Replenishment: ${pCount} PDFs.` : `Done - Manufacturing: ${mCount} PDFs ready.`) + historyNote);
        if (skuDriveResults) skuDriveResults.hidden = false;
        renderSkuDriveWorkspace();
        skuDriveSaveWorkspace();
        skuDriveStartPrefetch();
    } catch (error) {
        console.error('SKU Drive processing failed:', error);
        skuDriveSetStatus(error.message || 'Processing failed.', true);
    } finally {
        skuDriveSetRunning(false);
    }
}

function renderSkuDriveCounts() {
    if (!skuDriveCounts) return;
    const { meesho, flipkart, amazon } = skuDriveState.parsedSkus;
    const counts = skuDriveState.platformCounts || {
        meesho: meesho.length,
        flipkart: flipkart.length,
        amazon: amazon.length
    };
    skuDriveCounts.innerHTML = '';

    [
        ['Meesho', counts.meesho || 0],
        ['Flipkart', counts.flipkart || 0],
        ['Amazon', counts.amazon || 0]
    ].forEach(([platform, count]) => {
        const item = document.createElement('span');
        const label = document.createElement('span');
        label.className = 'sku-drive-count-label';
        label.textContent = platform;
        const value = document.createElement('strong');
        value.textContent = String(count);
        item.append(label, value);
        skuDriveCounts.appendChild(item);
    });

    skuDriveCounts.hidden = false;
}

function matchSkuDrivePdfs(items = skuDriveState.nonStockSkus) {
    const expandedPdfs = [];
    const missingSkus = [];
    skuDriveState.copyCounter = 0;

    for (const item of items) {
        const normalizedSku = skuDriveNormalizeSku(item.sku);
        const matchedPdf = skuDriveState.drivePdfs.find(pdf => {
            const pdfSku = pdf.skuKey || String(pdf.name || '').replace(/\.pdf$/i, '');
            return skuDriveNormalizeSku(pdfSku) === normalizedSku;
        });

        if (matchedPdf) {
            for (let i = 1; i <= item.quantity; i++) {
                skuDriveState.copyCounter += 1;
                expandedPdfs.push({
                    sku: item.sku,
                    copyIndex: i,
                    fileId: matchedPdf.id,
                    fileName: matchedPdf.name,
                    thumbnailUrl: null,
                    key: `copy-${skuDriveState.copyCounter}-${matchedPdf.id}-${i}`
                });
            }
        } else {
            missingSkus.push(item);
        }
    }

    skuDriveState.expandedPdfs = expandedPdfs;
    skuDriveState.missingSkus = missingSkus;
}

function renderSkuDriveMissingSkus() {
    if (!skuDriveMissingSkus) return;
    skuDriveMissingSkus.innerHTML = '';

    if (skuDriveState.missingSkus.length === 0) {
        skuDriveMissingSkus.hidden = true;
        return;
    }

    const label = document.createElement('span');
    label.className = 'sku-drive-missing-label';
    label.textContent = `Missing SKUs (${skuDriveState.missingSkus.length})`;
    skuDriveMissingSkus.appendChild(label);

    skuDriveState.missingSkus.forEach(item => {
        const chip = document.createElement('span');
        chip.className = 'sku-drive-missing-chip';
        chip.textContent = `${item.sku} - ${item.quantity}`;
        chip.title = `${item.sku} - quantity ${item.quantity}`;
        skuDriveMissingSkus.appendChild(chip);
    });

    skuDriveMissingSkus.hidden = false;
}

const SKU_DRIVE_IDB_NAME = 'skuDriveCache';
const SKU_DRIVE_IDB_VERSION = 1;
const SKU_DRIVE_PDF_CACHE_MAX_BYTES = 1500 * 1024 * 1024;
const SKU_DRIVE_LIST_FRESH_MS = 30 * 60 * 1000;
const skuDriveFileSizeById = new Map();
let skuDriveIdbPromise = null;
let skuDriveListingCache = null; // { files, savedAt }
let skuDriveListingInflight = null;
let skuDrivePdfCacheWritesSincePrune = 0;
const SKU_DRIVE_FAST_API = '/api/drive';
const skuDriveFileVersionById = new Map();
let skuDriveFastPathDisabled = false;
let skuDriveFastToken = null;
let skuDriveFastTokenInflight = null;

async function skuDriveFastFetchWithTimeout(url, options, ms) {
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), ms);
    try {
        return await fetch(url, { ...options, signal: controller.signal });
    } finally {
        clearTimeout(timer);
    }
}

async function skuDriveGetFastToken(force) {
    if (skuDriveFastPathDisabled || !/^https?:$/.test(location.protocol)) return null;
    if (!force && skuDriveFastToken && skuDriveFastToken.expiresAt - Date.now() > 120000) {
        return skuDriveFastToken.value;
    }
    if (skuDriveFastTokenInflight) return skuDriveFastTokenInflight;
    skuDriveFastTokenInflight = (async () => {
        try {
            const res = await skuDriveFastFetchWithTimeout(`${SKU_DRIVE_FAST_API}/token`, { credentials: 'same-origin' }, 15000);
            const ct = res.headers.get('content-type') || '';
            if (res.status === 401 || res.status === 503 || (res.status === 404 && !ct.includes('application/json'))) {
                skuDriveFastPathDisabled = true;
                return null;
            }
            if (!res.ok) return null;
            const data = await res.json();
            if (!data.success || !data.accessToken) return null;
            skuDriveFastToken = {
                value: data.accessToken,
                expiresAt: Number(data.expiresAt) || Date.now() + 30 * 60 * 1000
            };
            return skuDriveFastToken.value;
        } catch (error) {
            return null;
        }
    })().finally(() => {
        skuDriveFastTokenInflight = null;
    });
    return skuDriveFastTokenInflight;
}

async function skuDriveFastFetchPdf(fileId) {
    if (skuDriveFastPathDisabled || !/^https?:$/.test(location.protocol)) return null;
    for (let attempt = 0; attempt < 2; attempt += 1) {
        try {
            const token = await skuDriveGetFastToken(attempt > 0);
            if (!token) return null;
            const res = await skuDriveFastFetchWithTimeout(
                `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(fileId)}?alt=media&supportsAllDrives=true`,
                { headers: { Authorization: `Bearer ${token}` } },
                120000
            );
            if (res.status === 401 && attempt === 0) {
                skuDriveFastToken = null;
                continue;
            }
            if (!res.ok) return null;
            const bytes = new Uint8Array(await res.arrayBuffer());
            return bytes.length > 4 && bytes[0] === 0x25 && bytes[1] === 0x50 && bytes[2] === 0x44 && bytes[3] === 0x46 ? bytes : null;
        } catch (error) {
            return null;
        }
    }
    return null;
}

async function skuDriveFastList(force) {
    if (skuDriveFastPathDisabled || !/^https?:$/.test(location.protocol)) return null;
    try {
        const res = await skuDriveFastFetchWithTimeout(`${SKU_DRIVE_FAST_API}/list${force ? '?refresh=1' : ''}`, { credentials: 'same-origin' }, 20000);
        const ct = res.headers.get('content-type') || '';
        if (res.status === 401 || res.status === 503 || (res.status === 404 && !ct.includes('application/json'))) {
            skuDriveFastPathDisabled = true;
            return null;
        }
        if (!res.ok || !ct.includes('application/json')) return null;
        const data = await res.json();
        return data && data.success && Array.isArray(data.files) && data.files.length > 0 ? data : null;
    } catch (error) {
        return null;
    }
}

function skuDrivePdfCacheEntryUsable(entry, expectedSize) {
    return !!(entry && entry.bytes && entry.bytes.byteLength > 0 && (expectedSize == null || !entry.size || Number(entry.size) === Number(expectedSize)));
}

function skuDrivePickCacheEvictions(entries, maxBytes) {
    const list = Array.isArray(entries) ? entries : [];
    let total = 0;
    list.forEach(entry => {
        total += Number(entry && entry.size) || 0;
    });
    if (total <= maxBytes) return [];
    const keys = [];
    const sorted = list.slice().sort((a, b) => (Number(a && a.usedAt) || 0) - (Number(b && b.usedAt) || 0));
    for (let index = 0; index < sorted.length; index += 1) {
        if (total <= maxBytes) break;
        const entry = sorted[index];
        total -= Number(entry && entry.size) || 0;
        keys.push(entry && entry.key);
    }
    return keys;
}

function skuDriveListingIsFresh(savedAt, now, maxAgeMs) {
    return Number.isFinite(savedAt) && now - savedAt >= 0 && now - savedAt < maxAgeMs;
}

function skuDriveIdbOpen() {
    if (skuDriveIdbPromise) return skuDriveIdbPromise;
    skuDriveIdbPromise = new Promise(resolve => {
        try {
            if (!window.indexedDB) {
                resolve(null);
                return;
            }
            const request = indexedDB.open(SKU_DRIVE_IDB_NAME, SKU_DRIVE_IDB_VERSION);
            request.onupgradeneeded = () => {
                try {
                    const db = request.result;
                    if (!db.objectStoreNames.contains('pdfs')) db.createObjectStore('pdfs', { keyPath: 'fileId' });
                    if (!db.objectStoreNames.contains('meta')) db.createObjectStore('meta', { keyPath: 'key' });
                } catch (error) {
                    resolve(null);
                }
            };
            request.onsuccess = () => resolve(request.result || null);
            request.onerror = () => resolve(null);
            request.onblocked = () => resolve(null);
        } catch (error) {
            resolve(null);
        }
    });
    return skuDriveIdbPromise;
}

function skuDriveIdbRequest(storeName, mode, fn) {
    return skuDriveIdbOpen().then(db => new Promise(resolve => {
        try {
            if (!db) {
                resolve(null);
                return;
            }
            const tx = db.transaction(storeName, mode);
            const req = fn(tx.objectStore(storeName));
            if (req === undefined) {
                tx.oncomplete = () => resolve(null);
                tx.onerror = () => resolve(null);
                tx.onabort = () => resolve(null);
                return;
            }
            req.onsuccess = () => resolve(req.result);
            req.onerror = () => resolve(null);
        } catch (error) {
            resolve(null);
        }
    })).catch(() => null);
}

async function skuDriveIdbGetPdf(fileId) {
    try {
        const entry = await skuDriveIdbRequest('pdfs', 'readonly', s => s.get(fileId));
        if (!skuDrivePdfCacheEntryUsable(entry, skuDriveFileSizeById.get(fileId))) return null;
        const updated = Object.assign({}, entry, { usedAt: Date.now() });
        skuDriveIdbRequest('pdfs', 'readwrite', s => s.put(updated));
        return new Uint8Array(entry.bytes);
    } catch (error) {
        return null;
    }
}

async function skuDriveIdbPutPdf(fileId, bytes) {
    try {
        const copy = bytes.slice().buffer;
        const now = Date.now();
        await skuDriveIdbRequest('pdfs', 'readwrite', s => s.put({
            fileId,
            size: skuDriveFileSizeById.get(fileId) || bytes.byteLength,
            byteLength: bytes.byteLength,
            bytes: copy,
            savedAt: now,
            usedAt: now
        }));
        skuDrivePdfCacheWritesSincePrune += 1;
        if (skuDrivePdfCacheWritesSincePrune >= 10) {
            skuDrivePdfCacheWritesSincePrune = 0;
            skuDriveIdbPrune();
        }
    } catch (error) {
    }
}

async function skuDriveIdbPrune() {
    try {
        const db = await skuDriveIdbOpen();
        if (!db) return;
        const list = await new Promise(resolve => {
            const collected = [];
            try {
                const tx = db.transaction('pdfs', 'readonly');
                const request = tx.objectStore('pdfs').openCursor();
                request.onsuccess = () => {
                    const cursor = request.result;
                    if (!cursor) {
                        resolve(collected);
                        return;
                    }
                    const entry = cursor.value || {};
                    collected.push({ key: entry.fileId, size: entry.byteLength, usedAt: entry.usedAt });
                    cursor.continue();
                };
                request.onerror = () => resolve(collected);
                tx.onerror = () => resolve(collected);
                tx.onabort = () => resolve(collected);
            } catch (error) {
                resolve(collected);
            }
        });
        const keys = skuDrivePickCacheEvictions(list, SKU_DRIVE_PDF_CACHE_MAX_BYTES);
        for (let index = 0; index < keys.length; index += 1) {
            await skuDriveIdbRequest('pdfs', 'readwrite', s => s.delete(keys[index]));
        }
    } catch (error) {
    }
}

function skuDriveRememberFileSizes(files) {
    (files || []).forEach(file => {
        if (!file || !file.id) return;
        skuDriveFileSizeById.set(file.id, Number(file.size) || 0);
        skuDriveFileVersionById.set(file.id, String(file.modifiedTime || file.size || ''));
    });
}

async function skuDriveLoadCachedListing() {
    if (skuDriveListingCache) return skuDriveListingCache;
    try {
        const entry = await skuDriveIdbRequest('meta', 'readonly', s => s.get('driveList:' + SKU_DRIVE_TEST_FOLDER_ID));
        if (entry && Array.isArray(entry.files)) {
            skuDriveListingCache = { files: entry.files, savedAt: entry.savedAt };
            skuDriveRememberFileSizes(entry.files);
        }
    } catch (error) {
    }
    return skuDriveListingCache;
}

function skuDriveRefreshListing(force) {
    if (skuDriveListingInflight) return skuDriveListingInflight;
    skuDriveListingInflight = (async () => {
        const r = (await skuDriveFastList(!!force)) || await postToSheets({ action: 'listDriveTestPdfs', folderId: SKU_DRIVE_TEST_FOLDER_ID });
        if (!r || !r.success) throw new Error((r && r.message) || 'Could not list Drive PDFs');
        const files = r.files || [];
        skuDriveListingCache = { files, savedAt: Date.now() };
        skuDriveRememberFileSizes(files);
        skuDriveIdbRequest('meta', 'readwrite', s => s.put({ key: 'driveList:' + SKU_DRIVE_TEST_FOLDER_ID, files, savedAt: skuDriveListingCache.savedAt }));
        return r;
    })().finally(() => {
        skuDriveListingInflight = null;
    });
    return skuDriveListingInflight;
}

async function skuDriveGetListingFiles(options = {}) {
    if (options.forceRefresh) return (await skuDriveRefreshListing(true)).files || [];
    const cached = await skuDriveLoadCachedListing();
    if (cached && cached.files.length) {
        if (!skuDriveListingIsFresh(cached.savedAt, Date.now(), SKU_DRIVE_LIST_FRESH_MS)) {
            skuDriveRefreshListing().catch(() => {});
        }
        return cached.files;
    }
    return (await skuDriveRefreshListing()).files || [];
}

function skuDriveFetchPdfBytes(fileId) {
    if (skuDriveState.pdfBytesCache.has(fileId)) {
        return Promise.resolve(skuDriveState.pdfBytesCache.get(fileId));
    }

    if (skuDriveState.pdfBytesInflight.has(fileId)) {
        return skuDriveState.pdfBytesInflight.get(fileId);
    }

    const request = (async () => {
        const cached = await skuDriveIdbGetPdf(fileId);
        if (cached) {
            skuDriveState.pdfBytesCache.set(fileId, cached);
            return cached;
        }
        const fast = await skuDriveFastFetchPdf(fileId);
        if (fast) {
            skuDriveState.pdfBytesCache.set(fileId, fast);
            skuDriveIdbPutPdf(fileId, fast);
            return fast;
        }
        const result = await postToSheets({ action: 'getDrivePdfBase64', fileId });
        if (!result || result.success === false) {
            throw new Error((result && result.message) || 'PDF fetch failed');
        }
        if (!result.base64) throw new Error('No PDF data returned');

        const binary = atob(result.base64);
        const bytes = new Uint8Array(binary.length);
        for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
        skuDriveState.pdfBytesCache.set(fileId, bytes);
        skuDriveIdbPutPdf(fileId, bytes);
        return bytes;
    })();

    const tracked = request.finally(() => {
        skuDriveState.pdfBytesInflight.delete(fileId);
    });
    skuDriveState.pdfBytesInflight.set(fileId, tracked);
    return tracked;
}

async function ensureSkuDrivePdfBytes(fileIds, onProgress, options = {}) {
    const uniqueIds = [...new Set((fileIds || []).filter(Boolean))];
    const missingIds = uniqueIds.filter(fileId => !skuDriveState.pdfBytesCache.has(fileId));
    const total = missingIds.length;
    const silent = !!options.silent;
    const generation = options.generation;
    const isStale = () => generation !== undefined && generation !== skuDriveState.prefetchGeneration;
    let completed = 0;
    if (onProgress) onProgress(completed, total);
    if (total === 0) return;

    let cursor = 0;
    const failures = [];
    const workers = Array.from({ length: Math.min(SKU_DRIVE_FETCH_CONCURRENCY, total) }, async () => {
        while (cursor < total) {
            if (isStale()) return;
            const fileId = missingIds[cursor++];
            try {
                await skuDriveFetchPdfBytes(fileId);
            } catch (error) {
                failures.push(`${fileId}: ${error.message || error}`);
                if (!silent) console.error('Error fetching Drive PDF:', fileId, error);
            }
            completed += 1;
            if (onProgress) onProgress(completed, total);
        }
    });

    await Promise.all(workers);
    if (failures.length > 0 && !silent) {
        throw new Error(`Could not fetch ${failures.length} PDF(s). ${failures[0]}`);
    }
}

function skuDriveUpdateCacheBadge() {
    if (!skuDriveCacheBadge) return;

    const fileIds = [...new Set(skuDriveState.expandedPdfs.map(copy => copy.fileId).filter(Boolean))];
    const total = fileIds.length;
    const done = fileIds.filter(fileId => skuDriveState.pdfBytesCache.has(fileId)).length;
    const text = skuDriveFormatPrefetchStatus(done, total);

    skuDriveCacheBadge.textContent = text;
    skuDriveCacheBadge.hidden = !text;
    skuDriveCacheBadge.classList.toggle('is-ready', total > 0 && done >= total);
}

function skuDriveStartPrefetch() {
    skuDriveState.prefetchGeneration += 1;
    const generation = skuDriveState.prefetchGeneration;
    const fileIds = [...new Set(skuDriveState.expandedPdfs.map(copy => copy.fileId).filter(Boolean))];

    skuDriveUpdateCacheBadge();
    if (fileIds.length === 0) return;

    const refreshBadge = () => {
        if (generation === skuDriveState.prefetchGeneration) skuDriveUpdateCacheBadge();
    };

    ensureSkuDrivePdfBytes(fileIds, refreshBadge, { silent: true, generation })
        .catch(() => {})
        .finally(refreshBadge);
}

function skuDriveGetMergedOrderCopies() {
    const seenKeys = new Set();
    return skuDriveGetQueueCopies()
        .filter(copy => {
            if (seenKeys.has(copy.key)) return false;
            seenKeys.add(copy.key);
            return true;
        })
        .sort((left, right) => {
            const nameCompare = skuDriveCollator.compare(skuDriveBaseName(left.fileName), skuDriveBaseName(right.fileName));
            if (nameCompare !== 0) return nameCompare;

            const skuCompare = skuDriveCollator.compare(String(left.sku || ''), String(right.sku || ''));
            if (skuCompare !== 0) return skuCompare;

            return Number(left.copyIndex || 0) - Number(right.copyIndex || 0);
        });
}

async function buildSkuDriveMergedPdf(onProgress) {
    const copies = skuDriveGetMergedOrderCopies();
    await ensureSkuDrivePdfBytes(copies.map(pdf => pdf.fileId), onProgress);

    const mergedPdf = await PDFLib.PDFDocument.create();
    const loadedSources = new Map();
    for (const copy of copies) {
        const bytes = skuDriveState.pdfBytesCache.get(copy.fileId);
        if (!bytes) continue;
        let sourcePdf = loadedSources.get(copy.fileId);
        if (!sourcePdf) {
            sourcePdf = await PDFLib.PDFDocument.load(bytes.slice());
            loadedSources.set(copy.fileId, sourcePdf);
        }
        const pages = await mergedPdf.copyPages(sourcePdf, sourcePdf.getPageIndices());
        pages.forEach(page => mergedPdf.addPage(page));
    }
    return mergedPdf.save();
}

async function downloadSkuDriveMergedPdf() {
    if (skuDriveGetQueueCopies().length === 0) {
        skuDriveSetActionStatus('No PDFs to download.', true);
        return;
    }

    skuDriveSetActionsBusy(true);
    try {
        const bytes = await buildSkuDriveMergedPdf((done, total) => {
            if (total > 0) skuDriveSetActionStatus(`Fetching PDFs ${done}/${total}...`);
        });
        skuDriveDownloadBlob(new Blob([bytes], { type: 'application/pdf' }), `SKU_PDFs_${skuDriveDateStamp()}.pdf`);
        skuDriveSetActionStatus('Merged PDF downloaded.');
        skuDriveUpdateCacheBadge();
    } catch (error) {
        console.error('Error merging SKU PDFs:', error);
        skuDriveSetActionStatus(error.message || 'Could not merge PDFs.', true);
    } finally {
        skuDriveSetActionsBusy(false);
    }
}

function skuDriveClosePreview() {
    const overlay = skuDriveState.previewElement;
    if (!overlay) return;

    skuDriveState.previewElement = null;
    overlay.remove();

    try {
        if (navigator.keyboard && typeof navigator.keyboard.unlock === 'function') navigator.keyboard.unlock();
    } catch (error) {
        // Keyboard Lock is optional.
    }
}

function openSkuDriveFullPreview(fileId, title) {
    if (!fileId) return;

    skuDriveClosePreview();

    const host = skuDriveResults || document.body;
    const encodedId = encodeURIComponent(fileId);
    const overlay = document.createElement('div');
    overlay.className = 'sku-drive-preview-overlay';
    overlay.setAttribute('role', 'dialog');
    overlay.setAttribute('aria-modal', 'true');

    const dialog = document.createElement('div');
    dialog.className = 'sku-drive-preview-dialog';

    const header = document.createElement('div');
    header.className = 'sku-drive-preview-header';

    const heading = document.createElement('h3');
    heading.className = 'sku-drive-preview-title';
    heading.textContent = title || 'PDF preview';
    heading.title = title || '';

    const openLink = document.createElement('a');
    openLink.className = 'sku-drive-btn sku-drive-btn-quiet';
    openLink.href = `https://drive.google.com/file/d/${encodedId}/view`;
    openLink.target = '_blank';
    openLink.rel = 'noopener';
    openLink.textContent = 'Open in Drive';

    const closeBtn = document.createElement('button');
    closeBtn.type = 'button';
    closeBtn.className = 'sku-drive-btn sku-drive-btn-quiet';
    closeBtn.textContent = 'Close';
    closeBtn.title = 'Close (Esc)';
    closeBtn.addEventListener('click', skuDriveClosePreview);

    header.append(heading, openLink, closeBtn);

    const frame = document.createElement('iframe');
    frame.className = 'sku-drive-preview-frame';
    frame.src = `https://drive.google.com/file/d/${encodedId}/preview`;
    frame.allow = 'autoplay';
    frame.title = title || 'PDF preview';

    dialog.append(header, frame);
    overlay.appendChild(dialog);
    overlay.addEventListener('mousedown', event => {
        if (event.target === overlay) skuDriveClosePreview();
    });

    host.appendChild(overlay);
    skuDriveState.previewElement = overlay;
    closeBtn.focus();

    try {
        if (skuDriveIsFullscreenActive() && navigator.keyboard && typeof navigator.keyboard.lock === 'function') {
            navigator.keyboard.lock(['Escape']).catch(() => {});
        }
    } catch (error) {
        // Keyboard Lock is optional.
    }
}


// ============================================
// STOCK REFILL ZIP (browser port of stock_refil_pages.py)
// STOCK ANALYSIS "Prints" + "SKU" (right of "Available") -> exact {sku}.pdf
// from the Drive test folder -> "{sku} {rounded} sets.pdf"; merged with the
// visible SKU PDFs into one ZIP download from the SKU to PDF (Drive) toolbar.
// ============================================
function stockRefillParsePrints(value) {
    const text = String(value == null ? '' : value).trim();
    if (!/^[+-]?\d+$/.test(text)) return null;
    const parsed = parseInt(text, 10);
    return Number.isFinite(parsed) ? parsed : null;
}

function stockRefillRoundSets(prints) {
    const rounded = Math.ceil(prints / 25) * 25;
    return prints === 0 && rounded === 0 ? 25 : rounded;
}

function stockRefillSafeName(name) {
    return String(name == null ? '' : name).replace(/[\\/:*?"<>|]/g, '-');
}

function stockRefillOutputName(sku, rounded) {
    return `${stockRefillSafeName(sku)} ${rounded} sets.pdf`;
}

function stockRefillFindExactPdf(sku, driveFiles) {
    const expected = `${String(sku == null ? '' : sku)}.pdf`.toLowerCase();
    return (driveFiles || []).find(file => file && String(file.name || '').toLowerCase() === expected) || null;
}

function stockRefillBuildPlan(rows, driveFiles) {
    const filesByName = new Map();
    (driveFiles || []).forEach(file => {
        const key = String((file && file.name) || '').toLowerCase();
        if (key && !filesByName.has(key)) filesByName.set(key, file);
    });

    const items = [];
    const missing = [];
    const skipped = [];

    (rows || []).forEach(row => {
        const sku = String((row && row.sku) || '').trim();
        const printsText = String(row && row.prints != null ? row.prints : '').trim();
        const rowNumber = row && row.row;

        if (!sku || !printsText) {
            if (sku || printsText) skipped.push({ row: rowNumber, sku, prints: printsText, reason: 'empty Prints or SKU' });
            return;
        }

        const prints = stockRefillParsePrints(printsText);
        if (prints === null) {
            skipped.push({ row: rowNumber, sku, prints: printsText, reason: 'Prints is not a whole number' });
            return;
        }
        if (prints < 0) {
            skipped.push({ row: rowNumber, sku, prints: printsText, reason: 'negative Prints' });
            return;
        }

        const rounded = stockRefillRoundSets(prints);
        const file = filesByName.get(`${sku}.pdf`.toLowerCase());

        if (!file) {
            missing.push({ row: rowNumber, sku, prints, rounded });
            return;
        }

        items.push({
            row: rowNumber,
            sku,
            prints,
            rounded,
            fileId: file.id,
            sourceName: file.name,
            outName: stockRefillOutputName(sku, rounded)
        });
    });

    return { items, missing, skipped };
}

function stockRefillZipName(date) {
    const value = date instanceof Date ? date : new Date();
    const pad = number => String(number).padStart(2, '0');
    return `stock-refill_${value.getFullYear()}-${pad(value.getMonth() + 1)}-${pad(value.getDate())}.zip`;
}

const STOCK_REFILL_FETCH_CONCURRENCY = 8;
const STOCK_REFILL_JSZIP_URL = 'https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js';
const STOCK_REFILL_PINSET_MAX_PAGES = 150;
const STOCK_REFILL_PINSET_BASE_NAME = 'pinset-1set';

let stockRefillJsZipPromise = null;

function stockRefillPinsetPartRanges(totalPages, maxPages) {
    const step = maxPages == null ? 150 : maxPages;
    const ranges = [];
    for (let i = 0; i < totalPages; i += step) {
        ranges.push({
            name: `${'pinset-1set'} part${i / step + 1}.pdf`,
            start: i,
            end: Math.min(i + step, totalPages)
        });
    }
    return ranges;
}

function stockRefillTotalPinsetName(totalPages) {
    return `totalpinset=${totalPages}.xyz`;
}

function stockRefillComposeZipEntries(pinsetParts, totalPages, items, bytesByFileId) {
    const usedNames = new Set();
    const entries = [];
    const addEntry = (name, data) => {
        const entryName = String(name == null ? '' : name);
        if (!entryName || !data || usedNames.has(entryName)) return;
        usedNames.add(entryName);
        entries.push({ name: entryName, data });
    };

    (pinsetParts || []).forEach(part => {
        if (!part) return;
        addEntry(part.name, part.data);
    });

    if (totalPages > 0) {
        addEntry(stockRefillTotalPinsetName(totalPages), new Uint8Array([104, 101, 108, 108, 111]));
    }

    const lookup = bytesByFileId instanceof Map
        ? bytesByFileId
        : new Map(Object.entries(bytesByFileId || {}));

    (items || []).forEach(item => {
        if (!item) return;
        addEntry(item.outName, lookup.get(item.fileId));
    });

    return entries;
}

async function stockRefillSplitPinsetPdf(mergedBytes) {
    const sourcePdf = await PDFLib.PDFDocument.load(mergedBytes);
    const totalPages = sourcePdf.getPageCount();
    const ranges = stockRefillPinsetPartRanges(totalPages, 150);
    if (ranges.length === 1) {
        return { totalPages, parts: [{ name: ranges[0].name, data: mergedBytes }] };
    }

    const parts = [];
    for (const range of ranges) {
        const partPdf = await PDFLib.PDFDocument.create();
        const indices = [];
        for (let index = range.start; index < range.end; index += 1) indices.push(index);
        const copiedPages = await partPdf.copyPages(sourcePdf, indices);
        copiedPages.forEach(page => partPdf.addPage(page));
        const data = await partPdf.save();
        parts.push({ name: range.name, data });
    }
    return { totalPages, parts };
}

function stockRefillLoadJsZip() {
    if (window.JSZip) return Promise.resolve(window.JSZip);
    if (!stockRefillJsZipPromise) {
        stockRefillJsZipPromise = new Promise((resolve, reject) => {
            const script = document.createElement('script');
            script.src = STOCK_REFILL_JSZIP_URL;
            script.async = true;
            script.onload = () => (window.JSZip ? resolve(window.JSZip) : reject(new Error('JSZip did not load.')));
            script.onerror = () => {
                stockRefillJsZipPromise = null;
                reject(new Error('Could not load the ZIP library. Check the internet connection.'));
            };
            document.head.appendChild(script);
        });
    }
    return stockRefillJsZipPromise;
}

async function stockRefillFetchPdfs(fileIds, onProgress) {
    const ids = [...new Set((fileIds || []).filter(Boolean))];
    const results = new Map();
    const failures = [];
    let cursor = 0;
    let done = 0;

    if (onProgress) onProgress(0, ids.length);

    const workers = Array.from({ length: Math.min(STOCK_REFILL_FETCH_CONCURRENCY, ids.length) }, async () => {
        while (cursor < ids.length) {
            const fileId = ids[cursor++];
            try {
                results.set(fileId, await skuDriveFetchPdfBytes(fileId));
            } catch (error) {
                failures.push({ fileId, message: error.message || String(error) });
            }
            done += 1;
            if (onProgress) onProgress(done, ids.length);
        }
    });

    await Promise.all(workers);
    return { results, failures };
}

function stockRefillDownloadBlob(blob, fileName) {
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = fileName;
    document.body.appendChild(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 60000);
}

async function runSkuDriveStockRefillZip() {
    if (skuDriveState.actionsBusy || skuDriveState.running || skuDriveActiveWorkflow !== (SKU_DRIVE_PRINT_REPLENISHMENT_ENABLED ? 'replenishment' : 'manufacturing')) return;
    const defaultTitle = 'pinset-1set parts of visible files + totalpinset + STOCK ANALYSIS refill PDFs in one ZIP';
    skuDriveSetActionsBusy(true);
    skuDriveSetActionStatus('Building merged PDF...');

    try {
        let pinset = { parts: [], totalPages: 0 };
        if (skuDriveGetQueueCopies().length > 0) {
            const mergedBytes = await buildSkuDriveMergedPdf((done, total) => {
                if (total > 0) skuDriveSetActionStatus(`Fetching PDFs ${done}/${total}...`);
            });
            skuDriveSetActionStatus('Splitting pinset PDF...');
            pinset = await stockRefillSplitPinsetPdf(mergedBytes);
        }

        const jsZipPromise = stockRefillLoadJsZip();
        jsZipPromise.catch(() => {});

        skuDriveSetActionStatus('Reading STOCK ANALYSIS and Drive test folder...');
        let sheetResult = null;
        let listResult = null;
        try {
            [sheetResult, listResult] = await Promise.all([
                postToSheets({ action: 'getStockAnalysisPrints' }),
                skuDriveGetListingFiles().then(files => ({ success: true, files }))
            ]);
        } catch (error) {
            console.error('Could not read STOCK ANALYSIS:', error);
        }

        const rows = sheetResult && Array.isArray(sheetResult.rows) ? sheetResult.rows : null;
        const sheetMessage = sheetResult && sheetResult.message ? String(sheetResult.message) : '';
        const needsAppsScriptUpdate = !rows || /unknown action/i.test(sheetMessage);

        let missing = [];
        let failures = [];
        let entries;

        if (needsAppsScriptUpdate) {
            entries = stockRefillComposeZipEntries(pinset.parts, pinset.totalPages, [], new Map());
        } else {
            let plan = stockRefillBuildPlan(rows, (listResult && listResult.files) || []);
            if (plan.missing.length > 0) {
                try {
                    const fresh = await skuDriveGetListingFiles({ forceRefresh: true });
                    plan = stockRefillBuildPlan(rows, fresh);
                } catch (error) {
                    console.error('Drive list refresh failed:', error);
                }
            }
            missing = plan.missing;
            const fetched = await stockRefillFetchPdfs(plan.items.map(item => item.fileId), (done, total) => {
                if (total > 0) skuDriveSetActionStatus(`Fetching SKU PDFs ${done}/${total}...`);
            });
            failures = fetched.failures;
            entries = stockRefillComposeZipEntries(pinset.parts, pinset.totalPages, plan.items, fetched.results);
        }

        if (!entries.length) {
            skuDriveSetActionStatus(needsAppsScriptUpdate ? 'Could not verify bulk-stock print requirements.' : (missing.length || failures.length ? 'Print files missing or failed; check requirements.' : 'No prints required.'), needsAppsScriptUpdate || missing.length > 0 || failures.length > 0);
            return;
        }
        skuDriveSetActionStatus('Creating ZIP...');
        const JSZip = await jsZipPromise;
        const zip = new JSZip();
        entries.forEach(entry => zip.file(entry.name, entry.data));
        const blob = await zip.generateAsync({ type: 'blob', compression: 'STORE' });
        const zipName = stockRefillZipName(new Date());
        stockRefillDownloadBlob(blob, zipName);
        skuDriveUpdateCacheBadge();

        const setCount = entries.length - pinset.parts.length - (pinset.totalPages > 0 ? 1 : 0);
        const notes = [`ZIP: ${pinset.parts.length} pinset part(s), totalpinset=${pinset.totalPages} + ${setCount} sets`];
        if (missing.length > 0) notes.push(`${missing.length} missing`);
        if (failures.length > 0) notes.push(`${failures.length} failed`);
        if (needsAppsScriptUpdate) notes.push('stock analysis files need the Apps Script update');
        skuDriveSetActionStatus(notes.join(', '), failures.length > 0);

        if (skuDriveStockRefillBtn) {
            skuDriveStockRefillBtn.title = missing.length > 0
                ? `Missing SKU PDFs: ${missing.map(item => item.sku).join(', ')}`
                : defaultTitle;
        }
    } catch (error) {
        console.error('SKU drive stock refill ZIP failed:', error);
        skuDriveSetActionStatus(error.message || 'Could not build the ZIP.', true);
    } finally {
        skuDriveSetActionsBusy(false);
    }
}

if (skuDriveStockRefillBtn) skuDriveStockRefillBtn.addEventListener('click', runSkuDriveStockRefillZip);

function skuSearchNormalize(value) {
    let s = String(value == null ? '' : value).trim().toLowerCase();
    s = s.replace(/\.pdf$/, '');
    s = s.trim();
    while (/^(jb|x|q)-/.test(s)) {
        s = s.replace(/^(jb|x|q)-/, '');
    }
    return s;
}

function skuSearchFindMatches(input, files) {
    const key = skuSearchNormalize(input);
    if (!key) return [];
    const matches = (files || []).filter(file => file && file.name && skuSearchNormalize(file.name) === key);
    const raw = String(input == null ? '' : input).trim().toLowerCase();
    const exact = raw.endsWith('.pdf') ? raw : `${raw}.pdf`;
    const rank = file => {
        const name = String(file.name).toLowerCase();
        if (name === exact) return 0;
        if (name.startsWith('jb-')) return 1;
        return 2;
    };
    return matches.slice().sort((a, b) => {
        const rankA = rank(a);
        const rankB = rank(b);
        if (rankA !== rankB) return rankA - rankB;
        return String(a.name).toLowerCase().localeCompare(String(b.name).toLowerCase());
    });
}

const skuSearchInput = document.getElementById('skuDriveSkuSearchInput');
const skuSearchNote = document.getElementById('skuDriveSkuSearchToast');
const skuSearchLogList = document.getElementById('skuDriveSkuSearchLog');
const skuSearchDownloadBtn = document.getElementById('skuDriveSkuSearchDownloadBtn');
const skuSearchAddBtn = document.getElementById('skuDriveSkuSearchAddBtn');
const SKU_SEARCH_LOG_KEY = 'skuDrive:skuSearchLog';
const SKU_SEARCH_LOG_MAX = 3;
let skuSearchFiles = null;
let skuSearchBusy = false;
let skuSearchLog = [];

function skuSearchLogAdd(log, entry, max) {
    const limit = Number.isFinite(max) && max > 0 ? Math.floor(max) : 10;
    const list = Array.isArray(log) ? log : [];
    if (!entry || typeof entry !== 'object') return list.slice(0, limit);
    return [entry, ...list].slice(0, limit);
}

function skuSearchBuildAddedCopy(file, existingCopies, copyCounter) {
    const safeFile = file && typeof file === 'object' ? file : {};
    const fileId = safeFile.id == null ? '' : String(safeFile.id);
    const fileName = safeFile.name == null ? '' : String(safeFile.name);
    const copies = Array.isArray(existingCopies) ? existingCopies : [];
    const sameFileCopies = copies.filter(copy => copy && String(copy.fileId) === fileId);
    const existing = sameFileCopies.length ? sameFileCopies[sameFileCopies.length - 1] : null;
    const sku = existing && existing.sku != null && String(existing.sku) !== ''
        ? existing.sku
        : fileName.replace(/\.pdf$/i, '');
    const maxCopyIndex = sameFileCopies.reduce((max, copy) => {
        const value = Number(copy && copy.copyIndex) || 0;
        return value > max ? value : max;
    }, 0);
    const copyIndex = sameFileCopies.length ? (maxCopyIndex + 1) : 1;
    const nextCounter = (Number(copyCounter) || 0) + 1;
    return {
        copyCounter: nextCounter,
        copy: {
            sku: sku,
            copyIndex: copyIndex,
            fileId: fileId,
            fileName: fileName,
            thumbnailUrl: null,
            key: `copy-${nextCounter}-${fileId}-${copyIndex}`
        }
    };
}

function skuSearchNoteText(state, value) {
    const label = value == null ? '' : String(value);
    if (state === 'searching') return 'Searching…';
    if (state === 'found') return `Found & downloaded: ${label}`;
    if (state === 'added') return `Added: ${label}`;
    if (state === 'missing') return `File not found: ${label}`;
    if (state === 'error') return `Error: ${label}`;
    return '';
}

function skuSearchFormatTime(at) {
    const date = new Date(Number(at) || Date.now());
    const hours = String(date.getHours()).padStart(2, '0');
    const minutes = String(date.getMinutes()).padStart(2, '0');
    return `${hours}:${minutes}`;
}

function skuSearchLoadLog() {
    try {
        const stored = localStorage.getItem(SKU_SEARCH_LOG_KEY);
        const parsed = stored ? JSON.parse(stored) : [];
        if (!Array.isArray(parsed)) return [];
        return parsed.filter(entry => entry && typeof entry === 'object').slice(0, SKU_SEARCH_LOG_MAX);
    } catch (error) {
        return [];
    }
}

function skuSearchSaveLog() {
    try {
        localStorage.setItem(SKU_SEARCH_LOG_KEY, JSON.stringify(skuSearchLog));
    } catch (error) {
        return;
    }
}

function skuSearchRenderLog() {
    if (!skuSearchLogList) return;
    skuSearchLogList.innerHTML = '';
    skuSearchLog.forEach(entry => {
        const item = document.createElement('li');
        item.className = entry.ok ? 'is-found' : 'is-error';
        const time = document.createElement('time');
        time.textContent = skuSearchFormatTime(entry.at);
        const text = document.createElement('span');
        text.textContent = entry.text == null ? '' : String(entry.text);
        item.append(time, text);
        skuSearchLogList.appendChild(item);
    });
}

function skuSearchPushLog(entry) {
    skuSearchLog = skuSearchLogAdd(skuSearchLog, entry, SKU_SEARCH_LOG_MAX);
    skuSearchSaveLog();
    skuSearchRenderLog();
}

function skuSearchSetNote(state, value) {
    if (!skuSearchNote) return;
    skuSearchNote.textContent = skuSearchNoteText(state, value);
    skuSearchNote.classList.toggle('is-found', state === 'found' || state === 'added');
    skuSearchNote.classList.toggle('is-error', state === 'missing' || state === 'error');
}

skuSearchLog = skuSearchLoadLog();
skuSearchSaveLog();
skuSearchRenderLog();

async function skuSearchListFiles(forceRefresh) {
    if (!forceRefresh && Array.isArray(skuDriveState.drivePdfs) && skuDriveState.drivePdfs.length && !skuDriveListingCache) return skuDriveState.drivePdfs;
    const files = await skuDriveGetListingFiles({ forceRefresh: !!forceRefresh });
    skuSearchFiles = files;
    return files;
}

let skuSearchPrefetchTimer = null;
if (skuSearchInput) skuSearchInput.addEventListener('input', () => {
    clearTimeout(skuSearchPrefetchTimer);
    skuSearchPrefetchTimer = setTimeout(async () => {
        try {
            const raw = skuSearchInput.value.trim();
            if (!raw) return;
            const cached = skuDriveListingCache ? skuDriveListingCache.files : (skuDriveState.drivePdfs || []);
            const m = skuSearchFindMatches(raw, cached);
            if (m.length) skuDriveFetchPdfBytes(m[0].id).catch(() => {});
        } catch (e) {}
    }, 250);
});

async function runSkuSearchDownload() {
    if (skuSearchBusy) return;
    if (!skuSearchInput) return;
    const raw = skuSearchInput.value.trim();
    if (!raw) return;
    skuSearchBusy = true;
    skuSearchSetNote('searching');
    try {
        let matches = skuSearchFindMatches(raw, await skuSearchListFiles(false));
        if (!matches.length) {
            try {
                matches = skuSearchFindMatches(raw, await skuSearchListFiles(true));
            } catch (refreshError) {
                matches = [];
            }
        }
        if (!matches.length) {
            skuSearchSetNote('missing', raw);
            skuSearchPushLog({ ok: false, text: `Not found: ${raw}`, at: Date.now() });
            return;
        }
        const file = matches[0];
        const bytes = await skuDriveFetchPdfBytes(file.id);
        skuDriveDownloadBlob(new Blob([bytes], { type: 'application/pdf' }), file.name);
        skuSearchSetNote('found', file.name + (matches.length > 1 ? ` (${matches.length} matches)` : ''));
        skuSearchPushLog({ ok: true, text: file.name, at: Date.now() });
        skuSearchInput.select();
        if (typeof skuDriveUpdateCacheBadge === 'function') skuDriveUpdateCacheBadge();
    } catch (error) {
        console.error('SKU search failed:', error);
        const message = error && error.message ? error.message : 'Download failed';
        skuSearchSetNote('error', message);
        skuSearchPushLog({ ok: false, text: `${raw}: ${message}`, at: Date.now() });
    } finally {
        skuSearchBusy = false;
    }
}

async function runSkuSearchAddToView() {
    if (skuSearchBusy) return;
    if (!skuSearchInput) return;
    const raw = skuSearchInput.value.trim();
    if (!raw) return;
    skuSearchBusy = true;
    skuSearchSetNote('searching');
    try {
        let matches = skuSearchFindMatches(raw, await skuSearchListFiles(false));
        if (!matches.length) {
            try {
                matches = skuSearchFindMatches(raw, await skuSearchListFiles(true));
            } catch (refreshError) {
                matches = [];
            }
        }
        if (!matches.length) {
            skuSearchSetNote('missing', raw);
            skuSearchPushLog({ ok: false, text: `Not found: ${raw}`, at: Date.now() });
            return;
        }
        const file = matches[0];
        const built = skuSearchBuildAddedCopy(file, skuDriveState.expandedPdfs, skuDriveState.copyCounter);
        skuDriveRecordUndo();
        skuDriveState.copyCounter = built.copyCounter;
        skuDriveState.expandedPdfs.push(built.copy);
        if (skuDriveResults) skuDriveResults.hidden = false;
        skuDriveEnsureSelectionValid();
        renderSkuDriveWorkspace();
        skuDriveSaveWorkspace();
        if (typeof skuDriveStartPrefetch === 'function') skuDriveStartPrefetch();
        skuSearchSetNote('added', file.name);
        skuSearchPushLog({ ok: true, text: `Added: ${file.name}`, at: Date.now() });
        skuSearchInput.select();
    } catch (error) {
        console.error('SKU search add failed:', error);
        const message = error && error.message ? error.message : 'Add failed';
        skuSearchSetNote('error', message);
        skuSearchPushLog({ ok: false, text: `${raw}: ${message}`, at: Date.now() });
    } finally {
        skuSearchBusy = false;
    }
}

if (skuSearchDownloadBtn) skuSearchDownloadBtn.addEventListener('click', runSkuSearchDownload);
if (skuSearchAddBtn) skuSearchAddBtn.addEventListener('click', runSkuSearchAddToView);

if (skuSearchInput) skuSearchInput.addEventListener('keydown', event => {
    if (event.key === 'Enter') {
        event.preventDefault();
        event.stopPropagation();
        runSkuSearchAddToView();
    }
});

(function skuDriveWarmDriveCache() {
    const start = () => {
        skuDriveLoadCachedListing().then(cached => {
            if (!cached || !skuDriveListingIsFresh(cached.savedAt, Date.now(), SKU_DRIVE_LIST_FRESH_MS)) skuDriveRefreshListing().catch(() => {});
        }).catch(() => {});
    };
    if (typeof requestIdleCallback === 'function') requestIdleCallback(start, { timeout: 2000 });
    else setTimeout(start, 500);
})();
