# Литература для связанного расчёта N, Mx, My, T, Qx, Qy

PDF в этой папке — неизменённые копии из архивов авторов и издателей. Копии хранятся локально в рабочей папке проекта. В Git включаются библиография, SHA-256 и воспроизводимые команды получения. Перед внешним распространением копий учитывайте условия источника.

Трассировка формул и пояснения к ним ведутся по-русски. Для мемуара
Сен-Венана найдено русское издание 1961 года.

| Локальный файл | Библиография и источник | SHA-256 |
| --- | --- | --- |
| `NumericalControl/Gill-Murray-Saunders-Wright-1989-AntiCycling.pdf` | P. E. Gill, W. Murray, M. A. Saunders, M. H. Wright. *A practical anti-cycling procedure for linearly constrained optimization*. Mathematical Programming 45, 437–474 (1989). § 3.2 описывает двухпроходный выбор по Харрису при малом ведущем элементе. [DOI](https://doi.org/10.1007/BF01589114), [Stanford SOL](https://web.stanford.edu/group/SOL/papers/EXPAND.pdf), [сохранённая копия с зеркала](https://convexoptimization.com/sol/papers/EXPAND.pdf). | `fd9f5cf56d08f969d2e787685a715c57b16ce65c03bb09a6ff6f0b3bec95982f` |
| `NumericalControl/May-Vignollet-deBorst-2016-Energy-Control.pdf` | S. May, J. Vignollet, R. de Borst. *A new arc-length control method based on the rates of the internal and the dissipated energy*. Engineering Computations 33(1), 100–115 (2016). Проверена альтернативная координата продолжения по изменению внутренних переменных ASD. Её связь с энергией диссипации требует отдельного вывода. [Карточка и лицензия CC BY-NC 4.0](https://eprints.whiterose.ac.uk/id/eprint/100670/), [авторская версия PDF](https://eprints.whiterose.ac.uk/id/eprint/100670/1/draft.pdf). | `770adea5618d7b82af6fe8cbe2eda313de60eb6388b5ca9c96571d02e8dcac21` |
| `Freddi-Murat-Paroni-2010-Saint-Venant.pdf` | L. Freddi, F. Murat, R. Paroni. *Saint-Venant’s theory for beams with multi-connected cross-section: justification and error estimate*. Уравнения (20)–(23) дают постановку функции напряжений Прандтля и интеграл крутильной жёсткости. Для однородного квадрата проверены два независимых ряда решения. [PDF в научном архиве SNS](https://cvgmt.sns.it/media/doc/paper/551/fmp-2010-published-version.pdf). | `07A88EC181256E615BA29456921DE86671266D261EEA09EC70177A62FD6FB6AB` |
| `Poliotti-Bairan-2020-B-spline-section.pdf` | M. Poliotti, J. M. Bairán. *B-spline sectional model for general 3D effects in reinforced concrete elements*. Engineering Structures 207, 110200 (2020). [DOI](https://doi.org/10.1016/j.engstruct.2020.110200), [авторский PDF](https://upcommons.upc.edu/bitstreams/6ada7d69-15ee-4a9a-bc85-c32aeaa1ecfd/download). [Запись лицензии CC BY-NC-ND 4.0](https://agris.fao.org/search/en/providers/124988/records/6748869c7625988a371d1307). | `0fc6dde8b392b3444fadb6a1d770348df4b5861dbe8e4b766fbd4782dd06fd83` |
| `Poliotti-Bairan-2019-Evolutive-dilatancy.pdf` | M. Poliotti, J. M. Bairán. *A new concrete plastic-damage model with an evolutive dilatancy parameter*. Engineering Structures 189, 541–549 (2019). [DOI](https://doi.org/10.1016/j.engstruct.2019.03.086), [карточка UPC](https://hdl.handle.net/2117/131799), [авторский PDF](https://upcommons.upc.edu/server/api/core/bitstreams/24ee0506-67b8-4f2b-84ef-9577d362bf21/content). | `55b25e1c0ef995543e8f7414f04be670b112c294a9c69d02c1ece20ec9e0a08d` |
| `Osorio-Bustamante-2012-H45-Thesis.pdf` | E. F. Osorio Bustamante. *Efectos de los esfuerzos cortantes biaxiales en la respuesta sísmica de columnas de hormigón armado*. Диссертация UPC, 2012. Рис. 3-4 и табл. 3-2 содержат кривую и свойства H45. Рис. 4-1 и 4-2 содержат измерения продольной, поперечной и объёмной деформаций H35_01. [Карточка UPC](https://hdl.handle.net/2117/94961), [авторский PDF](https://upcommons.upc.edu/server/api/core/bitstreams/c7391d0a-e542-4b51-afd2-2796fa29258e/content). | `07153ac566681cb55797dca3d0cdc7206fee4122fc9fa20ba9d8da52aba7c18d` |
| `Bairan-2005-TINSA-thesis.pdf` | J. M. Bairán García. *A non-linear coupled model for the analysis of reinforced concrete sections under bending, shear, torsion and axial forces*. Диссертация UPC, 2005. [DOI](https://doi.org/10.5821/dissertation-2117-93489), [авторский PDF](https://upcommons.upc.edu/bitstream/handle/2117/93489/TJBG1de1.pdf). | `5b653fd1cd05ddf257c62f3121e3f537a370495b0e3ca75a3004618dca8ae142` |
| `Bairan-Mari-WCEE2004.pdf` | J. M. Bairán García, A. R. Marí Bernat. Доклад 840 на 13-й World Conference on Earthquake Engineering, 2004. Расчёт стержня в зоне постоянной поперечной силы и сравнение с опытом Kani. [PDF сборника](https://www.iitk.ac.in/nicee/wcee/article/13_840.pdf). | `34f738a5261288c59d3efbddc3c0f7d3f19fea92038f3dbe4b7c0486377be290` |
| `Benyahi-et-al-2021-SK3-Shear.pdf` | K. Benyahi, M. S. Kachi, Y. Bouafia, S. Barboura, J. Li. *Reliability assessment of the behavior of reinforced and/or prestressed concrete beams sections in shear failure*. Frattura ed Integrità Strutturale 57, 195–222 (2021). Табл. 2 содержит экспериментальные и расчётные пределы SK3. [DOI](https://doi.org/10.3221/IGF-ESIS.57.16), [PDF издателя, CC BY 4.0](https://fracturae.com/index.php/fis/article/download/3057/3268/16251), [копия PDF](https://pdfs.semanticscholar.org/b3dc/e841281a5da0adbace52b30a90067907d7be.pdf). | `9404cee73312cb0c3174fdf9a815960b60db99a1354707a2940c039d499f3cd4` |
| `Broyden-1965-Nonlinear-Equations.pdf` | C. G. Broyden. *A Class of Methods for Solving Nonlinear Simultaneous Equations*. Mathematics of Computation 19 (92), 577–593, 1965. Секущая поправка касательной к системе равновесия. [DOI](https://doi.org/10.1090/S0025-5718-1965-0198670-6), [PDF в архиве курса UNM](https://math.unm.edu/~vageli/courses/Ma576/Broyden_65.pdf). | `11d748ec088cd1a472a31ad90b67f63d48f5829e97d0faf2b668870265378d43` |
| `NumericalContinuation/Semenov-Leonov-2019-Continuation.pdf` | А. А. Семенов, С. С. Леонов. «Метод непрерывного продолжения решения по наилучшему параметру при расчете оболочечных конструкций». Учен. зап. Казан. ун-та. Сер. Физ.-матем. науки, 2019, т. 161, кн. 2, с. 230–249. Раздел 1.3, с. 234–235, формулы (9)–(15) использованы для исследования поворота вспомогательной ветви уравнений равновесия. Сохранена полная издательская версия на русском языке. [DOI](https://doi.org/10.26907/2541-7746.2019.2.230-249) · [PDF Казанского университета](https://kpfu.ru/portal/docs/F2002963978/UZKUSFMN_161_2_05.pdf) · [Условия журнала](https://kpfu.ru/uz-eng/phm/about-the-journal) · [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/). | `76E2C8A2BCFB1E4BE2CAC74E590FEC17DBCB42FA989A44F3100195AC735F8594` |
| `NumericalContinuation/Alt-Godau-1995-Frechet-Distance.pdf` | H. Alt, M. Godau. *Computing the Fréchet Distance Between Two Polygonal Curves*. International Journal of Computational Geometry & Applications 5(1–2), 75–91 (1995). Монотонная достижимость в диаграмме свободного пространства использована для сопоставления полей продолжения. Радиус и условие сонаправленности взяты из контрольной задачи НДМ. [DOI](https://doi.org/10.1142/S0218195995000064), [PDF Утрехтского университета](https://webspace.science.uu.nl/~kreve101/asci/ag-cfdbt-95.pdf). | `fe33c3d5c1481997a3f89fcd5c83a78824b4ab2949264b503efa4d129f0029b4` |
| `Rheinboldt-Burkardt-1983-Locally-Parameterized-Continuation.pdf` | W. C. Rheinboldt, J. V. Burkardt. *A Locally Parameterized Continuation Process*. ACM Transactions on Mathematical Software 9 (2), 215–235, 1983. Локальная координата продолжения и выбор альтернативной компоненты. [DOI](https://doi.org/10.1145/357456.357460), [авторский PDF](https://people.math.sc.edu/Burkardt/publications/rb_toms1_1983.pdf). | `00d7a980ecfdd7246df61a36b08b391359dee8ea59b89969fd538b694420aa53` |
| `Kuznetsov-2004-Best-Parameterization.pdf` | Е. Б. Кузнецов. «Наилучшая параметризация при построении кривых». ЖВМиМФ, 44 (9), 1540–1551, 2004. §2 обосновывает смену локального параметра при вырождении соответствующего минора. В §3, формула (3.4), дан секущий прогноз при равном шаге по длине дуги. В НДМ сохранены собственные критерии равновесия и материальной истории. [Карточка Math-Net](https://www.mathnet.ru/rus/zvmmf773), [PDF](https://m.mathnet.ru/php/getFT.phtml?jrnid=zvmmf&paperid=773&what=fullt&option_lang=rus). | `d40934320011940bca5d8bdf269dbce07c47102ae8c6f793efe09af307d3f3ea` |
| `More-1977-Levenberg-Marquardt-Argonne.pdf` | J. J. Moré. *The Levenberg–Marquardt Algorithm: Implementation and Theory*. Препринт Argonne National Laboratory, 1977. Масштабированные демпфированные поправки по полной невязке. [Отчёт и авторский PDF](https://www.osti.gov/servlets/purl/7256021). | `5d72d5b8befc5d3a29c0b2061e32e208531d17b2e7d07e608c34be6ac19104b9` |
| `Simo-Taylor-1985-Consistent-Tangent.pdf` | J. C. Simo, R. L. Taylor. *Consistent tangent operators for rate-independent elastoplasticity*. Computer Methods in Applied Mechanics and Engineering 48, 101–118, 1985. Согласованность касательной с дискретным обновлением пластического материала. [DOI](https://doi.org/10.1016/0045-7825(85)90070-2), [копия статьи](https://oss.jishulink.com/upload/201706/1498574013028_Consistent_tangent_operators_for_rate-independent_elastoplasticity.pdf). | `c4ff76f1c7563e8bbf1146c4a0ae73c715611fe200ba9eb35d3e820bcc8bf730` |
| `Conte-Barbato-Spacone-2004-ResponseSensitivity.pdf` | J. P. Conte, M. Barbato, E. Spacone. *Finite element response sensitivity analysis using force-based frame models*. International Journal for Numerical Methods in Engineering 59(13), 1781–1820, 2004. Уравнения (25), (28) и § 4.1 о дифференцировании равновесия и истории материала. [DOI](https://doi.org/10.1002/nme.994), [авторский PDF](https://barbatolab.ucdavis.edu/sites/g/files/dgvnsk10506/files/inline-files/01_Conte_Barbato_Spacone_IJNME_2004.pdf). | `b7d47f7a43a1ee5e02459c4ba3b691dde7f21d27e76231bdbc7acddffe4c68e1` |
| `Barbato-Conte-2006-SmoothNonSmooth.pdf` | M. Barbato, J. P. Conte. *Finite element structural response sensitivity and reliability analyses using smooth versus non-smooth material constitutive models*. International Journal of Reliability and Safety 1(1/2), 3–39, 2006. Сопоставление скачков чувствительности при негладких законах и достаточное условие непрерывности для квазистатических моделей с одноосными законами в приложении. [Издатель и DOI](https://www.inderscience.com/info/e_inarticle.php?artid=10688), [авторский PDF](https://barbatolab.ucdavis.edu/sites/g/files/dgvnsk10506/files/inline-files/05_Barbato_Conte_IJRS_2006.pdf). | `16179a01231d12b6ae8a252ca32d06fee3b052e3372c65bcb2d0abb377223d4f` |
| `Bairan-Mari-Mohr-TINSA-2010.pdf` | J. M. Bairán, A. R. Marí, S. Mohr. *Estudio del comportamiento del hormigón armado ante esfuerzos normales y tangentes mediante modelos seccionales de interacción completa*. Informes de la Construcción 62 (518), 65–77, 2010. Испанский текст. [DOI](https://doi.org/10.3989/ic.09.021), [копия PDF](https://pdfs.semanticscholar.org/09e3/36364173081a29440b2437273d2154980d77.pdf). | `04592c11e6995e234497f4373390f50c6ea4387aad470aa9cdaf5aaebc3b8306` |
| `Kagermanov-Ceresa-2018.pdf` | A. Kagermanov, P. Ceresa. *3D Fiber-Based Frame Element with Multiaxial Stress Interaction for RC Structures*. Advances in Civil Engineering, 8596970 (2018). [Издатель и лицензия CC BY](https://onlinelibrary.wiley.com/doi/10.1155/2018/8596970), [копия PDF](https://pdfs.semanticscholar.org/45b6/2b96db840a180cbdadca81bbd4f87e691440.pdf). | `7d9b0fd7d0bc62e5d77fa7a7727733bc109ef8c3ad33149e2f50b7f4c64f08b7` |
| `Collins-Vecchio-Mehlhorn-1985-PanelCompetition.pdf` | M. P. Collins, F. J. Vecchio, G. Mehlhorn. *An international competition to predict the response of reinforced concrete panels*. Canadian Journal of Civil Engineering 12(3), 624–644, 1985. Табл. 3 содержит измеренные деформации PV25 на четырёх уровнях нагрузки. [DOI](https://doi.org/10.1139/l85-070), [репозиторий Университета Торонто](https://hdl.handle.net/1807/10031). | `aed1f1c1b59085a0d0edcf666684bab3590a3c2dbb8d4e8032dce03f4b6444f0` |
| `Vecchio-Collins-1986-Primary-Panels.pdf` | F. J. Vecchio, M. P. Collins. *The Modified Compression-Field Theory for Reinforced Concrete Elements Subjected to Shear*. ACI Journal 83(2), 219–231, 1986. Табл. 1 содержит результаты панельных испытаний при чистом сдвиге и при совместном сдвиге и нормальных напряжениях. [DOI](https://doi.org/10.14359/10416), [копия исследовательской группы](https://www.vectoranalysisgroup.com/journal_publications/jp2.pdf). | `0dba6d0865906c7f998bb2c5cd2392a11f7d794be5644c6f0833e3c66c34f567` |
| `Vecchio-Collins-1988-SK3.pdf` | F. J. Vecchio, M. P. Collins. *Predicting the Response of Reinforced Concrete Beams Subjected to Shear Using the Modified Compression Field Theory*. ACI Structural Journal 85(3), 258–268, 1988. Табл. 1, рис. 10 и сопровождающий текст о свойствах, центральной зоне измерений и кривой балки SK3. [DOI](https://doi.org/10.14359/2515), [копия исследовательской группы](https://vectoranalysisgroup.com/journal_publications/jp4.pdf). | `d58dbd21b09ca181371f180d331a65957b27298d82362f966c475db2b27420a8` |
| `Huang-et-al-2019-SK3.pdf` | Z. Huang, Y. Tu, S. Meng, C. Sabau, C. Popescu, G. Sas. *Experimental study on shear deformation of reinforced concrete beams using digital image correlation*. Engineering Structures 181, 670–698, 2019. §6 и табл. 5 сопоставляют средний сдвиг и жёсткость опытных балок, включая SK3. [DOI](https://doi.org/10.1016/j.engstruct.2018.12.056), [открытый авторский препринт NVA](https://nva.sikt.no/registration/0198cc6a71f5-43422544-5b5c-4f80-974b-dd1b87fa4f86). | `3314ed1cd8a394534836c3836b4a2d556462728b0d4dede2d12269c3cdc7f907` |
| `MnDOT-2005-ASTM-Bar-Dimensions.pdf` | Minnesota Department of Transportation, *Bridge Construction Manual*, §5-393.250, рис. F 5-393.261, 2005. Справочная таблица связывает дюймовые обозначения стержней с номинальными площадями и диаметрами. [Документ Minnesota DOT](https://dot.mn.gov/bridge/pdf/constrmanual/chapter250.pdf). | `397baec1e07d01164abf2bc4150c9362d015376ce4218f72f85bee35cfd6273f` |
| `Wang-Huang-2017-MVT-NMVT.pdf` | P. Wang, Z. Huang. *A unified approach for determining the ultimate strength of RC members subjected to combined axial force, bending, shear and torsion*. PLOS ONE 12(4), e0175834, 2017. Нагрузочные стадии и результаты балок MVT и NMVT. [DOI и лицензия CC BY](https://doi.org/10.1371/journal.pone.0175834), [PDF издателя](https://journals.plos.org/plosone/article/file?id=10.1371/journal.pone.0175834&type=printable). | `6caace6ae16b06f76d16549d0b1cdbc6df12b4738fe326d0a3091b6098cbff3e` |
| `Yamamoto-Vecchio-2001-RASP.pdf` | T. Yamamoto, F. J. Vecchio. *Analysis of Reinforced Concrete Shells for Transverse Shear and Torsion*. ACI Structural Journal 98(2), 191–200, 2001. [DOI](https://doi.org/10.14359/10187), [копия исследовательской группы](https://www.vectoranalysisgroup.com/journal_publications/jp37.pdf). | `93612557981758e2fc5c0396df3cf1820da0c2d23e06a8cd41c91b9964c9b23b` |
| `Kuan-Bruun-Bentz-Collins-2020-ACI-SP344-04.pdf` | A. Kuan, E. P. G. Bruun, E. C. Bentz, M. P. Collins. *Alternative Design Procedures for Torsion in ACI 318-19: A Comparative Study*. ACI SP-344, с. 64–91, 2020. Номинальное сечение серии TBU и опытные предельные точки на рис. 9, с. 77. [DOI](https://doi.org/10.14359/51728291), [авторский PDF](https://static.wixstatic.com/ugd/a76105_a9e6a82e6f9a4d789ffce265a3aba8d2.pdf). | `814e9d4d584216f55499ecdbf9b16150401afff14d2631a3f0cb6b7c497c0b27` |
| `Lopes-Bernardo-2009-PureTorsion.pdf` | S. M. R. Lopes, L. F. A. Bernardo. *Twist behavior of high-strength concrete hollow beams – Formation of plastic hinges along the length*. Engineering Structures 31, 138–149, 2009. [DOI](https://doi.org/10.1016/j.engstruct.2008.08.003), [копия PDF](https://cmadeubi.wordpress.com/wp-content/uploads/2013/06/twist-behavior-of-high-strength-concrete-hollow-beamse28093formation-of-plastic-hinges-along-the-length.pdf). | `e1a825de9f4099a2e8cdf355696da22bbc75f2a6ae0582a76bd844e4b1e9a6b6` |
| `Lopes-Bernardo-2014-TorsionFailure.pdf` | S. M. R. Lopes, L. F. A. Bernardo. *Cracking and failure mode in HSC hollow beams under torsion*. Construction and Building Materials 51, 163–178, 2014. Локализация трещин и классификация механизма разрушения A2. [DOI](https://doi.org/10.1016/j.conbuildmat.2013.10.062), [копия PDF лаборатории](https://cmadeubi.wordpress.com/wp-content/uploads/2015/10/construction-and-building-materials-volume-51-31-january-2014-pages-163e28093178.pdf). | `c5acb30732f7eba9300798173b94ca0ae47ff60f569935a2d7f1c55f707313a1` |
| `Bernardo-et-al-2013-A2-HollowBeams.pdf` | L. F. A. Bernardo, J. M. A. Andrade, L. A. Pereira-de-Oliveira. *Reinforced and prestressed concrete hollow beams under torsion*. Journal of Civil Engineering and Management 19(S1), S141–S152, 2013. [DOI](https://doi.org/10.3846/13923730.2013.801895), [PDF издателя](https://journals.vilniustech.lt/index.php/JCEM/article/download/3967/3373). | `fea12eccf7c9c1bbd29e928bb43a348975d7dc6121a516d6372379514d7caa4b` |
| `Bernardo-et-al-2020-A2-SoftenedTruss.pdf` | L. Bernardo, C. Taborda. *Softened Truss Model for Reinforced Concrete Beams under Torsion Combined with Axial Force*. Applied Mechanics 1, 79–96, 2020. [Статья издателя](https://www.mdpi.com/2673-3161/1/1/6), [копия PDF](https://pdfs.semanticscholar.org/d99f/0012bc42060f93622020139a346f9df5dc39.pdf). | `83bf3db6babe0d01009d1a098a0fda8bba40cb3af71939e929e55128261c8564` |
| `Poliotti-2020-Thesis.pdf` | M. Poliotti. *A framework for 3D nonlinear analysis of reinforced concrete frames under general loading*. Диссертация UPC, 2020. [Карточка TDX](https://www.tdx.cat/handle/10803/670036), [авторский PDF](https://upcommons.upc.edu/server/api/core/bitstreams/b2895b6b-992e-4800-b82e-cfb7338ae19b/content). | `ad9c021bc838db51d5ff3935d696eba5f17b82539b1ccaedbddec7020d6ad22d` |
| `Budzynski-2008-Diagonal-cracks-torsion-shear.pdf` | W. Budzyński. *Proposition of a new method for the calculation of diagonal crack widths in reinforced concrete elements subjected to combined torsion and shear*. Budownictwo i Architektura, 2(1), с. 37–64, 2008. Польский текст. [Статья и лицензия](https://ph.pollub.pl/index.php/bia/en/article/view/2311), [PDF издателя](https://ph.pollub.pl/index.php/bia/en/article/download/2311/1955/7492). | `023258acfd9d656baee16679fe753f91592e3aff6fd37141e05e44fd96cf2150` |
| `Travush-et-al-2018-Torsion-Bending-Journal.pdf` | В. И. Травуш, Н. И. Карпенко, Вл. И. Колчунов, С. С. Каприелов, А. И. Демьянов, А. В. Конорев. *Результаты экспериментальных исследований конструкций квадратного и коробчатого сечений из высокопрочного бетона при кручении с изгибом*. Строительство и реконструкция, № 6 (80), с. 32–43, 2018. [Официальный PDF выпуска](https://oreluniver.ru/public/file/archive/Building_and_reconstruction_6%2880%29-2018.pdf). | `240b855aead8f1714927114168ff8c6b6df1358855c0fc081915fb4e132b2fc2` |
| `Kolchunov-Protchenko-2022-Square-Torsion-Bending.pdf` | Вл. И. Колчунов, М. В. Протченко. *Практическая модель и пример квадратной железобетонной конструкции при кручении с изгибом*. Научный журнал строительства и архитектуры, № 2 (66), с. 11–28, 2022. [DOI](https://doi.org/10.36622/VSTU.2022.66.2.001), [PDF журнала](https://journals.rcsi.science/2541-7592/article/download/412086/679400). | `1051afb06c9754c8e1d83bafd9d8bbc01d4ac4c4e69545146ab5e8b92f3c1501` |
| `Petracca-et-al-2023-ASDConcrete3D.pdf` | M. Petracca, G. Camata, E. Spacone, L. Pelà. *Efficient Constitutive Model for Continuous Micro-Modeling of Masonry Structures*. International Journal of Architectural Heritage 17(1), 134–146, 2023. Постановка внешнего материального контроля OpenSees. [DOI](https://doi.org/10.1080/15583058.2022.2124133), [авторский PDF](https://upcommons.upc.edu/server/api/core/bitstreams/6f943ba3-e261-4ca6-877d-0d8a36599ce8/content). | `8683600dc001e0d51a4cbf30a2ee649c49b72e1f50eda29dfaee2852f3741816` |
| `Scott-Fenves-2010-KrylovNewton.pdf` | M. H. Scott, G. L. Fenves. *Krylov Subspace Accelerated Newton Algorithm: Application to Dynamic Progressive Collapse Simulation of Frames*. Journal of Structural Engineering 136(5), 473–480, 2010. Уравнения (12)–(16) для вариантов поправки с повторным применением касательной. [DOI](https://doi.org/10.1061/%28ASCE%29ST.1943-541X.0000143), [авторский PDF](https://web.engr.oregonstate.edu/~mhscott/Scott-Fenves_JSE_2010.pdf), [исправление рис. 2](https://ascelibrary.org/doi/full/10.1061/%28ASCE%29ST.1943-541X.0002748). | `3b4c742b8bb7c4a26827bfa668a9adb762522b2a01e605f76a54e13e905ad2e1` |
| `Tulonen2023/Tulonen-Laaksonen-2023-Bending-Torsion-Tests.pdf` | J. Tulonen, A. Laaksonen. *Variable compression panel thickness for concrete members under bending and torsion: Experimental study*. Engineering Structures 279, 115606, 2023. [DOI](https://doi.org/10.1016/j.engstruct.2023.115606), [PDF библиотеки университета](https://trepo.tuni.fi/bitstream/handle/10024/208549/1_s2.0_S0141029623000202_main.pdf?sequence=1), [запись лицензии CC BY](https://researchportal.tuni.fi/en/publications/variable-compression-panel-thickness-for-concrete-members-under-b/), [карточка P1–P4](Tulonen2023BendingTorsionBenchmark.md). | `6797ec28088c5bd33954c7140af33201ebec32ff046d2354dd4c26bf433dd7cf` |
| [Dickson-et-al-2007-PseudoArclength.pdf](Dickson-et-al-2007-PseudoArclength.pdf) | K. I. Dickson, C. T. Kelley, I. C. F. Ipsen, I. G. Kevrekidis. *Condition Estimates for Pseudo-Arclength Continuation*. SIAM Journal on Numerical Analysis 45(1), 263–276, 2007. §2.2 для выбора управляющей плоскости и §3 для условий оценки обусловленности. [DOI](https://doi.org/10.1137/060654384), [PDF на сайте соавтора](https://ipsen.math.ncsu.edu/ps/sinum65438.pdf). | `09e85f5a1dc96a38d030de9b054c3a66b0734d4531884a15ccbdd22584cfb5b9` |
| `Ralph-1991-Path-Search.pdf` | D. Ralph. *Global Convergence of Damped Newton's Method for Nonsmooth Equations, via the Path Search*. IIASA Working Paper WP-91-1, 1991. Разделы 4–5 для анализа смены односторонних касательных и условий обратимости. [Оригинал IIASA](https://pure.iiasa.ac.at/3562/1/WP-91-001.pdf), [журнальная версия 1994 г.](https://doi.org/10.1287/moor.19.2.352). | `992d0f4a34ee1b8db29ccd7e1c3fec323bb056d44069ab18256c6bf1ded0b7b2` |

Исходная теория TINSA и программа валидации изложены также в статьях Bairán García и Marí Bernat (2006), Computers & Structures 84, [часть 1, с. 2254–2263](https://doi.org/10.1016/j.compstruc.2006.08.036), [часть 2, с. 2264–2276](https://doi.org/10.1016/j.compstruc.2006.08.035). В таблице указана полная авторская диссертация с уравнениями и исходными контрольными задачами.

Для [карточки TBU3](OnsongoTBU3Benchmark.md) использованы также таблицы диссертации Taira Yamamoto, *Nonlinear finite element analysis of transverse shear and torsional problems in reinforced concrete shells*, University of Toronto, 1999. Загрузка локальной копии из рабочего окружения пока не завершилась. [Диссертация в архиве Канады](https://central.bac-lac.gc.ca/.item?app=Library&id=MQ45940&oclc_number=1006745201&op=pdf).

Для уточнения базы измерения хомута TBU3 использован раздел *Transverse strains* статьи K. N. Rahal и M. P. Collins, *Combined Torsion and Bending in Reinforced and Prestressed Concrete Beams*, ACI Structural Journal 100(2), 157–165, 2003. Шаг 76 мм сверён по рис. 3(a) работы K. N. Rahal *Longitudinal Steel Stresses in Beams Due to Shear and Torsion in AASHTO-LRFD Specifications*. Авторские тексты и рисунки просмотрены по доступным представлениям. Загрузка этих двух полных PDF завершилась ошибками HTTP. Протокол и результаты доступа сохранены в `docs/regression/Audit03/LocalGradientDerivative20261115/TBU3QuadratureProtocol/SourceAudit.md`. [Rahal и Collins, DOI](https://doi.org/10.14359/12479) · [Авторский текст с рис. 5](https://www.researchgate.net/publication/267266746_Combined_Torsion_and_Bending_in_Reinforced_and_Prestressed_Concrete_Beams) · [Rahal, авторский текст с рис. 3](https://www.researchgate.net/publication/267268586_Longitudinal_steel_stresses_in_beams_due_to_shear_and_torsion_in_AASHTO-LRFD_specifications).

Для аналитического контроля кручения использован мемуар А. Ж. К. Барре де Сен-Венана. Русское издание *Мемуар о кручении призм. Мемуар об изгибе призм*, перевод А. А. Парийского под редакцией Г. Ю. Джанелидзе, Физматгиз, 1961. Для локального сохранения проверялись репозиторий университета и источник французского издания. Загрузка пока недоступна из рабочего окружения. [Французское издание 1855 года](https://books.google.com/books?id=Su7mAAAAMAAJ) · [Русское издание в каталоге РГБ](https://www.rsl.ru/files/rsl/4a4d22b0-9e74-4f06-9d33-f43913e910f3.pdf) · [Электронный каталог Запорожского национального университета](https://ebooks.znu.edu.ua/index.php?action=&category%5B0%5D=1659&start=10).

Для [карточки A2](LopesA2TorsionBenchmark.md) использованы табл. 4.1–4.2 диссертации T. F. C. S. Martins, *Pré-esforço Transversal em Vigas em Caixão Sujeitas à Torção*, Universidade da Beira Interior, 2012. Архив университета не ответил на загрузку локальной копии. [Диссертация UBI](https://ubibliorum.ubi.pt/bitstreams/c660cc5d-d900-4fed-a379-bb7ff13113e4/download).

Для диагностического продолжения TBU3 проверен секущий прогноз и коррекция по поперечной плоскости по § 3.3 статьи E. Riks, *An incremental approach to the solution of snapping and buckling problems*, International Journal of Solids and Structures 15(7), 529–551, 1979. Раздел сверён по доступной копии. Прямая загрузка PDF на рабочий компьютер завершилась тайм-аутом. Русскоязычное изложение секущего прогноза доступно в сохранённой статье Кузнецова, § 3. [DOI Riks](https://doi.org/10.1016/0020-7683(79)90081-7) · [Копия PDF](https://electronicsandbooks.com/edt/manual/Magazine/I/International%20Journal%20of%20Solidstate%20Structures/IJSS_Papers/Vol.01-15/06071111172402763.pdf) · [Кузнецов, Math-Net](https://www.mathnet.ru/rus/zvmmf773).

Для материальной пробы §307 использована огибающая S. Popovics, *A numerical approach to the complete stress-strain curve of concrete*, Cement and Concrete Research 3(5), 583–599, 1973, уравнения (2) и (8). Формулы проверены по представлению первичного текста. Источник не предоставил доступный для сохранения PDF. Соотношение 1,16 при равном двуосном сжатии взято из опубликованной аннотации H. Kupfer, H. K. Hilsdorf и H. Rüsch, *Behavior of Concrete Under Biaxial Stresses*, ACI Journal 66(8), 656–666, 1969. [Popovics, издатель](https://www.sciencedirect.com/science/article/pii/0008884673900963) · [Попович, представление исходной статьи](https://studylib.net/doc/29018448/0008-8846-2873-2990096-3) · [Kupfer, Hilsdorf и Rüsch, аннотация ACI](https://doi.org/10.14359/7388).

## Локальное восстановление PDF

Из корня проекта:

```powershell
curl.exe -fsSL 'https://convexoptimization.com/sol/papers/EXPAND.pdf' -o 'literature/Coupled6D/NumericalControl/Gill-Murray-Saunders-Wright-1989-AntiCycling.pdf'
curl.exe -fsSL 'https://cvgmt.sns.it/media/doc/paper/551/fmp-2010-published-version.pdf' -o 'literature/Coupled6D/Freddi-Murat-Paroni-2010-Saint-Venant.pdf'
curl.exe -fsSL 'https://upcommons.upc.edu/bitstreams/6ada7d69-15ee-4a9a-bc85-c32aeaa1ecfd/download' -o 'literature/Coupled6D/Poliotti-Bairan-2020-B-spline-section.pdf'
curl.exe -fsSL 'https://upcommons.upc.edu/server/api/core/bitstreams/24ee0506-67b8-4f2b-84ef-9577d362bf21/content' -o 'literature/Coupled6D/Poliotti-Bairan-2019-Evolutive-dilatancy.pdf'
curl.exe -fsSL 'https://upcommons.upc.edu/server/api/core/bitstreams/c7391d0a-e542-4b51-afd2-2796fa29258e/content' -o 'literature/Coupled6D/Osorio-Bustamante-2012-H45-Thesis.pdf'
curl.exe -fsSL 'https://upcommons.upc.edu/bitstream/handle/2117/93489/TJBG1de1.pdf' -o 'literature/Coupled6D/Bairan-2005-TINSA-thesis.pdf'
curl.exe -fsSL 'https://www.iitk.ac.in/nicee/wcee/article/13_840.pdf' -o 'literature/Coupled6D/Bairan-Mari-WCEE2004.pdf'
curl.exe -fsSL 'https://pdfs.semanticscholar.org/b3dc/e841281a5da0adbace52b30a90067907d7be.pdf' -o 'literature/Coupled6D/Benyahi-et-al-2021-SK3-Shear.pdf'
curl.exe -fsSL 'https://math.unm.edu/~vageli/courses/Ma576/Broyden_65.pdf' -o 'literature/Coupled6D/Broyden-1965-Nonlinear-Equations.pdf'
curl.exe -fsSL 'https://kpfu.ru/portal/docs/F2002963978/UZKUSFMN_161_2_05.pdf' -o 'literature/Coupled6D/NumericalContinuation/Semenov-Leonov-2019-Continuation.pdf'
curl.exe -fsSL 'https://webspace.science.uu.nl/~kreve101/asci/ag-cfdbt-95.pdf' -o 'literature/Coupled6D/NumericalContinuation/Alt-Godau-1995-Frechet-Distance.pdf'
curl.exe -fsSL 'https://people.math.sc.edu/Burkardt/publications/rb_toms1_1983.pdf' -o 'literature/Coupled6D/Rheinboldt-Burkardt-1983-Locally-Parameterized-Continuation.pdf'
curl.exe -fsSL -A 'Mozilla/5.0' --referer 'https://m.mathnet.ru/rus/zvmmf773' 'https://m.mathnet.ru/php/getFT.phtml?jrnid=zvmmf&paperid=773&what=fullt&option_lang=rus' -o 'literature/Coupled6D/Kuznetsov-2004-Best-Parameterization.pdf'
curl.exe -fsSL 'https://www.osti.gov/servlets/purl/7256021' -o 'literature/Coupled6D/More-1977-Levenberg-Marquardt-Argonne.pdf'
curl.exe -fsSL 'https://oss.jishulink.com/upload/201706/1498574013028_Consistent_tangent_operators_for_rate-independent_elastoplasticity.pdf' -o 'literature/Coupled6D/Simo-Taylor-1985-Consistent-Tangent.pdf'
curl.exe -fsSL 'https://barbatolab.ucdavis.edu/sites/g/files/dgvnsk10506/files/inline-files/01_Conte_Barbato_Spacone_IJNME_2004.pdf' -o 'literature/Coupled6D/Conte-Barbato-Spacone-2004-ResponseSensitivity.pdf'
curl.exe -fsSL 'https://barbatolab.ucdavis.edu/sites/g/files/dgvnsk10506/files/inline-files/05_Barbato_Conte_IJRS_2006.pdf' -o 'literature/Coupled6D/Barbato-Conte-2006-SmoothNonSmooth.pdf'
curl.exe -fsSL 'https://pdfs.semanticscholar.org/09e3/36364173081a29440b2437273d2154980d77.pdf' -o 'literature/Coupled6D/Bairan-Mari-Mohr-TINSA-2010.pdf'
curl.exe -fsSL 'https://pdfs.semanticscholar.org/45b6/2b96db840a180cbdadca81bbd4f87e691440.pdf' -o 'literature/Coupled6D/Kagermanov-Ceresa-2018.pdf'
curl.exe -fsSL 'https://utoronto.scholaris.ca/bitstreams/815fb60d-3ecd-43ba-bb2d-f7fccacd2d04/download' -o 'literature/Coupled6D/Collins-Vecchio-Mehlhorn-1985-PanelCompetition.pdf'
curl.exe -fsSL 'https://www.vectoranalysisgroup.com/journal_publications/jp2.pdf' -o 'literature/Coupled6D/Vecchio-Collins-1986-Primary-Panels.pdf'
curl.exe -fsSL 'https://vectoranalysisgroup.com/journal_publications/jp4.pdf' -o 'literature/Coupled6D/Vecchio-Collins-1988-SK3.pdf'
$huangFile = Invoke-RestMethod 'https://api.nva.unit.no/publication/0198cc6a71f5-43422544-5b5c-4f80-974b-dd1b87fa4f86/filelink/de50656c-6f88-46ab-8bb3-8a7084e67fb4'
curl.exe -fsSL $huangFile.id -o 'literature/Coupled6D/Huang-et-al-2019-SK3.pdf'
curl.exe -fsSL 'https://dot.mn.gov/bridge/pdf/constrmanual/chapter250.pdf' -o 'literature/Coupled6D/MnDOT-2005-ASTM-Bar-Dimensions.pdf'
curl.exe -fsSL 'https://journals.plos.org/plosone/article/file?id=10.1371/journal.pone.0175834&type=printable' -o 'literature/Coupled6D/Wang-Huang-2017-MVT-NMVT.pdf'
curl.exe -fsSL 'https://www.vectoranalysisgroup.com/journal_publications/jp37.pdf' -o 'literature/Coupled6D/Yamamoto-Vecchio-2001-RASP.pdf'
curl.exe -fsSL 'https://cmadeubi.wordpress.com/wp-content/uploads/2013/06/twist-behavior-of-high-strength-concrete-hollow-beamse28093formation-of-plastic-hinges-along-the-length.pdf' -o 'literature/Coupled6D/Lopes-Bernardo-2009-PureTorsion.pdf'
curl.exe -fsSL 'https://cmadeubi.wordpress.com/wp-content/uploads/2015/10/construction-and-building-materials-volume-51-31-january-2014-pages-163e28093178.pdf' -o 'literature/Coupled6D/Lopes-Bernardo-2014-TorsionFailure.pdf'
curl.exe -fsSL 'https://journals.vilniustech.lt/index.php/JCEM/article/download/3967/3373' -o 'literature/Coupled6D/Bernardo-et-al-2013-A2-HollowBeams.pdf'
curl.exe -fsSL 'https://pdfs.semanticscholar.org/d99f/0012bc42060f93622020139a346f9df5dc39.pdf' -o 'literature/Coupled6D/Bernardo-et-al-2020-A2-SoftenedTruss.pdf'
curl.exe -fsSL 'https://upcommons.upc.edu/server/api/core/bitstreams/b2895b6b-992e-4800-b82e-cfb7338ae19b/content' -o 'literature/Coupled6D/Poliotti-2020-Thesis.pdf'
curl.exe -fsSL 'https://ph.pollub.pl/index.php/bia/en/article/download/2311/1955/7492' -o 'literature/Coupled6D/Budzynski-2008-Diagonal-cracks-torsion-shear.pdf'
curl.exe -fsSL 'https://oreluniver.ru/public/file/archive/Building_and_reconstruction_6%2880%29-2018.pdf' -o 'literature/Coupled6D/Travush-et-al-2018-Torsion-Bending-Journal.pdf'
curl.exe -fsSL 'https://journals.rcsi.science/2541-7592/article/download/412086/679400' -o 'literature/Coupled6D/Kolchunov-Protchenko-2022-Square-Torsion-Bending.pdf'
curl.exe -fsSL 'https://upcommons.upc.edu/server/api/core/bitstreams/6f943ba3-e261-4ca6-877d-0d8a36599ce8/content' -o 'literature/Coupled6D/Petracca-et-al-2023-ASDConcrete3D.pdf'
curl.exe -fsSL 'https://web.engr.oregonstate.edu/~mhscott/Scott-Fenves_JSE_2010.pdf' -o 'literature/Coupled6D/Scott-Fenves-2010-KrylovNewton.pdf'
curl.exe -fsSL 'https://pure.iiasa.ac.at/3562/1/WP-91-001.pdf' -o 'literature/Coupled6D/Ralph-1991-Path-Search.pdf'
curl.exe -fsSL 'https://ipsen.math.ncsu.edu/ps/sinum65438.pdf' -o 'literature/Coupled6D/Dickson-et-al-2007-PseudoArclength.pdf'
curl.exe -fsSL --max-time 180 'https://static.wixstatic.com/ugd/a76105_a9e6a82e6f9a4d789ffce265a3aba8d2.pdf' -o 'literature/Coupled6D/Kuan-Bruun-Bentz-Collins-2020-ACI-SP344-04.pdf'
if (-not (Test-Path 'literature/Coupled6D/Tulonen2023')) { New-Item -ItemType Directory 'literature/Coupled6D/Tulonen2023' }
curl.exe -fsSL --max-time 180 'https://trepo.tuni.fi/bitstream/handle/10024/208549/1_s2.0_S0141029623000202_main.pdf?sequence=1' -o 'literature/Coupled6D/Tulonen2023/Tulonen-Laaksonen-2023-Bending-Torsion-Tests.pdf'
Get-ChildItem -LiteralPath 'literature/Coupled6D' -Filter '*.pdf' | Get-FileHash -Algorithm SHA256
```

Для Tulonen–Laaksonen сверяйте SHA байтов от `%PDF-` до конца PDF. Если перед ним пришла MIME-оболочка, сохраните отдельно её PDF-часть без граничных строк. Локальная копия открывается без восстановления и содержит 18 страниц. На текущем компьютере папка `Tulonen2023` связана с архивом на диске D из-за свободного места на C. В другом рабочем дереве для проверки достаточно обычной папки с тем же PDF.

## Первичные исходники и документация ASDConcrete3D

Для проверки §586 сохранены полный исходник материала из тега OpenSees
3.8.0 и официальная документация. Исходник позволяет воспроизвести
автоматические кривые, их параметры энергии и длину построения;
документация описывает команды пользовательских таблиц. Текст исходника
сохранён с его авторской шапкой. Русская версия этих первичных материалов
в проверке не использовалась.

| Локальный файл | Источник | SHA-256 |
| --- | --- | --- |
| `OpenSees-3.8.0-ASDConcrete3DMaterial.cpp` | OpenSees, тег `v3.8.0`, `SRC/material/nD/ASDConcrete3DMaterial.cpp`. [Точный исходник](https://raw.githubusercontent.com/OpenSees/OpenSees/v3.8.0/SRC/material/nD/ASDConcrete3DMaterial.cpp). | `210eade9c167da38fb5a7894570c64ba0ca35d9d9307a9818fde485435ebea31` |
| `OpenSees-ASDConcrete3D-Documentation-20261117.html` | OpenSees Documentation, *ASDConcrete3D Material*, копия от 17.11.2026. [Официальная страница](https://opensees.github.io/OpenSeesDocumentation/user/manual/material/ndMaterials/ASDConcrete3D.html). | `3e0d3928ab9fd79340fb94be77cc75937d62ad720119677406e7065413871fb6` |

```powershell
curl.exe -fsSL 'https://raw.githubusercontent.com/OpenSees/OpenSees/v3.8.0/SRC/material/nD/ASDConcrete3DMaterial.cpp' -o 'literature/Coupled6D/OpenSees-3.8.0-ASDConcrete3DMaterial.cpp'
curl.exe -fsSL 'https://opensees.github.io/OpenSeesDocumentation/user/manual/material/ndMaterials/ASDConcrete3D.html' -o 'literature/Coupled6D/OpenSees-ASDConcrete3D-Documentation-20261117.html'
```

Официальная веб-страница может обновляться; для повтора §586 используется
сохранённая копия с указанной контрольной суммой.

В §591 принадлежность C++-файла дополнительно проверена через GitHub API:
тег `v3.8.0` указывает на commit `6e55293513192aa05c7e1205e66a5a1a1ed088c4`,
Git blob файла — `000c50a2f927ff05ef82f424c93dab20b62ba504`.
Полные байты совпали с сохранённым исходником. В использованном
неявном режиме без вязкости и фиксированных плоскостей трещин
смешение повреждений содержит множитель `R`, зависящий от `cdf`.
При значении по умолчанию `cdf = 0` получается `R = 0`, и дополнительное
смешение выключено. На трёх историях по восемь состояний нативная
библиотека проверена с умолчанием и явными `cdf = 0, 1, 10`.
Согласованный с исходником прогноз всех 96 обновлений совпал
с напряжениями до 4,45·10⁻¹⁵ МПа. Упрощённый сравнительный прогноз
§591 не учитывал `R` и не доказывал различия исходника и сборки;
исправление и исходные свидетельства сохранены в §592 журнала.
Для численных сопоставлений закреплён SHA-256 реально загруженного
`opensees.pyd`: `25BA42E1672526137D765D9C3631D1403E091F54F5AFCDB9242F9243C63C3A96`.
Эта сверка относится к указанным режимам и историям, а не ко всем
ветвям исходника. [Идентификаторы и область проверки](OpenSees-3.8.0-ReferenceIdentity.json).

Заголовок `OpenSees-3.8.0-ASDConcrete3DMaterial.h` получен из того же
коммита [официального проекта](https://github.com/OpenSees/OpenSees/blob/6e55293513192aa05c7e1205e66a5a1a1ed088c4/SRC/material/nD/ASDConcrete3DMaterial.h).
Git blob `06e9ef4e828af69806705f847e9983d176d56288`, SHA-256
`C8296D6BD4A4CCCC4CE0748ABB0B9A0FB8709C15A2961C54ECB3DF41F2951DD7`.
Авторская шапка сохранена. Формула `plasticStrain = x − q/E` проверена
по этому заголовку. Значение по умолчанию `cdf` также указано в
[официальной документации](https://opensees.github.io/OpenSeesDocumentation/user/manual/material/ndMaterials/ASDConcrete3D.html).

## Диагностический интерфейс OpenSees

Для диагностики внешнего материального контроля также сохранены
первичные файлы интерфейса OpenSees 3.8.0. Они используются для
проверки чтения внутренних переменных, не как новая модель бетона.
В `OPS_NDGetResponse` вызов `setResponse` получает `opserr`, а созданный
`Response` в этой функции не удаляется. Само наличие этого участка
не устанавливает причину тайм-аутов расчёта; отрицательные запуски
и их фактический объём приведены в §596–597 журнала.

| Локальный файл | Первичный источник | SHA-256 |
| --- | --- | --- |
| `OpenSees-3.8.0-OpenSeesNDTestCommands.cpp` | OpenSees, тег `v3.8.0`, `SRC/interpreter/OpenSeesNDTestCommands.cpp`. [Исходник](https://raw.githubusercontent.com/OpenSees/OpenSees/v3.8.0/SRC/interpreter/OpenSeesNDTestCommands.cpp). Авторская шапка сохранена. | `6A128D53B374CBBF482EAA8CAD9FD98A182D18EA26047E92C64B28C469A5D3A1` |
| `OpenSees-3.8.0-PythonStream.cpp` | OpenSees, тег `v3.8.0`, `SRC/interpreter/PythonStream.cpp`. [Исходник](https://raw.githubusercontent.com/OpenSees/OpenSees/v3.8.0/SRC/interpreter/PythonStream.cpp). | `A20EA31FC7FAEBECA8FC3825B5392DACA39CF769D9E47304A33CC04FBCC55C10` |

## GMRES и ускорение Ньютона

Для §590 сохранена оригинальная статья Saad–Schultz. Использованы
алгоритм Арнольди, минимизация линейной невязки и последовательные
вращения QR из §3.1–3.2. VBA написан по математической постановке;
исходник `KrylovAccelerator` не переносился в рабочее ядро. В нём
используются история поправок Ньютона и least-squares LAPACK,
а проверенный VBA-вариант измеряет действие оператора на направления
и использует существующее LU как правый предобусловливатель.
Это разные реализации, совпадение с `KrylovNewton` этим не заявляется.

| Локальный файл | Первичный источник | SHA-256 |
| --- | --- | --- |
| `Saad-Schultz-1986-GMRES.pdf` | Y. Saad, M. H. Schultz. *GMRES: A Generalized Minimal Residual Algorithm for Solving Nonsymmetric Linear Systems*. SIAM J. Sci. Stat. Comput. 7(3), 856–869 (1986). [DOI](https://doi.org/10.1137/0907058), [полный текст](https://math.berkeley.edu/~mgu/MA228A/saad-schultz.pdf). | `4e90d7387751887455ee519208e83d8f40dc4b8972e4ea382d9a51e7c7db387d` |
| `OpenSees-3.8.0-KrylovAccelerator.cpp` | OpenSees, тег `v3.8.0`, `SRC/analysis/algorithm/equiSolnAlgo/accelerator/KrylovAccelerator.cpp`. [Точный исходник](https://raw.githubusercontent.com/OpenSees/OpenSees/v3.8.0/SRC/analysis/algorithm/equiSolnAlgo/accelerator/KrylovAccelerator.cpp). Авторская шапка сохранена. | `a4fc1e3770c21bb4a5db0fe35a91dc1d06a28cc7f4cae606d047ccdc4b104a74` |

Использована английская первичная статья. Нормативные требования и
свойства бетона по ней не задаются. PDF хранится локально вместе с
остальной литературой проекта по принятому правилу этой папки.
Сведения о команде OpenSees доступны в [официальной документации](https://opensees.github.io/OpenSeesDocumentation/user/manual/analysis/algorithm/KrylovNewton.html).

## Спектральная алгоритмическая касательная

Для производной замкнутого ASD-ответа сохранён первичный препринт Andrea
Panteghini, *A closed form exact formulation of the spectral representation
of a second-order symmetric tensor and of its derivatives*,
arXiv:2307.04478v1, 10.07.2023, 19 страниц. Заголовок на первой странице
PDF и версия arXiv проверены; связанная журнальная работа имеет
заголовок *A simple spectral representation of a second-order symmetric
tensor and its variation*.
[Авторский препринт](https://arxiv.org/abs/2307.04478v1),
[PDF](https://arxiv.org/pdf/2307.04478v1),
[связанная журнальная публикация](https://doi.org/10.1016/j.euromechsol.2023.105208).
Локальный файл `Panteghini-2023-Spectral-Representation.pdf`, SHA-256
`59EE64A475AE7779E05512768AE7B8C9329824DD9DB19ABE0848DCDBF7C5D0D6`.
Русскоязычная версия этой работы при поиске не найдена.

Использованы спектральное представление соосных симметричных тензоров и
учёт изменения главных направлений, §5, стр. 11–12. VBA написан
самостоятельно: все выполненные обновления обеих необратимых координат
дифференцируются по трём начальным главным напряжениям. Восстановление
содержит полную двойную сумму `ΣᵢΣⱼ (∂ηᵢ/∂λⱼ) Pᵢ⊗Pⱼ`; перекрёстные
производные не отбрасываются. Одночленная по индексам запись (39)
препринта буквально не переносится. Изменение направлений учитывается
разделёнными разностями. При близких главных значениях, знаковой границе
или расхождении с действительной пробой сохраняется разностный путь.
Статья не задаёт диаграммы, прочность или критерии разрушения бетона.

## Независимый гибридный численный контроль

В `NumericalControl/` сохранена официальная документация SciPy
`root(method='hybr')`, `least_squares` и OpenSees `NewtonLineSearch`.
Адреса, размеры и SHA-256 указаны в `NumericalControl/Sources.json`.
В контрольной пробе §615 фактически выполнен только MINPACK Powell
hybrid через SciPy 1.18.1. TRF не запускался. Материальные ответы и
их история оставались в VBA; менялся внешний численный алгоритм.
Найденное равновесие не является доказательством предела сечения.

В `NumericalControl/Minpack/` сохранены первичные исходники HYBRJ,
dogleg, QR и обновлений ранга один из CMinpack, точная Git-ревизия
`64c5635addd72fb54f44db8546c191feeb70e338`. `Sources.json` закрепляет
адрес каждого файла, Git blob и SHA-256. Исходники и авторские
описания сохранены без изменений. Полная лицензия находится в
`CopyrightMINPACK.txt`; при переносе кода необходимо сохранить её
условия и требуемое признание авторства в документации продукта.
[Авторский репозиторий](https://github.com/devernay/cminpack),
[официальная документация SciPy](https://docs.scipy.org/doc/scipy/reference/optimize.root-hybr.html).

Это источники численного метода, они не задают свойства материалов,
нормативные коэффициенты или критерий разрушения бетона. Полный
отчёт ANL-80-74 по первоначальной ссылке не получен (HTTP 403) и
не заявляется прочитанным. Авторская документация `docs/hybrj_.html`
и пример `examples/thybrjc.c` сохранены в той же закреплённой ревизии.

Квадратная ветвь HYBRJ перенесена в `CCoupledHybridSolver` и
`CCoupledHybridFactorization` с читающим `ICoupledEquationSystem`.
Сохранены dogleg, QR и секущие обновления ранга один при внешнем
масштабировании координат. Дополнительно поддержана центральная
разность полной невязки с включением каждой внутренней пробы в общий
бюджет; это способ численного решения, без изменения материала.
Полный текст лицензии включён также в исходник факторизации и нативный
экспорт VBA. Для пространственного CDP резерв запрашивается явно после
исчерпания деления шага; принятая история, равновесие шести усилий и
направление продолжения проверяются штатным ядром. При неразличимом
изменении нагрузки резерв может повторить только ранее численно
отвергнутую большую цель той же истории и проекции. На штатном
HardShear достигнута дополнительная проверенная точка; физический
предел и скорость остаются открытыми. Внешняя зависимость рабочей
книги не добавлена. Подробные проверки и ограничения — §616–618 журнала.

Для численного резерва при плохо обусловленной полной касательной
перенесена диагональная метрика HYBRJ mode=1 из того же `src/hybrj.c`:
первоначальные нормы столбцов и их монотонное увеличение при новой
линеаризации. Эквивалентная замена координат QR позволяет использовать
существующие dogleg и обновление ранга один. Отдельный режим строит
свежую полную касательную после принятой поправки. Эти настройки не
изменяют закон материала, критерии предела или допуски равновесия.
Норма столбцов и свежая матрица доступны по явному запросу управляемой
пробы; по умолчанию обе опции выключены.

Для исследования остановки при локализации деформаций добавлена первичная
работа Börjesson, Remmers и Fagerström (2022, DOI 10.1007/s00466-022-02175-w)
и страницы руководства Abaqus/Standard 2026 о модифицированном Riks.
Неизменённые копии сохранены локально в `NumericalControl`, ссылки и SHA-256 —
в [реестре](NumericalControl/PathFollowingSources20261119.json).
[Пояснения](NumericalControl/PathFollowingNotes20261119.md) отделяют опубликованные
формулы от собственных проверяемых параметризаций. Совпадение с полной
термодинамической диссипацией CDP и найденный физический предел не заявляются.

Для проверки немонотонного выбора промежуточной поправки сохранена
авторская копия Zhang–Hager (2004), DOI 10.1137/S1052623403428208.
Она находится в `NumericalControl/Zhang-Hager-2004-Nonmonotone.pdf`;
адрес и SHA-256 — в `NumericalControl/NonmonotoneSources20261121.json`.
[Пояснения](NumericalControl/NonmonotoneNotes20261121.md) отделяют
численную меру итераций от конечного равновесия и критериев прочности.
Теоремы для гладкой оптимизации не объявляются доказательством сходимости
при переключении материальных ветвей CDP.

Для проверки ускорения локального замыкания ASD сохранено официальное описание
`scipy.optimize.fixed_point` с методом Стеффенсена и ускорением Эйткена.
Копия от 01.12.2026 находится в
`NumericalControl/SciPy_FixedPoint_Documentation_20261201.html`.
SHA-256 — `D1A4CD926AD4AE92D945850F2285634F56D084282BED7451B8BB98DD3E0C4893`.
Испытанная векторная экстраполяция отклонена по расхождению внутренней истории.
[Официальная документация](https://docs.scipy.org/doc/scipy/reference/generated/scipy.optimize.fixed_point.html)

Для опыта у начала текучести стали сохранена статья K. Lewandowski и соавторов *Multifield finite strain plasticity: Theory and numerics* (2023), разделы 3–5. Авторы решают равновесие и условия дополнительности пластического течения совместно. В контрольном расчёте НДМ две односторонние поверхности одноосной стали имеют собственные приращения на трёх станциях. Перед принятием поля выполняется исходный возврат на диаграмму. Файл `NumericalControl/Lewandowski-2023-Multifield-Plasticity.pdf` имеет SHA-256 `411788fb425b34145e8ddcedefb71b22afb0aae9ca8d05525ba77c260c96f988`. [Авторская публикация](https://strathprints.strath.ac.uk/85842/).

```powershell
curl.exe -fsSL "https://strathprints.strath.ac.uk/85842/1/Lewandowski_etal_CMAME_2023_Multifield_finite_strain_plasticity_theory_and_numerics.pdf" -o "literature/Coupled6D/NumericalControl/Lewandowski-2023-Multifield-Plasticity.pdf"
```

При проверке позднего максимума T+Qx+Qy использован раздел 4.3 статьи C. Gräser, D. Kienle и O. Sander *Truncated nonsmooth Newton multigrid for phase-field brittle-fracture problems, with analysis*, Computational Mechanics 72, 1059–1089 (2023). Авторы рассматривают выбор производной соседней гладкой ветви спектрального разложения. В НДМ отдельно проверены знаковые переходы главного эффективного напряжения на её законе ASD. В `NumericalControl/GraeserKienleSander2023_TruncatedNonsmoothNewton.pdf` сохранён неизменённый издательский PDF с SHA-256 `128b56654ff3f91a68ee943e5cfd87a8b92b777b9e33c9a4cdfacb9e9d33853b`. [Публикация](https://doi.org/10.1007/s00466-023-02330-x), [лицензия CC BY 4.0](https://creativecommons.org/licenses/by/4.0/).

Для опыта с делением заданного материального приращения сверена постановка S. W. Sloan, *Substepping schemes for the numerical integration of elastoplastic stress-strain relations*, International Journal for Numerical Methods in Engineering 24(5), 893–911 (1987). Сопоставление 1–16 одинаковых промежутков выполнено штатным материальным откликом ASD. В опыте применена постановка с заданным приращением деформаций. Схемы интегрирования Эйлера и Рунге–Кутты из статьи в код не переносились. Текст просмотрен через поисковую копию университетской публикации. Прямая загрузка PDF для локального архива вернула HTTP 403. [DOI](https://doi.org/10.1002/nme.1620240505), [версия Университета Ньюкасла](https://www.newcastle.edu.au/__data/assets/pdf_file/0017/22463/12_Substepping-schemes-for-the-numerical-integration-of-elastoplastic-stress-strain-relations.pdf).

Для анализа раннего прекращения опорной коррекции проверен раздел 3 работы D. A. Aruliah, L. van Veen и A. Dubitski *PAMPAC: A Parallel Adaptive Method for Pseudo-Arclength Continuation* (2013). Авторы используют скорость убывания невязки для оценки перспективности промежуточного состояния. В опытной книге НДМ сохранены последовательности невязок и сопоставлены решения при действующих критериях приёмки. Неизменённый авторский PDF сохранён в локальной папке литературы как `NumericalControl/AruliahVanVeenDubitski2013_PAMPAC.pdf`, SHA-256 `e8b0016ff996ef18de36da8f948515682c0214a9943d5cfa72ce9a89ca0d4818`. [Препринт](https://arxiv.org/abs/1312.3491), [PDF](https://arxiv.org/pdf/1312.3491).

Для раздельной поправки деформаций и линейных реакций в задаче ASD использован принцип переменной проекции из работы G. H. Golub и V. Pereyra. С формулами (1.3) и (2.6)–(2.8) сверена авторская версия Stanford STAN-CS-72-261 за 1972 год. В тесте НДМ матрица линейных коэффициентов постоянна, поэтому достаточно одного QR-разложения на пробу. Приёмка по максимальной силовой невязке проверена отдельно. SHA-256 [сохранённого отчёта](NumericalControl/Golub-Pereyra-1972-Stanford-TR261.pdf) — `05fdc3b5eaaf91372781035c93ecc4d116fafde753bedee14c05d91c5be08405`. [Открытая архивная копия авторского отчёта](https://ftpmirror.your.org/pub/misc/bitsavers/pdf/stanford/Stanford_CS_TR_Collection_2025-12-12/PDF/1972/CS-TR-72-261.pdf), [журнальная версия](https://doi.org/10.1137/0710036).

Для опыта с несколькими поправками при одной касательной использован алгоритм 1 авторской работы F. Calabrò и A. Polsinelli о методе Шаманского. Таблицы статьи дают результаты на гладких задачах. В НДМ применена собственная проверка согласованности прогнозируемого и фактического снижения невязки ASD внутри одной пробы. Авторский PDF сохранён в локальной папке `NumericalControl/Calabro-Polsinelli-2016-Shamanskii.pdf`, SHA-256 `01e4a30f1465963c0bee629b12cd7dbea33badade96432348b961543da8774bb`. [Препринт](https://arxiv.org/abs/1609.03328), [PDF](https://arxiv.org/pdf/1609.03328v1).

Для построения альтернативных плоскостей по локальной касательной сверены разделы 1 и 2 отчёта Z. Drmač и K. Veselić *New Fast and Accurate Jacobi SVD Algorithm. I*, LAPACK Working Note 169. В тесте НДМ используется прямой цикл односторонних поворотов столбцов с накоплением правых сингулярных направлений. Ускоренная факторизация из отчёта в этот опыт не входит. [Сохранённый авторский PDF](NumericalControl/Drmac-Veselic-2005-Jacobi-SVD-LAWN169.pdf), SHA-256 `3b0f4e0c4495fe8b70a8ca8f063ed2a6675a4b5a058217b57e630e6226a14fef`. [Отчёт на сайте соавтора](https://www.fernuni-hagen.de/MATHPHYS/veselic/downloads/j0.pdf), [журнальная версия](https://doi.org/10.1137/050639193).

Для продолжения после стагнации Qx сопоставлены разделы 3.1–3.3 авторской работы Y. Zhang, J. Huang, Y. Yuan и H. Mang о регулировании приращения диссипации. В конкретной постановке авторов мера строится по раскрытию дискретных трещин и сцеплению. В тесте ASD используется собственная скалярная координата из площадей под огибающими растяжения и сжатия между принятыми и пробными материальными координатами. Тождество этой меры полной термодинамической диссипации для ASD не установлено. Локальный файл `NumericalControl/Zhang-Huang-Yuan-Mang-2020-Dissipation-Arc-Length.pdf` имеет SHA-256 `07769bcb6b3fd8ce5049bc014c5dd0e26f4d7afc7891ad7ec804520ca372173e`. [Препринт](https://arxiv.org/abs/2007.12594), [формулировка ограничения](https://arxiv.org/html/2007.12594#S3.SS1).
