# Литература для проверки интегрирования

Poliotti M., Bairán J.-M. B-spline sectional model for general3D effects in reinforced concrete elements (2020).

Полный авторскийPDF сохранён рядом: ../Poliotti-Bairan-2020-B-spline-section.pdf.
SHA256: 0FC6DDE8B392B3444FADB6A1D770348DF4B5861DBE8E4B766FBD4782DD06FD83.
Повторно просмотрены текст статьи и страницы8–9; копии этих страниц и извлечённый текст включены в доказательства этапа1333.

Используется независимость материальных интеграционных точек от кубическогоB-сплайн-базиса и пространственная слабая постановка. Авторы описывают интегрирование средними точками. Направленное разбиение поεzz=0 с составнымGauss5 в кандидате1334 — собственный численный эксперимент; статья не служит доказательством его точности. Проверка на450 точках выявила остаточную погрешность, поэтому необходим отдельный автоматический контроль интегрирования.

Первичный издательскийанонсBonet/Romero/Miguel/Fernandez2004 (DOI10.1016/j.compstruc.2003.10.009) просмотрен при поиске методов интегрирования; полный текст не получен. ЕгоMTLI не переносится в пространственныйASD и не заявляется реализованным. Русская версия этих источников не обнаружена при выполненном поиске.

## Контроль границ материальных переходов и положительных весов

- R. I. Saye. *High-Order Quadrature Methods for Implicitly Defined Surfaces and Volumes in Hyperrectangles*. SIAM Journal on Scientific Computing, 37(2), A993–A1019, 2015. DOI `10.1137/140966290`. Из раздела 3 использован принцип разбиения линий интегрирования по корням неявных границ. Диагностический вариант НДМ отслеживает несколько материальных признаков на истории и выбирает ограниченное число разрезов. Гарантии статьи относятся к её собственным проверкам монотонности. [Авторский PDF из LBNL](Saye2015_ImplicitQuadrature.pdf).
- J. A. Hernández, M. A. Caicedo, A. Ferrer. *Dimensional hyper-reduction of nonlinear finite element models via empirical cubature*. Computer Methods in Applied Mechanics and Engineering, 313, 687–722, 2017. DOI `10.1016/j.cma.2016.10.022`. Использована идея подбора положительных весов по значениям внутренних усилий на обучающих состояниях. В эксперименте НДМ применена собственная линейная задача с сохранением геометрических моментов и отдельной проверкой на других историях. Пространственный базис сечения сохранён. [Авторский PDF из репозитория UPC](HernandezCaicedoFerrer2017_EmpiricalCubature.pdf).

SHA-256 авторских файлов `3957d03352ffc5188f192739ed1db7c88a4180e54dafbe006986bd2680d1706d` и `e49035da950b37fddda3b7a48043917756377c489a171e1fb51bf7befc10afa4`. [Публикация Saye на сайте автора](https://math.lbl.gov/saye/96629.pdf), [публикация Hernández, Caicedo и Ferrer в UPC](https://upcommons.upc.edu/entities/publication/b51afbf5-036b-4e46-9e38-b375d73f4a07).

R. I. Saye. *High-order quadrature on multi-component domains implicitly defined by multivariate polynomials*. Journal of Computational Physics, 448, 110720, 2022. DOI 10.1016/j.jcp.2021.110720. В § 3.1 рассмотрено разбиение линий по нескольким неявным границам и выбор направления интегрирования. Работа рассмотрена для оценки продолжения экспериментов с материальными переходами в ASD. Условия статьи заданы для полиномиальных границ. Для зависящих от истории границ ASD применимость такого построения требует отдельной проверки. Русская версия при поиске не найдена. Файл с сайта автора распространяется под CC BY-NC-ND 4.0, SHA-256 7dfbdb41c01acae6c4b88ee0d292e1b75a2a26aaa36a296dd8b18a50e607c3c7. [Сохранённый PDF](Saye-2022-Implicit-Quadrature.pdf), [издатель](https://doi.org/10.1016/j.jcp.2021.110720).

## Вложенные контрольные формулы

S. Mehrotra и D. Papp, *Generating nested quadrature formulas for general weight functions with known moments*, версия 2 от 21 апреля 2016 года. По теореме 2 и уравнениям § 2 построены восемь дополнительных узлов к формуле Гаусса из семи узлов. Один набор материальных историй используется при двух наборах весов. Коэффициенты вычислены в отдельном эксперименте из условий на моменты, проверены положительность весов и моменты до степени 23. Русский полный текст этой статьи при поиске не найден. Авторский PDF сохранён локально в папке `literature/Coupled6D` как `Mehrotra-Papp-2016-NestedQuadrature.pdf`, SHA-256 `e0dceebc10fb52dd61e9593a1de34d567acae2c88564f0b802d2a494c622313c`. [Авторская версия и условия распространения](https://arxiv.org/abs/1203.1554).


## Симметричное правило для полного прямоугольника

F. D. Witherden и P. E. Vincent, *On the Identification of Symmetric Quadrature Rules for Finite Element Methods*. Computers & Mathematics with Applications, 69(10), 1232–1241, 2015. DOI `10.1016/j.camwa.2015.03.017`. Из таблицы 1 выбрана формула степени 15 на 48 внутренних узлах с положительными весами. Русский перевод статьи при поиске не найден. Авторский препринт v1 сохранён без изменений, SHA-256 `bb87995d5857e930079c9d5fa09148b6aea7e026c201a6cbc7a798f9e626c95c`. [Локальный PDF](WitherdenVincent2015_SymmetricQuadrature.pdf) · [Препринт авторов](https://arxiv.org/abs/1409.1865v1) · [CC BY 3.0](https://creativecommons.org/licenses/by/3.0/).

Координаты и веса сохранены из PyFR v2.0.3. SHA-256 исходной таблицы `f0dee9fa6f881c49954a2d639b6f973620f958e0b5b18e4adcc69d4c020cf35f`. Для испытания узлы аффинно перенесены с квадрата `[-1, 1]²` на контрольное прямоугольное сечение. Проверка на полиномах подтверждает точность квадратуры на этих функциях. Пригодность для нелинейного отклика проверяется отдельно по собственным траекториям равновесия. [Локальная таблица](witherden-vincent-n48-d15-sp.txt) · [Таблица PyFR](https://raw.githubusercontent.com/PyFR/PyFR/v2.0.3/pyfr/quadrules/quad/witherden-vincent-n48-d15-sp.txt) · [Лицензия PyFR](PyFR_v2.0.3_LICENSE.txt).

## Независимая проверка на другой траектории

M. Yano, A. T. Patera. *An LP empirical quadrature procedure for reduced basis treatment of parametrized nonlinear PDEs*. Computer Methods in Applied Mechanics and Engineering, 344, 1104–1123, 2019. DOI `10.1016/j.cma.2018.02.028`. В § 2 эмпирическое правило строится по набору параметров с положительными весами и контролем интегралов. В § 3 оценка ошибки решения опирается на проверку устойчивости и покрытие набора параметров. В НДМ эти идеи использованы при постановке проверки переноса общего набора Qy и All6 на отложенный Qx. Для ветвей ASD у пика применяется прямая сверка слабых уравнений на независимом плотном правиле.

Препринт от 03.11.2017 сохранён без изменений с сайта автора в `YanoPatera2019_LPEmpiricalQuadrature.local.pdf`. SHA-256 `6c6f095cb7bb5f4fb1cac094ccbaf1d47bb0a673449289ad49cc8762398696e2`. Русский перевод при поиске не найден. [Препринт](https://arrow.utias.utoronto.ca/~myano/papers/yp_2018_rb_eqp.pdf) · [Издатель](https://doi.org/10.1016/j.cma.2018.02.028).

## Уточнение координат и весов при заданном числе узлов

J. A. Hernández, J. R. Bravo, S. Ares de Parga. *CECM: A continuous empirical cubature method with application to the dimensional hyperreduction of parameterized finite element models*. В §§ 5.2.1–5.2.2 авторы рассматривают ранг системы и выбор поправки к координатам и весам. В [опыте НДМ](../../../docs/reports/Coupled6DASDShiftedCells_2026-12-17.md) число узлов фиксировано с начала коррекции. Для произведений бикубических полей используется собственная поправка минимальной нормы. Разреженное исключение узлов из CECM не применялось.

[Авторская версия 2023 года в UPC](https://upcommons.upc.edu/bitstream/2117/396913/1/hernandez2023CECM.pdf) · [Издатель](https://www.sciencedirect.com/science/article/pii/S004578252300676X). Русский перевод при поиске не найден. PDF сохранён локально как `HernandezBravoAresDeParga2023_CECM.local.pdf`, SHA-256 `c8aebd887d56db6953c83fb4af1f975f19ad0b4de4ad0b9170f187446b6fb069`.
