#include "raylib.h"
#include "rlImGui.h"
#include "imgui.h"
#include "implot.h"
#include "tinyfiledialogs.h"

#include <iostream>
#include <OpenXLSX.hpp>
#include <vector>
#include <string>
#include <cmath>
#include <numeric>
#include <limits>
#include <Eigen/Dense>

#include <boost/math/distributions/students_t.hpp>
#include <boost/math/distributions/chi_squared.hpp>
#include <boost/math/distributions/fisher_f.hpp>
#include <algorithm>
 
using namespace OpenXLSX;
using namespace std;

// структура для усіх регресійних даних
struct RegressionData
{
    vector<double> Y; // значення залежної змінної
    vector<vector<double>> X; // значення факторів
    vector<string> factor_names; // назви факторів
    
    string depVar = ""; // ім'я залежної змінної
    size_t n = 0; // кількість спостережень
    size_t m = 0; // кількість факторів
    bool valid = false;

    void clear()
    {
        Y.clear();
        X.clear();
        factor_names.clear();
        n = m = 0;
        valid = false;
    }
};

// структура для фільтрованих регресійних даних
struct FilteredData
{
    vector<double> Y; // значення залежної змінної
    vector<vector<double>> X; // значення факторів
    vector<string> factor_names; // назви факторів

	string depVar = ""; // ім'я залежної змінної
    size_t n = 0; // кількість спостережень
    size_t m = 0; // кількість факторів
    bool valid = false;

	// побудова фільтрованих даних з повної моделі
    void buildFrom(const RegressionData& src, const vector<char>& enabled)
    {
        clear();
        if (!src.valid || enabled.size() != src.m)
            return;

        n = src.n;
        for (size_t k = 0; k < src.m; ++k)
        {
            if (enabled[k])
            {
                factor_names.push_back(src.factor_names[k]);
                X.push_back(src.X[k]);
            }
        }
        m = factor_names.size();
        Y = src.Y;
        depVar = src.depVar;
        valid = (m > 0 && n > 0);
    }

    void clear()
    {
        Y.clear();
        X.clear();
        factor_names.clear();
        n = m = 0;
        valid = false;
    }
};

// структура для описової статистики залежної змінної/фактора
struct BasicStats
{
	// середнє значення, вибіркова дисперсія, середньоквадратичне відхилення, мінімальне/максимальне значення вибірки
    double mean = 0, var = 0, std = 0, min = INFINITY, max = -INFINITY;
};

// структура для описової статистики моделі
struct AllStats
{
    BasicStats y; // для залежної змінної
    vector<BasicStats> x; // для факторів
};

// структура кореляційних даних
struct CorrelationMatrix
{
    vector<vector<double>> R; // кореляційна матриця
    vector<double> r_y; // парна кореляція
    bool computed = false;
};

// структура методу Фаррара-Глобера
struct FarrarGlauberResult
{
	double alpha = 0.0; // коефіцієнт значущості
    double detR = 0.0; // визначник
    double chi2_obs = 0.0; // ксі квадрат
    double chi2_crit = 0.0; // ксі критичне
    bool has_multicollinearity = false; // наявність мультиколінеарності

    Eigen::MatrixXd invR; // обернена матриця
    Eigen::MatrixXd t_stats; // матриця т-статистик
    Eigen::MatrixXd partial_corr;
    double t_crit = 0.0; // т критичне
    bool computed = false;
};

// структура лінійної регресійної моделі
struct RegressionModel
{
    Eigen::VectorXd beta; // натуральні коефіцієнти
    Eigen::VectorXd B; // стандартизовані коефіцієнти
    double alpha = 0.0; // коефіцієнт значущості
    double R2 = 0.0; // коефіцієнт детермінації
    double R2_adj = 0.0; // скоригований коефіцієнт детермінації
    
    Eigen::VectorXd t_stats_beta; // т статистичне
    Eigen::VectorXd se_beta;
    double t_critical = 0.0; // т критичне
    
    double f_statistic = 0.0; // коефіцієнт Фішера адекватності моделі розрахунковий
    double f_critical = 0.0; // коефіцієнт Фішера адекватності моделі статистичний
    bool model_adequate = false;
    
    size_t active_factors = 0; // активні фактори (якщо є автоматичне видалення факторів)
    vector<size_t> active_indices; // індекси активних факторів
    
    bool computed = false;
    bool significance_computed = false;
};

// описова статистика для повної і фільтрованої моделі
static AllStats all_stats;
static AllStats all_stats_filtered;

// кореляційні дані для повної і фільтрованої моделі
static CorrelationMatrix corrmat;
static CorrelationMatrix corrmat_filtered;

static bool stats_ready = false;
static vector<char> factor_enabled;

// введення даних з файлу ексель
bool LoadDataFromExcel(const string& path, const string& sheetName, RegressionData& data)
{
    data.clear();

    XLDocument doc;
    try
    {
        doc.open(path);
        auto names = doc.workbook().sheetNames();
		auto wks = doc.workbook().worksheet(names[0]);
        uint32_t maxRow = wks.rowCount();
        if (maxRow < 2)
			return false;

        uint32_t maxCol = wks.columnCount();

		data.depVar = "Y";

        vector<string> headers;
        for (uint32_t col = 1; col <= maxCol; ++col)
        {
            auto ref  = XLCellReference(1, col);
            auto cell = wks.cell(ref);

            if (cell.value().type() == XLValueType::Empty)
                break;

            headers.push_back(cell.value().get<string>());
        }

        if (headers.size() < 2)
			return false;

        data.factor_names.assign(headers.begin() + 1, headers.end());
        data.m = data.factor_names.size();
        data.n = maxRow - 1;

        data.Y.resize(data.n);
        data.X.assign(data.m, std::vector<double>(data.n, 0.0));

        for (uint32_t r = 2; r <= maxRow; ++r)
        {
            size_t i = r - 2;
            {
                auto ref  = XLCellReference(r, 1);
                auto cell = wks.cell(ref);
                auto& val = cell.value();

                if (val.type() != XLValueType::Integer && val.type() != XLValueType::Float)
                    goto error;

                data.Y[i] = val.get<double>();
            }

            for (size_t k = 0; k < data.m; ++k)
            {
                auto ref  = XLCellReference(r, 2 + static_cast<uint32_t>(k));
                auto cell = wks.cell(ref);
                auto& val = cell.value();

                if (val.type() != XLValueType::Integer && val.type() != XLValueType::Float)
                    goto error;

                data.X[k][i] = val.get<double>();
            }
        }

        data.valid = true;
        doc.close();
        return true;

    error:
        doc.close();
        data.clear();
        return false;
    }
    catch (const exception& e)
    {
        cerr << "Exception: " << e.what() << endl;
        data.clear();
        return false;
    }
    catch (...)
    {
        data.clear();
        return false;
    }
}

// відкриття вікна вибору ексель файлу
string OpenFileDialog()
{
    const char* filterPatterns[] = { "*.xlsx", "*.xls" };
    const char* path = tinyfd_openFileDialog("Input file", "", 2, filterPatterns, "Excel file (*.xlsx, *.xls)", 0);

    return path ? string(path) : "";
}

// розрахунок даних описової статистики
template <typename DataType>
void ComputeBasicStats(const DataType& d, AllStats& stats)
{
    stats = AllStats{};

    if (d.n == 0)
		return;

    double n = static_cast<double>(d.n);

    double sum_y = 0.0, sum2_y = 0.0;
    stats.y.min = numeric_limits<double>::infinity();
    stats.y.max = -numeric_limits<double>::infinity();

    for (double v : d.Y)
    {
        sum_y  += v;
        sum2_y += v * v;
        stats.y.min = min(stats.y.min, v);
        stats.y.max = max(stats.y.max, v);
    }

    stats.y.mean = sum_y / n;
    stats.y.var  = (sum2_y - sum_y * sum_y / n) / (n - 1.0);
    stats.y.std  = sqrt(stats.y.var);

    stats.x.resize(d.m);
    for (size_t k = 0; k < d.m; ++k)
    {
        double sum = 0.0, sum2 = 0.0;
        auto& st = stats.x[k];
        st.min = numeric_limits<double>::infinity();
        st.max = -numeric_limits<double>::infinity();

        for (double v : d.X[k])
        {
            sum  += v;
            sum2 += v * v;
            st.min = min(st.min, v);
            st.max = max(st.max, v);
        }

        st.mean = sum / n;
        st.var  = (sum2 - sum * sum / n) / (n - 1.0);
        st.std  = sqrt(st.var);
    }
}

// розрахунок даних кореляційної структури
template <typename DataType>
void ComputeCorrelationMatrix(const DataType& d, const AllStats& stats, CorrelationMatrix& cm)
{
    if (d.n < 2)
		return;

    cm.R.assign(d.m, vector<double>(d.m, 0.0));
    cm.r_y.assign(d.m, 0.0);

    for (size_t i = 0; i < d.m; ++i)
    {
        cm.R[i][i] = 1.0;

        for (size_t j = i + 1; j < d.m; ++j)
        {
            double cov = 0.0;
            for (size_t row = 0; row < d.n; ++row)
            {
                double di = d.X[i][row] - stats.x[i].mean;
                double dj = d.X[j][row] - stats.x[j].mean;
                cov += di * dj;
            }
            double denom = (d.n - 1.0) * stats.x[i].std * stats.x[j].std;
            double r = (denom > 1e-12) ? cov / denom : 0.0;
            cm.R[i][j] = r;
            cm.R[j][i] = r;
        }
    }

    for (size_t k = 0; k < d.m; ++k)
    {
        double cov = 0.0;
        for (size_t row = 0; row < d.n; ++row)
        {
            double dx = d.X[k][row] - stats.x[k].mean;
            double dy = d.Y[row] - stats.y.mean;
            cov += dx * dy;
        }
        double denom = (d.n - 1.0) * stats.x[k].std * stats.y.std;
        cm.r_y[k] = (denom > 1e-12) ? cov / denom : 0.0;
    }

    cm.computed = true;
}

// розрахунок ксі критичної
double chi2_critical(double alpha, int df)
{
    boost::math::chi_squared dist(df);
    return quantile(boost::math::complement(dist, alpha));
}

// розрахунок т критичної
double t_critical(double alpha, int df)
{
    boost::math::students_t dist(df);
    return quantile(boost::math::complement(dist, alpha/2));
}

// розрахунок значення Фішера критичної
double f_critical(double alpha, int df1, int df2)
{
    boost::math::fisher_f dist(df1, df2);
    return quantile(boost::math::complement(dist, alpha));
}

// Визначення значущих факторів за допомогою методу Фаррара-Глобера з автоматичним видаленням факторів
FarrarGlauberResult CalculateFarrarGlauber(const CorrelationMatrix& cm, size_t n, vector<size_t>& active_factors, const double alpha)
{
    FarrarGlauberResult res;
    res.alpha = alpha;
    
    size_t l = active_factors.size();
    
    if (!cm.computed || l < 2)
		return res;

    Eigen::MatrixXd R(l, l);
    for (size_t i = 0; i < l; ++i)
        for (size_t j = 0; j < l; ++j)
            R(i, j) = cm.R[active_factors[i]][active_factors[j]];

    res.detR = R.determinant();
    if (res.detR < 1e-12)
		res.detR = 1e-12;

    double df = 0.5 * l * (l - 1);
    double factor = (static_cast<double>(n) - 1.0 - (2.0 * l + 5.0) / 6.0);
    res.chi2_obs = -factor * log(res.detR);
    res.chi2_crit = chi2_critical(res.alpha, static_cast<int>(df));
    res.has_multicollinearity = (res.chi2_obs > res.chi2_crit);

    res.invR = R.inverse();

    res.t_stats.resize(l, l);
    res.partial_corr.resize(l, l);
    res.t_crit = t_critical(alpha, static_cast<int>(n - l));

    for (size_t i = 0; i < l; ++i)
	{
        for (size_t j = 0; j < l; ++j)
        {
            if (i == j)
            {
				res.t_stats(i, j) = 0.0;
				res.partial_corr(i, j) = 1.0;
			}
            else
            {
                double r_partial = -res.invR(i, j) / sqrt(res.invR(i, i) * res.invR(j, j));
                res.t_stats(i, j) = r_partial * sqrt(static_cast<double>(n - l)) / sqrt(1.0 - r_partial * r_partial);
                res.partial_corr(i, j) = r_partial;
            }
        }
    }

    res.computed = true;

    if (res.has_multicollinearity)
    {
        vector<pair<size_t, size_t>> multicol_pairs;
        for (size_t i = 0; i < l; ++i)
            for (size_t j = i + 1; j < l; ++j)
                if (abs(res.t_stats(i, j)) > res.t_crit)
                    multicol_pairs.emplace_back(i, j);

        if (!multicol_pairs.empty())
        {
            vector<size_t> counts(l, 0);
            for (auto& p : multicol_pairs)
            {
                counts[p.first]++;
                counts[p.second]++;
            }

            auto max_it = max_element(counts.begin(), counts.end());
            size_t to_remove_idx = distance(counts.begin(), max_it);
            size_t global_remove = active_factors[to_remove_idx];
            active_factors.erase(active_factors.begin() + to_remove_idx);
        }
    }

    return res;
}

// розрахунок бета
void ComputeBetaSignificance(RegressionModel& model, size_t n, size_t l, const Eigen::MatrixXd& invR)
{
    if (l == 0 || n <= l + 1)
    {
        model.significance_computed = false;
        return;
    }

    double df = static_cast<double>(n - l - 1);
    if (df <= 0.0)
    {
        model.significance_computed = false;
        return;
    }

    double r2 = clamp(model.R2, 0.0, 1.0 - 1e-10);
    double common = sqrt((1.0 - r2) / df);

    model.t_critical = t_critical(model.alpha, static_cast<int>(df));
    model.se_beta.resize(l);
    model.t_stats_beta.resize(l);

    for (size_t k = 0; k < l; ++k)
    {
        double ckk = invR(k, k);
        if (ckk <= 0.0)
        {
            ckk = 1e-12;
            cerr << "Warning: invR(" << k << "," << k << ") = " << invR(k,k) << " ≤ 0" << endl;
        }
        model.se_beta(k) = common * sqrt(ckk);
        
        if (model.se_beta(k) == 0.0 || isnan(model.se_beta(k)))
            model.t_stats_beta(k) = 0.0;
        else
            model.t_stats_beta(k) = model.beta(k) / model.se_beta(k);
    }

    model.significance_computed = true;
}

// побудова лінійної регресійної моделі з автоматичним видаленням факторів
template <typename DataType>
RegressionModel CalculateRegression(const DataType& d, const AllStats& s, CorrelationMatrix& cm, FarrarGlauberResult& fg, const double alpha)
{
    RegressionModel model;
    model.alpha = alpha;
    if (!cm.computed || d.m == 0)
		return model;

    vector<size_t> active(d.m);
    iota(active.begin(), active.end(), 0);
    bool converged = false;
    int max_iter = static_cast<int>(d.m * 2);
    int iter = 0;

    while (!converged && !active.empty() && iter < max_iter)
    {
        ++iter;
        size_t l = active.size();

        if (static_cast<int>(d.n) <= static_cast<int>(l) + 1)
        {
            cerr << "Error: n <= l+1 → df <=0" << endl;
            break;
        }

        Eigen::MatrixXd R_l(l, l);
        Eigen::VectorXd r_y_l(l);
        for (size_t i = 0; i < l; ++i)
        {
            r_y_l(i) = cm.r_y[active[i]];
            for (size_t j = 0; j < l; ++j)
                R_l(i, j) = cm.R[active[i]][active[j]];
        }

        fg = CalculateFarrarGlauber(cm, d.n, active, fg.alpha);
        if (fg.has_multicollinearity)
			continue;

        double detR = R_l.determinant();
        if (abs(detR) < 1e-10)
        {
            cerr << "Warning: nearly singular R_l, det=" << detR << endl;
            continue;
        }

        Eigen::MatrixXd invR_l = R_l.inverse();

        model.beta = invR_l * r_y_l;

        model.B.resize(l + 1);
        double sum_BX = 0.0;
        for (size_t i = 0; i < l; ++i)
        {
            size_t k = active[i];
            model.B[i + 1] = model.beta(i) * (s.y.std / s.x[k].std);
            sum_BX += model.B[i + 1] * s.x[k].mean;
        }
        model.B[0] = s.y.mean - sum_BX;

        model.R2 = model.beta.dot(r_y_l);
        model.R2_adj = 1.0 - (1.0 - model.R2) * (static_cast<double>(d.n - 1.0)) / (static_cast<double>(d.n - l - 1.0));

        ComputeBetaSignificance(model, d.n, l, invR_l);
        model.computed = true;

        vector<size_t> to_keep;
        for (size_t i = 0; i < l; ++i)
        {
            if (abs(model.t_stats_beta(i)) > model.t_critical)
                to_keep.push_back(active[i]);
        }

        if (to_keep.size() == l)
            converged = true;
        else
            active = move(to_keep);
    }

    if (converged)
    {
        size_t l = active.size();
        model.f_statistic = (model.R2 / (1.0 - model.R2)) * (static_cast<double>(d.n - l - 1) / static_cast<double>(l));
        model.f_critical = f_critical(alpha, l, d.n - l - 1);
        model.model_adequate = (model.f_statistic > model.f_critical);
    }

    model.active_factors = active.size();
    model.active_indices = std::move(active);
    model.computed = converged;

    return model;
}

// побудова повної лінійної регресійної моделі
template <typename DataType>
RegressionModel CalculateFullRegression(const DataType& d, const AllStats& s, const CorrelationMatrix& cm, const double alpha)
{
    RegressionModel model;
    model.alpha = alpha;
    if (!cm.computed || d.m == 0)
		return model;

    size_t l = d.m;
    vector<size_t> active(d.m);
    iota(active.begin(), active.end(), 0);

    Eigen::MatrixXd R_l(l, l);
    Eigen::VectorXd r_y_l(l);
    for (size_t i = 0; i < l; ++i)
    {
        r_y_l(i) = cm.r_y[active[i]];
        for (size_t j = 0; j < l; ++j)
            R_l(i, j) = cm.R[active[i]][active[j]];
    }

    double detR = R_l.determinant();
    if (abs(detR) < 1e-12)
        ImGui::TextColored(ImVec4(1,0.5,0,1), "Попередження: майже сингулярна кореляційна матриця (det ≈ 0)");

    Eigen::MatrixXd invR_l;
    try
    {
        invR_l = R_l.inverse();
    }
    catch (...)
    {
        ImGui::TextColored(ImVec4(1,0,0,1), "Помилка: неможливо інвертувати матрицю кореляції (сингулярна)");
        return model;
    }

    model.beta = invR_l * r_y_l;
    model.R2 = model.beta.dot(r_y_l);

    model.R2_adj = 1.0 - (1.0 - model.R2) * double(d.n - 1) / double(d.n - l - 1);

    model.B.resize(l + 1);
    double sum_BX = 0.0;
    for (size_t i = 0; i < l; ++i)
    {
        size_t k = active[i];
        model.B[i + 1] = model.beta(i) * (s.y.std / s.x[k].std);
        sum_BX += model.B[i + 1] * s.x[k].mean;
    }
    model.B[0] = s.y.mean - sum_BX;

    ComputeBetaSignificance(model, d.n, l, invR_l);

    if (d.n > l + 1)
    {
		model.f_statistic = (model.R2 / (1.0 - model.R2)) * (static_cast<double>(d.n - l - 1) / static_cast<double>(l));
        model.f_critical = f_critical(alpha, l, d.n - l - 1);
        model.model_adequate = (model.f_statistic > model.f_critical);
    }

    model.active_factors = l;
    model.active_indices = move(active);
    model.computed = true;
    model.significance_computed = true;

    return model;
}

int main()
{
	SetConfigFlags(FLAG_WINDOW_RESIZABLE | FLAG_WINDOW_MAXIMIZED);
    InitWindow(1200, 800, "Multivariate Regression Analysis Lab");
    SetTargetFPS(60);

    rlImGuiSetup(true);
    
	ImGuiIO& io = ImGui::GetIO();

	io.Fonts->Clear();

	ImFont* font = io.Fonts->AddFontFromFileTTF("../font/Lato-Regular.ttf", 26.0f, nullptr, io.Fonts->GetGlyphRangesCyrillic());
    
	ImGuiStyle& style = ImGui::GetStyle();

	// Кольори
	ImVec4 color_bg          = ImVec4(0.98f, 0.98f, 0.98f, 1.00f); // Майже білий
	ImVec4 color_text        = ImVec4(0.10f, 0.10f, 0.12f, 1.00f); // Темно-сірий
	ImVec4 color_ui_low      = ImVec4(0.90f, 0.90f, 0.92f, 1.00f); // Світло-сірий
	ImVec4 color_accent_soft = ImVec4(0.85f, 0.88f, 0.94f, 1.00f); // М'який блакитний
	ImVec4 color_accent_high = ImVec4(0.30f, 0.45f, 0.70f, 1.00f); // Глибокий синій

	style.WindowRounding    = 4.0f;
	style.FrameRounding     = 3.0f;
	style.ScrollbarRounding = 10.0f;
	style.GrabRounding      = 3.0f;
	style.WindowBorderSize  = 1.0f;

	style.Colors[ImGuiCol_WindowBg]         = color_bg;
	style.Colors[ImGuiCol_ChildBg]          = color_bg;
	style.Colors[ImGuiCol_PopupBg]          = color_bg;
	style.Colors[ImGuiCol_Border]           = color_ui_low;
	style.Colors[ImGuiCol_Separator]        = color_ui_low;

	style.Colors[ImGuiCol_Text]             = color_text;
	style.Colors[ImGuiCol_TextDisabled]     = ImVec4(0.50f, 0.50f, 0.50f, 1.00f);

	style.Colors[ImGuiCol_TitleBg]          = color_ui_low;
	style.Colors[ImGuiCol_TitleBgActive]    = color_accent_soft;
	style.Colors[ImGuiCol_TitleBgCollapsed] = color_ui_low;

	style.Colors[ImGuiCol_FrameBg]          = ImVec4(1.0f, 1.0f, 1.0f, 1.0f);
	style.Colors[ImGuiCol_FrameBgHovered]   = color_accent_soft;
	style.Colors[ImGuiCol_FrameBgActive]    = color_accent_soft;

	style.Colors[ImGuiCol_Button]           = color_ui_low;
	style.Colors[ImGuiCol_ButtonHovered]    = color_accent_soft;
	style.Colors[ImGuiCol_ButtonActive]     = color_accent_high;

	style.Colors[ImGuiCol_TableHeaderBg]    = color_accent_soft;
	style.Colors[ImGuiCol_TableRowBg]       = ImVec4(0.0f, 0.0f, 0.0f, 0.00f);
	style.Colors[ImGuiCol_TableRowBgAlt]    = ImVec4(0.0f, 0.0f, 0.0f, 0.03f);
	style.Colors[ImGuiCol_TableBorderLight] = color_ui_low;
	style.Colors[ImGuiCol_TableBorderStrong]= ImVec4(0.70f, 0.70f, 0.75f, 1.00f);

	style.Colors[ImGuiCol_Header]           = color_accent_soft;
	style.Colors[ImGuiCol_HeaderHovered]    = color_accent_soft;
	style.Colors[ImGuiCol_HeaderActive]     = color_accent_high;
	style.Colors[ImGuiCol_CheckMark]        = color_accent_high;
	style.Colors[ImGuiCol_SliderGrab]       = color_accent_high;
	style.Colors[ImGuiCol_SliderGrabActive] = color_accent_high;
    
    ImPlot::CreateContext();

    while (!WindowShouldClose())
    {
		if (IsKeyPressed(KEY_F11))
			ToggleFullscreen();
		
        BeginDrawing();
        ClearBackground(GetColor(0x181818FF));

        rlImGuiBegin();
        
        static string last_file;
        
		static RegressionData dataset;
		static FilteredData filtered;
		
		static FarrarGlauberResult fg;
		static FarrarGlauberResult fg_full;
		
		static RegressionModel reg_model;
		static RegressionModel reg_filtered_model;
		static RegressionModel reg_full_model;
		
		static int selected_j = 0;
		
		static int selected_factor_idx = 0;
		
		string header = "";
        
        if (ImGui::Begin("Введення даних", nullptr))
        {
			if (ImGui::Button("Відкрити файл Excel"))
			{
				string path = OpenFileDialog();
				if (!path.empty())
				{
					if (LoadDataFromExcel(path, "Лист1", dataset))
						last_file = path;
					else
						ImGui::Text("Немає відкритого файлу");
				}
			}
			
			ImGui::Text("Файл: %s", last_file.empty() ? "Файл не знайдено" : last_file.c_str());
			
			if (ImGui::Button("Очистити дані / Скинути"))
			{
				dataset.clear();
				filtered.clear();
				
				all_stats = AllStats{};
				all_stats_filtered = AllStats{};
				
				corrmat = CorrelationMatrix{};
				corrmat_filtered = CorrelationMatrix{};
				
				fg_full = FarrarGlauberResult{};
				fg = FarrarGlauberResult{};
				
				reg_model = RegressionModel{};
				reg_filtered_model = RegressionModel{};
				reg_full_model = RegressionModel{};
				
				stats_ready = false;
				last_file.clear();
				ImGui::TextColored(ImVec4(0.4f,1.0f,0.4f,1.0f), "Дані очищені");
			}
			
			if (dataset.valid && factor_enabled.size() != dataset.m)
				factor_enabled.assign(dataset.m, 1);
			
			static double alpha = 0.05;
			ImGui::Text("Рівень значущості");

			ImGui::SetNextItemWidth(180);
			ImGui::InputDouble("##alpha", &alpha, 0.001, 0.01, "%.4f");
			
			if (ImGui::IsItemHovered())
			{
				ImGui::SetTooltip("Це параметр α — рівень значущості.\n"
						  "Ви можете змінювати його вручну або кнопками.\n"
						  "Зазвичай використовують 0.05 (5%%).");
			}
			ImGui::Text("Менше значення → суворіший тест.\n"
				"Змінюйте α вручну або кнопками.");
				
			if (ImGui::Button("0.01")) alpha = 0.01;
				ImGui::SameLine();
			if (ImGui::Button("0.05")) alpha = 0.05;
				ImGui::SameLine();
			if (ImGui::Button("0.10")) alpha = 0.10;

			alpha = std::clamp(alpha, 0.000001, 0.999999);
			
			fg.alpha = alpha;
			fg_full.alpha = alpha;
			
			reg_model.alpha = alpha;
			reg_filtered_model.alpha = alpha;
			reg_full_model.alpha = alpha;
			
			if (dataset.valid)
			{
				if (ImGui::CollapsingHeader("Фактори (вибір для моделі)"))
				{
					if (ImGui::Button("Включити всі"))
					{
						fill(factor_enabled.begin(), factor_enabled.end(), true);
						reg_model.computed = false;
					}
					ImGui::SameLine();
					if (ImGui::Button("Виключити всі"))
					{
						fill(factor_enabled.begin(), factor_enabled.end(), false);
						reg_model.computed = false;
					}

					if (ImGui::BeginTable("FactorSelect", 3, ImGuiTableFlags_Borders | ImGuiTableFlags_RowBg))
					{
						ImGui::TableSetupColumn("Вкл", ImGuiTableColumnFlags_WidthFixed, 40);
						
						ImGui::TableSetupColumn("№", ImGuiTableColumnFlags_WidthFixed, 40.0f);
						ImGui::TableSetupColumn("Назва фактора", ImGuiTableColumnFlags_WidthStretch, 1.0f);
						ImGui::TableHeadersRow();

						for (size_t i = 0; i < dataset.m; ++i)
						{
							ImGui::TableNextRow();
							ImGui::TableNextColumn();

							bool checked = (factor_enabled[i] != 0);

							std::string chk_id = "##chk" + std::to_string(i);
							if (ImGui::Checkbox(chk_id.c_str(), &checked))
								factor_enabled[i] = checked ? 1 : 0;

							ImGui::TableNextColumn();
							ImGui::Text("%zu", i+1);

							ImGui::TableNextColumn();
							ImGui::Text("%s", dataset.factor_names[i].c_str());
						}
						ImGui::EndTable();
					}
				}
				
				filtered.buildFrom(dataset, factor_enabled);
				
				ImGui::Text("Розмір вибірки: %zu   Фактори: %zu", filtered.n, filtered.m);
				if (!stats_ready)
				{
					ComputeBasicStats(dataset, all_stats);
					ComputeCorrelationMatrix(dataset, all_stats, corrmat);
					
					if (filtered.valid)
					{
						ComputeBasicStats(filtered, all_stats_filtered);
						ComputeCorrelationMatrix(filtered, all_stats_filtered, corrmat_filtered);
					}
					
					stats_ready = true;
				}
				
				header = "1. Кореляційне поле:";
				if (ImGui::CollapsingHeader(header.c_str()))
				{
					ImPlotSpec spec;
					
					for (size_t k = 0; k < filtered.m; ++k)
					{
						header = filtered.depVar + " and " + filtered.factor_names[k];
						if (ImPlot::BeginPlot(header.c_str(), ImVec2(-1.0f, 300.0f)))
						{
							ImPlot::SetupAxis(ImAxis_X1, "Значення фактора", ImPlotAxisFlags_AutoFit);
							ImPlot::SetupAxis(ImAxis_Y1, filtered.depVar.c_str(), ImPlotAxisFlags_AutoFit);
							
							ImPlot::SetupLegend(ImPlotLocation_NorthEast, ImPlotLegendFlags_Outside);

							spec.Marker = ImPlotMarker_Auto;
							spec.MarkerSize = 5.0f;

							string label = filtered.factor_names[k];

							ImPlot::PlotScatter(label.c_str(), filtered.X[k].data(), filtered.Y.data(), static_cast<int>(filtered.n), spec);

							ImPlot::EndPlot();
						}
					}
				}
				
				if (ImGui::CollapsingHeader("2. Вибіркові характеристики"))
				{
					if (ImGui::BeginTable("Stats", 6, ImGuiTableFlags_Borders | ImGuiTableFlags_RowBg | ImGuiTableFlags_SizingStretchProp)) // ImGuiTableFlags_Resizable
					{
						ImGui::TableSetupColumn("Змінна");
						ImGui::TableSetupColumn("Сер.");
						ImGui::TableSetupColumn("S^2");
						ImGui::TableSetupColumn("S");
						ImGui::TableSetupColumn("Min");
						ImGui::TableSetupColumn("Max");
						ImGui::TableHeadersRow();

						ImGui::TableNextRow();
						ImGui::TableNextColumn(); ImGui::Text("%s", filtered.depVar.c_str());
						ImGui::TableNextColumn(); ImGui::Text("%.3f", all_stats_filtered.y.mean);
						ImGui::TableNextColumn(); ImGui::Text("%.6f", all_stats_filtered.y.var);
						ImGui::TableNextColumn(); ImGui::Text("%.3f", all_stats_filtered.y.std);
						ImGui::TableNextColumn(); ImGui::Text("%.3f", all_stats_filtered.y.min);
						ImGui::TableNextColumn(); ImGui::Text("%.3f", all_stats_filtered.y.max);

						for (size_t k = 0; k < filtered.m; ++k)
						{
							ImGui::TableNextRow();
							ImGui::TableNextColumn(); ImGui::Text("%s", filtered.factor_names[k].c_str());
							ImGui::TableNextColumn(); ImGui::Text("%.3f", all_stats_filtered.x[k].mean);
							ImGui::TableNextColumn(); ImGui::Text("%.6f", all_stats_filtered.x[k].var);
							ImGui::TableNextColumn(); ImGui::Text("%.3f", all_stats_filtered.x[k].std);
							ImGui::TableNextColumn(); ImGui::Text("%.3f", all_stats_filtered.x[k].min);
							ImGui::TableNextColumn(); ImGui::Text("%.3f", all_stats_filtered.x[k].max);
						}

						ImGui::EndTable();
						ImGui::Text("Сер. - Вибіркове середнє");
						ImGui::Text("S^2. - Вибіркова дисперсія");
						ImGui::Text("S - Середньоквадратичне відхилення");
						ImGui::Text("Min - Мінімальне значення вибірки");
						ImGui::Text("Max - Максимальне значення вибірки");
					}
				}
			}	
		}
		ImGui::End();
        
        if (ImGui::Begin("3. Тест Фаррара-Глобера", nullptr))
        {
			if (corrmat.computed && corrmat_filtered.computed)
			{
				ImGui::SeparatorText("Кореляційна матриця (лише фактори)");

				if (ImGui::BeginTable("CorrMatrix", filtered.m + 1, ImGuiTableFlags_Borders | ImGuiTableFlags_SizingStretchProp))
				{
					ImGui::TableSetupColumn("");
					for (const auto& name : filtered.factor_names)
						ImGui::TableSetupColumn(name.c_str());

					ImGui::TableHeadersRow();

					for (size_t i = 0; i < filtered.m; ++i)
					{
						ImGui::TableNextRow();
						ImGui::TableNextColumn(); ImGui::Text("%s", filtered.factor_names[i].c_str());

						for (size_t j = 0; j < filtered.m; ++j)
						{
							ImGui::TableNextColumn();
							double r = corrmat_filtered.R[i][j];
							ImGui::TextColored(fabs(r) > 0.7 ? ImVec4(1.0f, 0.3f, 0.3f, 1.0f) : color_text, "%.3f", r);
						}
					}
					ImGui::EndTable();
				}

				ImGui::Spacing();
				ImGui::Text("Кореляція із залежною змінною (%s):", filtered.depVar.c_str());
				for (size_t k = 0; k < filtered.m; ++k)
					ImGui::Text("%s & %s :  %.3f", filtered.depVar.c_str(), filtered.factor_names[k].c_str(), corrmat_filtered.r_y[k]);
			}
			
			vector<size_t> active(filtered.m);
			iota(active.begin(), active.end(), 0);
			fg = CalculateFarrarGlauber(corrmat_filtered, filtered.n, active, fg.alpha);
			
			vector<size_t> active_full(dataset.m);
			iota(active_full.begin(), active_full.end(), 0);
			fg_full = CalculateFarrarGlauber(corrmat, dataset.n, active_full, fg_full.alpha);

			if (fg.computed && fg_full.computed)
			{
				ImGui::Text("Визначник |R|: %.6e", fg.detR);
				ImGui::Text("Розрахунковий хі-квадрат: %.4f", fg.chi2_obs);
				ImGui::Text("Критичний хі-квадрат: %.4f", fg.chi2_crit);

				if (fg.has_multicollinearity)
				{
					ImGui::TextColored(ImVec4(0.70f, 0.10f, 0.10f, 1.0f), "Статус: мультиколінеарність ВИЯВЛЕНО");
					ImGui::TextColored(ImVec4(0.70f, 0.10f, 0.10f, 1.0f), "Даний алгоритм для побудови моделі не придатний");
				}
				else
					ImGui::TextColored(ImVec4(0.10f, 0.50f, 0.10f, 1.0f), "Статус: мультиколінеарності немає");

				if (ImGui::CollapsingHeader("Обернена матриця кореляцій (C = R⁻¹)"))
				{
					if (ImGui::BeginTable("InvRTable", filtered.m + 1, ImGuiTableFlags_Borders | ImGuiTableFlags_SizingStretchProp))
					{
						ImGui::TableNextRow();
						ImGui::TableSetColumnIndex(0); ImGui::Text("Фактори");
						for (size_t i = 0; i < filtered.m; ++i)
						{
							ImGui::TableSetColumnIndex(i + 1);
							ImGui::Text("%s", filtered.factor_names[i].c_str());
						}

						for (size_t i = 0; i < filtered.m; ++i)
						{
							ImGui::TableNextRow();
							ImGui::TableSetColumnIndex(0); ImGui::Text("%s", filtered.factor_names[i].c_str());
							for (size_t j = 0; j < filtered.m; ++j)
							{
								ImGui::TableSetColumnIndex(j + 1);
								ImGui::Text("%.3f", fg.invR(i,j));
							}
						}
						ImGui::EndTable();
					}
				}

				if (fg.computed && fg.t_stats.rows() == filtered.m && fg.t_stats.cols() == filtered.m)
				{
					if (ImGui::CollapsingHeader("Часткові коефіцієнти кореляції"))
					{
						if (ImGui::BeginTable("PartialCorrTable", filtered.m + 1, ImGuiTableFlags_Borders | ImGuiTableFlags_SizingStretchProp))
						{
							ImGui::TableNextRow();
							ImGui::TableSetColumnIndex(0); ImGui::Text("Фактори");
							for (size_t i = 0; i < filtered.m; ++i)
							{
								ImGui::TableSetColumnIndex(i + 1);
								ImGui::Text("%s", filtered.factor_names[i].c_str());
							}
							
							for (size_t i = 0; i < filtered.m; ++i)
							{
								ImGui::TableNextRow();
								ImGui::TableSetColumnIndex(0); ImGui::Text("%s", filtered.factor_names[i].c_str());
								for (size_t j = 0; j < filtered.m; ++j)
								{
									ImGui::TableSetColumnIndex(j + 1);
									ImGui::Text("%.3f", fg.partial_corr(i,j));
								}
							}
							ImGui::EndTable();
						}
					}
					
					if (ImGui::CollapsingHeader("T-статистична матриця (пари факторів)"))
					{
						if (ImGui::BeginTable("TStatsTable", filtered.m + 1, ImGuiTableFlags_Borders | ImGuiTableFlags_SizingStretchProp))
						{
							ImGui::TableNextRow();
							ImGui::TableSetColumnIndex(0); ImGui::Text("Фактори");
							for (size_t i = 0; i < filtered.m; ++i)
							{
								ImGui::TableSetColumnIndex(i + 1);
								ImGui::Text("%s", filtered.factor_names[i].c_str());
							}

							for (size_t i = 0; i < filtered.m; ++i)
							{
								ImGui::TableNextRow();
								ImGui::TableSetColumnIndex(0); ImGui::Text("%s", filtered.factor_names[i].c_str());
								for (size_t j = 0; j < filtered.m; ++j)
								{
									ImGui::TableSetColumnIndex(j + 1);
									if (i != j && fabs(fg.t_stats(i, j)) > fg.t_crit)
										ImGui::TextColored(ImVec4(0.10f, 0.50f, 0.10f, 1.0f), "%.3f", fg.t_stats(i, j));
									else
										ImGui::Text("%.3f", fg.t_stats(i, j));
								}
							}
						
							ImGui::EndTable();
						}
					}
				}
				else
				{
					ImGui::TextColored(ImVec4(1,0.5,0,1), "Матриця t-статистики не відповідає повному набору факторів");
				}
			}
		}
		ImGui::End();
		
		if (ImGui::Begin("Модель регресії з автоматичним видаленням факторів", nullptr))
		{
			reg_model = CalculateRegression(filtered, all_stats_filtered, corrmat_filtered, fg, fg.alpha);
			
			if (reg_model.computed)
			{
				ImGui::Text("R-квадрат (D): %.4f", reg_model.R2);

				if (reg_model.significance_computed)
				{
					ImGui::SeparatorText("Значення бета-коефіцієнтів");

					if (ImGui::BeginTable("Бета-значення", 5, ImGuiTableFlags_Borders | ImGuiTableFlags_RowBg | ImGuiTableFlags_SizingStretchProp))
					{
						ImGui::TableSetupColumn("Фактор");
						ImGui::TableSetupColumn("Beta");
						ImGui::TableSetupColumn("t-статистика");
						ImGui::TableSetupColumn("Критичне t");
						ImGui::TableSetupColumn("«Значущий?»");
						ImGui::TableHeadersRow();

						for (size_t i = 0; i < reg_model.active_factors; ++i)
						{
							size_t k = reg_model.active_indices[i];
							double tval = reg_model.t_stats_beta(i);
							bool significant = abs(tval) > reg_model.t_critical;

							ImGui::TableNextRow();
							ImGui::TableNextColumn(); ImGui::Text("X%zu (%s)", k+1, filtered.factor_names[k].c_str());
							ImGui::TableNextColumn(); ImGui::Text("%.4f", reg_model.beta(i));
							ImGui::TableNextColumn(); ImGui::TextColored(significant ? ImVec4(0.10f, 0.50f, 0.10f, 1.0f) : ImVec4(0.9f,0.2f,0.2f,1), "%.3f", tval);
							ImGui::TableNextColumn(); ImGui::Text("%.3f", reg_model.t_critical);
							ImGui::TableNextColumn(); ImGui::Text("%s", significant ? "Так" : "Ні");
						}
						ImGui::EndTable();
					}

					ImGui::Text("Ступені свободи: %.0f Альфа = %.3f Критична t = %.3f", double(filtered.n) - double(reg_model.active_factors) - 1.0, reg_model.alpha, reg_model.t_critical);
				}
				
				if (ImGui::BeginTable("CoeffTable", 3, ImGuiTableFlags_Borders | ImGuiTableFlags_SizingStretchProp))
				{
					ImGui::TableSetupColumn("Фактор");
					ImGui::TableSetupColumn("Beta");
					ImGui::TableSetupColumn("B");
					ImGui::TableHeadersRow();

					for (size_t i = 0; i < reg_model.active_factors; ++i)
					{
						size_t k = reg_model.active_indices[i];
						ImGui::TableNextRow();
						ImGui::TableNextColumn(); ImGui::Text("X%zu (%s)", k+1, filtered.factor_names[k].c_str());
						ImGui::TableNextColumn(); ImGui::Text("%.4f", reg_model.beta(i));
						ImGui::TableNextColumn(); ImGui::Text("%.4f", reg_model.B[i+1]);
					}
					ImGui::EndTable();
					
					ImGui::Text("Beta - Натуральні коефіцієнти");
					ImGui::Text("B - Стандартизовані коефіцієнти");
				}
				
				ImGui::SeparatorText("Адекватність моделі (F-тест)");
				ImGui::Text("F розрахункове: %.4f", reg_model.f_statistic);
				ImGui::Text("Критична F: %.4f", reg_model.f_critical);
				
				if (reg_model.model_adequate)
					ImGui::TextColored(ImVec4(0.10f, 0.50f, 0.10f, 1.0f), "СТАТУС: Модель адекватна");
				else
					ImGui::TextColored(ImVec4(0.70f, 0.10f, 0.10f, 1.0f), "СТАТУС: Модель неадекватна");
				
				ImGui::SeparatorText("Рівняння регресії");
				string equation = "Y = " + to_string(reg_model.B[0]);
				for(size_t i = 0; i < reg_model.active_factors; ++i)
				{
					size_t k = reg_model.active_indices[i];
					double val = reg_model.B[i+1];
					equation += (val >= 0 ? " + " : " - ") + to_string(fabs(val)) + "*X" + to_string(k+1);
				}
				
				ImGui::PushTextWrapPos(ImGui::GetCursorPos().x + 500);
				ImGui::TextColored(ImVec4(0.20f, 0.35f, 0.60f, 1.00f), "%s", equation.c_str());
				ImGui::PopTextWrapPos();
			}
		}
		ImGui::End();
		
		if (ImGui::Begin("Модель регресії з ручним видаленням факторів", nullptr))
		{
			reg_filtered_model = CalculateFullRegression(filtered, all_stats_filtered, corrmat_filtered, fg.alpha);
			
			if (reg_filtered_model.computed)
			{
				ImGui::Text("R-квадрат (D): %.4f", reg_filtered_model.R2);

				if (reg_filtered_model.significance_computed)
				{
					ImGui::SeparatorText("Значення бета-коефіцієнтів");

					if (ImGui::BeginTable("Бета-значення", 5, ImGuiTableFlags_Borders | ImGuiTableFlags_RowBg | ImGuiTableFlags_SizingStretchProp))
					{
						ImGui::TableSetupColumn("Фактор");
						ImGui::TableSetupColumn("Beta");
						ImGui::TableSetupColumn("t-статистика");
						ImGui::TableSetupColumn("Критичне t");
						ImGui::TableSetupColumn("«Значущий?»");
						ImGui::TableHeadersRow();

						for (size_t i = 0; i < reg_filtered_model.active_factors; ++i)
						{
							size_t k = reg_filtered_model.active_indices[i];
							double tval = reg_filtered_model.t_stats_beta(i);
							bool significant = abs(tval) > reg_filtered_model.t_critical;

							ImGui::TableNextRow();
							ImGui::TableNextColumn(); ImGui::Text("X%zu (%s)", k+1, filtered.factor_names[k].c_str());
							ImGui::TableNextColumn(); ImGui::Text("%.4f", reg_filtered_model.beta(i));
							ImGui::TableNextColumn(); ImGui::TextColored(significant ? ImVec4(0.10f, 0.50f, 0.10f, 1.0f) : ImVec4(0.9f,0.2f,0.2f,1), "%.3f", tval);
							ImGui::TableNextColumn(); ImGui::Text("%.3f", reg_filtered_model.t_critical);
							ImGui::TableNextColumn(); ImGui::Text("%s", significant ? "Так" : "Ні");
						}
						ImGui::EndTable();
					}

					ImGui::Text("Ступені свободи: %.0f Альфа = %.3f Критична t = %.3f", double(filtered.n) - double(reg_filtered_model.active_factors) - 1.0, reg_filtered_model.alpha, reg_filtered_model.t_critical);
				}
				
				if (ImGui::BeginTable("CoeffTable", 3, ImGuiTableFlags_Borders | ImGuiTableFlags_SizingStretchProp))
				{
					ImGui::TableSetupColumn("Фактор");
					ImGui::TableSetupColumn("Beta");
					ImGui::TableSetupColumn("B");
					ImGui::TableHeadersRow();

					for (size_t i = 0; i < reg_filtered_model.active_factors; ++i)
					{
						size_t k = reg_filtered_model.active_indices[i];
						ImGui::TableNextRow();
						ImGui::TableNextColumn(); ImGui::Text("X%zu (%s)", k+1, filtered.factor_names[k].c_str());
						ImGui::TableNextColumn(); ImGui::Text("%.4f", reg_filtered_model.beta(i));
						ImGui::TableNextColumn(); ImGui::Text("%.4f", reg_filtered_model.B[i+1]);
					}
					ImGui::EndTable();
					
					ImGui::Text("Beta - Натуральні коефіцієнти");
					ImGui::Text("B - Стандартизовані коефіцієнти");
				}

				ImGui::SeparatorText("Адекватність моделі (F-тест)");
				ImGui::Text("F розрахункове: %.4f", reg_filtered_model.f_statistic);
				ImGui::Text("Критична F: %.4f", reg_filtered_model.f_critical);
				
				if (reg_filtered_model.model_adequate)
					ImGui::TextColored(ImVec4(0.10f, 0.50f, 0.10f, 1.0f), "СТАТУС: Модель адекватна");
				else
					ImGui::TextColored(ImVec4(0.70f, 0.10f, 0.10f, 1.0f), "СТАТУС: Модель неадекватна");
				
				ImGui::SeparatorText("Рівняння регресії");
				string equation = "Y = " + to_string(reg_filtered_model.B[0]);
				for(size_t i = 0; i < reg_filtered_model.active_factors; ++i)
				{
					size_t k = reg_filtered_model.active_indices[i];
					double val = reg_filtered_model.B[i+1];
					equation += (val >= 0 ? " + " : " - ") + to_string(fabs(val)) + "*X" + to_string(k+1);
				}
				
				ImGui::PushTextWrapPos(ImGui::GetCursorPos().x + 500);
				ImGui::TextColored(ImVec4(0.20f, 0.35f, 0.60f, 1.00f), "%s", equation.c_str());
				ImGui::PopTextWrapPos();
			}
		}
		ImGui::End();
		
		if (ImGui::Begin("Повна модель регресії за всіма факторами", nullptr))
		{
			reg_full_model = CalculateFullRegression(dataset, all_stats, corrmat, fg_full.alpha);
			
			if (reg_full_model.computed)
			{	
				ImGui::Text("R-квадрат (D): %.4f", reg_full_model.R2);

				if (reg_full_model.significance_computed)
				{
					ImGui::SeparatorText("Значення бета-коефіцієнтів");

					if (ImGui::BeginTable("Бета-значення", 5, ImGuiTableFlags_Borders | ImGuiTableFlags_RowBg | ImGuiTableFlags_SizingStretchProp)) 
					{
						ImGui::TableSetupColumn("Фактор");
						ImGui::TableSetupColumn("Beta");
						ImGui::TableSetupColumn("t-статистика");
						ImGui::TableSetupColumn("Критичне t");
						ImGui::TableSetupColumn("«Значущий?»");
						ImGui::TableHeadersRow();

						for (size_t i = 0; i < reg_full_model.active_factors; ++i)
						{
							size_t k = reg_full_model.active_indices[i];
							double tval = reg_full_model.t_stats_beta(i);
							bool significant = abs(tval) > reg_full_model.t_critical;

							ImGui::TableNextRow();
							ImGui::TableNextColumn(); ImGui::Text("X%zu (%s)", k+1, dataset.factor_names[k].c_str());
							ImGui::TableNextColumn(); ImGui::Text("%.4f", reg_full_model.beta(i));
							ImGui::TableNextColumn(); ImGui::TextColored(significant ? ImVec4(0.10f, 0.50f, 0.10f, 1.0f) : ImVec4(0.9f,0.2f,0.2f,1), "%.3f", tval);
							ImGui::TableNextColumn(); ImGui::Text("%.3f", reg_full_model.t_critical);
							ImGui::TableNextColumn(); ImGui::Text("%s", significant ? "Так" : "Ні");
						}
						ImGui::EndTable();
					}

					ImGui::Text("Ступені свободи: %.0f Альфа = %.3f Критична t = %.3f", double(dataset.n) - double(reg_full_model.active_factors) - 1.0, reg_full_model.alpha, reg_full_model.t_critical);
				}
				
				if (ImGui::BeginTable("CoeffTable", 3, ImGuiTableFlags_Borders | ImGuiTableFlags_SizingStretchProp))
				{
					ImGui::TableSetupColumn("Фактор");
					ImGui::TableSetupColumn("Beta");
					ImGui::TableSetupColumn("B");
					ImGui::TableHeadersRow();

					for (size_t i = 0; i < reg_full_model.active_factors; ++i)
					{
						size_t k = reg_full_model.active_indices[i];
						ImGui::TableNextRow();
						ImGui::TableNextColumn(); ImGui::Text("X%zu (%s)", k+1, dataset.factor_names[k].c_str());
						ImGui::TableNextColumn(); ImGui::Text("%.4f", reg_full_model.beta(i));
						ImGui::TableNextColumn(); ImGui::Text("%.4f", reg_full_model.B[i+1]);
					}
					ImGui::EndTable();
					
					ImGui::Text("Beta - Натуральні коефіцієнти");
					ImGui::Text("B - Стандартизовані коефіцієнти");
				}

				ImGui::SeparatorText("Адекватність моделі (F-тест)");
				ImGui::Text("F розрахункове: %.4f", reg_full_model.f_statistic);
				ImGui::Text("Критична F: %.4f", reg_full_model.f_critical);
				
				if (reg_full_model.model_adequate)
					ImGui::TextColored(ImVec4(0.10f, 0.50f, 0.10f, 1.0f), "СТАТУС: Модель адекватна");
				else
					ImGui::TextColored(ImVec4(0.70f, 0.10f, 0.10f, 1.0f), "СТАТУС: Модель неадекватна");
				
				ImGui::SeparatorText("Рівняння регресії");
				string equation = "Y = " + to_string(reg_full_model.B[0]);
				for(size_t i = 0; i < reg_full_model.active_factors; ++i)
				{
					size_t k = reg_full_model.active_indices[i];
					double val = reg_full_model.B[i+1];
					equation += (val >= 0 ? " + " : " - ") + to_string(fabs(val)) + "*X" + to_string(k+1);
				}
				
				ImGui::PushTextWrapPos(ImGui::GetCursorPos().x + 500);
				ImGui::TextColored(ImVec4(0.20f, 0.35f, 0.60f, 1.00f), "%s", equation.c_str());
				ImGui::PopTextWrapPos();
			}
		}
		ImGui::End();
        rlImGuiEnd();
        EndDrawing();
    }

    ImPlot::DestroyContext();
    rlImGuiShutdown();
    CloseWindow();
    return 0;
}
