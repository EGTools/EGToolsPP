// FxBigNumber.cpp — BIGNUMBER(operation, [decimals], value1, …)
//
// Excel의 15자리 한계를 넘는 사칙연산·통계. 계산은 core/BigDecimal.h(임의 자릿수
// 십진 정수)가 맡고, 여기서는 셀 값 ↔ 십진수 변환만 한다.
//   * 결과의 총 자릿수가 15 이하면 숫자, 초과하면 천 단위 구분 텍스트.
//   * 연산자(+ - * /)와 MOD·POWER는 빈 셀을 0으로 보고(Excel과 동일), 집계 함수
//     (SUM…)는 빈 셀을 건너뛴다(Excel 집계 함수와 동일).
//   * 숫자로 읽을 수 없는 텍스트·논리값·10^15 이상 숫자 셀은 조용히 빼지 않고
//     #VALUE!로 알린다. 단 COUNT는 숫자로 읽히는 값만 세고 나머지는(오류 포함)
//     무시한다(Excel COUNT와 같되 숫자 모양 텍스트도 센다).
//   * 인수는 총 245개(값 243개)까지 — 등록 한도(core/Registry.cpp).

#include "../core/Registry.h"
#include "../core/Ref3D.h"   // passedArgs
#include "../core/BigDecimal.h"

#include <xlOil/xlOil.h>
#include <xlOil/ExcelArray.h>
#include <optional>
#include <vector>

using namespace xloil;
namespace big = egtools::core::big;

namespace egtools::functions
{
    namespace
    {
        big::Parse parseCell(const ExcelObj& e, big::Dec& out)
        {
            switch (e.type())
            {
            case ExcelType::Num:
            case ExcelType::Int:     return big::parse(e.get<double>(), out);
            case ExcelType::Str:     return big::parse(e.toString(), out);
            case ExcelType::Nil:
            case ExcelType::Missing: return big::Parse::Blank;
            default:                 return big::Parse::Bad;
            }
        }

        // 값 하나를 목록에 더한다. 오류면 그 오류를 반환.
        std::optional<ExcelObj> collect(const ExcelObj& e, big::Op op, bool blankIsZero,
                                        std::vector<big::Dec>& out)
        {
            if (op == big::Op::Count)
            {
                big::Dec d;
                if (e.type() == ExcelType::Num || e.type() == ExcelType::Int
                    || parseCell(e, d) == big::Parse::Ok) out.emplace_back();
                return std::nullopt;
            }
            if (e.type() == ExcelType::Err) return ExcelObj(e);
            big::Dec d;
            switch (parseCell(e, d))
            {
            case big::Parse::Ok:    out.push_back(std::move(d)); break;
            case big::Parse::Blank: if (blankIsZero) out.emplace_back(); break;
            case big::Parse::Bad:   return ExcelObj(CellError::Value);
            }
            return std::nullopt;
        }
    }

    void registerBigNumber()
    {
        // 결과가 항상 스칼라인 순수 함수 → threadsafe.
        egtools::core::registerRawFn(L"BIGNUMBER",
            [](const FuncInfo& info, const ExcelObj** args) -> ExcelObj*
            {
                const size_t n = egtools::core::passedArgs(args, info.numArgs());
                if (n < 3) return returnValue(CellError::Value);

                if (args[0]->type() == ExcelType::Err) return returnValue(ExcelObj(*args[0]));
                if (args[0]->type() != ExcelType::Str) return returnValue(CellError::Value);
                const big::Op op = big::parseOp(args[0]->toString());
                if (op == big::Op::None) return returnValue(CellError::Value);

                std::optional<int> decimals;
                if (args[1]->type() == ExcelType::Err) return returnValue(ExcelObj(*args[1]));
                big::Dec dp;
                switch (parseCell(*args[1], dp))
                {
                case big::Parse::Bad:   return returnValue(CellError::Value);
                case big::Parse::Blank: break;   // 생략
                case big::Parse::Ok:
                {
                    const double v = std::trunc(args[1]->type() == ExcelType::Str
                        ? std::wcstod(big::toDigits(dp.v.mag).c_str(), nullptr)
                            * (dp.v.neg ? -1 : 1) / std::pow(10.0, dp.scale)
                        : args[1]->get<double>());
                    if (std::fabs(v) > big::kMaxChars) return returnValue(CellError::Num);
                    decimals = (int)v;
                }
                }

                const bool blankIsZero = big::isOperator(op) || big::isBinary(op);
                std::vector<big::Dec> xs;
                for (size_t i = 2; i < n; ++i)
                {
                    const ExcelObj& a = *args[i];
                    if (a.isType(ExcelType::Multi))
                    {
                        ExcelArray arr(a, /*trim*/ false);
                        const size_t cells = (size_t)arr.nRows() * arr.nCols();
                        for (size_t k = 0; k < cells; ++k)
                            if (auto err = collect(arr.at(k), op, blankIsZero, xs))
                                return returnValue(std::move(*err));
                    }
                    else if (auto err = collect(a, op, blankIsZero, xs))
                        return returnValue(std::move(*err));
                }

                const big::Result r = big::evaluate(op, decimals, xs);
                switch (r.status)
                {
                case big::Status::Value: return returnValue(CellError::Value);
                case big::Status::Num:   return returnValue(CellError::Num);
                case big::Status::Div0:  return returnValue(CellError::Div0);
                case big::Status::Ok:    break;
                }
                if (r.isNumber) return returnValue(ExcelObj(r.number));
                return returnValue(ExcelObj(std::wstring_view(r.text)));
            }, /*macro*/ false, /*threadsafe*/ true);
    }
}
