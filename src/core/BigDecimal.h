// BigDecimal.h — 임의 자릿수 십진 연산 코어 (BIGNUMBER 함수용, Excel/xlOil 비의존).
//
// 표현: 값 = ±mag × 10^-scale. mag는 10^9 진법 리틀엔디언 정수라 십진 문자열
// 변환이 선형이고 10의 거듭제곱 배율이 정확하다. 덧셈·뺄셈·곱셈은 오차가 없고
// 나눗셈·제곱근은 요청한 소수자릿수에서 단 한 번만 반올림한다(half away from zero,
// Excel ROUND와 동일).
//
// 검증: tools/bignum_selftest.cpp + tools/dev/bignum_check.py (Python 정수 연산과 대조).
#pragma once
#include <algorithm>
#include <cmath>
#include <cstdint>
#include <cwchar>
#include <optional>
#include <string>
#include <utility>
#include <vector>

namespace egtools::core::big
{
    constexpr uint32_t kBase = 1000000000u;   // 10^9
    constexpr int kBaseDigits = 9;

    // --- 부호 없는 정수 ------------------------------------------------------
    struct UInt
    {
        std::vector<uint32_t> d;   // 리틀엔디언, 최상위 0 없음(빈 벡터 = 0)

        UInt() = default;
        UInt(uint64_t v) { for (; v; v /= kBase) d.push_back((uint32_t)(v % kBase)); }

        bool zero() const { return d.empty(); }
        void trim() { while (!d.empty() && d.back() == 0) d.pop_back(); }

        size_t digits() const
        {
            if (d.empty()) return 1;
            size_t n = (d.size() - 1) * kBaseDigits;
            for (uint32_t t = d.back(); t; t /= 10) ++n;
            return n;
        }
    };

    inline int cmp(const UInt& a, const UInt& b)
    {
        if (a.d.size() != b.d.size()) return a.d.size() < b.d.size() ? -1 : 1;
        for (size_t i = a.d.size(); i-- > 0;)
            if (a.d[i] != b.d[i]) return a.d[i] < b.d[i] ? -1 : 1;
        return 0;
    }

    inline UInt add(const UInt& a, const UInt& b)
    {
        const UInt& x = a.d.size() >= b.d.size() ? a : b;
        const UInt& y = a.d.size() >= b.d.size() ? b : a;
        UInt r;
        r.d.reserve(x.d.size() + 1);
        uint32_t carry = 0;
        for (size_t i = 0; i < x.d.size(); ++i)
        {
            uint32_t t = x.d[i] + (i < y.d.size() ? y.d[i] : 0) + carry;   // < 2^31
            carry = t >= kBase;
            r.d.push_back(carry ? t - kBase : t);
        }
        if (carry) r.d.push_back(1);
        return r;
    }

    // a >= b 전제.
    inline UInt sub(const UInt& a, const UInt& b)
    {
        UInt r = a;
        uint32_t borrow = 0;
        for (size_t i = 0; i < r.d.size() && (borrow || i < b.d.size()); ++i)
        {
            const uint32_t s = (i < b.d.size() ? b.d[i] : 0) + borrow;
            borrow = r.d[i] < s;
            r.d[i] = borrow ? r.d[i] + kBase - s : r.d[i] - s;
        }
        r.trim();
        return r;
    }

    inline UInt mul(const UInt& a, const UInt& b)
    {
        UInt r;
        if (a.zero() || b.zero()) return r;
        r.d.assign(a.d.size() + b.d.size(), 0);
        for (size_t i = 0; i < a.d.size(); ++i)
        {
            uint64_t carry = 0;
            const uint64_t ai = a.d[i];
            if (!ai) continue;
            for (size_t j = 0; j < b.d.size(); ++j)
            {
                const uint64_t t = ai * b.d[j] + r.d[i + j] + carry;
                carry = t / kBase;
                r.d[i + j] = (uint32_t)(t - carry * kBase);
            }
            r.d[i + b.d.size()] = (uint32_t)carry;
        }
        r.trim();
        return r;
    }

    inline uint32_t divSmall(UInt& a, uint32_t v)   // a /= v, 나머지 반환
    {
        uint64_t rem = 0;
        for (size_t i = a.d.size(); i-- > 0;)
        {
            const uint64_t t = rem * kBase + a.d[i];
            a.d[i] = (uint32_t)(t / v);
            rem = t % v;
        }
        a.trim();
        return (uint32_t)rem;
    }

    // Knuth D (b != 0). q = a / b, r = a % b.
    inline void divmod(const UInt& a, const UInt& b, UInt& q, UInt& r)
    {
        if (cmp(a, b) < 0) { r = a; q = UInt(); return; }
        if (b.d.size() == 1)
        {
            UInt t = a;
            const uint32_t m = divSmall(t, b.d[0]);
            q = std::move(t); r = UInt(m);
            return;
        }
        const uint32_t norm = kBase / (b.d.back() + 1);
        UInt u = mul(a, UInt(norm));
        const UInt v = mul(b, UInt(norm));
        const size_t n = v.d.size(), m = a.d.size() - n;
        u.d.resize(a.d.size() + 1, 0);
        UInt out;
        out.d.assign(m + 1, 0);
        const uint64_t v1 = v.d[n - 1], v2 = v.d[n - 2];
        for (size_t j = m + 1; j-- > 0;)
        {
            const uint64_t top = (uint64_t)u.d[j + n] * kBase + u.d[j + n - 1];
            uint64_t qh = top / v1, rh = top % v1;
            while (qh >= kBase || qh * v2 > rh * kBase + u.d[j + n - 2])
            {
                --qh; rh += v1;
                if (rh >= kBase) break;
            }
            uint64_t carry = 0;
            uint32_t borrow = 0;
            for (size_t i = 0; i <= n; ++i)
            {
                const uint64_t p = (i < n ? qh * v.d[i] : 0) + carry;
                carry = p / kBase;
                const uint32_t s = (uint32_t)(p - carry * kBase) + borrow;
                uint32_t& x = u.d[i + j];
                borrow = x < s;
                x = borrow ? x + kBase - s : x - s;
            }
            if (borrow)   // qh가 1 컸다 — 되돌려 더한다
            {
                --qh;
                uint32_t c = 0;
                for (size_t i = 0; i <= n; ++i)
                {
                    const uint32_t t = u.d[i + j] + (i < n ? v.d[i] : 0) + c;
                    c = t >= kBase;
                    u.d[i + j] = c ? t - kBase : t;
                }
            }
            out.d[j] = (uint32_t)qh;
        }
        out.trim();
        u.trim();
        divSmall(u, norm);
        q = std::move(out); r = std::move(u);
    }

    inline UInt pow10(size_t e)
    {
        UInt r;
        r.d.assign(e / kBaseDigits + 1, 0);
        uint32_t t = 1;
        for (size_t i = 0; i < e % kBaseDigits; ++i) t *= 10;
        r.d.back() = t;
        return r;
    }

    inline UInt shift10(const UInt& a, size_t e) { return e ? mul(a, pow10(e)) : a; }

    // round(a / b), 0.5는 올림.
    inline UInt divRound(const UInt& a, const UInt& b)
    {
        UInt q, r;
        divmod(a, b, q, r);
        if (cmp(add(r, r), b) >= 0) q = add(q, UInt(1));
        return q;
    }

    // floor(sqrt(a)) — 참값 이상에서 출발하는 정수 뉴턴법.
    inline UInt isqrt(const UInt& a)
    {
        if (a.zero()) return a;
        size_t low = a.d.size() > 3 ? a.d.size() - 3 : 0;
        double t = 0;
        for (size_t i = a.d.size(); i-- > low;) t = t * kBase + a.d[i];
        t += 1;                                      // 버린 하위 자리 보상
        if (low % 2) { t *= kBase; --low; }
        UInt x((uint64_t)(std::sqrt(t) * (1 + 1e-12)) + 2);   // sqrt(t) < 10^18.1
        x.d.insert(x.d.begin(), low / 2, 0);
        for (;;)
        {
            UInt q, r;
            divmod(a, x, q, r);
            UInt y = add(x, q);
            divSmall(y, 2);
            if (cmp(y, x) >= 0) return x;
            x = std::move(y);
        }
    }

    inline std::wstring toDigits(const UInt& a)
    {
        if (a.zero()) return L"0";
        std::wstring s = std::to_wstring(a.d.back());
        s.reserve(a.d.size() * kBaseDigits);
        for (size_t i = a.d.size() - 1; i-- > 0;)
        {
            wchar_t buf[kBaseDigits];
            uint32_t t = a.d[i];
            for (int k = kBaseDigits; k-- > 0; t /= 10) buf[k] = (wchar_t)(L'0' + t % 10);
            s.append(buf, kBaseDigits);
        }
        return s;
    }

    inline UInt fromDigits(const std::wstring& s)   // 숫자만 있는 문자열
    {
        UInt r;
        for (size_t end = s.size(); end > 0;)
        {
            const size_t begin = end > kBaseDigits ? end - kBaseDigits : 0;
            uint32_t t = 0;
            for (size_t i = begin; i < end; ++i) t = t * 10 + (uint32_t)(s[i] - L'0');
            r.d.push_back(t);
            end = begin;
        }
        r.trim();
        return r;
    }

    // --- 부호 있는 정수 / 십진수 ----------------------------------------------
    struct Int
    {
        UInt mag;
        bool neg = false;
    };

    inline Int add(const Int& a, const Int& b)
    {
        if (a.neg == b.neg) return { add(a.mag, b.mag), a.neg };
        const int c = cmp(a.mag, b.mag);
        if (c == 0) return {};
        return c > 0 ? Int{ sub(a.mag, b.mag), a.neg } : Int{ sub(b.mag, a.mag), b.neg };
    }

    inline int cmp(const Int& a, const Int& b)
    {
        if (a.mag.zero() && b.mag.zero()) return 0;
        if (a.neg != b.neg) return a.neg ? -1 : 1;
        return a.neg ? cmp(b.mag, a.mag) : cmp(a.mag, b.mag);
    }

    struct Dec
    {
        Int v;
        int scale = 0;   // 소수 자릿수(>= 0)
    };

    // 셀 하나에 담을 수 있는 최대 글자 수 = 입력 한 값의 자릿수 상한.
    constexpr int kMaxChars = 32767;

    enum class Parse { Ok, Blank, Bad };

    // 텍스트 → 십진수. 천 단위 구분은 ','(3자리 묶음이 정확해야 함), 소수점은 '.',
    // 지수 표기 허용. 전각 문자(１，２３４．５)와 유니코드 빼기(−)도 받는다. 묶음이
    // 어긋난 "1,5" 같은 값은 소수점 오기일 수 있으므로 추측하지 않고 거부한다.
    inline Parse parse(const std::wstring& raw, Dec& out)
    {
        std::wstring s;
        s.reserve(raw.size());
        for (wchar_t c : raw)
        {
            if (c >= 0xFF01 && c <= 0xFF5E) c = (wchar_t)(c - 0xFEE0);
            if (c == 0x2212) c = L'-';
            if (c == 0x00A0 || c == 0x3000 || c == L'\t' || c == L'\r' || c == L'\n') c = L' ';
            s.push_back(c);
        }
        const size_t b = s.find_first_not_of(L' ');
        if (b == std::wstring::npos) return Parse::Blank;
        s = s.substr(b, s.find_last_not_of(L' ') - b + 1);

        auto isDigit = [](wchar_t c) { return c >= L'0' && c <= L'9'; };
        size_t i = 0;
        bool neg = false;
        if (s[i] == L'+' || s[i] == L'-') neg = s[i++] == L'-';

        std::wstring digits;
        digits.reserve(s.size());
        size_t group = 0;          // 현재 묶음의 자릿수
        bool grouped = false;
        for (; i < s.size(); ++i)
        {
            if (isDigit(s[i])) { digits.push_back(s[i]); ++group; }
            else if (s[i] == L',')
            {
                if (grouped ? group != 3 : (group < 1 || group > 3)) return Parse::Bad;
                grouped = true; group = 0;
            }
            else break;
        }
        if (grouped && group != 3) return Parse::Bad;

        long long scale = 0;
        if (i < s.size() && s[i] == L'.')
            for (++i; i < s.size() && isDigit(s[i]); ++i) { digits.push_back(s[i]); ++scale; }
        if (digits.empty()) return Parse::Bad;

        if (i < s.size() && (s[i] == L'E' || s[i] == L'e'))
        {
            bool eneg = false;
            if (++i < s.size() && (s[i] == L'+' || s[i] == L'-')) eneg = s[i++] == L'-';
            const size_t first = i;
            long long e = 0;
            for (; i < s.size() && isDigit(s[i]); ++i)
                e = (std::min)(e * 10 + (s[i] - L'0'), 1000000LL);
            if (i == first) return Parse::Bad;
            scale += eneg ? e : -e;
        }
        if (i != s.size()) return Parse::Bad;

        // 소수부의 끝 0은 값에 영향이 없으므로 걷어낸다.
        while (scale > 0 && digits.size() > 1 && digits.back() == L'0') { digits.pop_back(); --scale; }
        UInt mag = fromDigits(digits);
        if (mag.zero()) { out = Dec{}; return Parse::Ok; }
        if (scale > kMaxChars || (long long)mag.digits() - scale > kMaxChars) return Parse::Bad;
        if (scale < 0) { mag = shift10(mag, (size_t)-scale); scale = 0; }
        out.v = Int{ std::move(mag), neg };
        out.scale = (int)scale;
        return Parse::Ok;
    }

    // Excel 숫자 → 십진수. 화면에 보이는 유효 15자리를 그대로 취해 이진 오차(0.1 →
    // 0.1000000000000000055…)를 걷어낸다. 10^15 이상은 입력 시점에 이미 뒷자리가
    // 0으로 손상됐을 수 있어 거부한다 — 텍스트로 입력해야 한다.
    inline Parse parse(double v, Dec& out)
    {
        if (!std::isfinite(v) || std::fabs(v) >= 1e15) return Parse::Bad;
        wchar_t buf[40];
        swprintf(buf, 40, L"%.14e", v);
        return parse(std::wstring(buf), out);
    }

    // --- BIGNUMBER 평가 -------------------------------------------------------
    enum class Op { None, Add, Sub, Mul, Div, Sum, Average, Max, Min, StdevS, StdevP, VarS, VarP,
                    Product, Count, Median, Mod, Power };

    inline Op parseOp(const std::wstring& raw)
    {
        std::wstring s;
        for (wchar_t c : raw)
        {
            if (c >= 0xFF01 && c <= 0xFF5E) c = (wchar_t)(c - 0xFEE0);
            if (c == L' ') continue;
            if (c >= L'a' && c <= L'z') c = (wchar_t)(c - 32);
            s.push_back(c == L'_' ? L'.' : c);
        }
        static const std::pair<const wchar_t*, Op> table[] = {
            { L"+", Op::Add }, { L"-", Op::Sub }, { L"*", Op::Mul }, { L"/", Op::Div },
            { L"SUM", Op::Sum },
            { L"AVERAGE", Op::Average }, { L"AVG", Op::Average }, { L"AVR", Op::Average },
            { L"MAX", Op::Max }, { L"MIN", Op::Min },
            { L"STDEV.S", Op::StdevS }, { L"STDEV", Op::StdevS },
            { L"STDEV.P", Op::StdevP }, { L"STDEVP", Op::StdevP },
            { L"VAR.S", Op::VarS }, { L"VAR", Op::VarS },
            { L"VAR.P", Op::VarP }, { L"VARP", Op::VarP },
            { L"PRODUCT", Op::Product }, { L"COUNT", Op::Count }, { L"MEDIAN", Op::Median },
            { L"MOD", Op::Mod }, { L"POWER", Op::Power },
        };
        for (const auto& e : table) if (s == e.first) return e.second;
        return Op::None;
    }

    inline bool isOperator(Op op) { return op >= Op::Add && op <= Op::Div; }
    // 값의 위치에 의미가 있는 두 인수 함수.
    inline bool isBinary(Op op) { return op == Op::Mod || op == Op::Power; }

    enum class Status { Ok, Value, Num, Div0 };

    struct Result
    {
        Status status = Status::Ok;
        bool isNumber = true;    // true: number, false: text(천 단위 구분 포함)
        double number = 0;
        std::wstring text;
    };

    // 곱셈 중간값의 자릿수 상한(비정상적으로 긴 계산으로 Excel이 멈추는 것 방지).
    constexpr size_t kMaxWorkDigits = 200000;

    // v를 소수 dp자리(음수면 정수부 쪽)로 반올림.
    inline Dec roundTo(const Dec& x, int dp)
    {
        if (dp >= x.scale) return x;
        UInt q = divRound(x.v.mag, pow10((size_t)(x.scale - dp)));
        if (dp < 0) { q = shift10(q, (size_t)-dp); dp = 0; }
        return Dec{ Int{ std::move(q), x.v.neg }, dp };
    }

    // 십진수 → 결과. 총 자릿수(정수부+소수부, 앞쪽 0 제외)가 15 이하면 숫자,
    // 초과하면 천 단위 구분 텍스트. 셀 글자 수를 넘으면 #NUM!.
    inline Result format(const Dec& x)
    {
        Result r;
        if (x.v.mag.zero()) return r;
        std::wstring s = toDigits(x.v.mag);
        size_t scale = (size_t)x.scale;
        while (scale > 0 && s.back() == L'0') { s.pop_back(); --scale; }

        if (s.size() <= 15)
        {
            const std::wstring e = (x.v.neg ? L"-" : L"") + s + L"e-" + std::to_wstring(scale);
            r.number = std::wcstod(e.c_str(), nullptr);
            // 배정도 정규 범위 밖(1E-307 미만)은 숫자로 담을 수 없어 텍스트로 넘긴다.
            if (std::fabs(r.number) >= 1e-307) return r;
        }
        r.isNumber = false;
        if (s.size() <= scale) s.insert(0, scale + 1 - s.size(), L'0');
        const size_t whole = s.size() - scale;
        std::wstring& t = r.text;
        t.reserve(s.size() + whole / 3 + 2);
        if (x.v.neg) t.push_back(L'-');
        for (size_t i = 0; i < whole; ++i)
        {
            if (i && (whole - i) % 3 == 0) t.push_back(L',');
            t.push_back(s[i]);
        }
        if (scale) { t.push_back(L'.'); t.append(s, whole, std::wstring::npos); }
        if (t.size() > (size_t)kMaxChars) { r.status = Status::Num; r.text.clear(); }
        return r;
    }

    inline Result fail(Status s) { Result r; r.status = s; return r; }

    // decimals 생략(nullopt): 오차 없는 연산은 정확한 값 그대로, 나눗셈·평균·분산·
    // 표준편차·음수 지수 거듭제곱은 0자리.
    inline Result evaluate(Op op, std::optional<int> decimals, const std::vector<Dec>& xs)
    {
        if (op == Op::None) return fail(Status::Value);
        if (decimals && (*decimals > kMaxChars || *decimals < -kMaxChars)) return fail(Status::Num);
        const int dp = decimals.value_or(0);
        auto exact = [&](const Dec& v) { return format(decimals ? roundTo(v, dp) : v); };
        // 결과 k는 10^-dp 단위의 정수.
        auto units = [&](UInt k, bool neg)
        {
            if (dp < 0) return format(Dec{ Int{ shift10(k, (size_t)-dp), neg }, 0 });
            return format(Dec{ Int{ std::move(k), neg }, dp });
        };

        const size_t n = xs.size();
        if (op == Op::Count) return exact(Dec{ Int{ UInt(n) }, 0 });
        if (isBinary(op) && n != 2) return fail(Status::Value);
        if (n == 0)
        {
            if (op == Op::Product) return Result{};            // 네이티브와 같이 0
            if (op == Op::Median) return fail(Status::Num);    // 네이티브와 같이 #NUM!
            if (isOperator(op)) return fail(Status::Value);
            if (op == Op::Sum || op == Op::Max || op == Op::Min) return Result{};   // 네이티브와 같이 0
            return fail(Status::Div0);
        }

        if (op == Op::Power)
        {
            const Dec& x = xs[0];
            const Dec& p = xs[1];
            if (p.scale > 0) return fail(Status::Num);         // 정수 지수만
            if (x.v.mag.zero())
            {
                if (p.v.mag.zero()) return fail(Status::Num);  // 0^0, 네이티브와 동일
                return p.v.neg ? fail(Status::Div0) : Result{};
            }
            const bool odd = !p.v.mag.zero() && p.v.mag.d[0] % 2;
            const bool neg = x.v.neg && odd;
            const bool one = x.scale == 0 && cmp(x.v.mag, UInt(1)) == 0;
            if (!one && p.v.mag.d.size() > 1) return fail(Status::Num);
            uint64_t e = one || p.v.mag.zero() ? 0 : p.v.mag.d[0];
            if (e * (std::max)(x.v.mag.digits(), (size_t)x.scale) > kMaxWorkDigits)
                return fail(Status::Num);
            const int scale = (int)(e * x.scale);
            UInt r(1), b = x.v.mag;
            while (e)
            {
                if (e & 1) r = mul(r, b);
                if (e >>= 1) b = mul(b, b);
            }
            if (!p.v.neg) return exact(Dec{ Int{ std::move(r), neg }, scale });
            // 1 / (r/10^scale), 10^-dp 단위: 10^(scale+dp) / r
            const long long s = (long long)scale + dp;
            return units(divRound(s > 0 ? pow10((size_t)s) : UInt(1),
                                  s < 0 ? shift10(r, (size_t)-s) : r), neg);
        }

        if (op == Op::Mul || op == Op::Product || op == Op::Div)
        {
            const size_t from = op == Op::Div ? 1 : 0;
            bool neg = false, zero = false;
            size_t total = 0;
            for (size_t i = from; i < n; ++i)
            {
                zero = zero || xs[i].v.mag.zero();
                total += xs[i].v.mag.digits();
            }
            if (zero) return op == Op::Div ? fail(Status::Div0) : Result{};
            if (total > kMaxWorkDigits + n) return fail(Status::Num);
            UInt p(1);
            long long scale = 0;
            for (size_t i = from; i < n; ++i)
            {
                p = mul(p, xs[i].v.mag);
                scale += xs[i].scale;
                neg = neg != xs[i].v.neg;
            }
            if (op != Op::Div)
            {
                if (scale > (long long)kMaxWorkDigits) return fail(Status::Num);
                return exact(Dec{ Int{ std::move(p), neg }, (int)scale });
            }
            // a/10^sa ÷ p/10^scale, 10^-dp 단위: a·10^(scale-sa+dp) / p
            const Dec& a = xs[0];
            if (a.v.mag.zero()) return Result{};
            const long long e = scale - a.scale + dp;
            if (e > (long long)kMaxWorkDigits * 2 || e < -(long long)kMaxWorkDigits * 2)
                return fail(Status::Num);
            const UInt num = e > 0 ? shift10(a.v.mag, (size_t)e) : a.v.mag;
            const UInt den = e < 0 ? shift10(p, (size_t)-e) : p;
            return units(divRound(num, den), neg != a.v.neg);
        }

        // 나머지는 공통 소수자리로 맞춘 정수로 계산한다.
        int scale = 0;
        for (const auto& x : xs) scale = (std::max)(scale, x.scale);
        auto aligned = [&](const Dec& x)
        {
            return Int{ shift10(x.v.mag, (size_t)(scale - x.scale)), x.v.neg };
        };

        if (op == Op::Mod)   // 결과 부호는 제수를 따른다(네이티브 MOD와 동일)
        {
            const Int a = aligned(xs[0]), b = aligned(xs[1]);
            if (b.mag.zero()) return fail(Status::Div0);
            UInt q, r;
            divmod(a.mag, b.mag, q, r);
            if (!r.zero() && a.neg != b.neg) r = sub(b.mag, r);
            return exact(Dec{ Int{ std::move(r), b.neg }, scale });
        }

        if (op == Op::Median)
        {
            std::vector<Int> v;
            v.reserve(n);
            for (const auto& x : xs) v.push_back(aligned(x));
            std::sort(v.begin(), v.end(), [](const Int& a, const Int& b) { return cmp(a, b) < 0; });
            if (n % 2) return exact(Dec{ std::move(v[n / 2]), scale });
            Int mid = add(v[n / 2 - 1], v[n / 2]);             // 합 / 2 = 합 × 5 / 10
            mid.mag = mul(mid.mag, UInt(5));
            return exact(Dec{ std::move(mid), scale + 1 });
        }

        if (op == Op::Max || op == Op::Min)
        {
            Int best = aligned(xs[0]);
            size_t at = 0;
            for (size_t i = 1; i < n; ++i)
            {
                Int v = aligned(xs[i]);
                const int c = cmp(v, best);
                if (op == Op::Max ? c > 0 : c < 0) { best = std::move(v); at = i; }
            }
            return exact(xs[at]);
        }

        Int sum = aligned(xs[0]);
        UInt squares;
        const bool spread = op == Op::VarS || op == Op::VarP || op == Op::StdevS || op == Op::StdevP;
        if (spread) squares = mul(sum.mag, sum.mag);
        for (size_t i = 1; i < n; ++i)
        {
            Int v = aligned(xs[i]);
            if (op == Op::Sub) v.neg = !v.neg;
            if (spread) squares = add(squares, mul(v.mag, v.mag));
            sum = add(sum, v);
        }
        if (!spread && op != Op::Average) return exact(Dec{ std::move(sum), scale });

        if (op == Op::Average)
        {
            const long long e = (long long)dp - scale;
            const UInt num = e > 0 ? shift10(sum.mag, (size_t)e) : sum.mag;
            UInt den(n);
            if (e < 0) den = shift10(den, (size_t)-e);
            return units(divRound(num, den), sum.neg);
        }

        // 분산 = (nΣx² − (Σx)²) / (n·(n−1) 또는 n²) / 10^(2·scale)
        const bool sample = op == Op::VarS || op == Op::StdevS;
        if (sample && n < 2) return fail(Status::Div0);
        UInt num = sub(mul(squares, UInt(n)), mul(sum.mag, sum.mag));
        UInt den = mul(UInt(n), UInt(sample ? n - 1 : n));
        if (num.zero()) return Result{};
        const bool root = op == Op::StdevS || op == Op::StdevP;
        const long long e = (root ? 2LL * dp : dp) - 2LL * scale;
        if (e > 0) num = shift10(num, (size_t)e);
        if (e < 0) den = shift10(den, (size_t)-e);
        if (!root) return units(divRound(num, den), false);
        // round(√q) = floor((floor(2√q) + 1) / 2) — 중간 반올림 없이 정확하다.
        UInt q, r;
        divmod(mul(num, UInt(4)), den, q, r);
        UInt k = add(isqrt(q), UInt(1));
        divSmall(k, 2);
        return units(std::move(k), false);
    }
}
