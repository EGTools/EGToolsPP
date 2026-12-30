// bignum_selftest.cpp — BigDecimal.h 콘솔 시험기(Excel 불필요). Never shipped.
// 입력 파일 한 줄: op|decimals(빈칸=생략)|value|value|…
// 출력 한 줄: N|숫자(%.17g), T|텍스트, E|VALUE/NUM/DIV0. 대조는 tools/dev/bignum_check.py.
#include "core/BigDecimal.h"

#include <cstdio>
#include <fstream>
#include <iostream>
#include <string>

using namespace egtools::core::big;

int main(int argc, char** argv)
{
    if (argc < 2) return 2;
    std::ifstream in(argv[1]);
    std::string line;
    while (std::getline(in, line))
    {
        std::vector<std::wstring> f(1);
        for (char c : line) if (c == '|') f.emplace_back(); else f.back().push_back((wchar_t)c);
        std::vector<Dec> xs;
        bool bad = f.size() < 2;
        for (size_t i = 2; i < f.size() && !bad; ++i)
        {
            Dec d;
            const Parse p = parse(f[i], d);
            if (p == Parse::Bad) bad = true;
            if (p == Parse::Ok) xs.push_back(std::move(d));
        }
        std::optional<int> dp;
        if (!bad && !f[1].empty()) dp = std::stoi(f[1]);
        const Result r = bad ? fail(Status::Value) : evaluate(parseOp(f[0]), dp, xs);
        if (r.status == Status::Value) puts("E|VALUE");
        else if (r.status == Status::Num) puts("E|NUM");
        else if (r.status == Status::Div0) puts("E|DIV0");
        else if (r.isNumber) printf("N|%.17g\n", r.number);
        else printf("T|%ls\n", r.text.c_str());
    }
    return 0;
}
