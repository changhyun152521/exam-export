"use client";

import { useState, useCallback } from "react";
import {
  subjects,
  getMajorUnits,
  getMinorUnits,
  getDetailUnits,
  getDetailTypes,
} from "@/data/curriculum";
import * as XLSX from "xlsx";

type ProblemRow = {
  subject: string;
  majorUnit: string;
  minorUnit: string;
  detailUnit: string;
  detailType: string;
};

type ExamInfo = {
  schoolName: string;
  year: string;
  grade: string;
  semester: string;
  examType: string;
  problemCount: number;
};

const emptyRow: ProblemRow = {
  subject: "",
  majorUnit: "",
  minorUnit: "",
  detailUnit: "",
  detailType: "",
};

export default function Home() {
  const [step, setStep] = useState<"form" | "problems">("form");
  const [examInfo, setExamInfo] = useState<ExamInfo>({
    schoolName: "",
    year: "",
    grade: "",
    semester: "",
    examType: "",
    problemCount: 10,
  });
  const [problems, setProblems] = useState<ProblemRow[]>([]);
  const [selectedRows, setSelectedRows] = useState<Set<number>>(new Set());
  const [filter, setFilter] = useState<ProblemRow>({ ...emptyRow });

  const handleCreateExam = useCallback(() => {
    const count = Math.max(1, Math.min(500, examInfo.problemCount));
    setExamInfo((prev) => ({ ...prev, problemCount: count }));
    setProblems(Array.from({ length: count }, () => ({ ...emptyRow })));
    setStep("problems");
  }, [examInfo.problemCount]);

  const updateFilter = useCallback((field: keyof ProblemRow, value: string) => {
    setFilter((prev) => {
      const next = { ...prev, [field]: value };
      if (field === "subject") {
        next.majorUnit = "";
        next.minorUnit = "";
        next.detailUnit = "";
        next.detailType = "";
      } else if (field === "majorUnit") {
        next.minorUnit = "";
        next.detailUnit = "";
        next.detailType = "";
      } else if (field === "minorUnit") {
        next.detailUnit = "";
        next.detailType = "";
      } else if (field === "detailUnit") {
        next.detailType = "";
      }
      return next;
    });
  }, []);

  const applyToRow = useCallback(
    (index: number) => {
      setProblems((prev) => {
        const next = [...prev];
        next[index] = { ...filter };
        return next;
      });
    },
    [filter]
  );

  const applyToSelected = useCallback(() => {
    if (selectedRows.size === 0) return;
    setProblems((prev) =>
      prev.map((row, i) =>
        selectedRows.has(i) ? { ...filter } : row
      )
    );
  }, [filter, selectedRows]);

  const applyToAll = useCallback(() => {
    setProblems((prev) => prev.map(() => ({ ...filter })));
  }, [filter]);

  const toggleRow = useCallback((index: number) => {
    setSelectedRows((prev) => {
      const next = new Set(prev);
      if (next.has(index)) next.delete(index);
      else next.add(index);
      return next;
    });
  }, []);

  const toggleAllRows = useCallback(() => {
    if (selectedRows.size === problems.length) {
      setSelectedRows(new Set());
    } else {
      setSelectedRows(new Set(problems.map((_, i) => i)));
    }
  }, [problems.length, selectedRows.size]);

  const updateProblem = useCallback((index: number, field: keyof ProblemRow, value: string) => {
    setProblems((prev) => {
      const next = [...prev];
      const row = { ...next[index], [field]: value };
      if (field === "subject") {
        row.majorUnit = "";
        row.minorUnit = "";
        row.detailUnit = "";
        row.detailType = "";
      } else if (field === "majorUnit") {
        row.minorUnit = "";
        row.detailUnit = "";
        row.detailType = "";
      } else if (field === "minorUnit") {
        row.detailUnit = "";
        row.detailType = "";
      } else if (field === "detailUnit") {
        row.detailType = "";
      }
      next[index] = row;
      return next;
    });
  }, []);

  const handleExportExcel = useCallback(() => {
    const filename = `${examInfo.schoolName} ${examInfo.year}년 ${examInfo.grade}학년 ${examInfo.semester} ${examInfo.examType}.xlsx`;

    const rows: (string | number)[][] = [
      ["문제번호", "과목", "대단원", "소단원", "세부단원", "세부유형"],
      ...problems.map((p, i) => [
        i + 1,
        p.subject,
        p.majorUnit,
        p.minorUnit,
        p.detailUnit,
        p.detailType,
      ]),
    ];

    const ws = XLSX.utils.aoa_to_sheet(rows);
    const colWidths = [{ wch: 10 }, { wch: 14 }, { wch: 22 }, { wch: 28 }, { wch: 32 }, { wch: 42 }];
    ws["!cols"] = colWidths;
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "문제유형");

    XLSX.writeFile(wb, filename);
  }, [examInfo, problems]);

  if (step === "form") {
    return (
      <div className="min-h-screen bg-slate-50 py-10 px-4">
        <div className="mx-auto max-w-lg rounded-xl bg-white p-8 shadow-sm">
          <h1 className="mb-6 text-xl font-bold text-slate-800">
            시험 정보 입력
          </h1>
          <p className="mb-6 text-sm text-slate-500">
            아래 정보를 입력한 뒤 &quot;시험 만들기&quot;를 누르면 문제별로 과목·단원·유형을 지정할 수 있습니다.
          </p>
          <div className="space-y-4">
            <label className="block">
              <span className="mb-1 block text-sm font-medium text-slate-700">학교명</span>
              <input
                type="text"
                value={examInfo.schoolName}
                onChange={(e) =>
                  setExamInfo((p) => ({ ...p, schoolName: e.target.value }))
                }
                placeholder="예: 대전고등학교"
                className="w-full rounded-lg border border-slate-300 px-3 py-2 text-slate-800"
              />
            </label>
            <div className="grid grid-cols-2 gap-4">
              <label className="block">
                <span className="mb-1 block text-sm font-medium text-slate-700">년도</span>
                <input
                  type="text"
                  value={examInfo.year}
                  onChange={(e) =>
                    setExamInfo((p) => ({ ...p, year: e.target.value }))
                  }
                  placeholder="예: 2025"
                  className="w-full rounded-lg border border-slate-300 px-3 py-2 text-slate-800"
                />
              </label>
              <label className="block">
                <span className="mb-1 block text-sm font-medium text-slate-700">학년</span>
                <input
                  type="text"
                  value={examInfo.grade}
                  onChange={(e) =>
                    setExamInfo((p) => ({ ...p, grade: e.target.value }))
                  }
                  placeholder="예: 1"
                  className="w-full rounded-lg border border-slate-300 px-3 py-2 text-slate-800"
                />
              </label>
            </div>
            <label className="block">
              <span className="mb-1 block text-sm font-medium text-slate-700">학기</span>
              <input
                type="text"
                value={examInfo.semester}
                onChange={(e) =>
                  setExamInfo((p) => ({ ...p, semester: e.target.value }))
                }
                placeholder="예: 1학기"
                className="w-full rounded-lg border border-slate-300 px-3 py-2 text-slate-800"
              />
            </label>
            <label className="block">
              <span className="mb-1 block text-sm font-medium text-slate-700">유형</span>
              <input
                type="text"
                value={examInfo.examType}
                onChange={(e) =>
                  setExamInfo((p) => ({ ...p, examType: e.target.value }))
                }
                placeholder="예: 중간고사"
                className="w-full rounded-lg border border-slate-300 px-3 py-2 text-slate-800"
              />
            </label>
            <label className="block">
              <span className="mb-1 block text-sm font-medium text-slate-700">문제 수</span>
              <input
                type="number"
                min={1}
                max={500}
                value={examInfo.problemCount || ""}
                onChange={(e) =>
                  setExamInfo((p) => ({
                    ...p,
                    problemCount: parseInt(e.target.value, 10) || 0,
                  }))
                }
                className="w-full rounded-lg border border-slate-300 px-3 py-2 text-slate-800"
              />
            </label>
          </div>
          <div className="mt-8 flex gap-3">
            <button
              type="button"
              onClick={handleCreateExam}
              className="rounded-lg bg-indigo-600 px-5 py-2.5 font-medium text-white hover:bg-indigo-700"
            >
              시험 만들기
            </button>
          </div>
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-slate-50 py-6 px-4">
      <div className="mx-auto max-w-6xl">
        <div className="mb-6 flex flex-wrap items-center justify-between gap-4">
          <div>
            <h1 className="text-xl font-bold text-slate-800">
              문제별 유형 지정
            </h1>
            <p className="mt-1 text-sm text-slate-500">
              {examInfo.schoolName} {examInfo.year}년 {examInfo.grade}학년 {examInfo.semester}{" "}
              {examInfo.examType} · {problems.length}문항
            </p>
          </div>
          <div className="flex gap-2">
            <button
              type="button"
              onClick={() => setStep("form")}
              className="rounded-lg border border-slate-300 bg-white px-4 py-2 text-sm font-medium text-slate-700 hover:bg-slate-50"
            >
              시험 정보 수정
            </button>
            <button
              type="button"
              onClick={handleExportExcel}
              className="rounded-lg bg-emerald-600 px-4 py-2 text-sm font-medium text-white hover:bg-emerald-700"
            >
              엑셀 추출
            </button>
          </div>
        </div>

        {/* 상단 필터: 적용할 유형 선택 */}
        <div className="mb-6 rounded-xl border border-indigo-200 bg-indigo-50/50 p-5">
          <h2 className="mb-4 text-sm font-semibold text-indigo-900">
            문항에 적용할 유형 (아래에서 문항 선택 후 적용)
          </h2>
          <div className="flex flex-wrap items-end gap-3">
            <label className="min-w-[100px]">
              <span className="mb-1 block text-xs font-medium text-slate-600">과목</span>
              <select
                value={filter.subject}
                onChange={(e) => updateFilter("subject", e.target.value)}
                className="w-full rounded border border-slate-300 bg-white px-2 py-1.5 text-sm text-slate-800"
              >
                <option value="">선택</option>
                {subjects.map((s) => (
                  <option key={s} value={s}>{s}</option>
                ))}
              </select>
            </label>
            <label className="min-w-[120px]">
              <span className="mb-1 block text-xs font-medium text-slate-600">대단원</span>
              <select
                value={filter.majorUnit}
                onChange={(e) => updateFilter("majorUnit", e.target.value)}
                className="w-full rounded border border-slate-300 bg-white px-2 py-1.5 text-sm text-slate-800"
              >
                <option value="">선택</option>
                {getMajorUnits(filter.subject).map((m) => (
                  <option key={m} value={m}>{m}</option>
                ))}
              </select>
            </label>
            <label className="min-w-[160px]">
              <span className="mb-1 block text-xs font-medium text-slate-600">소단원</span>
              <select
                value={filter.minorUnit}
                onChange={(e) => updateFilter("minorUnit", e.target.value)}
                className="w-full rounded border border-slate-300 bg-white px-2 py-1.5 text-sm text-slate-800"
              >
                <option value="">선택</option>
                {getMinorUnits(filter.subject, filter.majorUnit).map((m) => (
                  <option key={m} value={m}>{m}</option>
                ))}
              </select>
            </label>
            <label className="min-w-[180px]">
              <span className="mb-1 block text-xs font-medium text-slate-600">세부단원</span>
              <select
                value={filter.detailUnit}
                onChange={(e) => updateFilter("detailUnit", e.target.value)}
                className="w-full rounded border border-slate-300 bg-white px-2 py-1.5 text-sm text-slate-800"
              >
                <option value="">선택</option>
                {getDetailUnits(filter.subject, filter.majorUnit, filter.minorUnit).map((d) => (
                  <option key={d} value={d}>{d}</option>
                ))}
              </select>
            </label>
            <label className="min-w-[220px]">
              <span className="mb-1 block text-xs font-medium text-slate-600">세부유형</span>
              <select
                value={filter.detailType}
                onChange={(e) => updateFilter("detailType", e.target.value)}
                className="w-full rounded border border-slate-300 bg-white px-2 py-1.5 text-sm text-slate-800"
              >
                <option value="">선택</option>
                {getDetailTypes(
                  filter.subject,
                  filter.majorUnit,
                  filter.minorUnit,
                  filter.detailUnit
                ).map((t) => (
                  <option key={t} value={t}>{t}</option>
                ))}
              </select>
            </label>
            <div className="flex gap-2">
              <button
                type="button"
                onClick={applyToSelected}
                disabled={selectedRows.size === 0}
                className="rounded-lg bg-indigo-600 px-4 py-2 text-sm font-medium text-white hover:bg-indigo-700 disabled:opacity-50"
              >
                선택 문항에 적용 ({selectedRows.size})
              </button>
              <button
                type="button"
                onClick={applyToAll}
                className="rounded-lg border border-indigo-600 px-4 py-2 text-sm font-medium text-indigo-600 hover:bg-indigo-100"
              >
                전체 적용
              </button>
            </div>
          </div>
        </div>

        <div className="overflow-x-auto rounded-xl border border-slate-200 bg-white shadow-sm">
          <table className="w-full min-w-[800px] text-left text-sm">
            <thead>
              <tr className="border-b border-slate-200 bg-slate-50">
                <th className="w-12 px-2 py-3">
                  <input
                    type="checkbox"
                    checked={selectedRows.size === problems.length && problems.length > 0}
                    onChange={toggleAllRows}
                    className="h-4 w-4 rounded border-slate-300"
                  />
                </th>
                <th className="px-4 py-3 font-semibold text-slate-700">문제번호</th>
                <th className="px-4 py-3 font-semibold text-slate-700">과목</th>
                <th className="px-4 py-3 font-semibold text-slate-700">대단원</th>
                <th className="px-4 py-3 font-semibold text-slate-700">소단원</th>
                <th className="px-4 py-3 font-semibold text-slate-700">세부단원</th>
                <th className="px-4 py-3 font-semibold text-slate-700">세부유형</th>
                <th className="w-16 px-2 py-3 font-semibold text-slate-700">적용</th>
              </tr>
            </thead>
            <tbody>
              {problems.map((row, index) => (
                <tr
                  key={index}
                  className="border-b border-slate-100 hover:bg-slate-50/50"
                >
                  <td className="px-2 py-2">
                    <input
                      type="checkbox"
                      checked={selectedRows.has(index)}
                      onChange={() => toggleRow(index)}
                      className="h-4 w-4 rounded border-slate-300"
                    />
                  </td>
                  <td className="px-4 py-2 font-medium text-slate-600">
                    {index + 1}
                  </td>
                  <td className="max-w-[120px] truncate px-4 py-2 text-slate-700" title={row.subject}>
                    {row.subject || "—"}
                  </td>
                  <td className="max-w-[140px] truncate px-4 py-2 text-slate-700" title={row.majorUnit}>
                    {row.majorUnit || "—"}
                  </td>
                  <td className="max-w-[160px] truncate px-4 py-2 text-slate-700" title={row.minorUnit}>
                    {row.minorUnit || "—"}
                  </td>
                  <td className="max-w-[180px] truncate px-4 py-2 text-slate-700" title={row.detailUnit}>
                    {row.detailUnit || "—"}
                  </td>
                  <td className="max-w-[220px] truncate px-4 py-2 text-slate-700" title={row.detailType}>
                    {row.detailType || "—"}
                  </td>
                  <td className="px-2 py-2">
                    <button
                      type="button"
                      onClick={() => applyToRow(index)}
                      className="rounded bg-slate-200 px-2 py-1 text-xs font-medium text-slate-700 hover:bg-slate-300"
                    >
                      적용
                    </button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}
