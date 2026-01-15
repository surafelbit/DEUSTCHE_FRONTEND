
"use client";

import { useState, useEffect, useMemo } from "react";
import * as XLSX from "xlsx";
import { jsPDF } from "jspdf";
import autoTable from "jspdf-autotable";

// shadcn/ui components
import {
  Card,
  CardContent,
  CardHeader,
  CardTitle,
  CardDescription,
} from "@/components/ui/card";
import { Input } from "@/components/ui/input";
import { Button } from "@/components/ui/button";
import { Checkbox } from "@/components/ui/checkbox";
import { Label } from "@/components/ui/label";
import {
  Table,
  TableBody,
  TableCell,
  TableHead,
  TableHeader,
  TableRow,
} from "@/components/ui/table";
import {
  Select,
  SelectContent,
  SelectItem,
  SelectTrigger,
  SelectValue,
} from "@/components/ui/select";
import {
  Loader2,
  Download,
  Search,
  ChevronDown,
  ChevronUp,
  RefreshCw,
  AlertCircle,
} from "lucide-react";

// Your API setup — keep as they are
import apiClient from "@/components/api/apiClient";
import endPoints from "@/components/api/endPoints";

// ─── Types ────────────────────────────────────────────────────────────────
interface NameEntity {
  id: number;
  name: string;
}

interface Student {
  id: number | string;
  firstNameENG: string;
  firstNameAMH?: string;
  fatherNameENG?: string;
  fatherNameAMH?: string;
  grandfatherNameENG?: string;
  grandfatherNameAMH?: string;
  motherNameENG?: string;
  motherNameAMH?: string;
  motherFatherNameENG?: string;
  motherFatherNameAMH?: string;
  gender?: "MALE" | "FEMALE" | string;
  age?: number;
  phoneNumber?: string;
  dateOfBirthEC?: string;
  dateOfBirthGC?: string;
  placeOfBirthWoreda?: NameEntity;
  placeOfBirthZone?: NameEntity;
  placeOfBirthRegion?: NameEntity;
  currentAddressWoreda?: NameEntity;
  currentAddressZone?: NameEntity;
  currentAddressRegion?: NameEntity;
  email?: string;
  maritalStatus?: string;
  impairment?: NameEntity;
  schoolBackground?: NameEntity;
  studentPhoto?: string;
  contactPersonFirstNameENG?: string;
  contactPersonFirstNameAMH?: string;
  contactPersonLastNameENG?: string;
  contactPersonLastNameAMH?: string;
  contactPersonPhoneNumber?: string;
  contactPersonRelation?: string;
  dateEnrolledEC?: string;
  dateEnrolledGC?: string;
  academicYear?: string;
  batchClassYearSemester?: NameEntity | string;
  studentRecentStatus?: string;
  departmentEnrolled?: NameEntity | string;
  programModality?: NameEntity | string;
  documentStatus?: string;
  remark?: string;
  isTransfer?: boolean;
  exitExamUserID?: string | null;
  exitExamScore?: number | null;
  isStudentPassExitExam?: boolean;
  [key: string]: any;
}

// ─── Component ────────────────────────────────────────────────────────────
export default function CustomizableStudentTable() {
  const [fields, setFields] = useState<string[]>([]);
  const [students, setStudents] = useState<Student[]>([]);
  const [visibleColumns, setVisibleColumns] = useState<string[]>([]);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);

  const [searchTerm, setSearchTerm] = useState("");
  const [showColumnsPanel, setShowColumnsPanel] = useState(false);

  // Filters — using "all" instead of "" to avoid SelectItem validation error
  const [genderFilter, setGenderFilter] = useState<string>("all");
  const [statusFilter, setStatusFilter] = useState<string>("all");

  // Fetch metadata + data
  useEffect(() => {
    let mounted = true;

    const load = async () => {
      setLoading(true);
      setError(null);

      try {
        // 1. Get available fields
        const fieldsRes = await apiClient.get<string[]>(endPoints.fields);
        const allFields = fieldsRes.data ?? [];
        setFields(allFields);

        // Sensible default columns
        const defaults = [
          "id",
          "firstNameENG",
          "fatherNameENG",
          "gender",
          "phoneNumber",
          "age",
          "studentRecentStatus",
          "departmentEnrolled",
          "batchClassYearSemester",
          "documentStatus",
        ].filter((f) => allFields.includes(f));

        setVisibleColumns(
          defaults.length > 0 ? defaults : allFields.slice(0, 8)
        );

        // 2. Get actual student records — keep using endPoints.students
        const studentsRes = await apiClient.get<Student[]>(endPoints.students);
        if (mounted) {
          setStudents(studentsRes.data ?? []);
        }
      } catch (err: any) {
        const msg =
          err.response?.data?.error || err.message || "Failed to load data";
        if (mounted) setError(msg);
        console.error(err);
      } finally {
        if (mounted) setLoading(false);
      }
    };

    load();

    return () => {
      mounted = false;
    };
  }, []);

  // Filtered students (memoized)
  const filteredStudents = useMemo(() => {
    return students.filter((student) => {
      // Search across visible columns
      if (searchTerm.trim()) {
        const term = searchTerm.toLowerCase();
        const hit = visibleColumns.some((col) => {
          const v = student[col];
          if (!v) return false;
          const str = typeof v === "object" && "name" in v ? v.name : String(v);
          return str.toLowerCase().includes(term);
        });
        if (!hit) return false;
      }

      // Gender filter — skip when "all"
      if (genderFilter !== "all" && student.gender !== genderFilter) {
        return false;
      }

      // Status filter — skip when "all"
      if (
        statusFilter !== "all" &&
        student.studentRecentStatus !== statusFilter
      ) {
        return false;
      }

      return true;
    });
  }, [students, searchTerm, genderFilter, statusFilter, visibleColumns]);

  // Helpers
  const toggleColumn = (field: string) => {
    setVisibleColumns((prev) =>
      prev.includes(field) ? prev.filter((f) => f !== field) : [...prev, field]
    );
  };

  const getDisplayValue = (student: Student, field: string): string => {
    const value = student[field];
    if (value == null) return "—";
    if (typeof value === "object" && value?.name) return value.name;
    if (typeof value === "boolean") return value ? "Yes" : "No";
    return String(value);
  };

  const exportExcel = () => {
    const exportData = filteredStudents.map((s) =>
      Object.fromEntries(
        visibleColumns.map((col) => [col, getDisplayValue(s, col)])
      )
    );

    const ws = XLSX.utils.json_to_sheet(exportData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Students");
    XLSX.writeFile(wb, "students_export.xlsx");
  };

  const exportPDF = () => {
    const doc = new jsPDF();
    autoTable(doc, {
      head: [visibleColumns],
      body: filteredStudents.map((s) =>
        visibleColumns.map((col) => getDisplayValue(s, col))
      ),
      styles: { fontSize: 9, cellPadding: 3, overflow: "linebreak" },
      headStyles: { fillColor: [30, 64, 175] },
      margin: { top: 12, left: 10, right: 10 },
    });
    doc.save("students_export.pdf");
  };

  if (loading) {
    return (
      <div className="flex min-h-[60vh] flex-col items-center justify-center gap-4">
        <Loader2 className="h-10 w-10 animate-spin text-primary" />
        <p className="text-lg text-muted-foreground">
          Loading student records...
        </p>
      </div>
    );
  }

  if (error) {
    return (
      <Card className="border-destructive">
        <CardHeader>
          <CardTitle className="flex items-center gap-2 text-destructive">
            <AlertCircle /> Error
          </CardTitle>
        </CardHeader>
        <CardContent className="space-y-4">
          <p>{error}</p>
          <Button variant="outline" onClick={() => window.location.reload()}>
            <RefreshCw className="mr-2 h-4 w-4" /> Retry
          </Button>
        </CardContent>
      </Card>
    );
  }

  return (
    <div className="container mx-auto space-y-6 py-6">
      <Card>
        <CardHeader className="pb-4">
          <div className="flex flex-col gap-4 sm:flex-row sm:items-center sm:justify-between">
            <div>
              <CardTitle className="text-2xl font-bold">
                Student Records
              </CardTitle>
              <CardDescription className="mt-1.5">
                {filteredStudents.length} record
                {filteredStudents.length !== 1 ? "s" : ""} found
              </CardDescription>
            </div>

            <div className="flex flex-wrap gap-2">
              <Button
                variant="outline"
                size="sm"
                onClick={() => setShowColumnsPanel(!showColumnsPanel)}
              >
                {showColumnsPanel ? (
                  <ChevronUp className="mr-2 h-4 w-4" />
                ) : (
                  <ChevronDown className="mr-2 h-4 w-4" />
                )}
                Columns
              </Button>
              <Button variant="outline" size="sm" onClick={exportExcel}>
                <Download className="mr-2 h-4 w-4" /> Excel
              </Button>
              <Button variant="outline" size="sm" onClick={exportPDF}>
                <Download className="mr-2 h-4 w-4" /> PDF
              </Button>
            </div>
          </div>
        </CardHeader>

        <CardContent className="space-y-6">
          {/* Column selection panel */}
          {showColumnsPanel && (
            <div className="rounded-lg border bg-card/50 p-5">
              <Label className="mb-3 block text-base font-medium">
                Visible Columns
              </Label>
              <div className="grid grid-cols-2 gap-x-6 gap-y-2 sm:grid-cols-3 md:grid-cols-4 lg:grid-cols-5">
                {fields.map((field) => (
                  <div key={field} className="flex items-center gap-2">
                    <Checkbox
                      id={`col-${field}`}
                      checked={visibleColumns.includes(field)}
                      onCheckedChange={() => toggleColumn(field)}
                    />
                    <Label
                      htmlFor={`col-${field}`}
                      className="cursor-pointer text-sm font-normal capitalize leading-none"
                    >
                      {field.replace(/([A-Z])/g, " $1")}
                    </Label>
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* Filters & Search */}
          <div className="grid gap-4 sm:grid-cols-2 lg:grid-cols-4">
            <div className="relative">
              <Search className="absolute left-3 top-1/2 h-4 w-4 -translate-y-1/2 text-muted-foreground" />
              <Input
                placeholder="Search students..."
                value={searchTerm}
                onChange={(e) => setSearchTerm(e.target.value)}
                className="pl-9"
              />
            </div>

            <div>
              <Label className="mb-1.5 text-sm">Gender</Label>
              <Select value={genderFilter} onValueChange={setGenderFilter}>
                <SelectTrigger>
                  <SelectValue placeholder="All Genders" />
                </SelectTrigger>
                <SelectContent>
                  <SelectItem value="all">All Genders</SelectItem>
                  <SelectItem value="MALE">Male</SelectItem>
                  <SelectItem value="FEMALE">Female</SelectItem>
                </SelectContent>
              </Select>
            </div>

            <div>
              <Label className="mb-1.5 text-sm">Status</Label>
              <Select value={statusFilter} onValueChange={setStatusFilter}>
                <SelectTrigger>
                  <SelectValue placeholder="All Statuses" />
                </SelectTrigger>
                <SelectContent>
                  <SelectItem value="all">All Statuses</SelectItem>
                  <SelectItem value="ACTIVE">Active</SelectItem>
                  <SelectItem value="GRADUATED">Graduated</SelectItem>
                  <SelectItem value="DROPPED">Dropped</SelectItem>
                  {/* Add more statuses according to your actual data */}
                </SelectContent>
              </Select>
            </div>
          </div>

          {/* Table */}
          <div className="overflow-x-auto rounded-md border">
            <Table>
              <TableHeader>
                <TableRow className="bg-muted/60">
                  {visibleColumns.map((col) => (
                    <TableHead
                      key={col}
                      className="whitespace-nowrap capitalize"
                    >
                      {col.replace(/([A-Z])/g, " $1")}
                    </TableHead>
                  ))}
                </TableRow>
              </TableHeader>
              <TableBody>
                {filteredStudents.length === 0 ? (
                  <TableRow>
                    <TableCell
                      colSpan={visibleColumns.length}
                      className="h-40 text-center text-muted-foreground"
                    >
                      No matching records found
                    </TableCell>
                  </TableRow>
                ) : (
                  filteredStudents.map((student) => (
                    <TableRow key={student.id ?? Math.random()}>
                      {visibleColumns.map((col) => (
                        <TableCell key={col} className="py-3">
                          {getDisplayValue(student, col)}
                        </TableCell>
                      ))}
                    </TableRow>
                  ))
                )}
              </TableBody>
            </Table>
          </div>
        </CardContent>
      </Card>
    </div>
  );
}
