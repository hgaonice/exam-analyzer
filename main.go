package main

import (
	"fmt"
	"log"
	"net/http"
	"os"
	"path/filepath"
	"sort"
	"strconv"
	"strings"

	"github.com/gin-gonic/gin"
	"github.com/xuri/excelize/v2"
)

// StudentRecord 学生单次考试记录
type StudentRecord struct {
	Name         string             `json:"name"`
	TotalScore   float64            `json:"totalScore"`
	SchoolRank   int                `json:"schoolRank"`
	ClassRank    int                `json:"classRank"`
	ExamName     string             `json:"examName"`
	SubjectScores map[string]float64 `json:"subjectScores,omitempty"` // 科目 -> 分数
}

// RankFluctuation 排名波动数据
type RankFluctuation struct {
	StudentName string   `json:"studentName"`
	Exams       []string `json:"exams"`
	SchoolRanks []int    `json:"schoolRanks"`
	ClassRanks  []int    `json:"classRanks"`
}

// SubjectStat 某科在某次考试中的统计
type SubjectStat struct {
	Avg float64 `json:"avg"`
	Max float64 `json:"max"`
	Min float64 `json:"min"`
}

// ExamStat 单次考试的统计
type ExamStat struct {
	ExamName     string                `json:"examName"`
	StudentCount int                   `json:"studentCount"`
	TotalScoreAvg float64              `json:"totalScoreAvg"`
	SubjectStats  map[string]SubjectStat `json:"subjectStats"`
}

// SubjectFluctuation 某学生某科成绩波动
type SubjectFluctuation struct {
	StudentName string    `json:"studentName"`
	SubjectName string    `json:"subjectName"`
	Exams       []string  `json:"exams"`
	Scores      []float64 `json:"scores"`
}

// ChartData ECharts 图表数据
type ChartData struct {
	Students          []RankFluctuation    `json:"students"`
	Summary           string               `json:"summary"`
	Exams             []string             `json:"exams"`
	Subjects          []string             `json:"subjects"`
	ExamStats         []ExamStat           `json:"examStats"`
	SubjectFluctuations []SubjectFluctuation `json:"subjectFluctuations"` // 每个学生每科一条
}

func main() {
	r := gin.Default()

	// 静态文件服务
	r.Static("/static", "./static")
	r.LoadHTMLGlob("templates/*")

	// 首页
	r.GET("/", func(c *gin.Context) {
		c.HTML(http.StatusOK, "index.html", nil)
	})

	// 上传 Excel 文件
	r.POST("/api/upload", handleUpload)

	// 启动服务器
	port := os.Getenv("PORT")
	if port == "" {
		port = "8080"
	}
	fmt.Printf("服务器运行在 http://localhost:%s\n", port)
	log.Fatal(r.Run(":" + port))
}

func handleUpload(c *gin.Context) {
	file, err := c.FormFile("file")
	if err != nil {
		c.JSON(http.StatusBadRequest, gin.H{"error": "未找到上传文件"})
		return
	}

	// 保存上传的文件
	filename := filepath.Join(os.TempDir(), file.Filename)
	if err := c.SaveUploadedFile(file, filename); err != nil {
		c.JSON(http.StatusInternalServerError, gin.H{"error": "保存文件失败: " + err.Error()})
		return
	}
	defer os.Remove(filename)

	// 解析 Excel
	records, err := parseExcel(filename)
	if err != nil {
		c.JSON(http.StatusBadRequest, gin.H{"error": "解析 Excel 失败: " + err.Error()})
		return
	}

	chartData := analyzeRankFluctuation(records)

	c.JSON(http.StatusOK, chartData)
}

func parseExcel(filename string) ([]StudentRecord, error) {
	f, err := excelize.OpenFile(filename)
	if err != nil {
		return nil, err
	}
	defer f.Close()

	var allRecords []StudentRecord
	sheetList := f.GetSheetList()

	// 如果只有一个工作表，使用文件名作为考试名称
	// 如果有多个工作表，使用工作表名称作为考试名称
	baseExamName := strings.TrimSuffix(filepath.Base(filename), filepath.Ext(filename))

	for _, sheetName := range sheetList {
		// 确定考试名称：多个工作表时使用工作表名，单个工作表时使用文件名
		examName := sheetName
		if len(sheetList) == 1 {
			examName = baseExamName
		}

		// 读取工作表的所有行
		rows, err := f.GetRows(sheetName)
		if err != nil {
			continue // 跳过无法读取的工作表
		}

		if len(rows) < 2 {
			continue // 跳过空工作表
		}

		// 表头：第一行可能是标题（如「819期末检测分数排名」），第二行才是列名
		headerRow := rows[0]
		dataStart := 1
		if len(rows) > 1 && findColumnIndex(rows[0], []string{"姓名", "Name", "名字"}) == -1 {
			headerRow = rows[1]
			dataStart = 2
		}
		nameCol := findColumnIndex(headerRow, []string{"姓名", "Name", "名字"})
		totalScoreCol := findColumnIndex(headerRow, []string{"总分", "Total Score", "总分"})
		schoolRankCol := findColumnIndex(headerRow, []string{"校排名", "School Rank", "学校排名"})
		classRankCol := findColumnIndex(headerRow, []string{"班排名", "Class Rank", "班级排名"})

		if nameCol == -1 {
			continue
		}

		subjectCols := findSubjectColumns(headerRow)

		for i := dataStart; i < len(rows); i++ {
			row := rows[i]
			if len(row) <= nameCol || strings.TrimSpace(row[nameCol]) == "" {
				continue
			}

			record := StudentRecord{
				Name:          strings.TrimSpace(row[nameCol]),
				ExamName:      examName,
				SubjectScores: make(map[string]float64),
			}

			if totalScoreCol >= 0 && totalScoreCol < len(row) {
				if score, err := strconv.ParseFloat(strings.TrimSpace(row[totalScoreCol]), 64); err == nil {
					record.TotalScore = score
				}
			}
			if schoolRankCol >= 0 && schoolRankCol < len(row) {
				if rank, err := strconv.Atoi(strings.TrimSpace(row[schoolRankCol])); err == nil {
					record.SchoolRank = rank
				}
			}
			if classRankCol >= 0 && classRankCol < len(row) {
				if rank, err := strconv.Atoi(strings.TrimSpace(row[classRankCol])); err == nil {
					record.ClassRank = rank
				}
			}
			for subName, colIdx := range subjectCols {
				if colIdx < len(row) && strings.TrimSpace(row[colIdx]) != "" {
					if score, err := strconv.ParseFloat(strings.TrimSpace(row[colIdx]), 64); err == nil {
						record.SubjectScores[subName] = score
					}
				}
			}
			allRecords = append(allRecords, record)
		}
	}

	if len(allRecords) == 0 {
		return nil, fmt.Errorf("未能从 Excel 文件中读取到任何有效数据")
	}

	return allRecords, nil
}

func findColumnIndex(headerRow []string, keywords []string) int {
	for i, cell := range headerRow {
		cellTrim := strings.TrimSpace(cell)
		for _, keyword := range keywords {
			if strings.Contains(cellTrim, keyword) || strings.Contains(strings.ToLower(cellTrim), strings.ToLower(keyword)) {
				return i
			}
		}
	}
	return -1
}

// 常见科目名（用于识别表头中的科目列）
var subjectKeywords = []string{"语文", "数学", "英语", "物理", "化学", "历史", "道法", "地理", "生物", "政治"}

func findSubjectColumns(headerRow []string) map[string]int {
	out := make(map[string]int)
	for i, cell := range headerRow {
		cellTrim := strings.TrimSpace(cell)
		if cellTrim == "" {
			continue
		}
		for _, kw := range subjectKeywords {
			if cellTrim == kw || strings.Contains(cellTrim, kw) {
				out[cellTrim] = i
				break
			}
		}
	}
	return out
}

func analyzeRankFluctuation(records []StudentRecord) ChartData {
	studentMap := make(map[string][]StudentRecord)
	for _, record := range records {
		studentMap[record.Name] = append(studentMap[record.Name], record)
	}

	examSet := make(map[string]bool)
	subjectSet := make(map[string]bool)
	for _, record := range records {
		examSet[record.ExamName] = true
		for sub := range record.SubjectScores {
			subjectSet[sub] = true
		}
	}
	examList := make([]string, 0, len(examSet))
	for name := range examSet {
		examList = append(examList, name)
	}
	sort.Strings(examList)
	subjectList := make([]string, 0, len(subjectSet))
	for name := range subjectSet {
		subjectList = append(subjectList, name)
	}
	sort.Strings(subjectList)

	// 按考试统计
	examStats := buildExamStats(records, examList, subjectList)

	// 排名波动
	var fluctuations []RankFluctuation
	for name, studentRecords := range studentMap {
		sort.Slice(studentRecords, func(i, j int) bool {
			return studentRecords[i].ExamName < studentRecords[j].ExamName
		})
		fluctuation := RankFluctuation{
			StudentName: name,
			Exams:       examList,
			SchoolRanks: make([]int, len(examList)),
			ClassRanks:  make([]int, len(examList)),
		}
		examIndexMap := make(map[string]int)
		for i, examName := range examList {
			examIndexMap[examName] = i
		}
		for _, record := range studentRecords {
			if idx, ok := examIndexMap[record.ExamName]; ok {
				if record.SchoolRank > 0 {
					fluctuation.SchoolRanks[idx] = record.SchoolRank
				}
				if record.ClassRank > 0 {
					fluctuation.ClassRanks[idx] = record.ClassRank
				}
			}
		}
		lastSchoolRank, lastClassRank := 0, 0
		for i := range fluctuation.SchoolRanks {
			if fluctuation.SchoolRanks[i] == 0 && lastSchoolRank > 0 {
				fluctuation.SchoolRanks[i] = lastSchoolRank
			} else if fluctuation.SchoolRanks[i] > 0 {
				lastSchoolRank = fluctuation.SchoolRanks[i]
			}
			if fluctuation.ClassRanks[i] == 0 && lastClassRank > 0 {
				fluctuation.ClassRanks[i] = lastClassRank
			} else if fluctuation.ClassRanks[i] > 0 {
				lastClassRank = fluctuation.ClassRanks[i]
			}
		}
		fluctuations = append(fluctuations, fluctuation)
	}
	sort.Slice(fluctuations, func(i, j int) bool {
		return fluctuations[i].StudentName < fluctuations[j].StudentName
	})

	// 每个学生每科的成绩波动（用于前端「某学生某科」折线图）
	subjectFluctuations := buildSubjectFluctuations(studentMap, examList, subjectList)

	return ChartData{
		Students:             fluctuations,
		Summary:               generateSummary(fluctuations),
		Exams:                 examList,
		Subjects:              subjectList,
		ExamStats:             examStats,
		SubjectFluctuations:   subjectFluctuations,
	}
}

func buildExamStats(records []StudentRecord, examList, subjectList []string) []ExamStat {
	// 按考试分组
	byExam := make(map[string][]StudentRecord)
	for _, r := range records {
		byExam[r.ExamName] = append(byExam[r.ExamName], r)
	}
	var stats []ExamStat
	for _, examName := range examList {
		list := byExam[examName]
		es := ExamStat{
			ExamName:      examName,
			StudentCount:  len(list),
			SubjectStats:  make(map[string]SubjectStat),
		}
		var totalSum float64
		for _, r := range list {
			totalSum += r.TotalScore
		}
		if len(list) > 0 {
			es.TotalScoreAvg = totalSum / float64(len(list))
		}
		for _, subName := range subjectList {
			var vals []float64
			for _, r := range list {
				if v, ok := r.SubjectScores[subName]; ok && v > 0 {
					vals = append(vals, v)
				}
			}
			if len(vals) == 0 {
				continue
			}
			var sum float64
			minV, maxV := vals[0], vals[0]
			for _, v := range vals {
				sum += v
				if v < minV {
					minV = v
				}
				if v > maxV {
					maxV = v
				}
			}
			es.SubjectStats[subName] = SubjectStat{
				Avg: sum / float64(len(vals)),
				Min: minV,
				Max: maxV,
			}
		}
		stats = append(stats, es)
	}
	return stats
}

func buildSubjectFluctuations(studentMap map[string][]StudentRecord, examList, subjectList []string) []SubjectFluctuation {
	var out []SubjectFluctuation
	examIdx := make(map[string]int)
	for i, e := range examList {
		examIdx[e] = i
	}
	for name, list := range studentMap {
		for _, subName := range subjectList {
			scores := make([]float64, len(examList))
			for _, r := range list {
				if idx, ok := examIdx[r.ExamName]; ok {
					if v, ok2 := r.SubjectScores[subName]; ok2 {
						scores[idx] = v
					}
				}
			}
			// 只保留至少有一次成绩的
			hasScore := false
			for _, v := range scores {
				if v > 0 {
					hasScore = true
					break
				}
			}
			if hasScore {
				out = append(out, SubjectFluctuation{
					StudentName: name,
					SubjectName: subName,
					Exams:       examList,
					Scores:      scores,
				})
			}
		}
	}
	return out
}

func generateSummary(fluctuations []RankFluctuation) string {
	if len(fluctuations) == 0 {
		return "暂无数据"
	}

	var improvements []string
	var declines []string

	for _, f := range fluctuations {
		if len(f.SchoolRanks) < 2 {
			continue
		}
		firstRank := f.SchoolRanks[0]
		lastRank := f.SchoolRanks[len(f.SchoolRanks)-1]

		if firstRank > 0 && lastRank > 0 {
			if lastRank < firstRank {
				improvements = append(improvements, fmt.Sprintf("%s（校排名从 %d 提升到 %d）", f.StudentName, firstRank, lastRank))
			} else if lastRank > firstRank {
				declines = append(declines, fmt.Sprintf("%s（校排名从 %d 下降到 %d）", f.StudentName, firstRank, lastRank))
			}
		}
	}

	var parts []string
	if len(improvements) > 0 {
		parts = append(parts, fmt.Sprintf("排名提升的学生：%s", strings.Join(improvements, "；")))
	}
	if len(declines) > 0 {
		parts = append(parts, fmt.Sprintf("排名下降的学生：%s", strings.Join(declines, "；")))
	}
	if len(parts) == 0 {
		parts = append(parts, "排名变化不明显")
	}

	return strings.Join(parts, "。")
}
