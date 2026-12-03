package excelutils

import (
	"os"
	"path/filepath"
	"testing"

	"github.com/xuri/excelize/v2"
)

func TestSaveAirportCodes(t *testing.T) {
	dir := t.TempDir()
	t.Setenv("SF_ASSETS_DIR", dir)

	f := excelize.NewFile()
	rows := [][]any{{214, "A02", "Charlotte", "NC"}, {nil, "A0N", "San Antonio", "TX"}, {nil, "ZZ9", "Miami", "FL"}}
	for i, r := range rows {
		cellName, _ := excelize.CoordinatesToCellName(1, i+1)
		if err := f.SetSheetRow("Sheet1", cellName, &r); err != nil {
			t.Fatal(err)
		}
	}
	f.NewSheet("airport_codes_to_update")
	if err := f.SaveAs(filepath.Join(dir, airportCodesFile)); err != nil {
		t.Fatal(err)
	}
	if err := os.Chmod(filepath.Join(dir, airportCodesFile), 0o640); err != nil {
		t.Fatal(err)
	}

	added, updated, err := SaveAirportCodes([]AirportCode{
		{Code: " DJT ", City: "West Palm Beach", State: "FL"},
		{Code: "A0N", City: "San Antonio", State: "TX"},
		{Code: "Y02", City: "Boston", State: "MA"},
	})
	if err != nil || added != 2 || updated != 1 {
		t.Fatalf("SaveAirportCodes = %d added, %d updated, %v", added, updated, err)
	}

	m, err := LoadAirportMap()
	if err != nil {
		t.Fatal(err)
	}
	if m["DJT"] != (CityState{City: "West Palm Beach", State: "FL"}) || m["Y02"].City != "Boston" || m["ZZ9"].City != "Miami" {
		t.Fatalf("map = %v", m)
	}
	got, _ := excelize.OpenFile(filepath.Join(dir, airportCodesFile))
	defer got.Close()
	if v, _ := got.GetCellValue("Sheet1", "B4"); v != "DJT" {
		t.Fatalf("B4 = %q, want the first new code below the last one", v)
	}
	if v, _ := got.GetCellValue("Sheet1", "A1"); v != "214" {
		t.Fatalf("A1 = %q, other columns should be kept", v)
	}
	if got.GetSheetName(1) != "airport_codes_to_update" {
		t.Fatal("second sheet lost")
	}
	if info, _ := os.Stat(filepath.Join(dir, airportCodesFile)); info.Mode().Perm() != 0o640 {
		t.Fatalf("workbook mode = %v, want the original 0640", info.Mode().Perm())
	}
	backups, _ := os.ReadDir(filepath.Join(dir, "backups"))
	if len(backups) != 1 {
		t.Fatalf("%d backups, want 1", len(backups))
	}

	if _, _, err := SaveAirportCodes([]AirportCode{{Code: "X", City: "", State: "OK"}}); err == nil {
		t.Fatal("a code without a city should be refused")
	}
}
