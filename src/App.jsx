// src/App.js (Cleaned-Up Root)
import React, { useState, useEffect, useMemo, useCallback } from "react";
import {
  Container,
  Box,
  Typography,
  Divider,
  Grid,
  TextField,
  Stack,
  Button,
  Snackbar,
  Alert,
  Tabs,
  Tab,
  Dialog,
  DialogTitle,
  DialogContent,
  DialogActions,
} from "@mui/material";
import { Download, Print, Search, Delete } from "@mui/icons-material";
import { saveAs } from "file-saver";
import * as XLSX from "xlsx";

// --- IMPORT COMPONENTS AND UTILS ---
import ScheduleTable from "./components/ScheduleTable";
import EntryDialog from "./components/EntryDialog";
import { usePersistentState } from "./utils/hooks";
import { SAMPLE_DATA, STORAGE_KEY, UID } from "./utils/data";

export default function App() {
  const [data, setData] = usePersistentState(STORAGE_KEY, SAMPLE_DATA);
  const [filter, setFilter] = useState("");
  const [openDialog, setOpenDialog] = useState(false);
  const [editing, setEditing] = useState(null);
  const [openConfirm, setOpenConfirm] = useState(false);
  const [toDelete, setToDelete] = useState(null);
  const [snack, setSnack] = useState(null);
  const [tabValue, setTabValue] = useState(0);

  const [timeTracking, setTimeTracking] = usePersistentState(
    "timeTrackingState",
    {}
  );
  const [_, setTick] = useState(0);

  // Time Tracking Interval
  useEffect(() => {
    const interval = setInterval(() => {
      if (Object.values(timeTracking).some((t) => t.running)) {
        setTick((p) => p + 1);
      }
    }, 1000);
    return () => clearInterval(interval);
  }, [timeTracking]);

  // Data Filtering and Sorting
  const filteredData = useMemo(() => {
    const matchesFilter = (item, q) => {
      if (!q) return true;
      const s = q.toLowerCase();
      return [
        item.name,
        item.machine,
        item.task,
        item.crop,
        item.farm,
        item.field,
        item.notes,
        item.startTime,
      ]
        .filter(Boolean)
        .some((v) => String(v).toLowerCase().includes(s));
    };

    const groups = {
      "day-shift": data
        .filter((d) => d.section === "day-shift")
        .sort((a, b) => (parseInt(a.no) || 0) - (parseInt(b.no) || 0)),
      irrigation: data
        .filter((d) => d.section === "irrigation")
        .sort((a, b) => (parseInt(a.no) || 0) - (parseInt(b.no) || 0)),
      "night-shift": data
        .filter((d) => d.section === "night-shift")
        .sort((a, b) => (parseInt(a.no) || 0) - (parseInt(b.no) || 0)),
    };

    return {
      "day-shift": groups["day-shift"].filter((d) => matchesFilter(d, filter)),
      irrigation: groups["irrigation"].filter((d) => matchesFilter(d, filter)),
      "night-shift": groups["night-shift"].filter((d) =>
        matchesFilter(d, filter)
      ),
    };
  }, [data, filter, _]);

  const nextNo = useCallback(
    (section) => {
      const list = data
        .filter((d) => d.section === section)
        .map((d) => parseInt(d.no) || 0);
      return list.length ? Math.max(...list) + 1 : 1;
    },
    [data]
  );

  // --- CRUD FUNCTIONS ---

  const openAdd = (section) => {
    setEditing({
      section,
      id: null,
      no: nextNo(section),
      name: "",
      machine: "",
      task: "",
      crop: "",
      farm: "Nericon",
      field: "",
      notes: "",
      startTime: "",
    });
    setOpenDialog(true);
  };

  const openEdit = (item) => {
    setEditing({ ...item });
    setOpenDialog(true);
  };

  const handleSave = () => {
    if (!editing || !editing.name) {
      setSnack({ severity: "error", message: "Name is required" });
      return;
    }
    const cleanNo = parseInt(editing.no) || nextNo(editing.section);
    const itemToSave = { ...editing, no: cleanNo };

    if (editing.id) {
      setData((prev) =>
        prev.map((p) => (p.id === editing.id ? itemToSave : p))
      );
      setSnack({ severity: "success", message: "Updated entry" });
    } else {
      setData((prev) => [...prev, { ...itemToSave, id: UID() }]);
      setSnack({ severity: "success", message: "Added entry" });
    }
    setOpenDialog(false);
    setEditing(null);
  };

  const handleCloseDialog = () => {
    setOpenDialog(false);
    setEditing(null);
  };

  const confirmDelete = (item) => {
    setToDelete(item);
    setOpenConfirm(true);
  };

  const doDelete = () => {
    if (!toDelete) return;
    setData((prev) => prev.filter((p) => p.id !== toDelete.id));
    setOpenConfirm(false);
    setSnack({ severity: "info", message: "Deleted entry" });
  };

  // --- TIME TRACKING FUNCTION ---

  const toggleTime = (id) => {
    setTimeTracking((prev) => {
      const now = Date.now();
      const entry = prev[id] || { running: false, accumulatedMs: 0 };
      if (!entry.running) {
        return { ...prev, [id]: { ...entry, running: true, startAt: now } };
      } else {
        const delta = now - (entry.startAt || now);
        return {
          ...prev,
          [id]: {
            running: false,
            accumulatedMs: (entry.accumulatedMs || 0) + delta,
          },
        };
      }
    });
  };

  // --- EXPORT FUNCTION ---

  const exportExcel = () => {
    const wb = XLSX.utils.book_new();
    const columns = [
      "No",
      "Name",
      "Machine",
      "Task",
      "Crop",
      "Farm",
      "Field",
      "Notes",
      "Start Time",
    ];

    const makeSheet = (arr, sheetName) => {
      const rows = arr.map((r) => ({
        No: r.no,
        Name: r.name,
        Machine: r.machine,
        Task: r.task,
        Crop: r.crop,
        Farm: r.farm,
        Field: r.field,
        Notes: r.notes,
        "Start Time": r.startTime,
      }));
      const ws = XLSX.utils.json_to_sheet(rows, { header: columns });
      XLSX.utils.book_append_sheet(wb, ws, sheetName);
    };

    makeSheet(
      data.filter((d) => d.section === "day-shift"),
      "Day Shift"
    );
    makeSheet(
      data.filter((d) => d.section === "irrigation"),
      "Irrigation"
    );
    makeSheet(
      data.filter((d) => d.section === "night-shift"),
      "Night Shift"
    );

    const wbout = XLSX.write(wb, { bookType: "xlsx", type: "array" });
    saveAs(
      new Blob([wbout], { type: "application/octet-stream" }),
      "farm-schedule.xlsx"
    );
  };

  return (
    <Container maxWidth="xl" sx={{ py: 3 }}>
      <Box
        className="no-print"
        display="flex"
        alignItems="center"
        justifyContent="space-between"
        mb={3}
        sx={{ flexWrap: "wrap", gap: 2 }}
      >
        <Typography variant="h4" component="h1" color="primary">
          🚜 Farm Work Schedule Manager
        </Typography>
        <Stack direction="row" spacing={1} sx={{ flexWrap: "wrap", gap: 1 }}>
          <TextField
            size="small"
            placeholder="Search all fields..."
            value={filter}
            onChange={(e) => setFilter(e.target.value)}
            InputProps={{ startAdornment: <Search sx={{ mr: 1 }} /> }}
          />
          <Button
            variant="contained"
            startIcon={<Download />}
            onClick={exportExcel}
          >
            Export Excel
          </Button>
          <Button
            variant="outlined"
            startIcon={<Print />}
            onClick={() => window.print()}
          >
            Print View
          </Button>
        </Stack>
      </Box>
      <Divider sx={{ mb: 3 }} className="no-print" />

      {/* Main Content Area */}
      <Grid container spacing={3}>
        <Grid item xs={12}>
          <Box
            sx={{ borderBottom: 1, borderColor: "divider" }}
            className="no-print"
          >
            <Tabs
              value={tabValue}
              onChange={(e, newValue) => setTabValue(newValue)}
              aria-label="schedule tabs"
            >
              <Tab label="Day Shift" />
              <Tab label="Irrigation" />
              <Tab label="Night Shift" />
            </Tabs>
          </Box>

          <Box sx={{ mt: 2 }}>
            {/* RENDER TABLE COMPONENT BASED ON TAB */}
            {tabValue === 0 && (
              <ScheduleTable
                title="Day Shift - Main Operations"
                data={filteredData["day-shift"]}
                section="day-shift"
                timeTracking={timeTracking}
                toggleTime={toggleTime}
                openAdd={openAdd}
                openEdit={openEdit}
                confirmDelete={confirmDelete}
              />
            )}
            {tabValue === 1 && (
              <ScheduleTable
                title="Day Shift - Irrigation"
                data={filteredData["irrigation"]}
                section="irrigation"
                timeTracking={timeTracking}
                toggleTime={toggleTime}
                openAdd={openAdd}
                openEdit={openEdit}
                confirmDelete={confirmDelete}
              />
            )}
            {tabValue === 2 && (
              <ScheduleTable
                title="Night Shift"
                data={filteredData["night-shift"]}
                section="night-shift"
                timeTracking={timeTracking}
                toggleTime={toggleTime}
                openAdd={openAdd}
                openEdit={openEdit}
                confirmDelete={confirmDelete}
              />
            )}
          </Box>
        </Grid>

        {/* Quick Tools */}
        <Grid item xs={12} className="no-print">
          <Button
            variant="contained"
            color="error"
            onClick={() => {
              localStorage.removeItem(STORAGE_KEY);
              localStorage.removeItem("timeTrackingState");
              setData(SAMPLE_DATA);
              setTimeTracking({});
              setSnack({
                severity: "success",
                message: "Data Reset to Sample",
              });
            }}
          >
            Reset All Data to Sample
          </Button>
        </Grid>
      </Grid>

      {/* Entry Dialog Component */}
      <EntryDialog
        open={openDialog}
        editing={editing}
        setEditing={setEditing}
        handleClose={handleCloseDialog}
        handleSave={handleSave}
      />

      {/* Confirm Delete Dialog (kept here as it's small and uses main state) */}
      <Dialog open={openConfirm} onClose={() => setOpenConfirm(false)}>
        <DialogTitle>Confirm Delete</DialogTitle>
        <DialogContent>
          <Typography>
            Are you sure you want to delete the entry for{" "}
            <strong>{toDelete?.name}</strong> (No: {toDelete?.no})?
          </Typography>
        </DialogContent>
        <DialogActions>
          <Button onClick={() => setOpenConfirm(false)}>Cancel</Button>
          <Button
            color="error"
            variant="contained"
            startIcon={<Delete />}
            onClick={doDelete}
          >
            Delete
          </Button>
        </DialogActions>
      </Dialog>

      {/* Snackbar Notifications */}
      <Snackbar
        open={!!snack}
        autoHideDuration={3000}
        onClose={() => setSnack(null)}
        anchorOrigin={{ vertical: "bottom", horizontal: "right" }}
      >
        {snack && (
          <Alert
            onClose={() => setSnack(null)}
            severity={snack.severity}
            sx={{ width: "100%" }}
          >
            {snack.message}
          </Alert>
        )}
      </Snackbar>

      {/* Print styles */}
      <style>{`@media print { .no-print { display: none !important; } .MuiPaper-root { box-shadow: none !important; } }`}</style>
    </Container>
  );
}
