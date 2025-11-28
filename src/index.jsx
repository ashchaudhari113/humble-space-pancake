// src/index.js
import React from "react";
import { createRoot } from "react-dom/client";
import App from "./App";
import { CssBaseline } from "@mui/material";

const container = document.getElementById("root");
const root = createRoot(container);

root.render(
  <React.StrictMode>
    {/* CssBaseline resets browser styles for consistent look */}
    <CssBaseline />
    <App />
  </React.StrictMode>
);
