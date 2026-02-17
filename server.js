const express = require("express");
const { PORT } = require("./config/env");
const app = express();
const cors = require("cors");
const morgan = require("morgan");
const uploadRouter = require("./routes/upload.js");

app.use(cors());
app.use(express.json());
app.use(express.urlencoded({ extended: true }));
app.use(morgan("dev"));

app.use("/api/recon", uploadRouter);

app.listen(PORT, () => {
  console.log(`Listening to Port ${PORT}`);
});
