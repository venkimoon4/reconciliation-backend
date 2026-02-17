const express = require("express");
const { reconciliateExcelFiles } = require("../controller/upload");

const router = express();

router.get("/v1/reconciliate-files", reconciliateExcelFiles);

module.exports = router;
