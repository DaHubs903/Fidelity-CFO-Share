import { Router, type IRouter } from "express";
import healthRouter from "./health";
import authRouter from "./auth";
import cfpRouter from "./cfp";

const router: IRouter = Router();

router.use(healthRouter);
router.use(authRouter);
router.use(cfpRouter);

export default router;
