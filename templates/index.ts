import { cafePack } from "./cafe";
import { cashbook } from "./cashbook";
import { clinicPack } from "./clinic";
import { invoicePack } from "./invoice-pack";
import type { Template } from "./kit";
import { landlordPack } from "./landlord";
import { monthlyBooks } from "./monthly-books";
import { mpesaStatement } from "./mpesa-statement";
import { payeCalculator } from "./paye-calculator";
import { payrollRegister } from "./payroll";
import { pharmacyPack, retailPack } from "./shop";

export const TEMPLATES: Template[] = [
  invoicePack, cashbook, payeCalculator, monthlyBooks, mpesaStatement, payrollRegister,
  retailPack, pharmacyPack, clinicPack, cafePack, landlordPack,
];
