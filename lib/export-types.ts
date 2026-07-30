export type RegistrationTransportType = 0 | 1 | 2 | 3 | 4 | 5

export type ExportRequest = {
  url: string
  method: string
  headers: Record<string, string>
  gateId: string
  CompanyPayName: string
  fromDate: string
  toDate: string
  orderbyCreate: boolean
  StepCheck: boolean
  RegistrationTransportStep: number
  typeRegistrationTransport: RegistrationTransportType[]
  extraBody: Record<string, unknown>
}

export type GoodsDetail = {
  nameProduct: string | null
}

export type TransportGoods = {
  companyName: string | null
  numberHQ: string | null
  typeHQ: string | null
  datetimeCreateHQ: string | null
  registrationTransportGoodsDetails: GoodsDetail[]
}

export type TransportDetail = {
  licensePlate: string | null
  dedicatedLicensePlate: string | null
  numberOfContainer: string | null
  numberOfTrailer: string | null
  unloadingPlace: string | null
  vehicleType: { name: string | null } | null
}

export type ChangeVehicle = {
  licencePlateChange: string | null
}

export type TransportRegistration = {
  createDate: string | null
  numberOfDeclaration: string | null
  feePayingCompanyName: string | null
  totalWeight: number | null
  type: number | null
  isFinish: boolean | null
  isChangeVehicle: boolean | null
  confirmFinish: boolean | null
  importExportTypeChanges: string[] | null
  registrationTransportGoods: TransportGoods[]
  registrationTransportDetails: TransportDetail[]
  changeVehicles: ChangeVehicle[]
}

export type ApiResponse = {
  result: number
  message?: string
  data?: TransportRegistration[]
}
