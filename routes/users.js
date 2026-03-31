var express = require("express");
var router = express.Router();
let { CreateUserValidator, validationResult } = require('../utils/validatorHandler')
let userModel = require("../schemas/users");
let userController = require('../controllers/users')
let { CheckLogin, CheckRole } = require('../utils/authHandler')
let { uploadExcel } = require('../utils/uploadHandler')
let exceljs = require('exceljs')
let path = require('path')
let fs = require('fs')
let mongoose = require('mongoose');
let roleModel = require('../schemas/roles')
let { sendMail } = require('../utils/mailHandler')


router.get("/", CheckLogin, CheckRole("ADMIN", "MODERATOR"), async function (req, res, next) {
  let users = await userModel
    .find({ isDeleted: false })
    .populate({
      path: 'role',
      select: 'name'
    })
  res.send(users);
});

router.get("/:id",CheckLogin,CheckRole("ADMIN"), async function (req, res, next) {
  try {
    let result = await userModel
      .find({ _id: req.params.id, isDeleted: false })
    if (result.length > 0) {
      res.send(result);
    }
    else {
      res.status(404).send({ message: "id not found" });
    }
  } catch (error) {
    res.status(404).send({ message: "id not found" });
  }
});

router.post("/", CreateUserValidator, validationResult, async function (req, res, next) {
  try {
    let newItem = await userController.CreateAnUser(
      req.body.username, req.body.password, req.body.email, req.body.role
    )
    res.send(newItem);
  } catch (err) {
    res.status(400).send({ message: err.message });
  }
});

router.put("/:id", async function (req, res, next) {
  try {
    let id = req.params.id;
    let updatedItem = await
      userModel.findByIdAndUpdate(id, req.body, { new: true });

    if (!updatedItem) return res.status(404).send({ message: "id not found" });

    let populated = await userModel
      .findById(updatedItem._id)
    res.send(populated);
  } catch (err) {
    res.status(400).send({ message: err.message });
  }
});

router.delete("/:id", async function (req, res, next) {
  try {
    let id = req.params.id;
    let updatedItem = await userModel.findByIdAndUpdate(
      id,
      { isDeleted: true },
      { new: true }
    );
    if (!updatedItem) {
      return res.status(404).send({ message: "id not found" });
    }
    res.send(updatedItem);
  } catch (err) {
    res.status(400).send({ message: err.message });
  }
});

router.post('/import', uploadExcel.single('file'), async function (req, res, next) {
  if (!req.file) {
    res.send({
      message: "file khong duoc rong"
    })
    return
  }

  let workBook = new exceljs.Workbook();
  let filePath = path.join(__dirname, '../uploads', req.file.filename)
  await workBook.xlsx.readFile(filePath)
  let worksheet = workBook.worksheets[0];
  let result = [];

  let roleUser = await roleModel.findOne({ name: { $regex: /^user$/i } })
  if (!roleUser) {
    fs.unlinkSync(filePath)
    return res.status(400).send({ message: "Role 'user' khong ton tai" })
  }

  let existingUsers = await userModel.find({ isDeleted: false })
  let existingUsernames = new Set(existingUsers.map(u => u.username.toLowerCase()))
  let existingEmails = new Set(existingUsers.map(u => u.email.toLowerCase()))

  for (let index = 2; index <= worksheet.rowCount; index++) {
    const row = worksheet.getRow(index)
    let username = row.getCell(1).value
    let email = row.getCell(2).value

    let errorsRow = []
    if (!username || !String(username).trim()) {
      errorsRow.push("username khong duoc rong")
    }
    if (!email || !String(email).trim()) {
      errorsRow.push("email khong duoc rong")
    }

    username = String(username).trim()
    email = String(email).trim().toLowerCase()

    if (username && existingUsernames.has(username.toLowerCase())) {
      errorsRow.push("username da ton tai")
    }
    if (email && existingEmails.has(email.toLowerCase())) {
      errorsRow.push("email da ton tai")
    }

    if (errorsRow.length > 0) {
      result.push({ success: false, data: errorsRow })
      continue
    }

    let password = Array.from({ length: 16 }, () => Math.floor(Math.random() * 36).toString(36)).join('')

    let session = await mongoose.startSession()
    session.startTransaction()
    try {
      let newUser = await userController.CreateAnUser(username, password, email, roleUser._id, session)
      await session.commitTransaction()
      await session.endSession()

      existingUsernames.add(username.toLowerCase())
      existingEmails.add(email.toLowerCase())

      await sendMail(
        email,
        "Thong tin tai khoan moi",
        `Chao ${username},\n\nTai khoan cua ban da duoc tao. Mat khau tam thoi: ${password}\nVui long doi mat khau sau khi dang nhap.`,
        `<p>Chao <b>${username}</b>,</p><p>Tai khoan cua ban da duoc tao.</p><p><b>Mat khau tam thoi:</b> ${password}</p><p>Vui long doi mat khau sau khi dang nhap.</p>`
      )

      result.push({ success: true, data: { username, email, password } })
    } catch (error) {
      await session.abortTransaction();
      await session.endSession();
      result.push({ success: false, data: [error.message] })
    }
  }

  fs.unlinkSync(filePath)
  result = result.map((r, index) => {
    if (r.success) {
      return { [index + 1]: r.data }
    } else {
      return { [index + 1]: r.data.join(',') }
    }
  })
  res.send(result)
})

module.exports = router;