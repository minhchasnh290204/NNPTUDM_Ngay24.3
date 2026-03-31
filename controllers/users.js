let userModel = require("../schemas/users");
let bcrypt = require('bcrypt');
const crypto = require('crypto');
const exceljs = require('exceljs');
const roleModel = require('../schemas/roles');
const { sendMail } = require('../utils/mailHandler');

module.exports = {
    CreateAnUser: async function (username, password, email, role,session,
        fullName, avatarUrl, status, loginCount
    ) {
        let hashedPassword = bcrypt.hashSync(password, 10);
        let newUser = new userModel({
            username: username,
            password: hashedPassword,
            email: email,
            fullName: fullName,
            avatarUrl: avatarUrl,
            status: status,
            role: role,
            loginCount: loginCount
        })
        await newUser.save({session});
        return newUser;
    },
    FindUserByUsername: async function (username) {
        return await userModel.findOne({
            isDeleted: false,
            username: username
        })
    }, FindUserByEmail: async function (email) {
        return await userModel.findOne({
            isDeleted: false,
            email: email
        })
    },
    FindUserByToken: async function (token) {
        let result =  await userModel.findOne({
            isDeleted: false,
            forgotPasswordToken: token
        })
        if(result.forgotPasswordTokenExp>Date.now()){
            return result;
        }
        return false
    },
    CompareLogin: async function (user, password) {
        if (bcrypt.compareSync(password, user.password)) {
            user.loginCount = 0;
            await user.save()
            return user;
        }
        user.loginCount++;
        if (user.loginCount == 3) {
            user.lockTime = new Date(Date.now() + 24 * 60 * 60 * 1000);
            user.loginCount = 0;
        }
        await user.save()
        return false;
    },
    GetUserById: async function (id) {
        try {
            let user = await userModel.findOne({
                _id: id,
                isDeleted: false
            }).populate('role')
            return user;
        } catch (error) {
            return false;
        }
    },
    ImportUsersFromFile: async function (filePath) {
        const workbook = new exceljs.Workbook();
        await workbook.xlsx.readFile(filePath);
        const worksheet = workbook.getWorksheet(1); // assuming first sheet
        const role = await roleModel.findOne({ name: 'user' });
        if (!role) {
            throw new Error('Role "user" not found');
        }
        const importedUsers = [];
        worksheet.eachRow((row, rowNumber) => {
            if (rowNumber === 1) return; // skip header
            const username = row.getCell(1).value;
            const email = row.getCell(2).value;
            if (username && email) {
                const plainPassword = crypto.randomBytes(8).toString('hex'); // 16 characters
                const hashedPassword = bcrypt.hashSync(plainPassword, 10);
                const newUser = new userModel({
                    username: username,
                    password: hashedPassword,
                    email: email,
                    role: role._id,
                    status: true
                });
                importedUsers.push({ user: newUser, plainPassword });
            }
        });
        for (const { user, plainPassword } of importedUsers) {
            await user.save();
            await sendMail(user.email, 'Your Account Password', `Your password is: ${plainPassword}`);
        }
        return importedUsers.length;
    }
}